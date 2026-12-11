/**
 * 文档锚点视图 · Host 服务
 *
 * 职责：
 *   1. 登记一篇 docx（路径或 base64），算出「段落序列 + 大纲」，落盘；
 *   2. 给浏览器返回渲染所需的 docx 字节（docx-preview 在客户端渲染）；
 *   3. 维护用户标记（可带锚点），供面板列表与 Agent 读写；
 *   4. 面对 Agent 的工具接口（open/list/outline/marks），让别的会话也能用。
 *
 * 边界：**只读用户的文档**，不改它；所有写操作只写本插件自己的数据目录。
 */

import fs from 'node:fs'
import { createHash } from 'node:crypto'
import path from 'node:path'
import { Readable, Transform } from 'node:stream'
import { pipeline } from 'node:stream/promises'

import { readZipBuffer } from './ooxml.js'
import { toFinalView, hasTrackedChanges } from './finalview.js'
import { parseParagraphs, parseStyles, buildOutline, occurrenceMap, foldText } from './docparse.js'
import { parsePdf } from './pdfparse.js'
import { DocStore, resolveDataDir } from './store.js'

/**
 * 解析一份 docx 时**真正需要**的 ZIP 条目。
 *
 * ⚠️ 刻意不列图片、嵌入对象、theme、字体……它们对「段落序列 + 大纲」毫无贡献，
 *    却可能是文件体积的绝大部分。列进来就等于让宿主把它们全部解压进内存。
 *
 * @type {string[]}
 */
const DOC_PARTS = ['word/document.xml', 'word/styles.xml']

/* ------------------------------------------------------------------ */
/* PDF 跨行断句：阅读层合并                                             */
/* ------------------------------------------------------------------ */

/**
 * 一句(或一段话)在 PDF 里是否被"编辑性"地断行——即换行只是排版换行,
 * 不是句子/段落边界。判定依据:上一行结尾的字符。
 *
 * 中文排版里一行常在任意字处断开,下一行接着写;结尾若是句末标点
 * (。！？；：)或右引号/括号,就是真边界,不该接下一行。
 *
 * @param {string} line
 * @returns {boolean} true=这行末尾是"未完成",应与下一行拼起来
 */
function isWrappedLine(line) {
  const s = String(line ?? '').replace(/\s+$/, '')
  if (!s) return false
  const last = s[s.length - 1]
  // 句末标点 → 真正的边界
  if (/[。！？!?；;：:…）)\]】》」』”"]/.test(last)) return false
  // 结尾是英文句号(需前面有内容,避免把 "..." 单字符误判)/逗号也无妨连读
  return true
}

/**
 * 把一组"按物理行切出来"的段落,合并成通顺的句子(供 Agent 阅读)。
 *
 * ⚠️ 只用于**输出文本**,不改存储的 paragraphs 与锚点——PDF 锚点精度依赖
 *    每一行的 rect,改存储会破坏跳转。这里仅把"该连读的行"用空串相接,
 *    让模型读到完整句子(如 "所以选型不"+"是挑最强的那个" → "所以选型不是…")。
 *
 * 合并后仍保留**首行的 index**(锚点跳到首行即可,PDF 靠 rect);spans 记录
 * 覆盖了哪些原始行,便于渲染时说明、也便于定位。
 *
 * @param {Array<{index:number, text:string}>} lines 连续段落(已按 index 顺序)
 * @returns {Array<{index:number, text:string, spans:number[]}>}
 */
export function mergeWrappedLines(lines) {
  const out = []
  let cur = null
  for (const line of lines) {
    const t = String(line?.text ?? '').trim()
    if (!t) continue
    if (!cur) {
      cur = { index: line.index, text: t, spans: [line.index], page: line.page }
      continue
    }
    // 上一行"未完成"→ 接到同一句(中文排版换行不加空格,直接相接)
    if (isWrappedLine(cur.text)) { cur.text += t; cur.spans.push(line.index) }
    else { out.push(cur); cur = { index: line.index, text: t, spans: [line.index], page: line.page } }
  }
  if (cur) out.push(cur)
  return out
}

/* ------------------------------------------------------------------ */
/* 句子流：阅读单位（锚点仍用物理行）                                   */
/* ------------------------------------------------------------------ */

/**
 * 把一段合并后的文本按句末标点切成句子。
 *
 * 防误伤：小数点/版本号（3.14、1.2 节）不断；省略号 …… / ... 不断在中间；
 * 句末标点后的右引号/右括号并入本句（"他说完了。" 不会被拆成两句）。
 *
 * @param {string} text
 * @returns {Array<string>}
 */
export function splitTextIntoSentences(text) {
  const s = String(text ?? '')
  const out = []
  let buf = ''
  const push = () => { const t = buf.trim(); if (t) out.push(t); buf = '' }
  for (let i = 0; i < s.length; i++) {
    const ch = s[i]
    buf += ch
    if (ch === '…') {
      // 省略号常是句中停顿("第二句……结束。"),不在此断句——交给后面的句号；
      // 整段收进 buf，避免把 "……" 拆成单字符。
      while (s[i + 1] === '…') buf += s[++i]
      continue
    }
    if ('。！？!?；;'.includes(ch)) {
      // 句末标点后紧跟的右引号/右括号属于本句（含直引号 " '）
      while (i + 1 < s.length && /[”』」）)\]】》"']/.test(s[i + 1])) buf += s[++i]
      push()
      continue
    }
    if (ch === '.') {
      const prev = s[i - 1] || '', next = s[i + 1] || ''
      if (/\d/.test(prev) && /\d/.test(next)) continue   // 3.14 / 1.2
      if (prev === '.' || next === '.') continue          // ... 省略号
      push()
      continue
    }
  }
  push()
  return out
}

/**
 * 段落 → 句子流（所有文档统一；docx 段多是语义段，PDF 靠跨行合并断句）。
 *
 * 每句带：no(句序号)、text、index(锚点首行)、spans(覆盖的物理行)、page。
 * 不改存储、不改锚点体系——句只是"阅读视图"，锚点/高亮仍落在物理行上。
 *
 * @param {Array<{index:number, text:string, page?:number}>} paras
 * @returns {Array<{no:number, text:string, index:number, spans:number[], page?:number}>}
 */
export function splitIntoSentences(paras) {
  const list = (paras ?? []).filter((p) => p && String(p.text ?? '').trim())
  const sentences = []

  // 把"该连读的行"合成一块，同时记录每个字符来自哪一行(owner)，
  // 这样每句能精确锚到它**起始的那个物理行**，而不是整块的第一行。
  let blocks = []
  let cur = null
  for (const p of list) {
    const t = String(p.text ?? '').trim()
    if (!cur) {
      cur = { text: '', owners: [], pages: [] }
      blocks.push(cur)
    } else if (!isWrappedLine(cur.text)) {
      cur = { text: '', owners: [], pages: [] }
      blocks.push(cur)
    }
    for (let k = 0; k < t.length; k++) { cur.text += t[k]; cur.owners.push(p.index) }
    cur.pages.push({ index: p.index, page: p.page })
  }

  for (const block of blocks) {
    if (!block.text) continue
    for (const t of splitTextIntoSentences(block.text)) {
      if (!t) continue
      // 这句在 block 里的起点 → 对应物理行
      const pos = block.text.indexOf(t)
      const startLine = pos >= 0 ? block.owners[pos] : block.owners[0]
      // spans：句子覆盖到的物理行（去重、保序）
      const spans = []
      if (pos >= 0) {
        for (let k = pos; k < pos + t.length && k < block.owners.length; k++) {
          const idx = block.owners[k]
          if (!spans.includes(idx)) spans.push(idx)
        }
      } else {
        spans.push(startLine)
      }
      const pg = block.pages.find((x) => x.index === startLine)?.page
      const s = { no: sentences.length, text: t, index: startLine, spans }
      if (pg !== undefined) s.page = pg
      sentences.push(s)
    }
  }
  return sentences
}

/* ------------------------------------------------------------------ */
/* 配置                                                               */
/* ------------------------------------------------------------------ */

/** 配置校验（Cordis 的 `~standard` 校验协议）。 */
export const Config = {
  '~standard': {
    version: 1,
    vendor: 'dsh-doc-anchor-viewer',
    validate(value) {
      const v = (value && typeof value === 'object') ? { ...value } : {}
      const num = (k, def, min, max) => {
        const n = Number(v[k] ?? def)
        if (!Number.isFinite(n) || n < min || n > max) return def
        return n
      }
      return {
        value: {
          dataDir: typeof v.dataDir === 'string' ? v.dataDir.trim() : '',
          maxDocxMb: num('maxDocxMb', 30, 1, 200),
          // PDF 通常比 docx 大得多（扫描件动辄几十 MB），单独给一个上限
          maxPdfMb: num('maxPdfMb', 60, 1, 300),
        },
      }
    },
  },
}

/* ------------------------------------------------------------------ */
/* 失败返回                                                            */
/* ------------------------------------------------------------------ */

/**
 * 统一的失败形状（Remote 与工具都吃这一种）。
 * @param {string} code
 * @param {string} message
 * @returns {{ok:false, error:{code:string, message:string}}}
 */
function fail(code, message) {
  return { ok: false, error: { code, message } }
}

/**
 * Remote 参数在这条链路上会被包成 `{ request: {...} }`；两种形状都接受。
 * @param {any} request
 * @returns {any}
 */
function unwrapArg(request) {
  if (request && typeof request === 'object' && request.request && typeof request.request === 'object') {
    return request.request
  }
  return request && typeof request === 'object' ? request : {}
}

/** 剥掉用户从资源管理器复制的引号。 */
function stripQuotes(v) {
  let s = String(v ?? '').trim()
  if (s.length >= 2) {
    const a = s[0]
    const b = s[s.length - 1]
    if ((a === '"' && b === '"') || (a === "'" && b === "'")) s = s.slice(1, -1).trim()
  }
  return s
}

/**
 * docId 的形状校验。
 *
 * ⚠️ 必须在**进入 store 之前**检查：docId 会被拼进文件路径，
 * `../../x` 这种值可以读到数据目录外的文件。抛异常也不行——Remote 会把
 * 未捕获的异常翻成 gateway/internal，用户看到的是一句莫名的话；
 * 这里统一返回可读的业务失败。
 *
 * @param {any} docId
 * @returns {string|null} 合法时返回原值，否则返回 null
 */
function safeDocId(docId) {
  const s = String(docId ?? '')
  return /^[A-Za-z0-9_-]{1,64}$/.test(s) ? s : null
}

/**
 * docId 由绝对路径 + 修改时间决定：同一份文件重复打开落到同一条记录，
 * 改过之后（mtime 变）自然成为新记录，旧标记不会错误地挂到新内容上。
 * @param {string} filePath
 * @param {number} mtimeMs
 * @returns {string}
 */
function makeDocId(filePath, mtimeMs) {
  const h = createHash('sha1').update(String(filePath).toLowerCase() + '\u0000' + mtimeMs).digest('hex')
  return 'd' + h.slice(0, 16)
}

/* ------------------------------------------------------------------ */
/* 评判字段（结构化，供面板分类着色）                                    */
/* ------------------------------------------------------------------ */

/**
 * 推荐的危险程度取值。
 *
 * ⚠️ 这**不是白名单**，只是给调用方（尤其是模型）的默认词汇建议。
 * 任何字符串都会被接受并按值自动配色——这个插件不想只服务于招投标，
 * 医疗病历、合同审阅、代码评审都能用它打标记，各自有各自的严重程度词汇。
 *
 * 内置值的好处只有一个：面板上有现成的中文标签与语义色；
 * 自定义值则原样显示、颜色由字符串哈希稳定生成（同一个词永远是同一个颜色）。
 */
export const SUGGESTED_SEVERITIES = ['fatal', 'high', 'medium', 'low', 'info']

/** 推荐的分类取值。同样**不是白名单**，任何字符串都接受。 */
export const SUGGESTED_CATEGORIES = [
  'invalid', 'qualification', 'scoring', 'technical', 'commercial', 'contract', 'other',
]

/**
 * 向后兼容的别名。
 *
 * 早期版本把这两个当强制枚举导出，外部可能已经引用了这两个名字；
 * 语义已放宽，但名字保留，避免无谓的破坏性改动。
 */
export const SEVERITIES = SUGGESTED_SEVERITIES
export const CATEGORIES = SUGGESTED_CATEGORIES

/** 标签/分类这类自由文本的上限：够表达语义，又不至于把界面撑爆。 */
const LABEL_MAX = 40

/**
 * 归一一个自由标签（严重程度、分类都用它）。
 *
 * 只做三件事：去首尾空白、去掉控制字符、限长。**不改大小写、不做白名单过滤**——
 * 调用方想用「严重」「P0」「blocker」「待确认」都行，插件不该替它决定词汇表。
 *
 * @param {any} v
 * @returns {string} 空串表示未设置
 */
function normLabel(v) {
  const raw = String(v ?? '')
  // 去掉控制字符（含换行/制表）：它们会破坏徽标的单行布局
  const cleaned = raw.replace(/[\u0000-\u001f\u007f]/g, ' ').replace(/\s+/g, ' ').trim()
  return cleaned.length > LABEL_MAX ? cleaned.slice(0, LABEL_MAX) : cleaned
}

/**
 * 归一一个可选的自定义颜色。
 *
 * 允许的值：十六进制（#rgb/#rrggbb）、rgb()/hsl() 函数、以及常用颜色名。
 * 不合法的一律落成空串——面板会退回「按 severity 哈希配色」，
 * 而不是把一段奇怪的字符串塞进 style 里。
 *
 * @param {any} v
 * @returns {string} 合法时返回原值，否则空串
 */
function normColor(v) {
  const s = String(v ?? '').trim()
  if (!s || s.length > 40) return ''
  if (/^#(?:[0-9a-f]{3}|[0-9a-f]{6}|[0-9a-f]{8})$/i.test(s)) return s
  if (/^(?:rgb|hsl)a?\([0-9.,%\s/]+\)$/i.test(s)) return s
  if (/^[a-z]{3,20}$/i.test(s)) return s
  return ''
}

/* ------------------------------------------------------------------ */
/* 服务                                                               */
/* ------------------------------------------------------------------ */

/**
 * 文档锚点视图服务。
 *
 * 公开方法即 Remote 面 + Agent 工具面（两边调用**同一份**实现，不各写一条逻辑）。
 */
export class DocAnchorViewer {
  /**
   * @param {object} ctx Cordis 上下文
   * @param {{dataDir?:string, maxDocxMb?:number}} config
   */
  constructor(ctx, config) {
    this.ctx = ctx
    this.config = config ?? {}
    this.dataDir = resolveDataDir(this.config.dataDir)
    this.store = new DocStore(this.dataDir)

    /**
     * Gateway 的服务发现直接读这个属性，而且必须挂在**实例**上。
     *
     * ⚠️ 只写 prototype 上的方法列表是不够的：Gateway 的 collectSrcClaims /
     * resolveBinding 都先要求 `Reflect.get(original, 'typertRemote')` 是个对象，
     * 并且 service === 实例、serviceKey / namespace 都对得上。少了这一条，
     * 整个命名空间根本不会进路由表，客户端调用表现为 **HTTP 404**——
     * 注意是「整个命名空间不存在」，不是「这个方法不存在」，
     * 所以很容易被误判成插件没装上或宿主没重载。
     */
    this.typertRemote = bindTypertRemote(this, 'docAnchorViewer', { namespace: 'docAnchor' })
  }

  /* ---------------- 内部：读 docx 并算结构 ---------------- */

  /**
   * 从字节解析出段落与大纲。
   *
   * ⚠️ 只解 ZIP 里**需要的两个条目**：解析只要 document.xml 与 styles.xml，
   *    图片、嵌入对象一概不解压——一份几十 MB 的招标文件里图片能占绝大多数体积，
   *    把它们全部 inflate 进内存既慢又危险（docx-preview 在浏览器里渲染时用的
   *    是**原始 docx 字节**，走的是 getDocxBytes，跟这里不是同一条路）。
   *
   * @param {Buffer} buf docx 字节
   * @returns {{paragraphs:Array, outline:Array, occurrence:Object, stats:object}}
   */
  _analyze(buf) {
    // 真实超长招标文件的 document.xml 解压后可达 75MB（实测 38MB 的邮政标书），
    // 默认 64MB 单条目上限会把它误判成压缩炸弹。这里放宽到 512MB：
    // maxOutputLength 是边解边停，真正的炸弹仍会在 512MB 处被挡（不会先分配内存）。
    const entries = readZipBuffer(buf, {
      only: DOC_PARTS,
      maxOutputLength: 512 * 1024 * 1024,
      maxTotalBytes: 768 * 1024 * 1024,
    })
    const docXml = entries.get('word/document.xml')
    if (!docXml) throw new Error('DOCX_NO_DOCUMENT_XML：这不是一个有效的 .docx')
    const stylesXml = entries.get('word/styles.xml')

    const styles = parseStyles(stylesXml ? stylesXml.toString('utf8') : '')
    const paragraphs = parseParagraphs(docXml.toString('utf8'), styles)
    const outline = buildOutline(paragraphs)
    const occ = occurrenceMap(paragraphs)

    // occurrence 用普通对象（段落序号 → 第几次）序列化，体积比数组键值对小
    const occurrence = {}
    for (const [k, v] of occ) occurrence[k] = v

    const textChars = paragraphs.reduce((n, p) => n + (p.text ? p.text.length : 0), 0)
    return {
      paragraphs,
      outline,
      occurrence,
      stats: {
        paragraphs: paragraphs.length,
        headings: outline.length,
        chars: textChars,
        styles: styles.size,
      },
    }
  }

  /**
   * 按文件类型分派解析。docx 走 ZIP+OOXML，pdf 走 PDF.js。
   *
   * 两条管线产出**同构**的结构（paragraphs / outline / occurrence / stats），
   * 所以后面的存储、标记、大纲、工具接口完全不用区分格式。
   *
   * @param {string} filePath
   * @param {Buffer} buf
   * @returns {Promise<object>}
   */
  async _analyzeAny(filePath, buf) {
    const ext = path.extname(filePath).toLowerCase()
    if (ext === '.pdf') return parsePdf(buf)
    return this._analyze(buf)
  }

  /**
   * 由一条记录组装落盘文档。
   * @param {object} input
   * @returns {Promise<object>}
   */
  async _persist(input) {
    const { filePath, buf, stat } = input
    const docId = makeDocId(filePath, stat.mtimeMs)
    const analysis = await this._analyzeAny(filePath, buf)
    const kind = path.extname(filePath).toLowerCase() === '.pdf' ? 'pdf' : 'docx'

    const prev = await this.store.readDoc(docId)
    const doc = {
      schemaVersion: 1,
      id: docId,
      // kind 决定浏览器侧用哪个渲染器；老记录没有这个字段，按 docx 处理
      kind,
      path: filePath,
      title: input.title || path.basename(filePath, path.extname(filePath)),
      size: stat.size,
      mtimeMs: stat.mtimeMs,
      openedAt: new Date().toISOString(),
      stats: analysis.stats,
      // 段落只存匹配需要的两个字段，不存样式细节——面板不展示它们，
      // 存了只会让单篇文档 JSON 从几百 KB 涨到几 MB。
      paragraphs: analysis.paragraphs.map((p) => ({
        index: p.index,
        text: p.text,
        norm: p.norm,
        heading: p.heading,
        level: p.level,
        // PDF 段落带页码与坐标；docx 没有这两项，undefined 不会写进 JSON
        ...(p.page ? { page: p.page } : {}),
        ...(p.rect ? { rect: p.rect } : {}),
      })),
      outline: analysis.outline,
      occurrence: analysis.occurrence,
      // PDF 独有：每页尺寸与每段的 PDF 坐标，客户端用来在 canvas 上摆锚点
      ...(analysis.pageSizes ? { pageSizes: analysis.pageSizes } : {}),
      // 标记是用户的，重复登记同一份文件时要保住
      marks: Array.isArray(prev?.marks) ? prev.marks : [],
    }
    await this.store.saveDoc(doc)
    return doc
  }

  /* ---------------- Remote / 工具：读 ---------------- */

  /**
   * 诊断：数据目录、配置、能力。
   * @returns {Promise<object>}
   */
  async diagnostics() {
    return {
      ok: true,
      dataDir: this.dataDir,
      maxDocxMb: this.config.maxDocxMb,
      maxPdfMb: this.config.maxPdfMb,
      store: await this.store.diagnostics(),
    }
  }

  /**
   * 已登记的文档列表（最近打开在前）。
   * @returns {Promise<object>}
   */
  async listDocs() {
    const docs = await this.store.listDocs()
    return {
      ok: true,
      docs: docs.map((d) => ({
        id: d.id,
        title: d.title,
        path: d.path,
        openedAt: d.openedAt,
        size: d.size,
        stats: d.stats,
        markCount: d.markCount ?? 0,
      })),
    }
  }

  /**
   * 打开/登记一篇 docx。
   *
   * 两种来源：
   *   · filePath —— 服务器本地绝对路径（Agent 最常用）；
   *   · base64   —— 浏览器选文件后传上来的字节（面板「打开本地文件」用）。
   *
   * @param {object} request { filePath?, base64?, fileName?, title? }
   * @returns {Promise<object>}
   */
  async openDoc(request) {
    const input = unwrapArg(request)

    /**
     * 判格式**只看真实文件名**，不能用显示名。
     *
     * ⚠️ PR review 抓到：以前用 `fileName ?? title` 判格式，而 title 只是
     *    给人看的显示名——40MB 的 PDF 配个 title「Report」就会按 docx 的
     *    30MB 上限被拒；反过来 docx 叫「Report.pdf」又拿到了 PDF 的宽松上限。
     *
     * 有 filePath 时**一律以它的扩展名为准**；fileName/title 只在
     * 上传（没有路径、字节是 base64）时才有意义——那时它们就是文件的真名。
     */
    let filePath = stripQuotes(input.filePath)
    const nameHint = filePath
      ? path.basename(filePath)
      : stripQuotes(input.fileName ?? input.title ?? '')
    const hintExt = path.extname(nameHint).toLowerCase()
    const isPdfHint = hintExt === '.pdf'
    // 路径打开：不再限制体积——解析只读 word/document.xml（跳过图片），
    // 大文件的瓶颈在传输，已由 getSourceBytes 的二进制通道解决。
    // base64 上传仍需上限：btoa/Node 字符串有硬上限，去掉只会直接崩。
    const maxMb = isPdfHint
      ? Number(this.config.maxPdfMb ?? 60)
      : Number(this.config.maxDocxMb ?? 30)
    const maxBytes = Infinity // 路径分支不限；base64 分支下面单独判

    let buf = null
    let stat = null

    if (filePath) {
      let st
      try { st = fs.statSync(filePath) } catch {
        return fail('doc/file-not-found', '文件不存在：' + filePath)
      }
      if (!st.isFile()) return fail('doc/not-a-file', '路径不是文件：' + filePath)
      const ext = path.extname(filePath).toLowerCase()
      if (ext !== '.docx' && ext !== '.pdf') {
        return fail('doc/unsupported-format', '只支持 .docx 与 .pdf；旧版 .doc 请先用 Word 另存为 .docx')
      }
      if (st.size > maxBytes) {
        return fail('doc/file-too-large', `文件 ${(st.size / 1048576).toFixed(1)}MB 超过上限 ${maxMb}MB`)
      }
      buf = fs.readFileSync(filePath)
      stat = { size: st.size, mtimeMs: st.mtimeMs }
    } else {
      // base64 上传：保留给外部 API 兼容（面板选文件与 Agent 工具都不走这里，
      // 它们走二进制通道）。不再限制体积——真正的调用方自己保证载荷可传输。
      const b64 = String(input.base64 ?? '')
      if (!b64) return fail('doc/invalid-input', '需要 filePath 或 base64 之一')
      buf = Buffer.from(b64, 'base64')
      if (!buf.length) return fail('doc/invalid-input', 'base64 解码为空，文件可能没读全')
      const name = String(input.fileName ?? input.title ?? (isPdfHint ? 'uploaded.pdf' : 'uploaded.docx'))
      // 上传的文件没有稳定路径。用内容哈希当路径标识，保证同一份文件重复打开命中同一条记录。
      const hash = createHash('sha1').update(buf).digest('hex').slice(0, 16)
      filePath = path.join(this.dataDir, 'uploads', hash + '-' + path.basename(name))
      try {
        fs.mkdirSync(path.dirname(filePath), { recursive: true })
        if (!fs.existsSync(filePath) || fs.statSync(filePath).size !== buf.length) {
          fs.writeFileSync(filePath, buf)
        }
      } catch (e) {
        return fail('doc/storage-failed', '保存上传文件失败：' + String(e?.message ?? e))
      }
      stat = { size: buf.length, mtimeMs: 0 }
    }

    let doc
    try {
      doc = await this._persist({ filePath, buf, stat, title: stripQuotes(input.title) })
    } catch (e) {
      const msg = String(e?.message ?? e)
      if (msg.startsWith('DOCX_NO_DOCUMENT_XML')) return fail('doc/not-a-docx', '这不是有效的 .docx（缺少 word/document.xml）')
      if (/Invalid PDF|PasswordException|Unable to parse PDF|format error/i.test(msg)) {
        return fail('doc/not-a-pdf', '这不是有效的 PDF，或文件已加密：' + msg)
      }
      // 压缩炸弹 / 条目过大：给一句用户看得懂的话，而不是把 zlib 内部话端出去
      // （条目名来自不可信的 ZIP，绝不能原样透出到界面或日志）。
      if (msg.startsWith('ZIP_ENTRY_TOO_LARGE') || msg.startsWith('ZIP_TOTAL_TOO_LARGE')) {
        return fail('doc/parse-failed', '解析失败：文件里有解压后过大的条目（疑似压缩炸弹），已拒绝读取。')
      }
      if (msg.startsWith('ZIP_BAD_CDH') || msg.startsWith('ZIP_BAD_LFH') || msg.startsWith('ZIP_TRUNCATED')) {
        return fail('doc/parse-failed', '解析失败：文件已损坏或不是有效的 .docx（ZIP 结构不完整）。')
      }
      return fail('doc/parse-failed', '解析失败：' + msg)
    }

    return {
      ok: true,
      doc: {
        id: doc.id,
        title: doc.title,
        path: doc.path,
        openedAt: doc.openedAt,
        stats: doc.stats,
        markCount: doc.marks.length,
      },
    }
  }

  /**
   * 一篇文档的元信息 + 大纲（不含全文段落）。
   * @param {object} request { docId }
   * @returns {Promise<object>}
   */
  async getDoc(request) {
    const docId = safeDocId(unwrapArg(request).docId)
    if (!docId) return fail('doc/invalid-input', '缺少或非法的 docId')
    const doc = await this.store.readDoc(docId)
    if (!doc) return fail('doc/not-found', '文档不存在：' + docId)
    const kind = doc.kind ?? 'docx'
    return {
      ok: true,
      doc: {
        id: doc.id,
        title: doc.title,
        path: doc.path,
        size: doc.size,
        openedAt: doc.openedAt,
        stats: doc.stats,
        kind,
        outline: doc.outline ?? [],
        marks: doc.marks ?? [],
        // PDF 渲染器需要每页尺寸与段落坐标来摆锚点；docx 没有这些字段。
        // 只传 anchor 相关的轻量元数据，不把全文 paragraph 再传一遍（getDigest 才是干那个的）。
        ...(doc.pageSizes ? { pageSizes: doc.pageSizes } : {}),
        ...(kind === 'pdf' ? {
          paragraphMeta: (doc.paragraphs ?? [])
            .filter((p) => p.rect)
            .map((p) => ({ index: p.index, page: p.page, rect: p.rect, text: p.text })),
        } : {}),
      },
    }
  }

  /**
   * 按**绝对路径**查一篇已登记的文档。
   *
   * 侧栏标签页拿到的只有文件路径（地址里带来的），不知道 docId；
   * 它需要知道「这篇文档在我这儿登记过没有」——登记过才显示大纲与标记，
   * 没登记过就退化成普通预览。没有这个方法的话，标签页就得先 listDocs
   * 再自己比对路径，多一次往返、还要在客户端复制 Windows 路径规范化逻辑。
   *
   * @param {object} request { filePath }
   * @returns {Promise<object>} 找到时同 getDoc；找不到时 { ok:true, found:false }
   */
  async getDocByPath(request) {
    const filePath = stripQuotes(unwrapArg(request).filePath)
    if (!filePath) return fail('doc/invalid-input', '缺少 filePath')
    // 路径比较：Windows 忽略大小写与分隔符差异；两边都归一成 / 再比
    const norm = (v) => {
      const t = String(v ?? '').replace(/\\/g, '/').replace(/\/+$/, '')
      return process.platform === 'win32' ? t.toLowerCase() : t
    }
    const docs = await this.store.listDocs()
    const hit = docs.find((d) => norm(d.path) === norm(filePath))
    if (!hit) return { ok: true, found: false, filePath }
    const full = await this.getDoc({ docId: hit.id })
    if (!full.ok) return { ok: true, found: false, filePath }
    return { ...full, found: true }
  }

  /**
   * 只取大纲（Agent 规划阅读顺序时最常用，比 getDoc 更省 token）。
   * @param {object} request { docId }
   * @returns {Promise<object>}
   */
  async getOutline(request) {
    const docId = safeDocId(unwrapArg(request).docId)
    if (!docId) return fail('doc/invalid-input', '缺少或非法的 docId')
    const doc = await this.store.readDoc(docId)
    if (!doc) return fail('doc/not-found', '文档不存在：' + docId)
    return { ok: true, docId: doc.id, title: doc.title, outline: doc.outline ?? [], stats: doc.stats }
  }

  /**
   * 按锚点/关键词取原文段落。
   *
   * 这是「锚点」对 Agent 的那一面：给定某条大纲的 index，或一段文字，
   * 取回它前后若干段——模型据此读上下文，而不是把整篇几百万字塞进上下文。
   *
   * @param {object} request { docId, index?, query?, before?, after?, maxChars? }
   * @returns {Promise<object>}
   */
  async readSection(request) {
    const input = unwrapArg(request)
    const docId = safeDocId(input.docId)
    if (!docId) return fail('doc/invalid-input', '缺少或非法的 docId')
    const doc = await this.store.readDoc(docId)
    if (!doc) return fail('doc/not-found', '文档不存在：' + docId)

    const paras = doc.paragraphs ?? []
    const before = Math.max(0, Math.min(200, Number(input.before ?? 2) || 0))
    const after = Math.max(0, Math.min(400, Number(input.after ?? 12) || 0))
    const maxChars = Math.max(200, Math.min(40000, Number(input.maxChars ?? 6000) || 6000))

    // 定位起点：优先 index，其次 query（精确 → 归一化包含 → 包含）
    let start = -1
    if (input.index !== undefined && input.index !== null && input.index !== '') {
      const n = Number(input.index)
      if (Number.isFinite(n)) start = paras.findIndex((p) => p.index === n)
    }
    if (start < 0 && input.query) {
      const q = String(input.query)
      const qf = q.normalize('NFKC')
      const qn = foldText(q)
      start = paras.findIndex((p) => String(p.text ?? '').normalize('NFKC') === qf)
      if (start < 0) start = paras.findIndex((p) => foldText(p?.norm) === qn)
      if (start < 0) start = paras.findIndex((p) => foldText(p?.norm).includes(qn))
      if (start < 0) start = paras.findIndex((p) => String(p.text ?? '').normalize('NFKC').includes(qf))
    }
    if (start < 0) {
      if (input.query || input.index !== undefined) {
        return fail('doc/anchor-not-found', '在这篇文档里没找到该锚点：' + (input.query ?? input.index))
      }
      start = 0
    }

    const from = Math.max(0, start - before)
    const to = Math.min(paras.length, start + after + 1)
    let picked = []
    let used = 0
    let truncated = false
    const raw = []
    for (let i = from; i < to; i++) {
      const p = paras[i]
      const line = p.text ?? ''
      if (used + line.length > maxChars && raw.length) { truncated = true; break }
      raw.push({ index: p.index, text: line, heading: !!p.heading, level: p.level ?? 0 })
      used += line.length
    }
    // PDF 按物理行切段：合并"未完成行"成完整句，避免模型把跨行的否定词读反
    // （"所以选型不"+"是挑最强的那个" → "所以选型不是挑最强的那个"）。docx 段本就是语义段，不动。
    if (doc.kind === 'pdf') {
      picked = mergeWrappedLines(raw).map((m) => ({
        index: m.index, text: m.text, heading: false, level: 0, spans: m.spans,
      }))
    } else {
      picked = raw
    }
    return {
      ok: true,
      docId: doc.id,
      title: doc.title,
      anchorIndex: paras[start].index,
      total: paras.length,
      truncated,
      wrapped: doc.kind === 'pdf',   // 告诉上层文本已按语义合并过
      paragraphs: picked,
    }
  }

  /**
   * 按句阅读：把文档切成句子流，从第 start 句读 count 句。
   *
   * 为什么要有这个接口：PDF 按物理行切段，一句完整话常横跨两行；让模型逐段读
   * 会把"所以选型不 / 是挑最强的那个"读成两句、丢了"不"字。句子流读时合并
   * 跨行、按句末标点断句，每句都是完整语义；分页边界正好落在句子上，不会
   * 从半句截断，避免上下文断裂。
   *
   * 锚点仍是物理行：每句带 index(首行) 与 spans(覆盖行)，打标/跳转/高亮都靠它，
   * 不改存储、不改渲染。leadIn 带上一页末句，翻页时读起来连贯。
   *
   * @param {object} request { docId, start?, count?, query? }
   * @returns {Promise<object>}
   */
  async readSentences(request) {
    const input = unwrapArg(request)
    const docId = safeDocId(input.docId)
    if (!docId) return fail('doc/invalid-input', '缺少或非法的 docId')
    const doc = await this.store.readDoc(docId)
    if (!doc) return fail('doc/not-found', '文档不存在：' + docId)

    const sentences = splitIntoSentences(doc.paragraphs ?? [])
    const total = sentences.length
    if (!total) return { ok: true, docId, title: doc.title, total: 0, sentences: [], hasMore: false }

    let start = Number.isFinite(Number(input.start)) ? Math.trunc(Number(input.start)) : 0
    if (input.query) {
      const qf = String(input.query).normalize('NFKC')
      const qn = foldText(input.query)
      let at = sentences.findIndex((s) => String(s.text ?? '').normalize('NFKC').includes(qf) || (qn && foldText(s.text).includes(qn)))
      if (at < 0) return fail('doc/anchor-not-found', '没有句子包含：' + qf)
      start = at
    }
    start = Math.max(0, Math.min(total - 1, start))
    const count = Math.max(1, Math.min(50, Number(input.count ?? 15) || 15))

    const picked = sentences.slice(start, start + count).map((s) => ({ ...s }))
    const nextStart = start + picked.length
    const leadIn = start > 0 ? { ...sentences[start - 1] } : null
    return {
      ok: true,
      docId,
      title: doc.title,
      total,
      start,
      count: picked.length,
      sentences: picked,
      leadIn,
      hasMore: nextStart < total,
      nextStart: nextStart < total ? nextStart : undefined,
    }
  }

  /**
   * 全文搜索：按关键词找出命中的段落，返回锚点与上下文。
   *
   * 与 readSection 的 query 定位不同：这里是**列出所有命中**供 UI 展示
   * 结果列表，点击某条再用 index 跳转。搜索只做大小写不敏感的子串匹配，
   * 不做正则——用户搜的是「投标保证金」这种词，不是表达式。
   *
   * @param {object} request { docId, query, limit? }
   * @returns {Promise<object>}
   */
  async search(request) {
    const input = unwrapArg(request)
    const docId = safeDocId(input.docId)
    if (!docId) return fail('doc/invalid-input', '缺少或非法的 docId')
    const q = String(input.query ?? '').trim()
    if (!q) return fail('doc/invalid-input', '搜索关键词不能为空')
    const doc = await this.store.readDoc(docId)
    if (!doc) return fail('doc/not-found', '文档不存在：' + docId)

    const limit = Math.max(1, Math.min(500, Number(input.limit ?? 100) || 100))
    // NFKC 折叠：AI/用户用常用字（自/人/力）搜 PDF 里的兼容异体字（⾃/⼈/⼒）也能命中
    const qLower = q.normalize('NFKC').toLowerCase()
    const qn = foldText(q).toLowerCase()
    const paras = doc.paragraphs ?? []
    const hits = []
    // 按章节分组：正段按出现顺序扫描，遇到章节边界就更新「当前章节」；
    // 每条命中记下它所在的章节（含标题/层级/锚点），客户端据此分组展示。
    // 边界自身命中时算作它自己那一节（先更新章节再判断命中）。
    //
    // ⚠️ 边界优先取 doc.outline，而不是只看 p.heading：带书签的 PDF 是
    //    pdfparse.emitOutline 生成的 outline，**不会**给段落打 heading 标记，
    //    只看 heading 会让这类 PDF 的所有命中都落到「正文」组（PR review 抓到）。
    //    docx 的大纲本来就从 heading 段落生成，两种口径一致；段落 heading 留作
    //    兜底，覆盖没有 outline 记录的情况。
    const outlineByIndex = new Map()
    for (const o of doc.outline ?? []) {
      const idx = Number(o?.index)
      if (!Number.isFinite(idx) || idx < 0 || outlineByIndex.has(idx)) continue
      outlineByIndex.set(idx, {
        index: idx,
        title: String(o?.title ?? '').trim(),
        level: Number(o?.level ?? 1),
        norm: String(o?.norm ?? ''),
      })
    }
    let section = null
    for (const p of paras) {
      const fromOutline = outlineByIndex.get(Number(p.index))
      if (fromOutline && (fromOutline.title || fromOutline.norm)) {
        section = fromOutline
      } else if (p.heading && String(p.norm ?? '')) {
        section = {
          index: p.index,
          title: String(p.text ?? '').trim(),
          level: Number(p.level ?? 1),
          norm: String(p.norm ?? ''),
        }
      }
      const text = String(p.text ?? '')
      const at = text.normalize('NFKC').toLowerCase().indexOf(qLower)
      if (at < 0 && qn && !foldText(p?.norm).toLowerCase().includes(qn)) continue
      // 命中处前后各取一小段做成摘要，避免整段文字撑爆列表
      const preview = at >= 0
        ? text.slice(Math.max(0, at - 24), at + q.length + 48).trim()
        : text.slice(0, 80)
      hits.push({
        index: p.index,
        page: p.page ?? null,
        // norm 用于客户端按原文精确定位：搜索命中的普通段落没有预打锚点，
        // jumpTo 只认 [data-anchor]，所以点击时用 norm 现场匹配并临时打锚点。
        norm: String(p.norm ?? ''),
        occurrence: Number(doc.occurrence?.[p.index] ?? 0),
        text: text.slice(0, 300),
        preview: (at > 0 ? '…' : '') + preview + (at + q.length + 48 < text.length ? '…' : ''),
        heading: !!p.heading,
        section: section ? { ...section } : null,
      })
      if (hits.length >= limit) break
    }
    return { ok: true, docId: doc.id, title: doc.title, query: q, total: hits.length, hits }
  }

  /**
   * 标记导出为 Markdown 或 JSON。
   *
   * 从 listMarks 的同一个数据源生成，保证与面板显示一致。
   * 每条标记带原文、锚点（便于回跳）、判定、分类、建议。
   *
   * @param {object} request { docId, format?: 'markdown'|'json' }
   * @returns {Promise<object>}
   */
  async exportMarks(request) {
    const input = unwrapArg(request)
    const docId = safeDocId(input.docId)
    if (!docId) return fail('doc/invalid-input', '缺少或非法的 docId')
    const doc = await this.store.readDoc(docId)
    if (!doc) return fail('doc/not-found', '文档不存在：' + docId)
    const format = String(input.format ?? 'markdown').toLowerCase()
    const marks = doc.marks ?? []

    if (format === 'json') {
      const content = JSON.stringify({
        title: doc.title,
        exportedAt: new Date().toISOString(),
        marks: marks.map((m) => ({
          id: m.id,
          index: m.anchor?.index ?? null,
          text: m.text,
          note: m.note ?? '',
          severity: m.severity ?? '',
          category: m.category ?? '',
          suggestion: m.suggestion ?? '',
          color: m.color ?? '',
        })),
      }, null, 2)
      return { ok: true, docId: doc.id, format, content, count: marks.length }
    }

    // Markdown：人读友好，可直接贴进审核报告
    const lines = ['# ' + doc.title + ' · 标记清单', '']
    lines.push('- 导出时间：' + new Date().toLocaleString('zh-CN'))
    lines.push('- 标记数：' + marks.length)
    lines.push('')
    for (const m of marks) {
      const tags = [m.severity, m.category].filter(Boolean).join(' / ')
      lines.push('## ' + (m.id || '标记') + (tags ? ' [' + tags + ']' : ''))
      lines.push('')
      lines.push('- **段落**：第 ' + (m.anchor?.index ?? '?') + ' 段' + (m.anchor?.occurrence ? '（第 ' + (Number(m.anchor.occurrence) + 1) + ' 次出现）' : ''))
      lines.push('- **原文**：' + String(m.text ?? '').replace(/\n/g, ' '))
      if (m.note) lines.push('- **判定**：' + String(m.note).replace(/\n/g, ' '))
      if (m.suggestion) lines.push('- **建议**：' + String(m.suggestion).replace(/\n/g, ' '))
      lines.push('')
    }
    return { ok: true, docId: doc.id, format: 'markdown', content: lines.join('\n'), count: marks.length }
  }

  /**
   * 取原始文件字节，供浏览器端渲染器使用。
   *
   * 为什么必须是原始字节：docx 渲染器 / PDF.js 都自己解文件格式、
   * 还原版式，给它们「已解析的中间结构」反而还原不出原样。
   *
   * ⚠️ 大文件传输（PR review 后的 200MB/300MB/1GB 实测）：
   *    以前返回 base64 字符串——Node 字符串上限 ~512MB，1GB 文件直接
   *    ERR_STRING_TOO_LONG；200/300MB 的 base64 还会撑爆浏览器渲染进程。
   *    DSH Remote 原生支持二进制响应（客户端 parseBinaryResponse 会把
   *    响应里的 Uint8Array 字段还原成真正的 Uint8Array，官方
   *    WorkspaceFileBytes 就是这么做的）。所以改成返回 `bytes: Uint8Array`，
   *    协议自动走 multipart 二进制通道，无字符串上限、无 33% 膨胀。
   *
   *    去掉体积上限：解析阶段 openDoc 只读 word/document.xml（跳过图片），
   *    大文件的瓶颈在传输，二进制通道已经解决；不再人为拒绝大文件。
   *
   *    保留 base64 作为**回退**：万一某环境的 gateway 没走二进制通道，
   *    客户端收到的是字符串形态，仍能用 base64 路径（小文件不受影响）。
   *
   * @param {object} request { docId, includeBase64? }
   * @returns {Promise<object>}
   */
  async getSourceBytes(request) {
    const input = unwrapArg(request)
    const docId = safeDocId(input.docId)
    if (!docId) return fail('doc/invalid-input', '缺少或非法的 docId')
    const doc = await this.store.readDoc(docId)
    if (!doc) return fail('doc/not-found', '文档不存在：' + docId)
    if (!doc.path || !fs.existsSync(doc.path)) {
      return fail('doc/file-missing', '源文件已不在原位置：' + (doc.path || '(未记录)'))
    }
    const kind = doc.kind === 'pdf' ? 'pdf' : 'docx'
    let buf
    try { buf = fs.readFileSync(doc.path) } catch (e) {
      return fail('doc/read-failed', '读取源文件失败：' + String(e?.message ?? e))
    }

    // ⚠️ 带修订痕迹的 docx（tracked changes）：渲染器不认识表格行级删除，
    //    会把 Word「最终状态」里不可见的删除行画出来——用户看到「凭空出现的
    //    空表格」（实测 38MB 标书：1246 行的业绩表里 668 行是删除状态）。
    //    这里把 document.xml 改写成 Word「显示最终状态」后再给浏览器。
    //    sha1 用**处理后**的字节算，这样同一份修订文档重复打开命中同一记录。
    if (kind === 'docx') {
      try {
        buf = await finalizeTrackedDocx(buf)
      } catch (e) {
        // 预处理失败：退回原始字节（宁可多显示修订，也不能打不开）
        console.error('[docanchor] 最终状态预处理失败，使用原文档：', String(e?.message ?? e))
      }
    }

    const hash = createHash('sha1').update(buf).digest('hex')

    // 二进制主通道：Uint8Array 走 multipart，无字符串上限
    const bytes = new Uint8Array(buf.byteLength)
    bytes.set(buf)
    const out = {
      ok: true, docId: doc.id, title: doc.title, kind,
      size: buf.length, sha1: hash, bytes,
    }
    // 回退：显式要求时才附 base64（大文件会让这一步很贵，默认不给）
    if (input.includeBase64 && buf.length <= 64 * 1024 * 1024) {
      out.base64 = buf.toString('base64')
    }
    return out
  }

  /**
   * 向后兼容的别名：老的 docx 专用端点维持可用，内部走通用方法。
   * @param {object} request
   */
  async getDocxBytes(request) {
    return this.getSourceBytes(request)
  }

  /**
   * 处理面板选文件的二进制上传（HTTP 流式路由）。
   *
   * DSH Remote 请求侧只支持 JSON，无法传二进制；base64 又有字符串上限。
   * 所以走 application/octet-stream 的流式 HTTP 路由：浏览器直接 POST
   * 原始 File 字节，这里流式落盘后按路径登记（复用 openDoc 的路径分支）。
   *
   * 认证由 DSH 的 connection 层负责（官方上传路由同款）。
   *
   * @param {Request} request
   * @returns {Promise<Response>}
   */
  async handleUploadRequest(request) {
    const json = (body, status = 200) => new Response(JSON.stringify(body), {
      status,
      headers: { 'content-type': 'application/json' },
    })
    if (request.method !== 'POST') {
      return json({ ok: false, error: { code: 'upload/method', message: '仅支持 POST' } }, 405)
    }
    const ct = String(request.headers?.get?.('content-type') ?? '').split(';', 1)[0].trim().toLowerCase()
    if (ct !== 'application/octet-stream') {
      return json({ ok: false, error: { code: 'upload/content-type', message: '需要 application/octet-stream' } }, 415)
    }
    const url = new URL(request.url)
    const name = stripQuotes(url.searchParams.get('name') ?? '') || 'uploaded.docx'
    const title = stripQuotes(url.searchParams.get('title') ?? '') || path.basename(name)

    // 流式落盘：不把整个文件读进内存（大文件关键）
    //
    // ⚠️ PR review：以前手写 read 循环 + createWriteStream，out 的 error 监听器
    //    直到最后才挂——中途 EACCES/ENOSPC 会变成 unhandled stream error，
    //    try/catch 接不住，可能终止宿主；drain 等待也没有错误监听会永久挂起。
    //    改用 pipeline：它统一管理所有流的错误（读端/写端任一失败都会 reject，
    //    并销毁其余流），是 Node 官方推荐的流式错误处理方式。
    const hash = createHash('sha1')
    let size = 0
    let filePath = ''
    let tmpPath = ''           // 提到 try 外：finally 要能清理（PR review）
    try {
      const dir = path.join(this.dataDir, 'uploads')
      fs.mkdirSync(dir, { recursive: true })
      // 用请求内的临时名，最终按内容 hash 重命名（去重 + 稳定 docId）
      tmpPath = path.join(dir, 'incoming-' + Date.now() + '-' + Math.random().toString(36).slice(2))
      const out = fs.createWriteStream(tmpPath)
      const source = request.body
        ? Readable.fromWeb(request.body)   // WHATWG ReadableStream → Node 流
        : Readable.from([Buffer.from(await request.arrayBuffer())]) // 无流式 body 的回退

      // Transform 逻辑：透传字节，同时累加 size 与 sha1
      const tally = new Transform({
        transform(chunk, _enc, cb) {
          size += chunk.length
          hash.update(chunk)
          cb(null, chunk)
        },
      })
      // pipeline 失败时会自动销毁 source/tally/out（不残留 open write stream）。
      await pipeline(source, tally, out)

      const finalName = hash.digest('hex').slice(0, 16) + '-' + path.basename(name)
      filePath = path.join(dir, finalName)
      // ⚠️ PR review：不能无条件 rename 覆盖——重复上传相同字节会改 mtime，
      //    而 docId 由 path+mtime 派生，导致同一文件被登记成新文档、标记全丢。
      //    linkSync 是原子去重：目标已存在则抛 EEXIST（不覆盖、不改原 mtime），
      //    恰好实现「内容寻址 + 并发安全」。
      try {
        fs.linkSync(tmpPath, filePath)   // 新内容：原子落位
      } catch (e) {
        if (e?.code !== 'EEXIST') throw e  // 已存在：保留原文件（含 mtime），正确去重
      }
    } catch (e) {
      // 客户端断开导致 request body 读取失败时，主动 cancel 它（PR review）
      try { await request.body?.cancel?.() } catch { /* ignore */ }
      return json({ ok: false, error: { code: 'upload/write-failed', message: String(e?.message ?? e) } }, 500)
    } finally {
      // ⚠️ PR review：失败时必须删掉部分写入的 incoming-* 文件——
      //    反复中断的大上传否则会堆积磁盘垃圾。成功落位后 linkSync 已有硬链接，
      //    删临时名不影响内容。
      if (tmpPath) { try { fs.unlinkSync(tmpPath) } catch { /* ignore */ } }
    }

    // 按路径登记（路径分支无体积上限、只读 XML、二进制通道）
    const r = await this.openDoc({ filePath, title })
    if (!r.ok) return json(r, 400)
    return json({ ok: true, doc: r.doc })
  }

  /* ---------------- Remote / 工具：标记 ---------------- */

  /**
   * 取一份「可以拿来总结」的压缩底稿。
   *
   * 为什么不是让模型自己 read_section 十几次：
   *   一份几千段的技术文档，逐段读会把上下文吃满，而且每一段都是同等的
   *   篇幅——但总结真正需要的是**骨架 + 每节的开头**。这里按大纲把文档切成
   *   若干节，每节只取前若干段（截断到 maxCharsPerSection），整体再按
   *   maxChars 收敛。模型拿到它就能写出结构化的总结，并**顺手拿到每节的
   *   段落序号**——那正是打锚点要用的 index。
   *
   * 返回的 sections[].anchor 可以直接喂给 set_marks，
   * 不用模型自己猜序号或复制原文。
   *
   * @param {object} request { docId, maxChars?, maxCharsPerSection?, maxSections? }
   * @returns {Promise<object>}
   */
  async getDigest(request) {
    const input = unwrapArg(request)
    const docId = safeDocId(input.docId)
    if (!docId) return fail('doc/invalid-input', '缺少或非法的 docId')
    const doc = await this.store.readDoc(docId)
    if (!doc) return fail('doc/not-found', '文档不存在：' + docId)

    const maxChars = Math.max(1000, Math.min(60000, Number(input.maxChars ?? 12000) || 12000))
    const perSection = Math.max(120, Math.min(4000, Number(input.maxCharsPerSection ?? 600) || 600))
    const maxSections = Math.max(1, Math.min(400, Number(input.maxSections ?? 120) || 120))

    const paras = doc.paragraphs ?? []
    const outline = doc.outline ?? []

    /**
     * 章节边界：大纲条目各自的 index。没有大纲时整篇当一节。
     *
     * ⚠️ PR review 抓到：PDF 书签可能产生**乱序**或**重复**的段落 index
     *    （刚才的坐标/标题匹配就会这样）。若直接拿 outline 的顺序当边界，
     *    [10, 0] 会让第一节 end=0 < start=10 → 空节且内容分组全错；
     *    两条书签指向同一段会产生 start===end 的空节。
     *
     * 所以：复制一份按 index 排序、去重后作为**分节边界**，
     * 同时保留每个边界对应的大纲条目（标题/level/norm）。
     * 原 outline 原样返回给客户端做导航，这里不改动它。
     */
    const boundaryList = outline.length
      ? outline
          .map((o, order) => ({ head: o, index: Number(o.index), order }))
          .filter((x) => Number.isFinite(x.index) && x.index >= 0)
          .sort((a, b) => a.index - b.index || a.order - b.order)
          .filter((x, i, arr) => i === 0 || x.index !== arr[i - 1].index)
      : [{ head: null, index: paras[0]?.index ?? 0 }]

    const bounds = boundaryList.map((x) => x.index)

    const sections = []
    let used = 0
    for (let s = 0; s < bounds.length && sections.length < maxSections; s++) {
      const start = bounds[s]
      const end = s + 1 < bounds.length ? bounds[s + 1] : paras.length
      const head = boundaryList[s].head
      const rawBody = []
      let secUsed = 0
      for (let i = start; i < end; i++) {
        const p = paras[i]
        if (!p) continue
        // 跳过标题本身在正文里的重复
        if (head && p.index === head.index) continue
        const line = String(p.text ?? '').trim()
        if (!line) continue
        if (secUsed + line.length > perSection) {
          if (!rawBody.length) rawBody.push(line.slice(0, perSection))
          break
        }
        rawBody.push({ index: p.index, text: line })
        secUsed += line.length
      }
      // PDF 按物理行切段：把"未完成行"合并成完整句再交给模型读，
      // 否则跨行的否定词/宾语会被读错（"所以选型不" / "是挑最强的那个"）。
      const body = doc.kind === 'pdf'
        ? mergeWrappedLines(rawBody).map((m) => m.text)
        : rawBody.map((x) => x.text)
      const text = body.join('\n')
      if (used + text.length > maxChars && sections.length) {
        sections.push({ truncatedAt: sections.length })
        break
      }
      used += text.length
      sections.push({
        index: sections.length,
        anchorIndex: head ? head.index : start,
        level: head ? head.level : 0,
        title: head ? head.title : '（无标题正文）',
        norm: head ? head.norm : '',
        occurrence: head ? head.occurrence : 0,
        text,
      })
    }

    return {
      ok: true,
      docId: doc.id,
      title: doc.title,
      path: doc.path,
      stats: doc.stats,
      sectionCount: sections.length,
      outlineCount: outline.length,
      wrapped: doc.kind === 'pdf',   // PDF 正文已按语义合并物理行
      sections,
    }
  }

  /**
   * 新增一条标记。
   *
   * 标记 = 「用户/AI 认为重要的一处原文」，带锚点（段落序号 + 归一化文本 +
   * 同文第几次出现），面板据此跳转，Agent 据此知道该回去看哪一段。
   *
   * @param {object} request { docId, text, note?, anchor? }
   * @returns {Promise<object>}
   */
  async addMark(request) {
    const input = unwrapArg(request)
    const docId = safeDocId(input.docId)
    if (!docId) return fail('doc/invalid-input', '缺少或非法的 docId')
    const text = String(input.text ?? '').trim()
    if (!text) return fail('doc/invalid-input', '标记内容不能为空')

    const r = await this.store.mutateDoc(String(docId), (doc) => {
      const marks = Array.isArray(doc.marks) ? doc.marks : []
      const anchor = this._normalizeAnchor(doc, input.anchor, text)
      const mark = {
        id: 'm' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6),
        text,
        note: String(input.note ?? '').trim(),
        // 评判三件套：严重程度 / 条款类别 / 建议怎么改。
        // 都留成可选：用户自己的标记不需要「严重程度」，只有 AI 评判时才带。
        severity: normLabel(input.severity),
        category: normLabel(input.category),
        // 可选：调用方直接指定颜色（十六进制/rgb/hsl/颜色名）。
        // 留空则由面板按 severity 文案哈希生成——同一个词永远同一个颜色。
        color: normColor(input.color),
        suggestion: String(input.suggestion ?? '').trim(),
        anchor,
        createdAt: new Date().toISOString(),
      }
      return { doc: { ...doc, marks: [...marks, mark] }, result: mark }
    })
    if (!r.ok) return fail('doc/not-found', r.error)
    return { ok: true, mark: r.result }
  }

  /**
   * 批量写标记：一次提交一组锚点。
   *
   * 为什么需要一个**批量**入口，而不是让调用方循环 addMark：
   *   1. 「总结一篇文档并标出要点」是一次语义动作，模型的产出天然是一组
   *      （要点 + 每条对应的原文），不是一条一条挤出来的。逐条调用会让一次
   *      总结变成十几次往返，且中途失败会留下一半的锚点。
   *   2. 批量写是**原子的**：任何一条锚点解析失败，整组不落盘，用户不会看到
   *      「标了一半」的文档。
   *   3. 它还能一次回传逐条的命中情况（哪条锚到了第几段、哪条没找到原文），
   *      调用方据此决定要不要重试那几条——这是逐条调用给不了的信息。
   *
   * @param {object} request { docId, marks: Array<{text, note?, anchor?}>, replace? }
   * @returns {Promise<object>}
   */
  async setMarks(request) {
    const input = unwrapArg(request)
    const docId = safeDocId(input.docId)
    if (!docId) return fail('doc/invalid-input', '缺少或非法的 docId')

    const list = Array.isArray(input.marks) ? input.marks : null
    if (!list) return fail('doc/invalid-input', 'marks 必须是数组')
    if (list.length > 200) return fail('doc/invalid-input', '一次最多写 200 条标记')

    const replace = input.replace === true
    const now = new Date().toISOString()

    const r = await this.store.mutateDoc(docId, (doc) => {
      const existing = Array.isArray(doc.marks) ? doc.marks : []
      const added = []
      const rejected = []

      for (let i = 0; i < list.length; i++) {
        const item = list[i] ?? {}
        const text = String(item.text ?? '').trim()
        if (!text) { rejected.push({ i, reason: 'text 为空' }); continue }

        // 锚点两种写法都接受：嵌套 { anchor: {index,norm,occurrence} } 或平铺的三字段。
        // 平铺是工具面的自然写法（参数表里逐项列出），嵌套是存储形状；
        // 只认一种的话，另一种写法会静默退化成「按文字找第一处」——同文多处时直接锚错。
        const rawAnchor = item.anchor ?? (
          (item.index !== undefined || item.norm !== undefined || item.occurrence !== undefined)
            ? { index: item.index, norm: item.norm, occurrence: item.occurrence }
            : undefined
        )
        const anchor = this._normalizeAnchor(doc, rawAnchor, text)
        // 锚点没落到任何一段 → 这条标记点了会跳不动，宁可退回让调用方改
        if (anchor.index < 0) {
          rejected.push({ i, text: text.slice(0, 60), reason: '在文档里找不到这段原文（锚点只做精确匹配）' })
          continue
        }
        added.push({
          id: 'm' + Date.now().toString(36) + i.toString(36) + Math.random().toString(36).slice(2, 5),
          text,
          note: String(item.note ?? '').trim(),
          severity: normLabel(item.severity),
          category: normLabel(item.category),
          color: normColor(item.color),
          suggestion: String(item.suggestion ?? '').trim(),
          anchor,
          createdAt: now,
        })
      }

      // 有任何一条被拒 → 整组不落盘（原子性），把原因如实带回去
      if (rejected.length) return { result: { added: [], rejected, applied: false } }

      const merged = replace ? added : [...existing, ...added]
      return {
        doc: { ...doc, marks: merged },
        result: { added, rejected: [], applied: true, total: merged.length },
      }
    })

    if (!r.ok) return fail('doc/not-found', r.error)
    const out = r.result
    if (!out.applied) {
      return {
        ok: false,
        error: {
          code: 'doc/marks-partially-invalid',
          message: `有 ${out.rejected.length} 条标记对不上原文，整组未写入：`
            + out.rejected.map((x) => (x.text ? `「${x.text}」${x.reason}` : x.reason)).join('；'),
        },
        rejected: out.rejected,
      }
    }
    return { ok: true, added: out.added.length, total: out.total, marks: out.added }
  }

  /**
   * 删掉一条标记。
   * @param {object} request { docId, markId }
   * @returns {Promise<object>}
   */
  async removeMark(request) {
    const args = unwrapArg(request)
    const docId = safeDocId(args.docId)
    const markId = String(args.markId ?? '').trim()
    if (!docId || !markId) return fail('doc/invalid-input', '需要 docId 与 markId')
    const r = await this.store.mutateDoc(String(docId), (doc) => {
      const marks = Array.isArray(doc.marks) ? doc.marks : []
      const next = marks.filter((m) => m.id !== markId)
      if (next.length === marks.length) return { result: { removed: false } }
      return { doc: { ...doc, marks: next }, result: { removed: true } }
    })
    if (!r.ok) return fail('doc/not-found', r.error)
    if (!r.result?.removed) return fail('doc/mark-not-found', '标记不存在：' + markId)
    return { ok: true, removed: true }
  }

  /**
   * 列出标记。
   * @param {object} request { docId }
   * @returns {Promise<object>}
   */
  async listMarks(request) {
    const docId = safeDocId(unwrapArg(request).docId)
    if (!docId) return fail('doc/invalid-input', '缺少或非法的 docId')
    const doc = await this.store.readDoc(docId)
    if (!doc) return fail('doc/not-found', '文档不存在：' + docId)
    return { ok: true, docId: doc.id, marks: doc.marks ?? [] }
  }

  /**
   * 把不完整/缺失的锚点补齐。
   *
   * 锚点三要素缺一不可（序号未命中时客户端会退化为全文精确匹配，但同文
   * 出现多次就必须靠 occurrence 区分）。补齐时**只认精确匹配**——模糊匹配
   * 会把「联系人」这种短词锚到一条长段上，这是明确的错位来源。
   *
   * @param {object} doc
   * @param {any} given
   * @param {string} text
   * @returns {{index:number, norm:string, occurrence:number}}
   */
  _normalizeAnchor(doc, given, text) {
    const paras = doc.paragraphs ?? []
    const g = (given && typeof given === 'object') ? given : {}

    // ⚠️ 不能写 Number.isFinite(Number(g.index))：Number(null)===0、Number('')===0，
    //    会把「没给 index」误判成第 0 段；选中的重复段落若与第 0 段同文，
    //    consistent 直接通过、occurrence 被忽略，标记落错段（PR review 抓到）。
    //    只接受真正的数字或数字字符串，其余一律当作「没给 index」。
    let index = (typeof g.index === 'number' && Number.isFinite(g.index))
      || (typeof g.index === 'string' && g.index.trim() !== '' && Number.isFinite(Number(g.index)))
      ? Number(g.index) : null
    // foldText：NFKC + 去空白——折叠 CJK 兼容异体字（⾃→自/⼈→人/⼒→力），
    // 兼容老记录里未折叠的 norm，也兼容 AI/用户用常用字打标（实测 @-1 的根因）。
    let norm = foldText(g.norm) || foldText(text)
    const fpara = (i) => foldText(paras[i]?.norm)
    let occurrence = Number.isFinite(Number(g.occurrence)) ? Number(g.occurrence) : null

    // 序号有效且文本一致 → 直接用
    const at = index === null ? -1 : paras.findIndex((p) => p.index === index)
    const consistent = at >= 0 && (!norm || fpara(at) === norm)
    let crossSpans = null // 跨段引用覆盖的段落序号（供多行标记整片高亮）
    let crossSegs = null  // 每段内被引用的字符区间（供 PDF 行内精确高亮）

    if (!consistent) {
      // 按归一化全文精确匹配；有 occurrence 时取**第 n 次**出现，
      // 否则同文多处的标记会全部挤到第一处。
      const want = occurrence ?? 0
      let seen = -1
      let hit = -1
      for (let i = 0; i < paras.length; i++) {
        if (fpara(i) !== norm) continue
        seen++
        if (seen === want) { hit = i; break }
      }
      if (hit < 0 && seen >= 0) hit = paras.findIndex((p) => foldText(p?.norm) === norm) // 出现次数不足时退回第一处

      // 跨段匹配：PDF 按物理行切段，一句完整话被拆在相邻两段里，单段精确匹配
      // 必然失败（引用"所以选型不是挑最强的那个"横跨两段，且引用常从段中开始）。
      // 做法：把所有段的 norm 顺序拼成一个大串，记录每个字符属于哪一段；在这个
      // 大串里做**子串**搜索，命中则锚到「引用首字所在的那一段」。
      // 仍只认精确子串（不做模糊），短词乱配的老问题不会回来。
      let crossHit = false
      if (hit < 0 && norm.length > 0) {
        let big = ''
        const owner = [] // owner[k] = big[k] 所属的 paras 下标
        const segStart = [] // segStart[i] = 第 i 段在 big 里的起始偏移
        for (let i = 0; i < paras.length; i++) {
          const s = fpara(i)
          segStart.push(big.length)
          big += s
          for (let k = 0; k < s.length; k++) owner.push(i)
        }
        const pos = big.indexOf(norm)
        if (pos >= 0) {
          hit = owner[pos]
          crossHit = true
          // 这句引用覆盖了哪些段落（保序去重）——一条标记跨多行，跳转整片高亮
          const set = new Set()
          for (let k = pos; k < pos + norm.length && k < owner.length; k++) set.add(paras[owner[k]].index)
          crossSpans = [...set]
          // 每段内被引用覆盖的字符区间（用于 PDF 行内精确高亮）
          crossSegs = []
          for (const pi of set) {
            const s0 = segStart[pi], s1 = s0 + fpara(pi).length
            const a = Math.max(s0, pos) - s0
            const b = Math.min(s1, pos + norm.length) - s0
            crossSegs.push({ index: paras[pi].index, start: a, end: b, len: s1 - s0 })
          }
        }
      }

      if (hit >= 0) {
        index = paras[hit].index
        if (!crossHit) {
          // 单段命中：算出引用文字在该段内的字符区间（行内精确高亮）
          const segLen = fpara(hit).length
          // norm 可能来自 g.norm（完整段 norm）；真正的"引用文字"用 text 的 fold
          const quote = foldText(text)
          const qPos = quote && fpara(hit).includes(quote) ? fpara(hit).indexOf(quote) : 0
          crossSegs = [{ index: paras[hit].index, start: qPos, end: qPos + (quote || norm).length, len: segLen }]
          norm = paras[hit].norm
        }
        occurrence = want
      } else if (at >= 0) {
        // 序号有效但文本对不上（用户手改了标记文字）：保留序号，文本以原文为准
        norm = paras[at].norm
        occurrence = doc.occurrence?.[paras[at].index] ?? 0
      }
    }
    if (occurrence === null) occurrence = index !== null ? (doc.occurrence?.[index] ?? 0) : 0
    const anchor = { index: index === null ? -1 : index, norm, occurrence }

    // PDF 行内高亮区间：每段内引用文字的字符起止/段长。客户端用锚点热区矩形
    // 按 start/len、end/len 切子矩形——不依赖浏览器 TextLayer 文本匹配（实测 no-range）。
    if (doc.kind === 'pdf' && crossSegs && crossSegs.length) {
      anchor.hlSegs = crossSegs.map((s) => ({
        index: s.index,
        start: s.start, end: s.end, len: s.len,
      }))
    }

    // 跨段引用：带上覆盖的所有段落序号与各自原文，客户端据此整片跳转/高亮
    if (crossSpans && crossSpans.length > 1) {
      anchor.spans = crossSpans
      anchor.spanTexts = crossSpans.map((idx) => String(paras.find((p) => p.index === idx)?.text ?? ''))
    }
    // 调用方显式给了 spans（如面板选区直接算出）则优先采用
    if (Array.isArray(g.spans) && g.spans.length > 1) anchor.spans = g.spans.map(Number).filter(Number.isFinite)
    // 选区精确矩形（相对文档容器坐标，滚动无关）：跳转时原样重画高亮，
    // "选中多少高亮多少"的最可靠来源。只透传结构合法的少量矩形。
    if (Array.isArray(g.hlRects) && g.hlRects.length && g.hlRects.length <= 200) {
      const ok = g.hlRects.every((r) => r && ['l', 't', 'w', 'h'].every((k) => Number.isFinite(Number(r[k]))))
      if (ok) anchor.hlRects = g.hlRects.map((r) => ({ l: Number(r.l), t: Number(r.t), w: Number(r.w), h: Number(r.h) }))
    }
    return anchor
  }

  /**
   * 删掉一篇文档（只删本插件登记，不动源文件）。
   * @param {object} request { docId }
   * @returns {Promise<object>}
   */
  async removeDoc(request) {
    const docId = safeDocId(unwrapArg(request).docId)
    if (!docId) return fail('doc/invalid-input', '缺少或非法的 docId')
    const removed = await this.store.removeDoc(docId)
    if (!removed) return fail('doc/not-found', '文档不存在：' + docId)
    return { ok: true, removed: true }
  }
}

/* ------------------------------------------------------------------ */
/* 插件入口                                                            */
/* ------------------------------------------------------------------ */

/** 暴露给浏览器的 Remote 方法名（必须与 lib/client.js 的 descriptors 逐位一致）。 */
export const REMOTE_METHODS = [
  'diagnostics',
  'listDocs',
  'openDoc',
  'getDoc',
  'getDocByPath',
  'getOutline',
  'readSection',
  'readSentences',
  'search',
  'exportMarks',
  'getSourceBytes',
  'getDocxBytes',
  'getDigest',
  'addMark',
  'setMarks',
  'removeMark',
  'listMarks',
  'removeDoc',
]

const REMOTE_METHODS_KEY = '@deepseek-ai/dsh-typert-protocol/remote-methods'

/**
 * 把一个 Service 绑定到它的 Remote 命名空间。
 *
 * 协议包存在时用官方的 `bindTypertRemote`；这里手写同样三个字段——
 * Gateway 的发现逻辑（collectSrcClaims / readBinding）读的就是这几处，
 * 所以契约仍然成立。
 *
 * @param {object} service 服务实例
 * @param {string} serviceKey Cordis 服务键
 * @param {{namespace:string}} options 线上市名空间
 * @returns {{service:object, serviceKey:string, namespace:string}}
 */
function bindTypertRemote(service, serviceKey, options) {
  return { service, serviceKey, namespace: options.namespace }
}

/**
 * 把带修订痕迹的 docx 改写成 Word「显示最终状态」。
 *
 * 用 JSZip 解包 → toFinalView 处理 document.xml → 重打包。
 * 压缩级别用 6（平衡体积与耗时）；其他条目（图片/样式等）原样保留。
 *
 * ⚠️ JSZip 从 docx-preview 的依赖里来（已安装），动态 import 避免顶层 await。
 *
 * @param {Buffer} buf 原始 docx
 * @returns {Promise<Buffer>} 最终状态 docx；无修订痕迹时返回原 buffer
 */
async function finalizeTrackedDocx(buf) {
  // 快速探测：直接扫 ZIP 条目看 document.xml 是否带修订
  const entries = readZipBuffer(buf, {
    only: ['word/document.xml'],
    maxOutputLength: 512 * 1024 * 1024,
    maxTotalBytes: 768 * 1024 * 1024,
  })
  const docXml = entries.get('word/document.xml')
  if (!docXml || !hasTrackedChanges(docXml.toString('utf8'))) return buf

  const JSZip = (await import('jszip')).default
  const zip = await JSZip.loadAsync(buf)
  const file = zip.file('word/document.xml')
  if (!file) return buf
  const xml = await file.async('string')
  zip.file('word/document.xml', toFinalView(xml))
  const out = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE', compressionOptions: { level: 6 } })
  return out
}

/**
 * 把方法标记为可 Remote 调用（纯 JS 没有装饰器，手写同样的两个字段）。
 * @param {object} instance
 * @param {string[]} methods
 */
function markRemoteMethods(instance, methods) {
  const proto = Object.getPrototypeOf(instance)
  if (!proto) return
  Object.defineProperty(proto, REMOTE_METHODS_KEY, {
    configurable: true,
    value: Object.freeze({
      version: 1,
      methods: Object.freeze(methods.map((m) => Object.freeze({ method: m, invocation: Object.freeze({ kind: 'direct' }) }))),
    }),
  })
}

/**
 * 插件入口：服务 + Remote 面 + Agent 工具。
 *
 * @param {object} ctx
 * @param {object} config
 */
/**
 * 面板选文件的二进制上传路由路径。
 *
 * 为什么需要它：DSH Remote 的请求侧只支持 JSON（body:JSON.stringify），
 * 无法直接传二进制；而 base64 上传有硬上限（btoa/Node 字符串），40MB+
 * 的文件会被拒。参考官方 dsh-client-file-upload 的做法，注册一个
 * application/octet-stream 的流式路由，浏览器直接 POST 原始字节。
 */
export const UPLOAD_ROUTE = '/api/doc-anchor/upload'

export function apply(ctx, config) {
  const svc = new DocAnchorViewer(ctx, config)
  ctx.provide('docAnchorViewer')
  ctx.set('docAnchorViewer', svc)
  markRemoteMethods(svc, REMOTE_METHODS)

  // 二进制上传路由：可选注册（宿主没有 connection 服务时退回 base64 上传）
  ctx.inject(['connection'], (connCtx) => {
    const fetchSvc = connCtx.connection?.fetch
    if (!fetchSvc || typeof fetchSvc.register !== 'function') return
    connCtx.effect(() => fetchSvc.register({
      path: UPLOAD_ROUTE,
      methods: ['POST'],
      requestBody: 'streaming',
      fetch: (request) => svc.handleUploadRequest(request),
    }), 'docanchor:upload-route')
  })

  // Agent 工具：可选注册（宿主没有 tools 服务时插件其余部分照常工作）
  ctx.inject(['tools'], (toolsCtx) => {
    const disposers = buildDocTools(toolsCtx, svc)
    toolsCtx.effect(() => () => {
      for (const d of disposers) { try { d() } catch { /* ignore */ } }
    }, 'docanchor:tools')
  })

  return () => { /* ctx.set 由 Cordis 在 fiber 销毁时回收 */ }
}

/* ------------------------------------------------------------------ */
/* Agent 工具                                                          */
/* ------------------------------------------------------------------ */

/**
 * 构造并注册工具。
 *
 * 为什么是**一个**工具 + action 参数，而不是五六个小工具：
 * 这些动作共享同一组参数语义（docId/锚点）与同一份失败含义
 * （「文档不存在」该去先 open_doc），拆成多个只会让模型在每个工具上都学一遍。
 *
 * @param {object} ctx 已含 tools 的上下文
 * @param {DocAnchorViewer} svc
 * @returns {Array<() => void>}
 */
export function buildDocTools(ctx, svc) {
  const tools = ctx.get('tools')
  if (!tools) return []

  const compile = (spec) => {
    const properties = {}
    const required = []
    for (const [k, v] of Object.entries(spec ?? {})) {
      const { required: req, ...rest } = v ?? {}
      properties[k] = rest
      if (req === true) required.push(k)
    }
    return { type: 'object', properties, ...(required.length ? { required } : {}) }
  }
  const text = (t) => [{ type: 'text', text: t }]

  /**
   * 把标记的标签压成一行，如 "[fatal/qualification]"。
   *
   * ⚠️ 不做白名单：severity / category 是**自由文本**，原样显示。
   * 模型写「废标」「P0」「blocker」都能读懂，插件不该替调用方决定词汇表。
   *
   * @param {{severity?:string, category?:string}} m
   * @returns {string} 没有标签时返回空串
   */
  function fmtTag(m) {
    const sev = String(m?.severity ?? '').trim()
    const cat = String(m?.category ?? '').trim()
    if (!sev && !cat) return ''
    return '[' + [sev, cat].filter(Boolean).join('/') + ']'
  }

  /**
   * 把结果渲染成给人/模型看的纯文本。
   * @param {any} v
   * @returns {string}
   */
  const render = (v) => {
    if (!v || v.ok === false) {
      return '失败：' + (v?.error?.message ?? '未知错误') + (v?.error?.code ? `（${v.error.code}）` : '')
    }
    const lines = []
    if (Array.isArray(v.docs)) {
      lines.push(`共 ${v.docs.length} 篇文档：`)
      for (const d of v.docs) {
        lines.push(`- ${d.id}  ${d.title}  [${d.stats?.paragraphs ?? '?'} 段 / ${d.stats?.headings ?? '?'} 标题 / ${d.markCount ?? 0} 标记]`)
      }
    } else if (v.doc) {
      // open 的返回同时带 doc 与 outline：先报文档，再附大纲（模型下一步就要用）
      const d = v.doc
      lines.push(`已登记 ${d.id}：${d.title}`)
      lines.push(`路径：${d.path}`)
      lines.push(`统计：${d.stats?.paragraphs ?? '?'} 段 / ${d.stats?.headings ?? '?'} 标题 / ${(v.outline ?? []).length} 条大纲`)
      const ol = v.outline ?? []
      lines.push(ol.length ? '大纲：' : '大纲：这篇文档没有识别到标题样式。')
      for (const o of ol) {
        lines.push(`${'  '.repeat(Math.max(0, (o.level ?? 1) - 1))}- [${o.index}] ${o.title}`)
      }
    } else if (v.outline) {
      lines.push(`${v.title ?? v.docId}：${v.stats?.paragraphs ?? '?'} 段，${v.outline.length} 条大纲`)
      for (const o of v.outline) {
        lines.push(`${'  '.repeat(Math.max(0, (o.level ?? 1) - 1))}- [${o.index}] ${o.title}`)
      }
    } else if (Array.isArray(v.sentences)) {
      lines.push(`${v.title}：第 ${v.start}-${v.start + v.count - 1} 句 / 共 ${v.total} 句${v.hasMore ? '（还有后续，用 nextStart=' + v.nextStart + ' 继续）' : '（已读完）'}`)
      lines.push('每句形如 [句号] 文字（行X-Y = 覆盖的物理行，锚点用 index）。打标请引用完整句，不要按单行。')
      if (v.leadIn) lines.push(`（衔接上页末句：${v.leadIn.text}）`)
      for (const s of v.sentences) {
        const span = s.spans && s.spans.length > 1 ? '(行' + s.spans[0] + '-' + s.spans[s.spans.length - 1] + ')' : ''
        lines.push(`[${s.no}] ${s.text}${span ? ' ' + span : ''}${s.page ? ' p' + s.page : ''}  ⟨index=${s.index}⟩`)
      }
    } else if (Array.isArray(v.paragraphs)) {
      lines.push(`${v.title}（锚点第 ${v.anchorIndex} 段，共 ${v.total} 段${v.truncated ? '，已截断' : ''}）`)
      if (v.wrapped) lines.push('提示：PDF 原文按物理行分段，已把未结束的行合并为完整句；[序号] 是首行锚点，spans 为覆盖的原始行。原文引用请按完整句，不要按单行。')
      for (const p of v.paragraphs) {
        lines.push(`[${p.index}]${p.heading ? ' #' : ''} ${p.text}${p.spans && p.spans.length > 1 ? ' (行' + p.spans[0] + '-' + p.spans[p.spans.length - 1] + ')' : ''}`)
      }
    } else if (Array.isArray(v.hits)) {
      lines.push(`「${v.query}」命中 ${v.total} 段：`)
      for (const h of v.hits) {
        lines.push(`- [${h.index}]${h.page ? ' p' + h.page : ''}${h.heading ? ' #' : ''} ${h.preview}`)
      }
      lines.push('点击面板左侧搜索结果或用 read_section index 跳转；导出的内容可用 export_marks。')
    } else if (v.content !== undefined && v.format) {
      // export_marks：内容太长时给摘要，完整内容在 content 字段里供程序读取
      lines.push(`已导出 ${v.count} 条标记（${v.format}，${v.content.length} 字符）。`)
      lines.push(v.content.length > 1200 ? v.content.slice(0, 1200) + '\n…（已截断，完整内容见 content 字段）' : v.content)
    } else if (Array.isArray(v.sections)) {
      lines.push(`${v.title}：${v.stats?.paragraphs ?? '?'} 段，按大纲切成 ${v.sectionCount} 节（共 ${v.outlineCount} 条大纲）`)
      if (v.wrapped) lines.push('提示：PDF 原文按物理行分段，正文已把未结束的行合并为完整句，避免跨行断句误读；原文引用请按完整句，不要按单行。')
      lines.push('每节形如：- [段落序号] 标题 … 正文节选。要把某节标成锚点，用 set_marks 并带上该节的 anchorIndex/norm/occurrence。')
      for (const sec of v.sections) {
        if (sec.truncatedAt !== undefined) { lines.push(`…（超出篇幅上限，后面的节已省略）`); break }
        lines.push('')
        lines.push(`- [${sec.anchorIndex}] L${sec.level} ${sec.title}`)
        if (sec.text) lines.push(sec.text)
      }
    } else if (v.added !== undefined) {
      // ⚠️ 必须排在 marks 数组分支**前面**：set_marks 的返回也带 marks，
      //    顺序反了会把「已写入 N 条」误显示成「共 N 条标记」。
      lines.push(`已写入 ${v.added} 条标记（该文档现有 ${v.total} 条）。`)
      for (const m of v.marks ?? []) {
        lines.push('- ' + [m.id, '@' + (m.anchor?.index ?? '?'), fmtTag(m)].filter(Boolean).join(' ') + '：' + m.text
          + (m.note ? `（${m.note}）` : '')
          + (m.suggestion ? ` → ${m.suggestion}` : ''))
      }
    } else if (Array.isArray(v.marks)) {
      lines.push(`共 ${v.marks.length} 条标记：`)
      for (const m of v.marks) {
        lines.push('- ' + [m.id, '@' + (m.anchor?.index ?? '?'), fmtTag(m)].filter(Boolean).join(' ') + '：' + m.text
          + (m.note ? `（${m.note}）` : '')
          + (m.suggestion ? ` → ${m.suggestion}` : ''))
      }
    } else if (v.mark) {
      lines.push('已加标记 ' + [v.mark.id, '@' + (v.mark.anchor?.index ?? '?'), fmtTag(v.mark)].filter(Boolean).join(' ')
        + '：' + v.mark.text
        + (v.mark.note ? `（${v.mark.note}）` : '')
        + (v.mark.suggestion ? ` → ${v.mark.suggestion}` : ''))
    } else {
      lines.push(JSON.stringify(v))
    }
    return lines.join('\n')
  }

  const disposers = []

  disposers.push(tools.register({
    name: 'doc_viewer',
    description: '文档锚点视图（通用）：打开 .docx 或 .pdf 并按原版式在面板里预览，附带可跳转的大纲锚点与自定义标记。'
      + '两种格式共用同一套大纲、锚点与标记机制——docx 用 docx-preview 渲染，pdf 用 PDF.js 渲染；'
      + 'PDF 的大纲优先取书签，没有书签时按字号推断。'
      + '标记是通用的——严重程度与分类都是**自由文本**，不限于招投标；合同审阅、方案评审、病历批注、'
      + '会议纪要都能用同一套机制。'
      + '通读一篇文档的标准走法：open → get_digest（按大纲分节、每节带好锚点的压缩底稿）→ '
      + 'read_sentences（按句分页精读，start/count 顺序翻页，避免上下文断裂）→ 写出要点/判定 → '
      + 'set_marks（批量写入，用户在面板里点一条就跳到对应段落）。'
      + '也可以用 get_outline / read_section 按锚点读原文段落，不必把整篇文档读进上下文。'
      + '只读用户的文档，只写本插件自己的数据目录。',
    parameters: compile({
      action: {
        type: 'string',
        required: true,
        enum: ['open', 'list_docs', 'get_outline', 'get_digest', 'read_section', 'read_sentences', 'search', 'add_mark', 'set_marks', 'list_marks', 'export_marks', 'remove_mark', 'remove_doc', 'diagnostics'],
        description: 'open=登记并预览一篇 docx 或 pdf；list_docs=已登记文档；get_outline=取大纲锚点；'
          + 'get_digest=取用于总结的压缩底稿（按大纲分段、每节截断，带每节的段落序号）；'
          + 'read_section=按锚点读原文段落；read_sentences=按句分页精读（start/count，避免上下文断裂）；'
          + 'search=全文搜索关键词并列出命中段落（带锚点可跳转）；'
          + 'add_mark=加一条标记；set_marks=批量写标记（总结后一次落锚用这个）；'
          + 'list_marks=读写标记；export_marks=导出标记为 Markdown/JSON；'
          + 'remove_mark=删标记；remove_doc=移除登记；diagnostics=诊断',
      },
      filePath: { type: 'string', description: 'open 时必填：.docx 或 .pdf 的绝对路径' },
      docId: { type: 'string', description: '除 open / list_docs / diagnostics 外必填：文档 id（由 open 返回）' },
      title: { type: 'string', description: 'open 时可选：显示名，默认取文件名' },
      index: { type: 'number', description: 'read_section 时可选：从哪一段开始（大纲里的 index）' },
      query: { type: 'string', description: 'read_section 时可选：用一段原文定位（与 index 二选一）；search 时必填：搜索关键词' },
      limit: { type: 'number', description: 'search：最多返回几条命中，默认 100' },
      format: { type: 'string', enum: ['markdown', 'json'], description: 'export_marks：导出格式，默认 markdown' },
      before: { type: 'number', description: 'read_section：向前取几段，默认 2' },
      after: { type: 'number', description: 'read_section：向后取几段，默认 12' },
      start: { type: 'number', description: 'read_sentences：从第几句开始（0 起，默认 0）；也可用 query 定位' },
      count: { type: 'number', description: 'read_sentences：读几句（默认 15，上限 50）；配合 nextStart 顺序翻页' },
      maxChars: { type: 'number', description: 'read_section：返回字符上限，默认 6000；get_digest：整份底稿上限，默认 12000' },
      maxCharsPerSection: { type: 'number', description: 'get_digest：每节最多取多少字符，默认 600' },
      maxSections: { type: 'number', description: 'get_digest：最多返回几节，默认 120' },
      text: { type: 'string', description: 'add_mark 时必填：要标记的原文文字' },
      note: { type: 'string', description: 'add_mark 时可选：备注（评判时写结论）' },
      severity: {
        type: 'string',
        description: '这条标记的严重程度，**自由文本**：写什么就显示什么（推荐 fatal/high/medium/low/info，'
          + '面板自带中文标签；也可以写「P0」「严重」「blocker」等任意词）。颜色按词自动生成，也可用 color 指定。不评判时省略。',
      },
      category: {
        type: 'string',
        description: '分类标签，**自由文本**：写什么就显示什么（推荐 invalid/qualification/scoring/technical/'
          + 'commercial/contract/other，面板自带中文标签；也可以写「风险点」「待确认」「第三章」等任意词）。',
      },
      color: {
        type: 'string',
        description: '可选：这条标记的颜色，十六进制（#e0574b）或 rgb()/hsl()/颜色名。省略则按 severity 自动配色。',
      },
      suggestion: { type: 'string', description: '可选：建议怎么改 / 该注意什么（与 note 分开，note 写结论，这里写行动）' },
      markId: { type: 'string', description: 'remove_mark 时必填：标记 id' },
      marks: {
        type: 'array',
        description: 'set_marks 时必填：标记数组。每项 { text, note?, anchor? }。'
          + 'text 必须是文档里**逐字存在**的一段原文（只做精确匹配，不做模糊包含）；'
          + 'anchor 可选，写 { index, norm, occurrence } 可精确指定第几段。'
          + 'get_digest 返回的 sections[].anchorIndex / norm / occurrence 可以直接拿来填。',
        items: {
          type: 'object',
          properties: {
            text: { type: 'string', description: '原文文字（逐字）' },
            note: { type: 'string', description: '这条锚点的结论（评判时就是判定理由）' },
            severity: {
              type: 'string',
              description: '严重程度，自由文本（推荐 fatal/high/medium/low/info，也可自定义）',
            },
            category: {
              type: 'string',
              description: '分类标签，自由文本（推荐 invalid/qualification/scoring/technical/commercial/contract/other，也可自定义）',
            },
            color: { type: 'string', description: '可选：颜色（#hex / rgb() / hsl() / 颜色名），省略则按 severity 自动配色' },
            suggestion: { type: 'string', description: '建议怎么改 / 该注意什么' },
            index: { type: 'number', description: '可选：段落序号' },
            norm: { type: 'string', description: '可选：去掉空白后的全文' },
            occurrence: { type: 'number', description: '可选：同文第几次出现（0 起）' },
          },
          required: ['text'],
        },
      },
      replace: { type: 'boolean', description: 'set_marks 时可选：true 表示替换掉已有标记，默认追加' },
    }),
    output: {
      schema: { type: 'object' },
      render: (_args, v) => text(render(v)),
    },
    async execute(args = {}) {
      switch (args.action) {
        case 'open': {
          if (!args.filePath) return fail('doc/invalid-input', 'open 需要 filePath')
          const r = await svc.openDoc({ filePath: args.filePath, title: args.title })
          if (r.ok) {
            // 打开后顺手把大纲带回去：模型下一步多半就要用它，省一次往返
            const o = await svc.getOutline({ docId: r.doc.id })
            return { ...r, outline: o.ok ? o.outline : [] }
          }
          return r
        }
        case 'list_docs': return svc.listDocs()
        case 'get_outline': return svc.getOutline({ docId: args.docId })
        case 'read_section':
          return svc.readSection({
            docId: args.docId, index: args.index, query: args.query,
            before: args.before, after: args.after, maxChars: args.maxChars,
          })
        case 'read_sentences':
          return svc.readSentences({
            docId: args.docId, start: args.start, count: args.count, query: args.query,
          })
        case 'get_digest':
          return svc.getDigest({
            docId: args.docId, maxChars: args.maxChars,
            maxCharsPerSection: args.maxCharsPerSection, maxSections: args.maxSections,
          })
        case 'add_mark':
          return svc.addMark({
            docId: args.docId, text: args.text, note: args.note,
            severity: args.severity, category: args.category,
            color: args.color, suggestion: args.suggestion,
          })
        case 'set_marks': {
          const items = Array.isArray(args.marks) ? args.marks : []
          return svc.setMarks({
            docId: args.docId,
            replace: args.replace === true,
            marks: items.map((m) => ({
              text: m?.text,
              note: m?.note,
              severity: m?.severity,
              category: m?.category,
              color: m?.color,
              suggestion: m?.suggestion,
              // 扁平参数（index/norm/occurrence）收成 anchor 对象，与 Host 的锚点形状一致
              anchor: (m && (m.index !== undefined || m.norm !== undefined || m.occurrence !== undefined))
                ? { index: m.index, norm: m.norm, occurrence: m.occurrence }
                : undefined,
            })),
          })
        }
        case 'search':
          return svc.search({ docId: args.docId, query: args.query, limit: args.limit })
        case 'list_marks': return svc.listMarks({ docId: args.docId })
        case 'export_marks':
          return svc.exportMarks({ docId: args.docId, format: args.format })
        case 'remove_mark': return svc.removeMark({ docId: args.docId, markId: args.markId })
        case 'remove_doc': return svc.removeDoc({ docId: args.docId })
        case 'diagnostics': return svc.diagnostics()
        default:
          return fail('doc/invalid-input', '未知的 action：' + args.action)
      }
    },
  }))

  return disposers
}
