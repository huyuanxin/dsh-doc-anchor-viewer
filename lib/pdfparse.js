/**
 * PDF 解析层 · Node 侧
 *
 * 职责：用 PDF.js 把 PDF 抽成与 docx **同构**的结构：
 *   · paragraphs: [{ index, text, norm, heading, level, page }]
 *   · outline:    [{ index, title, text, norm, occurrence, level, page }]
 *
 * 为什么要自己抽、不用浏览器侧的结果：
 *   docx 那条路已证明——Host 与浏览器各读各的，锚点必须有一份**稳定、
 *   可序列化**的表示。PDF 更甚：浏览器里只有 canvas 位图 + 可选文本层，
 *   文本层还是按「视觉行」切分的，直接用它做锚点会得到一堆半截句子。
 *   Node 侧按 PDF.js 的 getTextContent 聚合，能把散落的 span 拼回完整的行。
 *
 * 大纲来源有两条，按优先级：
 *   1. **PDF 书签**（getOutline）——最可靠，是作者显式标注的结构
 *   2. **字号启发式**——没有书签时，把明显大于正文的行视为标题
 *      （真实文档里很多 PDF 没书签，这一步让大纲不至于空着）
 *
 * 零第三方运行时依赖之外只依赖 pdfjs-dist，且只用它做**文本解析**，
 * 不做渲染——渲染在浏览器侧，见 client.js。
 */

import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs'

/**
 * 归一化：去掉所有空白。与 Host 的 normText / Client 的 normAnchor 必须一致，
 * 否则同一个段落两边算出的键不同，锚点永远对不上。
 * @param {string} s
 * @returns {string}
 */
export function normText(s) {
  // NFKC：折叠 CJK 兼容区异体字（⾃→自、⼈→人、⼒→力…），
  // 否则 AI/用户用常用字打标时与 PDF 原文精确匹配不上。
  return String(s ?? '').normalize('NFKC').replace(/\s+/g, '').trim()
}

/**
 * PDF.js 的文本项 → 按视觉行聚合。
 *
 * getTextContent 返回的是一个个 span（有时一个汉字一个 span），带 transform
 * 与 height。真正有意义的单位是「视觉行」：y 坐标相近、在同一页上的 span
 * 合并成一段。这样锚点落在整行上，而不是落在半个词上。
 *
 * @param {Array} items getTextContent().items
 * @returns {Array<{text:string, y:number, h:number, x:number}>}
 */
export function groupLines(items) {
  const lines = []
  let cur = null
  for (const it of items) {
    // ⚠️ PR review 抓到：这里原来写 `!it.str.trim()`，把纯空白 span 也丢了。
    //    但 PDF 里的 " " 常常是**词间分隔符**——"Hello" + " " + "world"
    //    会拼成 "Helloworld"，getDigest / readSection 读到的原文就不可读了。
    //    只跳过真正的空串；空白保留在 text 里，归一化（normText）时才去掉。
    if (typeof it.str !== 'string' || it.str.length === 0) continue
    const tf = it.transform || [1, 0, 0, 1, 0, 0]
    // PDF 的 y 轴向上，transform[5] 是基线位置
    const y = Math.round(tf[5] * 10) / 10
    const h = Math.round((it.height || Math.abs(tf[3]) || 12) * 10) / 10
    const x = tf[4]

    if (!cur || Math.abs(cur.y - y) > Math.max(2, cur.h * 0.45)) {
      cur = { parts: [], y, h, x, right: x }
      lines.push(cur)
    }
    cur.parts.push(it.str)
    cur.h = Math.max(cur.h, h)
    cur.x = Math.min(cur.x, x)
    // 粗略估算宽度：字宽约为字高的 0.55 倍（CJK 更接近 1.0，但取小值
    // 只影响锚点热区宽度，宁可窄一点也不要盖住相邻行）
    cur.right = Math.max(cur.right, x + (it.width || String(it.str).length * h * 0.55))
  }
  return lines.map((l) => ({
    text: l.parts.join('').trim(),
    y: l.y, h: l.h, x: l.x,
    w: Math.max(l.h, l.right - l.x),
  })).filter((l) => l.text.length > 0)
}

/**
 * 把 PDF 书签的 dest 解析成页码 + 目标坐标。
 *
 * dest 有两种形态：已解析的数组 `[ref, {name:'XYZ'}, x, y, z]`，
 * 或未解析的命名目标字符串（要再调 getDestination）。
 *
 * ⚠️ PR review 抓到：以前只取页码就丢了 XYZ 里的 y 坐标。
 *    同一页上有两个同名标题（都叫「Overview」）时，两个书签按标题匹配
 *    都会落到第一个（occurrence 0），第二个书签就跳错了。
 *    y 是 PDF 页面坐标（原点左下），和段落 rect.y 同一空间，可直接比距离。
 *
 * @param {object} doc PDFDocumentProxy
 * @param {any} dest
 * @returns {Promise<{pageIdx:number, x:number|null, y:number|null}>}
 */
async function destInfo(doc, dest) {
  const none = { pageIdx: -1, x: null, y: null }
  try {
    let d = dest
    if (typeof d === 'string') d = await doc.getDestination(d)
    if (!Array.isArray(d) || !d[0] || typeof d[0] !== 'object') return none
    const pageIdx = await doc.getPageIndex(d[0])
    if (pageIdx < 0) return none
    // 只有 XYZ/FitH/FitBH 之类带 y 的才有位置；z（缩放）我们不用
    const y = typeof d[3] === 'number' ? d[3] : null
    const x = typeof d[2] === 'number' ? d[2] : null
    return { pageIdx, x, y }
  } catch {
    return none
  }
}

/**
 * 解析整份 PDF。
 *
 * @param {Buffer|Uint8Array} buf PDF 字节
 * @returns {Promise<{paragraphs:Array, outline:Array, occurrence:Object, stats:object, pageCount:number}>}
 */
export async function parsePdf(buf) {
  // ⚠️ PDF.js 用 `data.constructor === Uint8Array` 做严格校验，而 Buffer 是
  //    Uint8Array 的子类 —— 直接传 Buffer 会被拒。必须显式复制一份。
  //    复制还有个附带好处：调用方之后改动 buffer 不会影响正在解析的文档。
  const data = new Uint8Array(buf.byteLength ?? buf.length)
  data.set(buf)
  const doc = await getDocument({
    data,
    useSystemFonts: true,
    isEvalSupported: false,
    // 不要字体数据：只抽文本，字体字形表对结果没贡献，还会拖慢速度
    fontData: false,
  }).promise

  try {
    const pageCount = doc.numPages
    const paragraphs = []
    const pageStarts = [] // 每页第一个段落的 index，书签定位要用
    const pageSizes = []  // 每页的 PDF 尺寸（pt），客户端摆锚点要用

    for (let pn = 0; pn < pageCount; pn++) {
      const page = await doc.getPage(pn + 1)
      const vp = page.getViewport({ scale: 1 })
      pageSizes.push({ width: vp.width, height: vp.height })
      const tc = await page.getTextContent()
      const lines = groupLines(tc.items)
      pageStarts.push(paragraphs.length)
      for (const line of lines) {
        paragraphs.push({
          index: paragraphs.length,
          text: line.text,
          norm: normText(line.text),
          heading: false,
          level: 0,
          fontSize: Math.round(line.h * 10) / 10,
          page: pn + 1, // 1 起页码，给用户看
          // PDF 坐标（pt，原点在左下）。客户端把 canvas 画出来后，
          // 用这几个数把 data-anchor 精确定位到这行文字上面——
          // PDF 渲染结果是 canvas，没有 <p> 可以像 docx 那样直接打锚点。
          rect: {
            x: Math.round(line.x * 10) / 10,
            y: Math.round(line.y * 10) / 10,
            h: Math.round(line.h * 10) / 10,
            w: Math.round(line.w * 10) / 10,
          },
        })
      }
      page.cleanup()
    }

    // ---- 大纲：优先书签 ----
    let rawOutline = []
    try { rawOutline = (await doc.getOutline()) ?? [] } catch { /* 没书签很正常 */ }

    /**
     * 书签 → 段落锚点。
     *
     * PR review 抓到两个问题，现在都处理：
     *   · 以前只按页 + 标题匹配，书签里的 XYZ 坐标被丢弃 →
     *     同页两个同名标题会都落到第一个（occurrence 0）
     *   · 以前只遍历一层子书签，三级以上全丢
     *
     * 坐标与标题怎么配合（实测后的取舍）：
     *   单纯「坐标优先」会把「文档预处理后端接口」锚到它下面那行 URL——
     *   因为 XYZ 的 y 常指向标题**上方空白**，不是标题基线本身。
     *   所以反过来：**标题匹配定位置，坐标只用来在同名候选间消歧**：
     *     1. 算该页每段的标题匹配得分（完全相等 > 包含 > 逐字重合）
     *     2. 取最高分的一批候选
     *     3. 若有多个同分候选且有 y 坐标 → 选基线最接近 y 的那个
     *        （这正是「同页两个 Overview」的场景）
     *     4. 若完全没有标题匹配（全 0 分）但有坐标 → 用坐标兜底
     *     5. 都没有 → 该页第一段
     *
     * @param {string} title
     * @param {{pageIdx:number, x:number|null, y:number|null}} info
     */
    const findAnchor = (title, info) => {
      const pageIdx = info.pageIdx
      const from = pageIdx >= 0 && pageStarts[pageIdx] !== undefined ? pageStarts[pageIdx] : 0
      const to = pageIdx + 1 < pageStarts.length ? pageStarts[pageIdx + 1] : paragraphs.length
      const hasY = typeof info.y === 'number'

      const t = normText(title)
      const candidates = []
      for (let i = from; i < to; i++) {
        const p = paragraphs[i]
        if (!p.norm) continue
        let score = 0
        if (p.norm === t) score = 3
        else if (p.norm.includes(t) || t.includes(p.norm)) score = 2
        else {
          let same = 0
          for (const ch of t) if (p.norm.includes(ch)) same++
          score = same / Math.max(1, t.length)
        }
        candidates.push({ index: i, score })
      }
      if (!candidates.length) return from

      const maxScore = Math.max(...candidates.map((c) => c.score))
      const top = candidates.filter((c) => c.score === maxScore)

      // 同名多候选 + 有坐标：用 y 距离消歧
      if (top.length > 1 && hasY) {
        let best = top[0].index
        let bestD = Infinity
        for (const c of top) {
          const p = paragraphs[c.index]
          if (!p.rect || typeof p.rect.y !== 'number') continue
          const d = Math.abs(p.rect.y - info.y)
          if (d < bestD) { bestD = d; best = c.index }
        }
        if (bestD < Infinity) return best
      }

      // 完全没匹配上但有坐标：纯用坐标选行
      if (maxScore === 0 && hasY) {
        let best = from
        let bestD = Infinity
        for (let i = from; i < to; i++) {
          const p = paragraphs[i]
          if (!p.rect || typeof p.rect.y !== 'number') continue
          const d = Math.abs(p.rect.y - info.y)
          if (d < bestD) { bestD = d; best = i }
        }
        if (bestD < Infinity) return best
      }

      return top[0].index
    }

    const outline = []

    /**
     * 递归展开书签树，携带真实层级。
     *
     * @param {Array} nodes PDF.js 的 outline 节点
     * @param {number} level 1 起层级
     * @param {object|null} parentInfo 父书签的 dest（子书签坐标缺失时兜底）
     */
    const emitOutline = async (nodes, level, parentInfo) => {
      for (const node of nodes ?? []) {
        const info = await destInfo(doc, node.dest)
        const effective = info.pageIdx >= 0 ? info : (parentInfo ?? info)
        const idx = findAnchor(node.title, effective)
        const norm = paragraphs[idx]?.norm ?? normText(node.title)
        outline.push(makeOutline(node.title, level, idx, norm, paragraphs, effective.pageIdx + 1 || 1))
        // 递归到任意深度，层级随递归递增
        if (node.items?.length) await emitOutline(node.items, level + 1, effective)
      }
    }

    if (rawOutline.length) {
      await emitOutline(rawOutline, 1, null)
    } else {
      // ---- 没有书签：字号启发式 ----
      // 取全文正文字号的中位数，明显大于它的行视为标题。
      // 只认 >= 1.25 倍且 >= 12pt，避免把加粗的正文小标题都算进来。
      const sizes = paragraphs.map((p) => p.fontSize).filter((n) => n > 0).sort((a, b) => a - b)
      const median = sizes.length ? sizes[Math.floor(sizes.length / 2)] : 12
      for (const p of paragraphs) {
        if (p.fontSize >= Math.max(12, median * 1.25) && p.norm.length > 0 && p.norm.length <= 80) {
          p.heading = true
          // 粗略分级：字号越大级别越靠前
          const ratio = p.fontSize / median
          p.level = ratio >= 1.8 ? 1 : ratio >= 1.45 ? 2 : 3
          outline.push({
            index: p.index,
            title: p.text.trim(),
            text: p.text,
            norm: p.norm,
            level: p.level,
            page: p.page,
          })
        }
      }
    }

    // occurrence：与 docx 保持同一算法（全文统计，不只在大纲里数）
    const seen = new Map()
    const occurrence = {}
    for (const p of paragraphs) {
      const k = p.norm || ('\u0000' + p.index)
      const n = seen.get(k) ?? 0
      seen.set(k, n + 1)
      occurrence[p.index] = n
    }
    for (const o of outline) o.occurrence = occurrence[o.index] ?? 0

    return {
      paragraphs,
      outline,
      occurrence,
      pageCount,
      pageSizes,
      stats: {
        paragraphs: paragraphs.length,
        headings: outline.length,
        chars: paragraphs.reduce((n, p) => n + p.text.length, 0),
        pages: pageCount,
        outlineSource: rawOutline.length ? 'bookmarks' : 'font-size',
      },
    }
  } finally {
    // PDF.js 6 的 PDFDocumentProxy 没有 destroy()，只有 cleanup；
    // 不强依赖，有就调。
    if (typeof doc.cleanup === 'function') await doc.cleanup()
  }
}

/**
 * 构造一条大纲记录。
 * @param {string} title
 * @param {number} level
 * @param {number} index
 * @param {string} norm
 * @param {Array} paragraphs
 * @param {number} page
 */
function makeOutline(title, level, index, norm, paragraphs, page) {
  return {
    index,
    title: String(title ?? '').trim(),
    text: paragraphs[index]?.text ?? String(title ?? ''),
    norm,
    level,
    page,
  }
}
