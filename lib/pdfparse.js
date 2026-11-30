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
  return String(s ?? '').replace(/\s+/g, '').trim()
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
 * 把 PDF 书签的 dest 解析成 0 起的页码。
 *
 * dest 有两种形态：已解析的数组 `[ref, {name:'XYZ'}, ...]`，
 * 或未解析的命名目标字符串（要再调 getDestination）。
 *
 * @param {object} doc PDFDocumentProxy
 * @param {any} dest
 * @returns {Promise<number>} 0 起页码；解析不出来返回 -1
 */
async function pageOfDest(doc, dest) {
  try {
    let d = dest
    if (typeof d === 'string') d = await doc.getDestination(d)
    if (!Array.isArray(d) || !d[0]) return -1
    if (typeof d[0] !== 'object') return -1
    return await doc.getPageIndex(d[0])
  } catch {
    return -1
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
     * 书签的 dest 只给到「页」，不给具体行。若一律锚到该页第一段，
     * 同一页上的多个书签会全部跳到同一个位置——点了等于没点（实测踩过）。
     *
     * 所以先在目标页里找文字与书签标题最接近的一段：
     *   1. 归一化后完全相等 → 最理想
     *   2. 一方包含另一方 → 次选（书签标题常带「…」省略或多余空格）
     *   3. 都不中 → 才退回该页第一段，并保留 page 信息让客户端至少能滚到页
     */
    const findAnchor = (title, pageIdx) => {
      const from = pageIdx >= 0 && pageStarts[pageIdx] !== undefined ? pageStarts[pageIdx] : 0
      const to = pageIdx + 1 < pageStarts.length ? pageStarts[pageIdx + 1] : paragraphs.length
      const t = normText(title)
      let best = from
      let bestScore = -1
      for (let i = from; i < to; i++) {
        const p = paragraphs[i]
        if (!p.norm) continue
        let score = 0
        if (p.norm === t) score = 3
        else if (p.norm.includes(t) || t.includes(p.norm)) score = 2
        else {
          // 逐字重合度（标题常被拆成多个 span，只重合一部分）
          let same = 0
          for (const ch of t) if (p.norm.includes(ch)) same++
          score = same / Math.max(1, t.length)
        }
        if (score > bestScore) { bestScore = score; best = i }
        if (score === 3) break
      }
      return best
    }

    const outline = []
    if (rawOutline.length) {
      for (const node of rawOutline) {
        const pageIdx = await pageOfDest(doc, node.dest)
        const anchorIdx = findAnchor(node.title, pageIdx)
        const norm = paragraphs[anchorIdx]?.norm ?? normText(node.title)
        outline.push(makeOutline(node.title, 1, anchorIdx, norm, paragraphs, pageIdx + 1 || 1))

        // 一层子书签
        for (const child of node.items ?? []) {
          const ci = await pageOfDest(doc, child.dest)
          const cidx = findAnchor(child.title, ci >= 0 ? ci : pageIdx)
          const cnorm = paragraphs[cidx]?.norm ?? normText(child.title)
          outline.push(makeOutline(child.title, 2, cidx, cnorm, paragraphs, ci + 1 || 1))
        }
      }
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
