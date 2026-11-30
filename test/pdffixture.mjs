/**
 * 可移植的 PDF 测试夹具 —— 在内存里手写最小 PDF，不依赖任何外部文件。
 *
 * PR review 抓到：之前真正解析 PDF 的测试都指向开发者本机的 Windows 路径，
 * 文件不存在就 return（零断言）——干净检出在 CI 上全绿却没测到 PDF 管线。
 *
 * 支持：文本、多页、书签树（含 XYZ 坐标、多级嵌套），足够覆盖
 * 解析 / 锚点 / dest 消歧 / 递归大纲。
 */

/**
 * @param {object} opts
 * @param {Array<Array<{text:string,x?:number,y?:number,size?:number}>>} opts.pages
 * @param {Array} opts.outlines 书签树 [{title, page, x, y, items:[...]}]
 * @param {number} opts.pageW / opts.pageH
 * @returns {Buffer}
 */
export function makePdf({ pages = [[]], outlines = [], pageW = 612, pageH = 792 } = {}) {
  const nPages = pages.length
  const objs = new Map() // objNum -> body string

  // 编号规划：1=Catalog 2=Pages，页面 3..(2+n)，内容流紧随，然后 Font/Outlines/书签项
  const pageNums = pages.map((_, i) => 3 + i)
  const contentStart = 3 + nPages
  const fontNum = contentStart + nPages
  const outlinesNum = fontNum + 1

  objs.set(1, `<< /Type /Catalog /Pages 2 0 R ${outlines.length ? '/Outlines ' + outlinesNum + ' 0 R' : ''} >>`)
  objs.set(2, `<< /Type /Pages /Kids [${pageNums.map((n) => n + ' 0 R').join(' ')}] /Count ${nPages} >>`)
  objs.set(fontNum, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>')

  pages.forEach((items, i) => {
    objs.set(pageNums[i],
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${pageW} ${pageH}] ` +
      `/Contents ${contentStart + i} 0 R /Resources << /Font << /F1 ${fontNum} 0 R >> >> >>`)
    const stream = items.map((t) => {
      const safe = String(t.text).replace(/([\\()])/g, '\\$1')
      return `BT /F1 ${t.size ?? 12} Tf ${t.x ?? 72} ${t.y ?? 700} Td (${safe}) Tj ET`
    }).join('\n')
    objs.set(contentStart + i,
      `<< /Length ${Buffer.byteLength(stream, 'latin1')} >>\nstream\n${stream}\nendstream`)
  })

  // 书签摊平：分配编号、记录父/兄弟关系
  const flat = []
  let nextNum = outlinesNum + 1
  const flatten = (items, parentNum) => {
    const kids = []
    for (const it of items) {
      const num = nextNum++
      const pref = pageNums[(it.page ?? 1) - 1] ?? pageNums[0]
      const dest = (it.x !== undefined && it.y !== undefined)
        ? `[${pref} 0 R /XYZ ${it.x} ${it.y} 0]`
        : `[${pref} 0 R /Fit]`
      const node = { num, parentNum, title: it.title, dest }
      flat.push(node)
      kids.push(num)
      flatten(it.items ?? [], num)
    }
    return kids
  }
  const topKids = flatten(outlines, outlinesNum)

  if (outlines.length) {
    objs.set(outlinesNum,
      `<< /Type /Outlines /First ${topKids[0]} 0 R /Last ${topKids[topKids.length - 1]} 0 R /Count ${outlines.length} >>`)
    flat.forEach((f, i) => {
      const prev = i > 0 ? flat[i - 1].num : 0
      const next = i < flat.length - 1 ? flat[i + 1].num : 0
      let s = `/Title (${f.title}) /Parent ${f.parentNum} 0 R /Prev ${prev} 0 R /Next ${next} 0 R /Dest ${f.dest}`
      const childNums = flat.filter((x) => x.parentNum === f.num).map((x) => x.num)
      if (childNums.length) {
        s += ` /First ${childNums[0]} 0 R /Last ${childNums[childNums.length - 1]} 0 R /Count ${childNums.length}`
      }
      objs.set(f.num, `<< ${s} >>`)
    })
  }

  const maxNum = Math.max(...objs.keys())
  let pdf = '%PDF-1.4\n'
  const off = [0]
  for (let i = 1; i <= maxNum; i++) {
    const body = objs.get(i)
    if (!body) continue
    off[i] = Buffer.byteLength(pdf, 'latin1')
    pdf += `${i} 0 obj\n${body}\nendobj\n`
  }
  const xref = Buffer.byteLength(pdf, 'latin1')
  pdf += `xref\n0 ${maxNum + 1}\n0000000000 65535 f \n`
  for (let i = 1; i <= maxNum; i++) {
    pdf += `${String(off[i] ?? 0).padStart(10, '0')} 00000 n \n`
  }
  pdf += `trailer\n<< /Size ${maxNum + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF`
  return Buffer.from(pdf, 'latin1')
}
