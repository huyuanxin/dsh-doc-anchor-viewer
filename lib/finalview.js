/**
 * docx「最终状态」视图预处理 · Host 侧
 *
 * 问题背景（实测 38MB 邮政标书）：
 *   招标应答文件常带大量修订痕迹（tracked changes）。Word 默认显示
 *   「最终状态」——删除的行/文字不可见。而 docx-preview 等渲染器只处理
 *   文字级删除（renderDeletedText → null），**不认识表格行级删除**
 *   （<w:tr> 的 trPr 里的 <w:del>），会把删除的行也画出来：
 *   一个 Word 里几十行的表格渲染成 1246 行、几万格全空的巨型表格，
 *   用户看到「凭空出现的空表格」。
 *
 * 方案：渲染前把 document.xml 改写成「最终状态」——
 *   1. 移除行级删除的整个 <w:tr>
 *   2. 移除 <w:del> 包裹的已删除内容（文字级）
 *   3. <w:ins> 保留（插入的内容在最终状态里是可见的）
 *
 * 为什么用字符级配对而不是正则：
 *   document.xml 里有嵌套表格（表格套表格），非贪婪正则会在嵌套处
 *   错误截断。这里用手工扫描配对 <w:tr ...> / </w:tr> 与 <w:del ...> / </w:del>，
 *   深度计数保证正确闭合。
 */

/**
 * 把 document.xml 改写成 Word「显示最终状态」的样子。
 *
 * @param {string} xml 原始 document.xml
 * @returns {string} 处理后的 document.xml
 */
export function toFinalView(xml) {
  // 快速路径：没有修订痕迹就不动（避免无谓的改写）
  if (!xml.includes('<w:del ') && !xml.includes('<w:del>')) return xml

  // 1) 移除行级删除的 <w:tr>（trPr 内含 <w:del）
  //    注意：必须先处理行，否则第 2 步删掉 <w:del> 块后 trPr 结构变化
  let out = ''
  let i = 0
  while (i < xml.length) {
    const trStart = xml.indexOf('<w:tr', i)
    if (trStart < 0) { out += xml.slice(i); break }
    // 找配对的 </w:tr>（考虑嵌套表格里的 <w:tr>）
    let depth = 0
    let j = trStart
    let trEnd = -1
    while (j < xml.length) {
      if (xml.startsWith('<w:tr ', j)) { depth++; j += 6; continue }
      if (xml.startsWith('<w:tr>', j)) { depth++; j += 6; continue }
      if (xml.startsWith('</w:tr>', j)) {
        depth--
        if (depth === 0) { trEnd = j + '</w:tr>'.length; break }
        j += 7; continue
      }
      j++
    }
    if (trEnd < 0) { out += xml.slice(i); break } // 畸形 XML：原样保留剩余

    // ⚠️ 行之前的普通内容（段落、文档头部等）必须先追加——
    //    之前漏了这段，导致每次循环丢掉 i..trStart 的全部内容，
    //    输出直接从第一个 <w:tr> 开始（文档头被切掉，XML 报 prefix unbound）
    out += xml.slice(i, trStart)

    const tr = xml.slice(trStart, trEnd)
    // 行级删除：<w:trPr> 里含 <w:del（只看行头部分，避免误伤单元格内容里的引用）
    // trPr 一定在行的最前面（OOXML schema）；<w:del 带空格排除 <w:delText>
    const isDeletedRow = /<w:trPr>[\s\S]*?<w:del [\s\S]*?<\/w:trPr>/.test(tr.slice(0, 1200))
    i = trEnd
    if (isDeletedRow) continue // 删除行：跳过不输出
    out += tr
  }
  xml = out

  // 2) 移除 <w:del ...>...</w:del> 包裹的已删除内容（文字级修订）
  //    配对扫描：<w:del 可以嵌套吗？OOXML 里 w:del 是 run 容器，不嵌套 w:del。
  //    但为稳妥仍做深度计数。
  out = ''
  i = 0
  while (i < xml.length) {
    const delStart = xml.indexOf('<w:del ', i)
    const delStart2 = xml.indexOf('<w:del>', i)
    const s = (delStart < 0 || delStart2 < 0) ? Math.max(delStart, delStart2) : Math.min(delStart, delStart2)
    if (s < 0) { out += xml.slice(i); break }
    out += xml.slice(i, s)
    // 找配对 </w:del>（w:del 不嵌套，但保险起见按出现次数配对）
    // ⚠️ 两个坑：
    //    1. <w:delText> / <w:delText ...> 的前缀也是 <w:del，要确认
    //       第 7 个字符是空格或 > 才是真正的 w:del 开标签
    //    2. trPr 里的 <w:del .../> 是**自闭合**（无 </w:del>），不进深度计数
    const isDelOpen = (p) => xml[p + 6] === '>' || xml[p + 6] === ' '
    const isSelfClosing = (p) => {
      const gt = xml.indexOf('>', p)
      return gt > 0 && xml[gt - 1] === '/'
    }
    let depth = 1
    let j = s + 7
    let delEnd = -1
    while (j < xml.length) {
      if (xml[j] === '<' && isDelOpen(j)) {
        if (isSelfClosing(j)) { j += 7; continue }
        depth++; j += 7; continue
      }
      if (xml.startsWith('</w:del>', j)) {
        depth--
        if (depth === 0) { delEnd = j + '</w:del>'.length; break }
        j += 8; continue
      }
      j++
    }
    if (delEnd < 0) { out += xml.slice(s); break } // 畸形：原样保留剩余
    i = delEnd
  }
  return out
}

/**
 * 文档是否带修订痕迹（需要最终状态处理）。
 * @param {string} xml
 * @returns {boolean}
 */
export function hasTrackedChanges(xml) {
  return xml.includes('<w:del ') || xml.includes('<w:del>')
}
