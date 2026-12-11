/**
 * 全文搜索 + 标记导出 + 渲染缓存：测试
 *
 * - S1：search 按关键词找出所有命中段落，返回锚点与上下文
 * - S2：search 大小写/空白归一，limit 生效
 * - S3：export_marks 输出 Markdown（人读）与 JSON（结构化）
 * - S4：工具 action 与参数包含 search/export_marks
 * - S5：client 有搜索 tab、结果列表、导出按钮
 */
import { test } from 'node:test'
import assert from 'node:assert/strict'
import { readFileSync, mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { DocAnchorViewer, buildDocTools, REMOTE_METHODS } from '../lib/index.js'

async function withSvc(fn) {
  const prev = process.env.DOC_ANCHOR_VIEWER_DIR
  const dir = mkdtempSync(join(tmpdir(), 'dav-se-'))
  process.env.DOC_ANCHOR_VIEWER_DIR = dir
  try {
    return await fn(new DocAnchorViewer({}, {}))
  } finally {
    if (prev === undefined) delete process.env.DOC_ANCHOR_VIEWER_DIR
    else process.env.DOC_ANCHOR_VIEWER_DIR = prev
    rmSync(dir, { recursive: true, force: true })
  }
}

// 用 store 直接造一篇带标记的小文档，不依赖真实文件
async function seed(svc) {
  const paras = [
    { index: 0, text: '第一章 总则', norm: '第一章总则', heading: true, level: 1 },
    { index: 1, text: '投标人须提供投标保证金。', norm: '投标人须提供投标保证金。', heading: false, level: 0 },
    { index: 2, text: '投标保证金的金额为 10 万元。', norm: '投标保证金的金额为10万元。', heading: false, level: 0 },
    { index: 3, text: '第二章 评分办法', norm: '第二章评分办法', heading: true, level: 1 },
    { index: 4, text: '本项目不接受联合体投标。', norm: '本项目不接受联合体投标。', heading: false, level: 0 },
  ]
  await svc.store.saveDoc({
    schemaVersion: 1, id: 'dsearchtest', kind: 'docx', path: 'test.docx', title: '测试文档',
    size: 100, mtimeMs: 0, openedAt: '', stats: { paragraphs: 5, headings: 2 },
    paragraphs: paras, outline: [], occurrence: {},
    marks: [{ id: 'm1', text: '投标保证金', note: '要写金额', severity: 'high', category: '商务', anchor: { index: 1, norm: '投标人须提供投标保证金。', occurrence: 0 } }],
  })
  return 'dsearchtest'
}

// 带书签的 PDF：outline 有章节，但段落没有 heading 标记（pdfparse.emitOutline 的行为）
async function seedBookmarkedPdf(svc) {
  const paras = [
    { index: 0, text: '封面标题', norm: '封面标题', heading: false, level: 0, page: 1 },
    { index: 1, text: '第一章 投标须知', norm: '第一章投标须知', heading: false, level: 0, page: 2 },
    { index: 2, text: '投标保证金需在开标前缴纳。', norm: '投标保证金需在开标前缴纳。', heading: false, level: 0, page: 2 },
    { index: 3, text: '第二章 合同草案', norm: '第二章合同草案', heading: false, level: 0, page: 3 },
    { index: 4, text: '投标保证金的退还办法见合同。', norm: '投标保证金的退还办法见合同。', heading: false, level: 0, page: 3 },
  ]
  const outline = [
    { index: 1, title: '第一章 投标须知', norm: '第一章投标须知', level: 1, page: 2 },
    { index: 3, title: '第二章 合同草案', norm: '第二章合同草案', level: 1, page: 3 },
  ]
  await svc.store.saveDoc({
    schemaVersion: 1, id: 'dpdfbookmark', kind: 'pdf', path: 'test.pdf', title: '书签PDF',
    size: 100, mtimeMs: 0, openedAt: '', stats: { paragraphs: 5, headings: 0 },
    paragraphs: paras, outline, occurrence: {}, marks: [],
  })
  return 'dpdfbookmark'
}

test('S1 search 找出所有命中段落，返回锚点与摘要', async () => {
  await withSvc(async (svc) => {
    const id = await seed(svc)
    const r = await svc.search({ docId: id, query: '投标保证金' })
    assert.equal(r.ok, true)
    assert.equal(r.total, 2)
    assert.deepEqual(r.hits.map((h) => h.index), [1, 2])
    assert.ok(r.hits[0].preview.includes('投标保证金'))
    assert.ok(r.hits[0].text.length > 0)
    // 跳转必需：普通段落没预打锚点，靠 norm+occurrence 现场定位
    assert.equal(r.hits[0].norm, '投标人须提供投标保证金。')
    assert.equal(typeof r.hits[0].occurrence, 'number')
    // 按章节分组：两条命中都在「第一章 总则」下
    assert.equal(r.hits[0].section?.title, '第一章 总则')
    assert.equal(r.hits[1].section?.title, '第一章 总则')
    assert.equal(r.hits[0].section?.level, 1)

    // 换个命中第二章的词，验证章节随标题切换
    const r2 = await svc.search({ docId: id, query: '联合体' })
    assert.equal(r2.total, 1)
    assert.equal(r2.hits[0].section?.title, '第二章 评分办法')
  })
})

test('S1b 书签 PDF（无 heading 标记）也按 outline 分章节', async () => {
  await withSvc(async (svc) => {
    const id = await seedBookmarkedPdf(svc)
    const r = await svc.search({ docId: id, query: '投标保证金' })
    assert.equal(r.ok, true)
    assert.equal(r.total, 2)
    // 段落没有 heading 标记，但章节必须来自 outline，而不是全落到「正文」
    assert.equal(r.hits[0].section?.title, '第一章 投标须知')
    assert.equal(r.hits[0].section?.level, 1)
    assert.equal(r.hits[1].section?.title, '第二章 合同草案')
    assert.ok(r.hits.every((h) => h.section !== null), '不能有任何命中落到「正文」组')
  })
})

test('S2 search 大小写/空白归一，limit 生效，空关键词被拒', async () => {
  await withSvc(async (svc) => {
    const id = await seed(svc)
    const r = await svc.search({ docId: id, query: '  投标保证金  ', limit: 1 })
    assert.equal(r.ok, true)
    assert.equal(r.total, 1, 'limit 生效')
    const empty = await svc.search({ docId: id, query: '' })
    assert.equal(empty.ok, false)
    assert.equal(empty.error.code, 'doc/invalid-input')
    const none = await svc.search({ docId: id, query: '不存在的词' })
    assert.equal(none.total, 0)
  })
})

test('S3 export_marks 输出 Markdown 与 JSON', async () => {
  await withSvc(async (svc) => {
    const id = await seed(svc)
    const md = await svc.exportMarks({ docId: id, format: 'markdown' })
    assert.equal(md.ok, true)
    assert.equal(md.format, 'markdown')
    assert.equal(md.count, 1)
    assert.ok(md.content.includes('测试文档'))
    assert.ok(md.content.includes('投标保证金'))
    assert.ok(md.content.includes('high / 商务'))
    assert.ok(md.content.includes('要写金额'))

    const json = await svc.exportMarks({ docId: id, format: 'json' })
    assert.equal(json.format, 'json')
    const parsed = JSON.parse(json.content)
    assert.equal(parsed.marks.length, 1)
    assert.equal(parsed.marks[0].severity, 'high')
    assert.equal(parsed.marks[0].index, 1)
  })
})

test('S4 工具与 Remote 暴露 search / exportMarks', () => {
  const reg = []
  buildDocTools({ get: (k) => (k === 'tools' ? { register: (d) => { reg.push(d); return () => {} } } : undefined) }, new DocAnchorViewer({}, {}))
  const def = reg[0]
  assert.ok(def.parameters.properties.action.enum.includes('search'))
  assert.ok(def.parameters.properties.action.enum.includes('export_marks'))
  assert.ok(def.parameters.properties.limit, '要有 limit 参数')
  assert.ok(def.parameters.properties.format, '要有 format 参数')
  assert.ok(REMOTE_METHODS.includes('search'))
  assert.ok(REMOTE_METHODS.includes('exportMarks'))
})

test('S5 client 有搜索 tab 与结果列表，不再有导出按钮', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  assert.ok(src.includes("const onSearch = useCallback"), '要有搜索回调')
  assert.ok(src.includes("'search'"), '要有 search tab')
  assert.ok(!src.includes('导出 MD') && !src.includes('导出 JSON'), '导出按钮已移除')
  assert.ok(!src.includes('const onExport = useCallback'), 'onExport 回调已移除')
  assert.ok(src.includes("'search', 'request'"), 'descriptor 要对齐')
})

test('S6 渲染 LRU 缓存：sha1 键、上限 3、命中跳过重渲染', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  assert.ok(src.includes('RENDER_CACHE_MAX = 3'), '缓存上限 3')
  assert.ok(src.includes('const renderCache = new Map()'), '模块级 LRU Map')
  assert.ok(src.includes('function cacheGet') && src.includes('function cachePut'), '要有 get/put')
  assert.ok(src.includes('usedAt = Date.now()'), '命中刷新 LRU 时间')

  // docx：命中跳过 renderAsync（用下一个函数为界，避免插入代码后固定长度截断）
  const dx = src.slice(src.indexOf('function DocxView'), src.indexOf('/* ================================================================\n        主面板'))
  assert.ok(dx.includes('cacheGet(sha1)'), 'docx 查缓存')
  assert.ok(dx.includes('cachePut(sha1'), 'docx 写缓存')
  const dHit = dx.slice(dx.indexOf('if (cached'), dx.indexOf('用旧引擎'))
  assert.ok(dHit.includes('appendChild'), '命中时直接插 DOM')
  assert.ok(!dHit.includes('lib.renderAsync('), '命中时不重新渲染')

  // pdf：命中时复制节点 + 拷 canvas 像素，不移动共享节点（同样用下一个函数为界）
  const pv = src.slice(src.indexOf('function PdfView'), src.indexOf('function DocView'))
  assert.ok(pv.includes('cacheGet(sha1)') && pv.includes('cachePut(sha1'), 'pdf 查写缓存')
  const hit = pv.slice(pv.indexOf('if (cached && cached.kind'), pv.indexOf('try {\n            pdfDoc = await lib.getDocument'))
  assert.ok(hit.includes('cloneNode(true)'), '命中时复制页面节点（不移动共享节点）')
  assert.ok(hit.includes('drawImage'), 'canvas 像素要显式拷贝（cloneNode 不复制位图）')
  assert.ok(!hit.includes('host.appendChild(cached.pages[i])'), '不能直接 append 缓存节点（会抽走别的预览）')
  // 缓存命中必须按当前 anchors 重建热区，并计算真实匹配数（PR review 抓到）
  assert.ok(hit.includes('placePdfAnchors('), '命中时按当前 anchors 重建热区')
  assert.ok(/matched, total, missing: Math\.max\(0, total - matched\)/.test(hit), '返回真实匹配数，不虚报')
  // setProgress 只属于 DocxView；PDF 缓存命中分支不能调它（ReferenceError，PR review 抓到）
  assert.ok(!hit.includes('setProgress('), 'PDF 缓存命中分支不能调 setProgress')

  // 首次渲染：缓存条目要带 transform + anchors，供命中时重建；用 placePdfAnchors 摆热区
  assert.ok(pv.includes('placePdfAnchors(pageEl, pageAnchors, vp.transform, want)'), '首次渲染用统一 helper 摆热区')
  assert.ok(pv.includes('transform: Array.from(vp.transform)'), '缓存条目存 transform')
  assert.ok(pv.includes('anchors: pageAnchors'), '缓存条目存段落坐标')
})

test('S6b placePdfAnchors 重建热区：先清旧的，再按当前 anchors 摆', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  const fn = src.slice(src.indexOf('function placePdfAnchors'), src.indexOf('function bytesFromResult'))
  assert.ok(fn.includes("querySelectorAll('.dav-pdf-anchor')"), '找出旧热区')
  assert.ok(fn.includes('.remove()'), '先清掉旧热区')
  assert.ok(fn.includes('want.has(p.index)'), '只摆当前需要的段')
  assert.ok(fn.includes('return matched'), '返回真实摆出的数量')
})

test('S7 搜索结果可跳转：norm+occurrence 现场打锚点', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  assert.ok(src.includes('const jumpToHit = useCallback'), '要有 jumpToHit')
  assert.ok(src.includes('onClick: () => jumpToHit(hit)'), '搜索结果用 jumpToHit')
  const fn = src.slice(src.indexOf('const jumpToHit'), src.indexOf('打开文档后统一收尾'))
  assert.ok(fn.includes('hit.norm'), '按完整 norm 匹配（不能用截断的 text）')
  assert.ok(fn.includes('occurrence'), '用 occurrence 区分同文重复')
  assert.ok(fn.includes('setAttribute(\'data-anchor\''), '现场打锚点')
  assert.ok(fn.includes('jumpTo(hit.index'), '复用 jumpTo 的滚动+闪烁')
})

test('S7b PDF 搜索结果可跳转：现场补锚点热区（PR review 抓到）', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  assert.ok(src.includes('function ensurePdfAnchor'), '要有 ensurePdfAnchor helper')
  const helper = src.slice(src.indexOf('function ensurePdfAnchor'), src.indexOf('function bytesFromResult'))
  assert.ok(helper.includes("doc?.kind !== 'pdf'"), '只处理 PDF')
  assert.ok(helper.includes('.dav-pdf-anchor[data-anchor='), '优先复用已有热区')
  assert.ok(helper.includes('paragraphMeta'), '从 paragraphMeta 取坐标')
  assert.ok(helper.includes('data-transform'), '用渲染时存的 transform 投影')
  assert.ok(helper.includes('placePdfAnchors('), '复用投影口径补热区')

  const fn = src.slice(src.indexOf('const jumpToHit'), src.indexOf('打开文档后统一收尾'))
  assert.ok(fn.includes("doc?.kind === 'pdf'") && fn.includes('ensurePdfAnchor(box, hit, doc)'), 'jumpToHit 有 PDF 分支')
  assert.ok(fn.includes('}, [jumpTo, doc])'), '依赖 doc（取 paragraphMeta）')

  // 渲染时把 transform 存到页元素上，供现场补锚点用
  assert.ok(src.includes("setAttribute('data-transform'"), '页元素存 transform')
})

test('S7c 切文档/新搜索作废旧响应，清空搜索状态（PR review 抓到）', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  const panel = src.slice(src.indexOf('function DocAnchorPanel'), src.indexOf('/* ================================================================\n        侧栏标签页'))

  // 请求代次 ref
  assert.ok(panel.includes('const searchSeqRef = useRef(0)'), '要有搜索请求代次 ref')

  // onSearch：每次请求自增，迟到响应按代次作废
  const onSearch = panel.slice(panel.indexOf('const onSearch = useCallback'), panel.indexOf('/** 正文里松开鼠标'))
  assert.ok(onSearch.includes('const seq = ++searchSeqRef.current'), '每次搜索自增代次')
  assert.ok(onSearch.includes('if (seq !== searchSeqRef.current) return []'), '旧响应作废，不覆盖也不返回给自动跳转')

  // 切文档 effect：自增代次 + 清空搜索状态
  const docEffect = panel.slice(panel.indexOf('if (!docId) { setDoc(null)'), panel.indexOf("getDoc', { request: { docId }"))
  assert.ok(docEffect.includes('searchSeqRef.current++'), '切文档作废在途搜索')
  assert.ok(docEffect.includes('setSearchHits([])'), '切文档清空搜索结果')
  assert.ok(docEffect.includes('setSearchQuery(\'\')'), '切文档清空搜索词')
  assert.ok(docEffect.includes('setActiveHit(-1)'), '切文档清空当前命中')
})

test('S11b 落标后补锚点按 occurrence 选对重复段落（PR review 抓到）', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  assert.ok(src.includes('function stampMarkAnchor'), '要有 stampMarkAnchor helper')
  const fn = src.slice(src.indexOf('function stampMarkAnchor'), src.indexOf('function ensurePdfAnchor'))
  assert.ok(fn.includes('Number(a.occurrence) || 0'), '读返回锚点的 occurrence')
  assert.ok(fn.includes('if (seen === want)'), '按第 n 处命中')
  assert.ok(fn.includes("getAttribute('data-anchor') === null"), '已有锚点不覆盖')

  // 两个面板落成标记后都调用 helper（不是字面 find 第一个）
  const panel = src.slice(src.indexOf('function DocAnchorPanel'), src.indexOf('/* ================================================================\n        侧栏标签页'))
  const tab = src.slice(src.indexOf('function DocxTabPanel'), src.indexOf('function DocxTabTitle'))
  for (const [name, code] of [['主面板', panel], ['侧栏标签页', tab]]) {
    assert.ok(code.includes('stampMarkAnchor(bodyRef.current, mark, doc)'), name + '补锚点用 occurrence 口径')
  }
  assert.ok(!panel.includes("normAnchor(p.textContent) === normAnchor(mark.anchor.norm)"), '不能再 find 第一处')
})

test('S8 高亮等滚动停稳后再触发（长距离滚动不会提前播完）', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  assert.ok(src.includes('function flashWhenSettled'), '要有 flashWhenSettled')
  const fn = src.slice(src.indexOf('function flashWhenSettled'), src.indexOf('function stampAnchors'))
  assert.ok(fn.includes('requestAnimationFrame'), '按帧检测位置')
  assert.ok(fn.includes('stable >= 3'), '连续稳定才判定停稳')
  assert.ok(fn.includes("'scrollend'"), '监听 scrollend 加速')
  assert.ok(fn.includes('setTimeout(finish, 3000)'), '有超时兜底')

  // 两处 jumpTo 都必须用 flashWhenSettled（参数可为单个元素或整片 targets）
  const calls = (src.match(/(?<!function )flashWhenSettled\((?:el|targets), box(?:, exactText(?:, hlRects(?:, occurrence(?:, hlSegs)?)?)?)?\)/g) || []).length
  assert.equal(calls, 2, '主面板与侧栏标签页都要用（实际 ' + calls + '）')
  const jumps = [...src.matchAll(/scrollIntoView\(\{ block: 'center', behavior: 'smooth' \}\)([\s\S]{0,600})/g)]
  assert.equal(jumps.length, 2, '两处 smooth scroll')
  for (const j of jumps) {
    assert.ok(!j[1].includes("classList.add('dav-flash')"), '不能在滚动开始就高亮')
    assert.ok(j[1].includes('flashWhenSettled'), '滚动后要等停稳再高亮')
  }
})

test('S10 搜索结果按章节分组：groupHits + 可点节头', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  assert.ok(src.includes('function groupHits'), '要有 groupHits')
  const fn = src.slice(src.indexOf('function groupHits'), src.indexOf('/* ================================================================\n        主面板'))
  assert.ok(fn.includes('hit.section'), '按 Host 给的 section 分组')
  assert.ok(fn.includes("'正文'"), '无章节的命中归到正文组')
  assert.ok(fn.includes('flat'), '保留平铺序号供 Enter 翻条高亮')
  const panel = src.slice(src.indexOf('function DocAnchorPanel'), src.indexOf('/* ================================================================\n        侧栏标签页'))
  assert.ok(panel.includes('groupedHits = useMemo(() => groupHits(searchHits)'), '搜索结果走分组')
  assert.ok(panel.includes('dav-sgrp-hd'), '渲染分组节头')
  assert.ok(panel.includes('jumpTo(g.index'), '节头可点跳到章节')
})

test('S9 搜索键盘快捷键：Ctrl+F 聚焦、Enter/Shift+Enter 翻条、Esc 关闭', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  const panel = src.slice(src.indexOf('function DocAnchorPanel'), src.indexOf('/* ================================================================\n        侧栏标签页'))

  // 状态与 ref
  assert.ok(panel.includes('const [searchedQuery, setSearchedQuery]'), '记住已搜索的词（区分新词与翻条）')
  assert.ok(panel.includes('const [activeHit, setActiveHit]'), '记录当前命中项')
  assert.ok(panel.includes('const searchInputRef = useRef(null)'), '搜索框 ref（聚焦用）')
  assert.ok(panel.includes('const rootRef = useRef(null)'), '根 ref（判断焦点是否在本面板）')

  // 全局键盘处理
  assert.ok(panel.includes("document.addEventListener('keydown', onKey, true)"), '捕获阶段挂全局 keydown')
  assert.ok(panel.includes("(key === 'f' || key === 'F')"), 'Ctrl/⌘+F')
  assert.ok(panel.includes('searchInputRef.current.focus()'), 'Ctrl+F 聚焦搜索框')
  // 焦点判定：body 也算在内——打开面板后焦点常在 body，只认 root.contains 会让 Ctrl+F 永远无效
  assert.ok(panel.includes('active === document.body'), '焦点在 body 时也要响应 Ctrl+F')
  assert.ok(panel.includes('root.getClientRects().length > 0'), '隐藏面板不响应（主面板/侧栏可能同时挂载）')
  const cf = panel.slice(panel.indexOf("if (mod && (key === 'f'"), panel.indexOf("if (tabRef.current"))
  // 焦点在别的输入控件里时不抢它的 Ctrl+F（PR review 抓到）；
  // inside 已把 body/documentElement/无焦点算作「在本面板」，不影响正常使用
  assert.ok(cf.includes('if (!inside) return'), 'Ctrl+F 要先检查 inside，不能抢别的编辑器')
  assert.ok(panel.includes('moveHit(e.shiftKey ? -1 : 1)'), 'Enter 下一条 / Shift+Enter 上一条')
  assert.ok(panel.includes("setTab('outline')"), 'Esc 切回大纲（关闭搜索）')

  // 翻条回调 & 高亮
  assert.ok(panel.includes('const moveHit = useCallback'), '要有 moveHit')
  assert.ok(panel.includes("(flat === activeHit ? ' on' : '')"), '当前命中项高亮（按平铺序号）')
  assert.ok(panel.includes('ref: searchInputRef'), '搜索框绑定 ref')
  assert.ok(panel.includes('ref: rootRef'), '根节点绑定 ref')
})

test('S11 选中文字直接打标：解析选区 + 工具条 + 落标记', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')

  // 选区解析 helper
  assert.ok(src.includes('function resolveSelectionForMark'), '要有选区解析')
  const fn = src.slice(src.indexOf('function resolveSelectionForMark'), src.indexOf('function bytesFromResult'))
  assert.ok(fn.includes('getSelection'), '读浏览器选区')
  assert.ok(fn.includes('closest(\'p\')'), '向上找承载段落')
  assert.ok(fn.includes('occurrence'), '数同文第几次出现，精确锚定')
  assert.ok(fn.includes('data-anchor'), '优先用已有锚点的 index')
  assert.ok(fn.includes('normAnchor'), '用归一化全文做锚点')
  // 未打锚点的段落不能传 index:null（Host 会把 Number(null) 当 0）——只在有锚点时加 index 字段
  const docxBranch = fn.slice(fn.indexOf('// ---- docx'), fn.indexOf('// ---- PDF'))
  assert.ok(docxBranch.includes('const anchor = { norm: full, occurrence }'), 'docx 默认只给 norm+occurrence')
  assert.ok(docxBranch.includes('if (hasIndex) anchor.index ='), '有 DOM 锚点才附加 index')
  assert.ok(!docxBranch.includes('index: null'), 'docx 不能再无条件传 index:null')

  // 两个面板都接了选区打标
  const panel = src.slice(src.indexOf('function DocAnchorPanel'), src.indexOf('/* ================================================================\n        侧栏标签页'))
  const tab = src.slice(src.indexOf('function DocxTabPanel'), src.indexOf('function DocxTabTitle'))
  for (const [name, code] of [['主面板', panel], ['侧栏标签页', tab]]) {
    assert.ok(code.includes('onMouseUp: onBodyMouseUp'), name + '正文挂了 mouseup')
    assert.ok(code.includes('const onMarkSelection = useCallback'), name + '有落标记回调')
    assert.ok(code.includes('dav-selbar'), name + '有打标工具条')
    assert.ok(code.includes("'标为标记'"), name + '有「标为标记」按钮')
    assert.ok(code.includes('callRemote(remoteRef.current, \'addMark\''), name + '调 addMark')
    // 切文档时必须清掉选区工具条，避免把 A 的选中文字提交给 B（PR review 抓到）
    const docChange = code.slice(code.indexOf('useEffect(() => {'), code.indexOf('useEffect(() => {') + 500)
    assert.ok(code.includes('setSelBar(null)'), name + '有清选区的逻辑')
  }
  // 主面板在 docId 变化的 effect 里清；侧栏在 absPath 变化的 effect 里清
  const mainDocEffect = panel.slice(panel.indexOf('if (!docId) { setDoc(null)'), panel.indexOf('getDoc\', { request: { docId }'))
  assert.ok(mainDocEffect.includes('setSelBar(null)'), '主面板切文档清选区')
  const tabPathEffect = tab.slice(tab.indexOf('let alive = true'), tab.indexOf('getDocByPath'))
  assert.ok(tabPathEffect.includes('setSelBar(null)'), '侧栏切路径清选区')
})

test('S12 PDF 选中文字能打标：映射到 paragraphMeta 坐标而非仅靠已有热区', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  const fn = src.slice(src.indexOf('function resolveSelectionForMark'), src.indexOf('function placePdfAnchors'))
  const pdfBranch = fn.slice(fn.indexOf('// ---- PDF'), fn.length)
  // 关键：不能只靠 .dav-pdf-anchor（只给大纲/已有标记段预摆，普通段落选了也弹不出工具条）
  assert.ok(pdfBranch.includes('paragraphMeta'), '按 paragraphMeta 坐标映射，覆盖所有段落')
  assert.ok(pdfBranch.includes('data-transform'), '用页面渲染时存的 transform 投影')
  assert.ok(pdfBranch.includes('data-pdf-page'), '按页筛 paragraphMeta')
  assert.ok(pdfBranch.includes('getBoundingClientRect'), '选区中心换算到屏幕坐标')
  assert.ok(pdfBranch.includes('兜底'), '已有热区作为兜底')
  // 落标后新标记在 PDF 里也要能跳：stampMarkAnchor 要 PDF 分支
  const stamp = src.slice(src.indexOf('function stampMarkAnchor'), src.indexOf('function ensurePdfAnchor'))
  assert.ok(stamp.includes("doc?.kind === 'pdf'"), 'stampMarkAnchor 有 PDF 分支')
  assert.ok(stamp.includes('ensurePdfAnchor('), 'PDF 落标后从 paragraphMeta 补热区')

  // 关键 bug：onBodyMouseUp 只依赖 [docId]，若直接闭包 doc 会读到异步加载前的 null，
  //   导致 PDF 分支 doc?.kind!=='pdf' 失效 → 工具条不弹。必须用 docRef。
  const panel = src.slice(src.indexOf('function DocAnchorPanel'), src.indexOf('/* ================================================================\n        侧栏标签页'))
  const tab = src.slice(src.indexOf('function DocxTabPanel'), src.indexOf('function DocxTabTitle'))
  for (const [name, code] of [['主面板', panel], ['侧栏标签页', tab]]) {
    assert.ok(code.includes('docRef = useRef(doc)'), name + '要有 docRef')
    assert.ok(code.includes('resolveSelectionForMark(bodyRef.current, e, docRef.current)'), name + '选区解析用 docRef 读最新 doc')
  }
})
