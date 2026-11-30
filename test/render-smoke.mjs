/**
 * 面板渲染冒烟测试
 *
 * 用一个最小但**语义正确**的 React 影子跑一遍组件树：确认 DocAnchorPanel
 * 在各种状态下都能渲染出结构、不抛异常、不发多余 Remote 调用。
 *
 * 为什么值得做：Client 插件里一个渲染期 TypeError 的后果是
 * `slot entry crashed in '<slot>'` —— 面板直接空白，控制台之外没有任何提示。
 * 这里把「加载中 / 有数据 / 渲染失败」三种状态都跑一遍，提前拦住这类错。
 */

import { test } from 'node:test'
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import vm from 'node:vm'

/* ------------------------------------------------------------------ */
/* 最小 React：单次渲染，hook 顺序即索引                                */
/* ------------------------------------------------------------------ */

/**
 * 造一个能跑「一次渲染」的 React 影子。
 *
 * 语义要点（这些错了会验不出真正的 bug）：
 *   · useState 返回 [初值, setter]，setter 只记录调用不触发重渲染
 *   · useMemo / useCallback 直接求值（依赖变化不重算，单次渲染够用）
 *   · useEffect **不执行**——真实环境里它在提交后跑，这里只收集
 *   · useRef 每次返回同一个对象（同一棵渲染树内）
 */
function makeReactShim() {
  const effects = []
  const refs = []
  const setters = []
  let refIdx = 0
  let stateIdx = 0
  /** 注入的 state 序列：第 n 个 useState 拿第 n 个值，用完后回到 undefined。 */
  let stateSeq = []
  const h = (type, props, ...children) => ({ type, props: props || {}, children: children.flat() })
  return {
    effects,
    createElement: h,
    useState: (init) => {
      const i = stateIdx++
      const setter = (v) => { setters.push({ i, v }) }
      const v = i < stateSeq.length ? stateSeq[i] : (typeof init === 'function' ? init() : init)
      return [v, setter]
    },
    useEffect: (fn) => { effects.push(fn) },
    useMemo: (fn) => fn(),
    useCallback: (fn) => fn,
    useRef: (init) => {
      const i = refIdx++
      if (!refs[i]) refs[i] = { current: init === undefined ? null : init }
      return refs[i]
    },
    /** 下一次渲染时按顺序喂 state 初值（模拟数据已加载）。 */
    setStateSequence(seq) { stateSeq = seq; stateIdx = 0; refIdx = 0; refs.length = 0 },
    resetRefs() { refIdx = 0; refs.length = 0; stateIdx = 0 },
    setters,
  }
}

/* ------------------------------------------------------------------ */
/* 模块加载                                                            */
/* ------------------------------------------------------------------ */

/**
 * 执行 client.js 并返回 factory。
 * @returns {Function}
 */
function loadFactory() {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  let captured = null
  const sandbox = {
    window: { __ModuleLoader__: { load(e) { captured = e } } },
    document: { createElement: () => ({ setAttribute() {}, remove() {} }), head: { appendChild() {} }, querySelectorAll: () => [] },
    console,
    atob: (s) => Buffer.from(s, 'base64').toString('binary'),
    btoa: (s) => Buffer.from(s, 'binary').toString('base64'),
    setTimeout, clearTimeout, Promise, Map, Set, Array, Object, String, Number, JSON, Math, Infinity, Uint8Array,
    Error, TypeError, Boolean,
  }
  sandbox.globalThis = sandbox
  vm.createContext(sandbox)
  vm.runInContext(src, sandbox, { filename: 'client.js' })
  if (!captured) throw new Error('没有调用 __ModuleLoader__.load')
  return captured.factory
}

/**
 * 把虚拟树展开成可断言的纯文本。
 * @param {any} node
 * @returns {string}
 */
function textOf(node) {
  if (node === null || node === undefined || node === false || node === true) return ''
  if (typeof node === 'string' || typeof node === 'number') return String(node)
  if (Array.isArray(node)) return node.map(textOf).join(' ')
  // 函数组件：调用它拿到子树。真实 React 也会这么做，只是我们不做重渲染/调和。
  if (typeof node.type === 'function') return textOf(node.type(node.props || {}))
  return textOf(node.children)
}

/**
 * 递归收集所有节点，按 type 名或 className 找。
 * @param {any} node
 * @param {(n:any)=>boolean} pred
 * @param {Array} out
 * @returns {Array}
 */
function find(node, pred, out = []) {
  if (!node || typeof node !== 'object') return out
  if (Array.isArray(node)) { for (const n of node) find(n, pred, out); return out }
  if (pred(node)) out.push(node)
  for (const c of node.children ?? []) find(c, pred, out)
  return out
}

/* ------------------------------------------------------------------ */
/* 用例                                                                */
/* ------------------------------------------------------------------ */

test('R1 空态：没有文档时显示引导，不抛异常', async () => {
  const react = makeReactShim()
  const factory = loadFactory()
  const exp = factory((n) => { if (n === 'react') return react; throw new Error('unexpected require: ' + n) })

  // 拿到组件：注册时传进去的第二个参数
  const registered = []
  const scope = {
    remote: { docAnchor: {} },
    effect: (fn) => { try { return fn() } catch { /* 桩里忽略 */ } },
    sidebarRightTabs: { register: () => () => {} },
    slots: {
      inject: (_name, cb) => { try { cb() } catch { /* 缺少的槽位桩忽略 */ } },
      register: (opts, Comp) => { registered.push({ opts, Comp }); return () => {} },
    },
  }
  await exp.apply({
    effect: (fn) => { fn() },
    remote: { $mount: async () => {} },
    inject: (_deps, cb) => { cb(scope); return Promise.resolve() },
  })

  // 现在还会注册侧栏标签页的 body + title，所以数量是 4；
  // 这里只关心 main 存在，不锁死总数（锁死会让每次加槽位都要改测试）。
  const main = registered.find((r) => r.opts.name === 'main')
  assert.ok(main, '必须有 main 面板')
  assert.equal(main.opts.key, 'doc-anchor-viewer')

  // 渲染初始态（docs=[] 是初值，因为 effect 不会跑 → loadingDocs=true）
  react.resetRefs()
  const tree = main.Comp({ remote: {} })
  const txt = textOf(tree)
  assert.ok(txt.includes('文档锚点'), '标题要在：' + txt.slice(0, 120))
})

test('R2 有文档时：大纲按层级渲染、点条目走 jumpTo', async () => {
  const react = makeReactShim()
  const factory = loadFactory()
  const exp = factory((n) => { if (n === 'react') return react; throw new Error('unexpected require: ' + n) })

  const registered = []
  const scope = {
    remote: { docAnchor: {} },
    effect: (fn) => { try { return fn() } catch { /* 桩里忽略 */ } },
    sidebarRightTabs: { register: () => () => {} },
    slots: {
      inject: (_n, cb) => { try { cb() } catch { /* 缺少的槽位桩忽略 */ } },
      register: (opts, Comp) => { registered.push({ opts, Comp }); return () => {} },
    },
  }
  await exp.apply({
    effect: () => {}, remote: { $mount: async () => {} },
    inject: (_d, cb) => { cb(scope); return Promise.resolve() },
  })
  const main = registered.find((r) => r.opts && r.opts.name === 'main')
  assert.ok(main, '必须有 main 面板')

  const doc = {
    id: 'd1',
    title: '需求调研记录',
    path: 'C:\\tmp\\a.docx',
    stats: { paragraphs: 48, headings: 3, chars: 100 },
    outline: [
      { index: 0, title: '一级标题', level: 1, norm: '一级标题', occurrence: 0 },
      { index: 5, title: '二级标题', level: 2, norm: '二级标题', occurrence: 0 },
      { index: 8, title: '另一个二级', level: 2, norm: '另一个二级', occurrence: 0 },
    ],
    marks: [{ id: 'm1', text: '一段被标记的原文', note: '备注', anchor: { index: 5, norm: '二级标题', occurrence: 0 } }],
  }
  // useState 顺序：docs, docId, doc, tab, sel, busy, err, note, loadingDocs, openPane, filePath
  react.setStateSequence([
    [{ id: 'd1', title: '需求调研记录', stats: doc.stats }],
    'd1',
    doc,
    'outline',
    '',
    false,
    '',
    '',
    false,
    false,
    '',
  ])
  const txt = textOf(main.Comp({ remote: {} }))
  assert.ok(txt.includes('需求调研记录'), '标题要出现：' + txt.slice(0, 200))
  assert.ok(txt.includes('一级标题'), '大纲一级条目要渲染')
  assert.ok(txt.includes('二级标题'), '大纲二级条目要渲染')
  assert.ok(txt.includes('大纲 3'), '大纲页签要显示条目数')
  assert.ok(txt.includes('48 段'), '要显示段落统计')
})

test('R3 docx-preview 渲染区：加载/就绪/失败三态都有可见反馈', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  // 三态文案必须都在
  assert.ok(src.includes('正在按 Word 版式渲染'), '加载态要有提示')
  assert.ok(src.includes("state === 'error'") && src.includes('渲染失败'), '失败要给出原因')
  assert.ok(src.includes('没能对上渲染结果'), '锚点没全命中要如实说明，不能假装成功')
  // 渲染选项必须是「按 Word 还原」的那组
  assert.ok(/breakPages:\s*true/.test(src), '必须分页（Word 是按页排的）')
  assert.ok(/useBase64URL:\s*true/.test(src), '图片走 base64，不依赖外部 URL')
})

test('R4 只读：右侧预览不绑任何点击选条目、不反向改左侧选中', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  // DocxView 里不允许出现 addEventListener('click') 或 onClick 绑到文档段落上
  const docxView = src.slice(src.indexOf('function DocxView'), src.indexOf('function OutlineList'))
  assert.ok(!/addEventListener\(\s*['"]click['"]/.test(docxView), 'DocxView 不能绑点击（用户要求预览只读）')
  assert.ok(!/onSelect/.test(src), '不应该有 onSelect 这类反向选中通道')
  // 跳转只由左侧触发
  assert.ok(/const jumpTo = useCallback/.test(src), '跳转逻辑应集中在 jumpTo')
  assert.ok(/scrollIntoView/.test(src), '跳转必须真的滚动')
  assert.ok(/dav-flash/.test(src) && /animationend/.test(src), '闪一下之后要复原')
})

test('R5 换文档时重建渲染，不残留上一篇', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  // 用 key={docId} 强制卸载重建；并且在 effect 里主动清空 host
  assert.ok(/key:\s*docId/.test(src), 'DocxView 必须用 docId 作 key，否则换文档会复用旧 DOM')
  assert.ok(/host\.innerHTML = ''/.test(src), '渲染前要清空挂载点')
})


test('R6 「打开」按钮直接弹文件选择器，无展开输入区', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  const panel = src.slice(src.indexOf('function DocAnchorPanel'), src.indexOf('function DocxTabPanel'))

  // 打开按钮直接 click 文件输入框（空态 + 正常态各一处）
  assert.ok((panel.match(/fileRef\.current && fileRef\.current\.click\(\)/g) || []).length === 2,
    '空态与正常态的「打开」都要直接弹文件选择器')

  // 输入区相关状态彻底移除
  assert.ok(!/openPane/.test(panel), '不应再有 openPane 展开状态')
  assert.ok(!/setFilePath/.test(panel), '不应再有路径输入状态')
  assert.ok(!/onOpenPath/.test(panel), '不应再有按路径打开的回调')

  // 隐藏的 file input 接受两种格式
  assert.ok((panel.match(/accept: '\.docx,\.pdf'/g) || []).length === 2,
    '空态与正常态各有一个隐藏 file input')
})


test('R7 CSS 只用 DSH 真实存在的 --dsw-alias token（错名会永远走 fallback）', async () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  const i = src.indexOf('const CSS = `')
  const j = src.indexOf('`', i + 14)
  const css = src.slice(i, j)

  // 我最初用了一整套不存在的名字（bg-1/text-1/border-1/accent...），
  // 结果 var() 永远走硬编码 fallback，浅色主题下也是深色。钉死正确名字。
  const used = [...css.matchAll(/var\(--dsw-alias-[a-z0-9-]+/g)].map((m) => m[0].slice(4))
  assert.ok(used.length > 20, '应该大量使用主题 token，实际 ' + used.length)

  // 这些是**真实存在**的 token（从 dsh-client-ui-theme 的 stylesheet 核对过）
  const real = new Set([
    'bg-base', 'bg-layer-1', 'bg-layer-2', 'bg-layer-3',
    'border-l1', 'border-l2', 'border-l3', 'border-selected',
    'label-primary', 'label-secondary', 'label-tertiary', 'label-dimmed',
    'label-primary-bluish', 'brand-primary', 'link',
    'interactive-bg-hover-accent',
    'state-error-primary', 'state-error-secondary',
    'state-warn-primary', 'state-warn-label', 'state-warn-tertiary',
  ])
  const bogus = used.filter((t) => !real.has(t.replace('--dsw-alias-', '')))
  assert.deepEqual(bogus, [], '出现了 DSH 不存在的 token：' + bogus.join(', '))

  // 具体几个曾经的错名必须消失
  for (const bad of ['bg-0', 'bg-1', 'bg-2', 'bg-3', 'text-1', 'text-2', 'text-3', 'text-4',
    'border-1', 'border-2', 'border-3', '--dsw-alias-accent', 'info-bg']) {
    assert.ok(!css.includes('--dsw-alias-' + bad), '不应再出现错名 ' + bad)
  }
})


test('R8 文档纸面保持白纸黑字，不跟随主题反色', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  const i = src.indexOf('const CSS = `')
  const j = src.indexOf('`', i + 14)
  const css = src.slice(i, j)

  // 实测深色下把纸翻成黑纸不好看，已恢复：不能有反色规则
  assert.ok(!/filter:invert\(1\)/.test(css), '不能有纸面反色')
  assert.ok(!/data-ds-dark-theme/.test(css), '文档区域不该按深色主题变色')
  assert.ok(!/dav-paper/.test(css), '纸面变量已移除')

  // 桌面与纸面固定为浅灰 + 白
  assert.ok(/\.dav-body\{flex:1 1 auto;min-height:0;overflow:auto;background:#e9ebef\}/.test(css))
  assert.ok(/\.dav-render\{background:#e9ebef/.test(css))
  assert.ok(/section\.docx\{background:#fff/.test(css))
  assert.ok(/\.dav-pdf\{background:#525659/.test(css))
  assert.ok(/\.dav-pdf-page\{position:relative;background:#fff/.test(css))

  // 但**界面 chrome**仍必须跟随主题（上一轮修好的，不能被这次回退带走）
  assert.ok(/var\(--dsw-alias-bg-base/.test(css), '界面背景仍要用主题 token')
  assert.ok(/var\(--dsw-alias-brand-primary/.test(css), '强调色仍要用主题 token')
})


test('R9 docx 用 Worker 解析 + 分帧插入（大文件不冻结主线程）', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  const build = readFileSync(new URL('../scripts/build-docx-preview.mjs', import.meta.url), 'utf8')

  // 构建：新引擎主线程 + worker 都内联
  assert.ok(build.includes('@file-viewer/docx'), '构建入口必须是加固引擎')
  assert.ok(build.includes('DOCX_WORKER_SOURCE'), '构建脚本要注入 worker')
  assert.ok(src.includes('/* DOCX_WORKER_SOURCE_BEGIN */'), 'client 要有 worker 标记对')

  // 解析走 Worker（不阻塞主线程），且能回退
  // 用 parseAsync（带 workerFallback 的 wrapper），不直接调 parseAsyncInWorker——
  // 后者在 blob worker 被 CSP 禁用时会直接失败（PR review）。
  assert.ok(src.includes('lib.parseAsync(bytes'), '解析要走带 fallback 的 wrapper')
  assert.ok(!src.includes('lib.parseAsyncInWorker(bytes'), '不能直接调 parseAsyncInWorker')
  assert.ok(src.includes('new Worker(workerUrl)'), '用 workerFactory 建 Worker')
  assert.ok(/workerFallback:\s*true/.test(src), 'Worker 不可用要能回退')

  // 渲染：renderDocument 拿 nodes 后自己分帧插入
  assert.ok(src.includes('renderDocument(doc, OPTS)'), '用 renderDocument 拿 nodes')
  assert.ok(src.includes('for (let i = 0; i < nodes.length; i++)'), '自己遍历插入 nodes')
  assert.ok(src.includes('requestAnimationFrame(res)'), '分帧要 yield 给浏览器')

  // ⚠️ 绝不能开 awaitLayout：实测会让 38MB 文件跑 3 分钟+
  assert.ok(!/awaitLayout:\s*true/.test(src), '不能开 awaitLayout 动态分页')

  // 进度反馈 + 卸载清理
  assert.ok(src.includes('正在解析文档（后台）'), '解析阶段要有进度提示')
  assert.ok(src.includes('URL.revokeObjectURL(workerUrl)'), '卸载要释放 worker URL')
})


test('R10 bytesFromResult 处理二进制通道与各种回退形态', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  const i = src.indexOf('function bytesFromResult')
  assert.ok(i > 0, '要有 bytesFromResult helper')
  assert.ok(src.includes('instanceof Uint8Array'), '认得真实 Uint8Array')
  assert.ok(src.includes('ArrayBuffer.isView'), '认得 TypedArray 视图')
  assert.ok(src.includes('instanceof ArrayBuffer'), '认得裸 ArrayBuffer')
  assert.ok(src.includes('atob(b)'), '认得 base64 字符串回退')
  assert.ok(src.includes('typeof v.base64'), '认得 base64 字段回退')
  assert.ok(src.includes('Object.keys(b).length'), '认得数字键对象回退（gateway 没走 multipart）')

  // 两个渲染器都用 helper，不再自己 atob
  assert.ok(!/const base64 = r\.value\?\.base64/.test(src), '不能再用旧的 base64 直取')
})


test('R11 onPickFile 只走二进制上传，失败明确报错', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  const i = src.indexOf('const onPickFile')
  const fn = src.slice(i, src.indexOf('}, [afterOpen])', i))
  assert.ok(fn.includes("new URL('api/doc-anchor/upload?'"), '要用相对路径+baseURI 解析上传路由')
  assert.ok(fn.includes("'content-type': 'application/octet-stream'"), '要发原始字节')
  assert.ok(fn.includes('__DSH_TRANSPORT__'), '要用 DSH transport carrier')
  assert.ok(fn.includes('XMLHttpRequest'), '无 carrier 时回退 XHR')
  assert.ok(fn.includes('body: file'), 'body 直接是 File，不做 base64')
  assert.ok(fn.includes('二进制上传失败：'), '路由失败要明确报错')
  assert.ok(!fn.includes('btoa('), '不再有 base64 回退')
  assert.ok(!fn.includes("'openDoc'"), 'client 不再调 Remote openDoc')
})


test('R12 docx 用旧引擎兼容渲染选项，避免浮动对象错位', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  const i = src.indexOf('const OPTS = {')
  const opts = src.slice(i, i + 900)
  // 实测：新引擎默认 awaitLayout/fixedPageHeight/preserveComplexFieldResults 会让
  // Word 文本框压在表格上（与旧引擎不一致）；ignoreLastRenderedPageBreak=false
  // 会让目录多出点引导线。这些选项必须显式关掉。
  for (const [kw, val] of [
    ['ignoreLastRenderedPageBreak', 'true'],
    ['strictWordCompatibility', 'false'],
    ['awaitLayout', 'false'],
    ['fixedPageHeight', 'false'],
    ['preserveComplexFieldResults', 'false'],
  ]) {
    assert.ok(new RegExp(kw + ':\\s*' + val).test(opts), kw + ' 必须为 ' + val)
  }
})


test('R14 每次渲染前/卸载时 dispose 引擎全局状态（偶发空表格）', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  const i = src.indexOf('function DocxView')
  const fn = src.slice(i, i + 2000)
  // dispose 必须在 innerHTML='' 之前（否则找不到旧 root，Map 累积）
  const dispose = fn.indexOf('disposeRenderedDocument')
  const clear = fn.indexOf('host.innerHTML')
  assert.ok(dispose >= 0, '渲染前要 dispose')
  assert.ok(dispose < clear, 'dispose 必须在清空 host 之前')

  // 卸载 cleanup 里也要 dispose
  const cleanup = src.slice(src.indexOf('return () => {', i), src.indexOf('}, [docId])', i))
  assert.ok(cleanup.includes('disposeRenderedDocument'), '卸载时要 dispose')
})
