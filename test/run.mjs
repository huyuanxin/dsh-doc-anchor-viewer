/**
 * 文档锚点视图 · 测试
 *
 * 覆盖四层：
 *   P：解析（标题层级、样式继承、同文计数、域代码/删除文本不计入）
 *   A：锚点（Host 算出的锚点 ↔ 客户端匹配规则，杜绝 includes 误匹配）
 *   H：Host 服务（登记、大纲、按锚点读原文、标记增删、路径安全）
 *   C：契约（REMOTE_METHODS 与 client descriptors 逐位一致、客户端可解析）
 *
 * 不依赖真实招标文件：样本由 test/fixtures.mjs 现场造，测的是结构行为本身。
 */

import { test } from 'node:test'
import assert from 'node:assert/strict'
import { mkdtempSync, writeFileSync, rmSync, existsSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { readFileSync } from 'node:fs'

import { makeDocx, stylesXml, para } from './fixtures.mjs'
import { parseParagraphs, parseStyles, buildOutline, occurrenceMap, headingLevel, normText } from '../lib/docparse.js'
import { readZipBuffer } from '../lib/ooxml.js'
import { DocAnchorViewer, REMOTE_METHODS, apply, buildDocTools, mergeWrappedLines, splitTextIntoSentences, splitIntoSentences } from '../lib/index.js'

/* ------------------------------------------------------------------ */
/* 公共：临时数据目录                                                  */
/* ------------------------------------------------------------------ */

/**
 * 每个用例一个独立数据目录（环境变量覆盖，避免污染真实数据）。
 * @param {Function} fn
 */
async function withTemp(fn) {
  const dir = mkdtempSync(join(tmpdir(), 'dav-test-'))
  const prev = process.env.DOC_ANCHOR_VIEWER_DIR
  process.env.DOC_ANCHOR_VIEWER_DIR = dir
  try {
    await fn(dir)
  } finally {
    if (prev === undefined) delete process.env.DOC_ANCHOR_VIEWER_DIR
    else process.env.DOC_ANCHOR_VIEWER_DIR = prev
    rmSync(dir, { recursive: true, force: true })
  }
}

/** 造一个服务实例（不需要 Cordis：构造器只用到 ctx 存引用）。 */
function makeService() {
  return new DocAnchorViewer({}, { dataDir: '', maxDocxMb: 30 })
}

/** 把 docx 写到临时目录并返回路径。 */
function writeDocx(dir, name, buf) {
  const p = join(dir, name)
  writeFileSync(p, buf)
  return p
}

/* ------------------------------------------------------------------ */
/* P：解析                                                             */
/* ------------------------------------------------------------------ */

test('P1 解析标题层级：outlineLvl 与样式名两条判据都要认', () => {
  const styles = parseStyles(stylesXml([
    { id: 'Heading1', name: 'heading 1', outlineLvl: 0 },
    { id: 'Heading2', name: 'heading 2', outlineLvl: 1 },
    { id: 'MyTitle', name: '标题 3' },
    { id: 'Body', name: 'Normal' },
  ]))
  assert.equal(styles.get('Heading1').outlineLvl, 0)
  assert.equal(styles.get('Heading2').outlineLvl, 1)

  assert.deepEqual(headingLevel({ outlineLvl: 0, name: 'heading 1', styleId: 'Heading1' }), { heading: true, level: 1 })
  assert.deepEqual(headingLevel({ outlineLvl: 2, name: '', styleId: '' }), { heading: true, level: 3 })
  // 只有名字（中文 Word 常见）
  assert.deepEqual(headingLevel({ outlineLvl: null, name: '标题 3', styleId: 'MyTitle' }), { heading: true, level: 3 })
  // 正文：两条都不成立 → 不猜
  assert.deepEqual(headingLevel({ outlineLvl: null, name: 'Normal', styleId: 'Body' }), { heading: false, level: 0 })
})

test('P2 样式继承：outlineLvl 写在 basedOn 的祖先上也要认出来', () => {
  const styles = parseStyles(stylesXml([
    { id: 'Base', name: 'base', outlineLvl: 1 },
    { id: 'Child', name: 'child', basedOn: 'Base' },
  ]))
  const xml = '<w:document><w:body>'
    + para('继承出来的二级标题', 'Child')
    + para('正文一段', 'Child2')
    + '</w:body></w:document>'
  const ps = parseParagraphs(xml, styles)
  assert.equal(ps.length, 2)
  assert.equal(ps[0].heading, true)
  assert.equal(ps[0].level, 2, 'basedOn 的 outlineLvl=1 → 2 级')
  assert.equal(ps[1].heading, false, '没定义样式的段落不猜成标题')
})

test('P3 文本收集：域代码与修订删除不计入，正文正常解码', () => {
  const xml = '<w:document><w:body>'
    + '<w:p><w:r><w:t>第</w:t></w:r>'
    + '<w:r><w:instrText>PAGEREF _Toc1</w:instrText></w:r>'
    + '<w:r><w:t>一</w:t></w:r></w:p>'
    + '<w:p><w:r><w:delText>被删掉的旧文字</w:delText></w:r><w:r><w:t>保留的</w:t></w:r></w:p>'
    + '<w:p><w:r><w:t>A&amp;B &lt;C&gt;</w:t></w:r></w:p>'
    + '</w:body></w:document>'
  const ps = parseParagraphs(xml, new Map())
  assert.equal(ps.length, 3)
  assert.equal(ps[0].text, '第一', '域代码不进正文')
  assert.equal(ps[1].text, '保留的', '删除修订不进正文')
  assert.equal(ps[2].text, 'A&B <C>', 'XML 实体正确解码')
})

test('P4 同文计数：occurrence 按全文统计（不是只在大纲里数）', () => {
  const styles = parseStyles(stylesXml([
    { id: 'H1', name: 'heading 1', outlineLvl: 0 },
  ]))
  const xml = '<w:document><w:body>'
    + para('1.1', 'H1')        // 标题，第 0 次
    + para('正文', '')
    + para('1.1', '')          // 正文，第 1 次
    + para('1.1', 'H1')        // 又是标题，第 2 次
    + '</w:body></w:document>'
  const ps = parseParagraphs(xml, styles)
  const occ = occurrenceMap(ps)
  assert.equal(occ.get(0), 0)
  assert.equal(occ.get(2), 1)
  assert.equal(occ.get(3), 2)

  const outline = buildOutline(ps)
  assert.equal(outline.length, 2)
  // 关键：两个标题各自的 occurrence 必须是 0 和 2（跨全文），
  // 若只在大纲里数就会是 0 和 1，第二处会锚错。
  assert.equal(outline[0].occurrence, 0)
  assert.equal(outline[1].occurrence, 2)
})

test('P5 归一化：空白差异不影响匹配键', () => {
  assert.equal(normText('格 式  要求\n'), '格式要求')
  assert.equal(normText('\u3000金额'), '金额')
  const xml = '<w:document><w:body>'
    + '<w:p><w:r><w:t>格 式 要 求</w:t></w:r></w:p>'
    + '<w:p><w:r><w:t>格式要求</w:t></w:r></w:p>'
    + '</w:body></w:document>'
  const ps = parseParagraphs(xml, new Map())
  assert.equal(ps[0].norm, ps[1].norm, '两段的归一化键相同 → 靠 occurrence 区分')
})

/* ------------------------------------------------------------------ */
/* A：锚点匹配规则                                                     */
/* ------------------------------------------------------------------ */

test('A1 锚点匹配只用精确相等：短表头不会被长段「包含」而误锚', async () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  // 取出 stampAnchors 函数体（到下一个顶层 function 之前）
  const start = src.indexOf('function stampAnchors')
  assert.ok(start > 0, 'client.js 里应该有 stampAnchors')
  const end = src.indexOf('\n    function ', start + 10)
  const body = src.slice(start, end > 0 ? end : start + 4000)
  assert.ok(/normAnchor\(p\.textContent\)/.test(body), '必须按段落的归一化全文取键')
  assert.ok(!/\.includes\(/.test(body), 'stampAnchors 里不允许出现 includes（会误匹配短文本）')
})

test('A2 锚点键的归一化实现与 Host 完全一致（含 NFKC 折叠）', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  const body = src.slice(src.indexOf('function normAnchor(s)'), src.indexOf('function normAnchor(s)') + 300)
  assert.ok(body.includes("normalize('NFKC')"), '客户端 normAnchor 必须做 NFKC 折叠')
  assert.ok(body.includes('.replace(/\\s+/g, \'\').trim()'), '且去空白')
  // Host normText 同样 NFKC
  assert.equal(normText(' a b\tc\n'), 'abc')
  assert.equal(normText('⾃⼈⼒'), '自人力', 'CJK 兼容异体字折叠为常用字')
})

/* ------------------------------------------------------------------ */
/* H：Host 服务                                                        */
/* ------------------------------------------------------------------ */

test('H1 登记 + 大纲 + 按锚点读原文', async () => {
  await withTemp(async (dir) => {
    const buf = makeDocx([
      para('第一章 总则', 'H1'),
      para('本章说明适用范围。'),
      para('1.1 适用范围', 'H2'),
      para('适用于所有投标人。'),
      para('1.1 适用范围', 'H2'),
      para('重复标题下的第二处正文。'),
    ], stylesXml([
      { id: 'H1', name: 'heading 1', outlineLvl: 0 },
      { id: 'H2', name: 'heading 2', outlineLvl: 1 },
    ]))
    const p = writeDocx(dir, 'a.docx', buf)

    const svc = makeService()
    const r = await svc.openDoc({ filePath: p })
    assert.equal(r.ok, true, JSON.stringify(r))
    assert.equal(r.doc.stats.paragraphs, 6)
    assert.equal(r.doc.stats.headings, 3)

    const o = await svc.getOutline({ docId: r.doc.id })
    assert.equal(o.ok, true)
    assert.deepEqual(o.outline.map((x) => x.title), ['第一章 总则', '1.1 适用范围', '1.1 适用范围'])
    // 同名标题的第二处 occurrence 必须是 1（全文第 1 次出现之后）
    assert.equal(o.outline[1].occurrence, 0)
    assert.equal(o.outline[2].occurrence, 1)

    // 按 index 读
    const s1 = await svc.readSection({ docId: r.doc.id, index: 3, before: 1, after: 1 })
    assert.equal(s1.ok, true)
    assert.equal(s1.anchorIndex, 3)
    assert.deepEqual(s1.paragraphs.map((x) => x.text), ['1.1 适用范围', '适用于所有投标人。', '1.1 适用范围'])

    // 按 query 读（默认落到第一个同文处）
    const s2 = await svc.readSection({ docId: r.doc.id, query: '不存在的锚点文字' })
    assert.equal(s2.ok, false)
    assert.equal(s2.error.code, 'doc/anchor-not-found')
  })
})

test('H2 标记：加、列、删；锚点缺失时由 Host 用精确匹配补齐', async () => {
  await withTemp(async (dir) => {
    const buf = makeDocx([
      para('联系人', ''),
      para('联系人信息表如下：姓名、电话、地址、邮编、传真。'),
    ])
    const p = writeDocx(dir, 'b.docx', buf)
    const svc = makeService()
    const r = await svc.openDoc({ filePath: p })
    assert.equal(r.ok, true)

    // 只给文字、不给锚点 → Host 按全文精确匹配（不是 includes）
    const m = await svc.addMark({ docId: r.doc.id, text: '联系人', note: '看这里' })
    assert.equal(m.ok, true)
    assert.equal(m.mark.anchor.index, 0, '应该锚到第 0 段那个**恰好等于**「联系人」的段落')
    assert.equal(m.mark.anchor.norm, '联系人')

    const l = await svc.listMarks({ docId: r.doc.id })
    assert.equal(l.marks.length, 1)

    const rm = await svc.removeMark({ docId: r.doc.id, markId: m.mark.id })
    assert.equal(rm.ok, true)
    const l2 = await svc.listMarks({ docId: r.doc.id })
    assert.equal(l2.marks.length, 0)

    // 再删一次：明确报「不存在」，不静默成功
    const rm2 = await svc.removeMark({ docId: r.doc.id, markId: m.mark.id })
    assert.equal(rm2.ok, false)
    assert.equal(rm2.error.code, 'doc/mark-not-found')
  })
})

test('H2b 未打锚点的重复段落：index:null 不能当成第 0 段，按 occurrence 落到正确段落', async () => {
  await withTemp(async (dir) => {
    // 三段里第 0 段与第 2 段同文——选中第 2 段时客户端可能只给 norm+occurrence
    const buf = makeDocx([
      para('重复的标题', ''),
      para('中间正文，内容不同。', ''),
      para('重复的标题', ''),
    ])
    const p = writeDocx(dir, 'dup.docx', buf)
    const svc = makeService()
    const r = await svc.openDoc({ filePath: p })
    assert.equal(r.ok, true)

    // null index + occurrence=1 → 必须锚到第 2 段（index 2），不是第 0 段
    const m = await svc.addMark({
      docId: r.doc.id, text: '重复的标题',
      anchor: { index: null, norm: '重复的标题', occurrence: 1 },
    })
    assert.equal(m.ok, true)
    assert.equal(m.mark.anchor.index, 2, 'occurrence=1 应命中第二处「重复的标题」')
    assert.equal(m.mark.anchor.occurrence, 1)
  })
})

test('H3 同一份文件重复登记保留标记；改过之后是新记录', async () => {
  await withTemp(async (dir) => {
    const p = join(dir, 'c.docx')
    writeFileSync(p, makeDocx([para('标题', 'H1')], stylesXml([{ id: 'H1', name: 'heading 1', outlineLvl: 0 }])))
    const svc = makeService()
    const a = await svc.openDoc({ filePath: p })
    await svc.addMark({ docId: a.doc.id, text: '标题' })
    const b = await svc.openDoc({ filePath: p })
    assert.equal(b.doc.id, a.doc.id, '同一路径同一 mtime → 同一条记录')
    assert.equal(b.doc.markCount, 1, '重复登记不能把用户标记冲掉')

    // 改内容（mtime 变）→ 新记录，旧标记不会错挂到新内容上
    await new Promise((r) => setTimeout(r, 20))
    writeFileSync(p, makeDocx([para('标题改了', 'H1')], stylesXml([{ id: 'H1', name: 'heading 1', outlineLvl: 0 }])))
    const c = await svc.openDoc({ filePath: p })
    assert.notEqual(c.doc.id, b.doc.id, '内容变了应该是新记录')
    assert.equal(c.doc.markCount, 0)
  })
})

test('H4 base64 上传：来源无路径也能登记，且重复上传命中同一条', async () => {
  await withTemp(async () => {
    const buf = makeDocx([para('上传的文档', 'H1')], stylesXml([{ id: 'H1', name: 'heading 1', outlineLvl: 0 }]))
    const svc = makeService()
    const a = await svc.openDoc({ base64: buf.toString('base64'), fileName: 'upload.docx' })
    assert.equal(a.ok, true, JSON.stringify(a))
    assert.equal(a.doc.stats.paragraphs, 1)
    const b = await svc.openDoc({ base64: buf.toString('base64'), fileName: 'upload.docx' })
    assert.equal(b.doc.id, a.doc.id, '同样的内容 + 同样的文件名 → 同一条记录')
  })
})

test('H5 错误路径：文件不存在 / 不是 docx / 空 base64 都给出可读原因', async () => {
  await withTemp(async (dir) => {
    const svc = makeService()
    const a = await svc.openDoc({ filePath: join(dir, 'nope.docx') })
    assert.equal(a.ok, false)
    assert.equal(a.error.code, 'doc/file-not-found')

    const txt = writeDocx(dir, 'x.txt', Buffer.from('hello'))
    const b = await svc.openDoc({ filePath: txt })
    assert.equal(b.ok, false)
    assert.equal(b.error.code, 'doc/unsupported-format')

    const bad = writeDocx(dir, 'bad.docx', Buffer.from('not a zip'))
    const c = await svc.openDoc({ filePath: bad })
    assert.equal(c.ok, false)
    assert.ok(c.error.code === 'doc/not-a-docx' || c.error.code === 'doc/parse-failed')

    const d = await svc.openDoc({})
    assert.equal(d.ok, false)
    assert.equal(d.error.code, 'doc/invalid-input')
  })
})

test('H6 docId 路径穿越被拒绝', async () => {
  await withTemp(async () => {
    const svc = makeService()
    const r = await svc.getDoc({ docId: '../../etc/passwd' })
    assert.equal(r.ok, false, '非法 docId 不能读到库外文件')
    assert.equal(r.error.code, 'doc/invalid-input')
  })
})

test('H7 删文档只删登记，不删源文件', async () => {
  await withTemp(async (dir) => {
    const p = writeDocx(dir, 'd.docx', makeDocx([para('内容')]))
    const svc = makeService()
    const a = await svc.openDoc({ filePath: p })
    const rm = await svc.removeDoc({ docId: a.doc.id })
    assert.equal(rm.ok, true)
    assert.equal(existsSync(p), true, '源文件必须还在')
    const list = await svc.listDocs()
    assert.equal(list.docs.length, 0)
  })
})

/* ------------------------------------------------------------------ */
/* C：契约                                                             */
/* ------------------------------------------------------------------ */

test('C1 REMOTE_METHODS 与 client descriptors 逐位一致', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  const block = src.slice(src.indexOf('descriptors: ['), src.indexOf('],', src.indexOf('descriptors: [')))
  const names = [...block.matchAll(/desc\('([A-Za-z0-9_]+)'/g)].map((m) => m[1])
  assert.deepEqual(names, REMOTE_METHODS, '两边方法名与顺序必须完全一致（错一位全挂）')
})

test('C1b typertRemote 绑定齐全：缺它 = 整个命名空间 HTTP 404', () => {
  // 这条守的是一个**极难从现象反推**的契约：
  //   Gateway 先读 service 实例上的 typertRemote（service/serviceKey/namespace），
  //   再读 prototype 上的方法列表。只写后者的话，命名空间根本不进路由表，
  //   客户端收到的不是「方法不存在」而是整条路由 404——第一反应会去
  //   怀疑插件没装、宿主没重载，而真正的修法只是补一个对象。
  // 方法列表是 apply() 写上去的（构造函数只负责实例上的绑定），
  // 所以这里要走真实的 apply 路径，而不是裸 new。
  let svc = null
  apply(
    { provide: () => {}, set: (k, v) => { if (k === 'docAnchorViewer') svc = v }, inject: () => {}, effect: () => {} },
    {},
  )
  assert.ok(svc, 'apply 必须把服务挂到 ctx 上')
  const b = svc.typertRemote
  assert.ok(b, '服务实例上必须有 typertRemote（Gateway 的服务发现入口）')
  assert.equal(b.service, svc, 'binding.service 必须指向实例本身')
  assert.equal(b.serviceKey, 'docAnchorViewer', 'binding.serviceKey 必须是 Cordis 服务键')
  assert.equal(b.namespace, 'docAnchor', 'binding.namespace 必须与客户端 descriptors 的 namespace 一致')

  const KEY = '@deepseek-ai/dsh-typert-protocol/remote-methods'
  const markers = Object.getPrototypeOf(svc)[KEY]
  assert.ok(markers, 'prototype 上必须有方法列表')
  assert.deepEqual(markers.methods.map((m) => m.method), REMOTE_METHODS, '方法列表要与 REMOTE_METHODS 一致')
})

test('C2 带参方法的 wire 名必须是 request（等于 Host 形参名）', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  const block = src.slice(src.indexOf('descriptors: ['), src.indexOf('],', src.indexOf('descriptors: [')))
  for (const m of block.matchAll(/desc\('([A-Za-z0-9_]+)'(?:,\s*'([^']*)')?\)/g)) {
    const [, name, wire] = m
    const host = DocAnchorViewer.prototype[name]
    if (typeof host === 'function' && host.length > 0) {
      assert.equal(wire, 'request', `${name} 在 Host 上是带参方法，wire 必须是 request`)
    } else {
      assert.equal(wire, undefined, `${name} 在 Host 上无参，descriptor 也不能带 wire`)
    }
  }
})

test('C3 客户端模块能被解析且注册了 main / sidebar.panellist', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  assert.ok(src.includes("id: 'dsh-doc-anchor-viewer'"), '模块 id 必须是包名')
  assert.ok(src.includes("name: 'main'"), '必须注册 main 面板')
  assert.ok(src.includes("id: PANEL_ID"), '必须注册侧栏入口')
  assert.ok(src.includes('DOCX_PREVIEW_IIFE_BEGIN') && src.includes('DOCX_PREVIEW_IIFE_END'), 'docx-preview 标记对必须还在')
  assert.ok(src.length > 200_000, '内联的 docx-preview 应该在（约 170KB）')
})

test('C4 package.json 的 files 覆盖全部运行时文件', () => {
  const pkg = JSON.parse(readFileSync(new URL('../package.json', import.meta.url), 'utf8'))
  const files = pkg.files.join(' ')
  assert.ok(files.includes('lib/*.js'), 'lib 必须被打包')
  assert.ok(files.includes('cordis.patch.yml'))
  assert.ok(files.includes('locale/*.json'))
  assert.ok(pkg.exports['./client'], '必须导出 client 半边')
  assert.ok(pkg.dsh.client, '必须声明 dsh.client')
  assert.ok(pkg.dsh.bundle.patch, '必须声明 bundle patch')
})

/* ------------------------------------------------------------------ */
/* 跨行断句：阅读层合并 + 锚定层跨段引用                                */
/* ------------------------------------------------------------------ */

test('W1 mergeWrappedLines 把物理行拼回完整句，保留首行锚点', () => {
  const lines = [
    { index: 217, text: '粒度定了，能力上限也就定了。所以选型不' },
    { index: 218, text: '是挑最强的那个，而是先回答两个问题' },
    { index: 219, text: '下面三层是递进的' },
    { index: 220, text: '第一层是系统认知' },
  ]
  const merged = mergeWrappedLines(lines)
  // 217 末尾"不"是未完成行 → 与 218 合并；218 末尾"题"未完成 → 又与 219 合并？
  // 注意:"问题"结尾不是标点,按规则会继续接;这是保守策略(宁可多连,不丢字)
  assert.equal(merged[0].index, 217, '锚点=首行')
  assert.ok(merged[0].text.includes('所以选型不是挑最强的那个'), '否定词"不"被接回来了')
  assert.ok(merged[0].spans.includes(218), 'spans 记录覆盖的行')
})

test('W2 mergeWrappedLines 在句末标点处断开，不跨句乱连', () => {
  const merged = mergeWrappedLines([
    { index: 0, text: '第一句结束了。' },
    { index: 1, text: '第二句开始但没完' },
    { index: 2, text: '续上第二句。' },
  ])
  assert.equal(merged.length, 2, '两句')
  assert.equal(merged[0].text, '第一句结束了。')
  assert.equal(merged[1].text, '第二句开始但没完续上第二句。')
})

test('W3 PDF 打标：跨物理行的完整句引用能锚定到首段（不再 @-1）', async () => {
  await withTemp(async () => {
    const svc = new DocAnchorViewer({}, {})
    // 直接造一篇 PDF 记录（内容是按行切的两段）
    await svc.store.saveDoc({
      schemaVersion: 1, id: 'dw1', kind: 'pdf', path: 'w.pdf', title: '断句测试',
      size: 10, mtimeMs: 0, openedAt: '', stats: { paragraphs: 2, headings: 0 },
      paragraphs: [
        { index: 0, text: '粒度定了，能力上限也就定了。所以选型不', norm: '粒度定了能力上限也就定了所以选型不', heading: false, level: 0 },
        { index: 1, text: '是挑最强的那个，而是先回答两个问题。', norm: '是挑最强的那个而是先回答两个问题', heading: false, level: 0 },
      ],
      outline: [], occurrence: {}, marks: [],
    })
    const m = await svc.addMark({
      docId: 'dw1', text: '所以选型不是挑最强的那个',
    })
    assert.equal(m.ok, true)
    assert.equal(m.mark.anchor.index, 0, '跨段匹配应锚到首段')
    assert.notEqual(m.mark.anchor.index, -1, '不能再 @-1')
  })
})

test('W4 getDigest/readSection 对 PDF 合并物理行，对 docx 不动', async () => {
  await withTemp(async () => {
    const svc = new DocAnchorViewer({}, {})
    await svc.store.saveDoc({
      schemaVersion: 1, id: 'dw2', kind: 'pdf', path: 'w2.pdf', title: '断句',
      size: 10, mtimeMs: 0, openedAt: '', stats: { paragraphs: 2, headings: 0 },
      paragraphs: [
        { index: 0, text: '所以选型不', norm: '所以选型不', heading: false, level: 0 },
        { index: 1, text: '是挑最强的那个。', norm: '是挑最强的那个', heading: false, level: 0 },
      ],
      outline: [], occurrence: {}, marks: [],
    })
    const d = await svc.getDigest({ docId: 'dw2', maxCharsPerSection: 2000 })
    assert.equal(d.wrapped, true, 'PDF 标记 wrapped')
    assert.ok(d.sections[0].text.includes('所以选型不是挑最强的那个'), 'digest 文本合并了跨行')
    const r = await svc.readSection({ docId: 'dw2', index: 0 })
    assert.equal(r.wrapped, true)
    assert.ok(r.paragraphs[0].text.includes('所以选型不是挑最强的那个'), 'readSection 也合并')
    assert.deepEqual(r.paragraphs[0].spans, [0, 1], 'spans 覆盖两行')
  })
})

/* ------------------------------------------------------------------ */
/* 按句阅读（read_sentences）                                           */
/* ------------------------------------------------------------------ */

test('W5 splitTextIntoSentences 正确断句，不误伤小数/省略号/引号', () => {
  const s = splitTextIntoSentences('版本是3.14版本。第一句话！第二句……结束。"他说完了。"再续。')
  assert.ok(s.includes('版本是3.14版本。'), '小数点不断句')
  assert.ok(s.includes('第一句话！'), '中文叹号断句')
  assert.ok(s.some((x) => x.includes('第二句……结束。')), '省略号不中途断句')
  assert.ok(s.some((x) => x.includes('他说完了。"')), '句末句号后直引号并入本句')
})

test('W6 splitIntoSentences 每句锚到起始物理行、spans 覆盖跨行', () => {
  const paras = [
    { index: 0, text: '所以选型不', page: 2 },
    { index: 1, text: '是挑最强的那个。第二句开始了。', page: 2 },
  ]
  const ss = splitIntoSentences(paras)
  assert.equal(ss.length, 2, '断成两句')
  assert.ok(ss[0].text.includes('所以选型不是挑最强的那个'), '第一句跨行合并且带"不"')
  assert.equal(ss[0].index, 0, '锚到首行')
  assert.deepEqual(ss[0].spans, [0, 1], 'spans 覆盖两行')
  assert.equal(ss[0].page, 2, '带页码')
  // 第二句从同一物理行(1)中间开始 → 锚到该行
  assert.equal(ss[1].text, '第二句开始了。')
  assert.equal(ss[1].index, 1)
})

test('W7 readSentences 分页 + leadIn + query 定位', async () => {
  await withTemp(async () => {
    const svc = new DocAnchorViewer({}, {})
    const paras = []
    for (let i = 0; i < 10; i++) paras.push({ index: i, text: `第${i}句话内容。`, norm: `第${i}句话内容`, heading: false, level: 0 })
    await svc.store.saveDoc({
      schemaVersion: 1, id: 'dw3', kind: 'docx', path: 'w3.docx', title: '按句读',
      size: 10, mtimeMs: 0, openedAt: '', stats: { paragraphs: 10, headings: 0 },
      paragraphs: paras, outline: [], occurrence: {}, marks: [],
    })
    const p1 = await svc.readSentences({ docId: 'dw3', start: 0, count: 3 })
    assert.equal(p1.total, 10)
    assert.equal(p1.sentences.length, 3)
    assert.equal(p1.sentences[0].text, '第0句话内容。')
    assert.equal(p1.leadIn, null, '首页无 leadIn')
    assert.equal(p1.hasMore, true)
    assert.equal(p1.nextStart, 3)

    const p2 = await svc.readSentences({ docId: 'dw3', start: p1.nextStart, count: 3 })
    assert.equal(p2.sentences[0].text, '第3句话内容。')
    assert.equal(p2.leadIn.text, '第2句话内容。', '翻页带上页末句作衔接')

    const pq = await svc.readSentences({ docId: 'dw3', query: '第7句' })
    assert.equal(pq.sentences[0].text, '第7句话内容。', 'query 定位到该句')

    const last = await svc.readSentences({ docId: 'dw3', start: 8, count: 10 })
    assert.equal(last.hasMore, false, '读到底')
    assert.equal(last.nextStart, undefined)
  })
})

test('W8 read_sentences 工具 action/schema/execute/render 齐全', () => {
  assert.ok(REMOTE_METHODS.includes('readSentences'), 'Remote 方法已暴露')
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  assert.ok(src.includes("desc('readSentences', 'request')"), 'client descriptor 对齐')
  const reg = []
  buildDocTools({ get: (k) => (k === 'tools' ? { register: (d) => { reg.push(d); return () => {} } } : undefined) }, new DocAnchorViewer({}, {}))
  const def = reg[0]
  assert.ok(def.parameters.properties.action.enum.includes('read_sentences'), '工具 action 含 read_sentences')
  assert.ok(def.parameters.properties.start, '有 start 参数')
  assert.ok(def.parameters.properties.count, '有 count 参数')
  const srcHost = readFileSync(new URL('../lib/index.js', import.meta.url), 'utf8')
  assert.ok(srcHost.includes("case 'read_sentences'"), 'execute 分发')
  assert.ok(srcHost.includes('Array.isArray(v.sentences)'), 'render 有句子分支')
})

test('W12 CJK 兼容异体字：AI 用常用字打标能锚到 PDF 里的异体字原文', async () => {
  await withTemp(async () => {
    const svc = new DocAnchorViewer({}, {})
    // PDF 原文用兼容区异体字：⾃(U+2F83) ⼈(U+2F08) ⼒(U+2F52) ⽽(U+2F7D)
    await svc.store.saveDoc({
      schemaVersion: 1, id: 'dw5', kind: 'pdf', path: 'w5.pdf', title: '异体字',
      size: 10, mtimeMs: 0, openedAt: '', stats: { paragraphs: 2, headings: 0 },
      paragraphs: [
        { index: 0, text: '差别也不在模型，⽽在各⾃把知识切成了什么粒度。', norm: '差别也不在模型,⽽在各⾃把知识切成了什么粒度', heading: false, level: 0 },
        { index: 1, text: '能⼒上限也就定了。', norm: '能⼒上限也就定了', heading: false, level: 0 },
      ],
      outline: [], occurrence: {}, marks: [],
    })
    // AI 用常用字（而/自/力），与原文的异体字（⽽/⾃/⼒）码位不同
    const m = await svc.addMark({ docId: 'dw5', text: '差别也不在模型，而在各自把知识切成了什么粒度' })
    assert.equal(m.ok, true)
    assert.equal(m.mark.anchor.index, 0, 'NFKC 折叠后精确命中，不再 @-1')
    // 搜索同样能用常用字命中
    const s = await svc.search({ docId: 'dw5', query: '各自把知识' })
    assert.equal(s.total, 1, 'NFKC 后搜索命中')
    assert.equal(s.hits[0].index, 0)
  })
})

test('W9 跨行标记：anchor 带 spans/spanTexts，跳转整片高亮', async () => {
  await withTemp(async () => {
    const svc = new DocAnchorViewer({}, {})
    await svc.store.saveDoc({
      schemaVersion: 1, id: 'dw4', kind: 'pdf', path: 'w4.pdf', title: '跨行标记',
      size: 10, mtimeMs: 0, openedAt: '', stats: { paragraphs: 3, headings: 0 },
      paragraphs: [
        { index: 0, text: '第一段开头内容', norm: '第一段开头内容', heading: false, level: 0 },
        { index: 1, text: '这是跨行的第一半', norm: '这是跨行的第一半', heading: false, level: 0 },
        { index: 2, text: '和跨行的第二半结束。', norm: '和跨行的第二半结束', heading: false, level: 0 },
      ],
      outline: [], occurrence: {}, marks: [],
    })
    // 引用跨两段 → Host 算出 spans
    const m = await svc.addMark({
      docId: 'dw4', text: '这是跨行的第一半和跨行的第二半结束',
    })
    assert.equal(m.ok, true)
    assert.equal(m.mark.anchor.index, 1, '锚到首段')
    assert.deepEqual(m.mark.anchor.spans, [1, 2], '覆盖两段')
    assert.deepEqual(m.mark.anchor.spanTexts, ['这是跨行的第一半', '和跨行的第二半结束。'], '带各段原文供 DOM 定位')

    // 显式给 spans（面板选区）优先采用
    const m2 = await svc.addMark({
      docId: 'dw4', text: '这是跨行的第一半和跨行的第二半结束',
      anchor: { index: 1, norm: '这是跨行的第一半和跨行的第二半结束', spans: [1, 2] },
    })
    assert.deepEqual(m2.mark.anchor.spans, [1, 2])

    // 选区精确矩形透传（"选中多少高亮多少"的来源）
    const m3 = await svc.addMark({
      docId: 'dw4', text: '这是跨行的第一半和跨行的第二半结束',
      anchor: { index: 1, norm: '这是跨行的第一半和跨行的第二半结束', hlRects: [{ l: 10, t: 20, w: 100, h: 14 }, { l: 10, t: 40, w: 80, h: 14 }] },
    })
    assert.equal(m3.mark.anchor.hlRects.length, 2, 'hlRects 被保留')
    assert.deepEqual(m3.mark.anchor.hlRects[0], { l: 10, t: 20, w: 100, h: 14 })
  })
})

test('W13 PDF 行内高亮区间 hlSegs：单段/跨段都算出字符起止', async () => {
  await withTemp(async () => {
    const svc = new DocAnchorViewer({}, {})
    await svc.store.saveDoc({
      schemaVersion: 1, id: 'dw6', kind: 'pdf', path: 'w6.pdf', title: '行内高亮',
      size: 10, mtimeMs: 0, openedAt: '', stats: { paragraphs: 3, headings: 0 },
      paragraphs: [
        { index: 0, text: '前缀文字知识切成了什么粒度后缀', norm: '前缀文字知识切成了什么粒度后缀', heading: false, level: 0, rect: { x: 10, y: 700, w: 200, h: 14 }, page: 1 },
        { index: 1, text: '另一段内容。', norm: '另一段内容', heading: false, level: 0, rect: { x: 10, y: 680, w: 100, h: 14 }, page: 1 },
        { index: 2, text: '结束。', norm: '结束', heading: false, level: 0, rect: { x: 10, y: 660, w: 50, h: 14 }, page: 1 },
      ],
      outline: [], occurrence: {}, marks: [],
    })
    // 单段内引用（非整段）
    const m = await svc.addMark({ docId: 'dw6', text: '知识切成了什么粒度' })
    assert.equal(m.ok, true)
    assert.equal(m.mark.anchor.index, 0)
    assert.ok(Array.isArray(m.mark.anchor.hlSegs), '有行内区间')
    assert.equal(m.mark.anchor.hlSegs[0].index, 0)
    assert.equal(m.mark.anchor.hlSegs[0].start, 4, '从第 4 个字开始（跳过"前缀文字"）')
    assert.equal(m.mark.anchor.hlSegs[0].end, 4 + 9, '覆盖 9 个字')
  })
})

test('W10 client 支持整片高亮：jumpTo 按 spans、flashWhenSettled 接数组', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  assert.ok(src.includes('Array.isArray(el) ? el.filter(Boolean)'), 'flashWhenSettled 支持元素数组')
  assert.ok(/const found = spans\.map\(/.test(src), 'jumpTo 按 spans 收集所有元素')
  assert.ok((src.match(/jumpTo = useCallback\(\(index, key, spans, exactText, hlRects, occurrence, hlSegs\)/g) || []).length === 2, '两个面板 jumpTo 都收 hlSegs')
  assert.ok((src.match(/jumpTo\(m\.anchor\?\.index, 'm' \+ m\.id, m\.anchor\?\.spans, m\.text, m\.anchor\?\.hlRects, m\.anchor\?\.occurrence, m\.anchor\?\.hlSegs\)/g) || []).length === 2, '标记点击都传 hlSegs')
  assert.ok(src.includes('a.spanTexts'), 'stampMarkAnchor 用 spanTexts 定位各行')
})

test('W11 精确高亮：按 Range 字符矩形画覆盖层，不整行、不依赖新 API', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  assert.ok(src.includes('function findTextRangeInBox'), '要有精确 Range 定位 helper')
  const fn = src.slice(src.indexOf('function findTextRangeInBox'), src.indexOf('function flashWhenSettled'))
  assert.ok(fn.includes('createTreeWalker'), '遍历文本节点')
  assert.ok(fn.includes('replace(/\\s+/g'), '忽略空白差异')
  assert.ok(fn.includes('setStart') && fn.includes('setEnd'), '构造精确 Range')
  // AI 标记没有选区矩形：从锚点元素起算 + occurrence，避免重复文本高亮第一处
  assert.ok(fn.includes('nearEl'), '从锚点元素附近起算')
  assert.ok(fn.includes('occurrence'), '按 occurrence 跳过前 n 次命中')
  assert.ok(fn.includes('dav-pdf-page-label'), '排除 PDF 页码标签干扰')
  assert.ok(fn.includes('indexOf(target, fromPos)'), '从偏移继续找重复项')
  assert.ok(src.includes('function flashExactText'), '要有精确高亮函数')
  // 首选：打标时存的选区矩形（相对容器坐标），原样重画；退回按文字找 Range
  assert.ok(fn.includes('hlRects'), '优先用保存的选区矩形')
  assert.ok(fn.includes('box.scrollLeft') && fn.includes('box.scrollTop'), '相对坐标换算回视口')
  assert.ok(fn.includes('getClientRects'), '退回按字符矩形高亮')
  assert.ok(fn.includes("className = 'dav-exact-hl'"), '画覆盖层 div')
  assert.ok(src.includes('.dav-exact-hl{position:fixed'), 'fixed 定位的覆盖层样式')
  assert.ok(/flashWhenSettled\(targets, box, exactText, hlRects, occurrence, hlSegs\)/.test(src), '传 hlSegs 做精确高亮')
  assert.ok(src.includes("source = 'hlSegs'"), 'hlSegs 兜底路径')
  assert.ok(fn.includes('r.width * (start / len)'), '按字符比例切子矩形')
  // 打标时捕获选区矩形并存进 anchor
  const sel = src.slice(src.indexOf('function resolveSelectionForMark'), src.indexOf('function placePdfAnchors'))
  assert.ok(sel.includes("console.info('[docanchor] 选区打标"), '有诊断日志')
  assert.ok(sel.includes('anchor.hlRects = hlRects'), '选区矩形存进 anchor')
})
