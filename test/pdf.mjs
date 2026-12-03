/**
 * PDF 支持：测试
 *
 * 覆盖：
 *   P  — pdfparse 的段落聚合、书签、字号启发式、坐标
 *   H  — Host 的 openDoc/getDoc/getSourceBytes 对 PDF 的分派
 *   C  — 客户端渲染分派、契约、bundle
 *   E  — 真实 PDF 端到端（文本、大纲、锚点、字节）
 */

import { test } from 'node:test'
import assert from 'node:assert/strict'
import { mkdtempSync, writeFileSync, rmSync, readFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import vm from 'node:vm'

import { parsePdf, groupLines, normText } from '../lib/pdfparse.js'
import { DocAnchorViewer, REMOTE_METHODS } from '../lib/index.js'
import { makePdf } from './pdffixture.mjs'

/** 可移植夹具：带书签的 2 页 PDF（多级书签 + 同页同名标题消歧）。 */
function sampleBookmarked() {
  return makePdf({
    pages: [
      [
        { text: 'Document Title', x: 72, y: 740, size: 24 },
        { text: 'Overview A', x: 72, y: 700, size: 18 },
        { text: 'body text of section A', x: 72, y: 660 },
        { text: 'Overview B', x: 72, y: 620, size: 18 },
        { text: 'body text of section B', x: 72, y: 580 },
      ],
      [
        { text: 'Second Page', x: 72, y: 740, size: 20 },
        { text: 'more content', x: 72, y: 700 },
      ],
    ],
    outlines: [
      { title: 'Document Title', page: 1, x: 72, y: 740, items: [
        { title: 'Overview', page: 1, x: 72, y: 700, items: [
          { title: 'Deep child', page: 1, x: 72, y: 660 },
        ] },
        { title: 'Overview', page: 1, x: 72, y: 620 },
        { title: 'Second Page', page: 2, x: 72, y: 740 },
      ] },
    ],
  })
}

/**
 * 可移植夹具：无书签 PDF，字号有大有小用于启发式大纲。
 *
 * 用 ASCII：手写 PDF 用 Helvetica（Latin-1），中文会被 PDF.js 解码成乱码。
 * 夹具只验证管线逻辑（解析/大纲/锚点），内容用什么语言无所谓。
 */
function samplePlain() {
  return makePdf({ pages: [[
    { text: 'Procurement Notice', x: 72, y: 740, size: 24 },
    { text: 'Section One: Method', x: 72, y: 700, size: 18 },
    { text: 'Open tender and competitive negotiation.', x: 72, y: 660, size: 12 },
    { text: 'Bidders must submit a sealed proposal.', x: 72, y: 635, size: 12 },
    { text: 'The deadline is strictly enforced.', x: 72, y: 610, size: 12 },
    { text: 'Section Two: Content', x: 72, y: 580, size: 18 },
    { text: 'Project name, buyer and price ceiling.', x: 72, y: 555, size: 12 },
    { text: 'All items must be listed in the schedule.', x: 72, y: 530, size: 12 },
    { text: 'Attachments are part of the contract.', x: 72, y: 505, size: 12 },
    { text: 'Section Three: Platform', x: 72, y: 475, size: 18 },
    { text: 'Publish on the procurement platform.', x: 72, y: 450, size: 12 },
    { text: 'Changes must be announced as well.', x: 72, y: 425, size: 12 },
  ]] })
}

/** 把 fixture 写到临时目录，返回 (dir, path) 供 Host 测试用。 */
function writeFixture(dir, name, buf) {
  const p = join(dir, name)
  writeFileSync(p, buf)
  return p
}

/** 临时数据目录。 */
async function withTemp(fn) {
  const dir = mkdtempSync(join(tmpdir(), 'dav-pdf-'))
  const prev = process.env.DOC_ANCHOR_VIEWER_DIR
  process.env.DOC_ANCHOR_VIEWER_DIR = dir
  try { await fn(dir) } finally {
    if (prev === undefined) delete process.env.DOC_ANCHOR_VIEWER_DIR
    else process.env.DOC_ANCHOR_VIEWER_DIR = prev
    rmSync(dir, { recursive: true, force: true })
  }
}

/* ------------------------------------------------------------------ */
/* P：解析器                                                            */
/* ------------------------------------------------------------------ */

test('P1 groupLines 把散落的 span 聚成视觉行', () => {
  const items = [
    { str: '第一', transform: [1, 0, 0, 1, 10, 700], height: 14, width: 28 },
    { str: '行', transform: [1, 0, 0, 1, 38, 700], height: 14, width: 14 },
    { str: '第二行', transform: [1, 0, 0, 1, 10, 670], height: 14, width: 42 },
  ]
  const lines = groupLines(items)
  assert.equal(lines.length, 2)
  assert.equal(lines[0].text, '第一行')
  assert.equal(lines[1].text, '第二行')
  assert.ok(lines[0].w > 0, '要有宽度，客户端才能摆锚点热区')
})

test('P2 normText 与 docx/客户端的归一化规则完全一致', () => {
  assert.equal(normText('第一章  概　述'), normText('第一章概述'))
  assert.equal(normText(' a\tb\nc '), 'abc')
})

test('P3 带书签 PDF：解析出段落与坐标，每页尺寸齐全', async () => {
  const r = await parsePdf(sampleBookmarked())
  assert.equal(r.stats.outlineSource, 'bookmarks')
  assert.ok(r.stats.paragraphs >= 7, '至少 7 段文本')
  assert.equal(r.stats.pages, 2)
  assert.equal(r.pageSizes.length, 2, '每页都要有尺寸')
  for (const p of r.paragraphs) {
    assert.ok(p.rect.x >= 0 && p.rect.y >= 0, 'PDF 坐标非负')
    assert.ok(p.rect.w > 0 && p.rect.h > 0, '锚点热区要有面积')
    assert.ok(p.page >= 1 && p.page <= r.stats.pages, '页码在范围内')
  }
})

test('P4 书签锚到对应段落，多级书签全部保留', async () => {
  const r = await parsePdf(sampleBookmarked())
  // 5 条书签：Root / Overview / Deep child / Overview / Second Page
  assert.equal(r.outline.length, 5, '三级书签一个都不能丢')
  const levels = r.outline.map((o) => o.level)
  assert.ok(levels.includes(1) && levels.includes(2) && levels.includes(3),
    '层级要真实（1/2/3 都要有），实际 ' + levels.join(','))

  // 每个书签都锚到有文字的段落
  for (const o of r.outline) {
    const p = r.paragraphs[o.index]
    assert.ok(p && p.norm.length > 0, '书签 ' + o.title + ' 要锚到实际段落')
  }
  // 「Second Page」应锚到第 2 页
  const second = r.outline.find((o) => o.title === 'Second Page')
  assert.ok(second, '要有 Second Page 书签')
  assert.equal(r.paragraphs[second.index].page, 2, '书签要锚到正确的页')
})

test('P4b 同页同名标题：用 XYZ 坐标消歧，两条 Overview 锚到不同段', async () => {
  const r = await parsePdf(sampleBookmarked())
  const overs = r.outline.filter((o) => o.title === 'Overview')
  assert.equal(overs.length, 2, '有两个同名书签')
  assert.notEqual(overs[0].index, overs[1].index,
    '同页两个 Overview 必须锚到不同段落（坐标消歧），实际都是 ' + overs[0].index)
  // 分别应落在 y=700 和 y=620 两行
  const texts = overs.map((o) => r.paragraphs[o.index].text)
  assert.ok(texts.includes('Overview A') && texts.includes('Overview B'),
    '应分别锚到 Overview A 与 Overview B，实际 ' + texts.join(','))
})

test('P5 无书签 PDF：outlineSource=font-size，仍能读出文本', async () => {
  const r = await parsePdf(samplePlain())
  assert.equal(r.stats.outlineSource, 'font-size')
  assert.ok(r.paragraphs.length >= 7)
  assert.ok(r.paragraphs.some((p) => p.text.includes('Procurement')), '文本要读得出来')
  assert.ok(r.outline.length >= 3, '字号启发式应识别出标题')
  assert.ok(r.outline.every((o) => o.level >= 1 && o.level <= 3))
})

/* ------------------------------------------------------------------ */
/* H：Host 分派                                                         */
/* ------------------------------------------------------------------ */

test('H1 openDoc 接受 .pdf，落盘标记 kind=pdf 并带坐标', async () => {
  await withTemp(async (dir) => {
    const fixture = writeFixture(dir, 'sample.pdf', sampleBookmarked())
    const svc = new DocAnchorViewer({}, {})
    const r = await svc.openDoc({ filePath: fixture })
    assert.equal(r.ok, true, JSON.stringify(r))
    assert.equal(r.doc.stats.pages, 2)

    const full = await svc.store.readDoc(r.doc.id)
    assert.equal(full.kind, 'pdf')
    assert.ok(full.pageSizes.length === 2)
    assert.ok(full.paragraphs.some((p) => p.rect), '段落要带 PDF 坐标')

    const d = await svc.getDoc({ docId: r.doc.id })
    assert.equal(d.doc.kind, 'pdf')
    assert.ok(d.doc.paragraphMeta.length > 0, 'getDoc 要给客户端坐标元数据')
    assert.ok(d.doc.paragraphMeta[0].rect, '元数据里要有 rect')
  })
})

test('H2 getSourceBytes 返回 kind 与原始字节', async () => {
  await withTemp(async (dir) => {
    const fixture = writeFixture(dir, 'sample.pdf', sampleBookmarked())
    const svc = new DocAnchorViewer({}, {})
    const open = await svc.openDoc({ filePath: fixture })
    const b = await svc.getSourceBytes({ docId: open.doc.id })
    assert.equal(b.ok, true)
    assert.equal(b.kind, 'pdf')
    assert.equal(b.size, readFileSync(fixture).length)
    // 二进制通道：返回 Uint8Array（无 base64 膨胀/字符串上限）
    assert.ok(b.bytes instanceof Uint8Array, '要返回 Uint8Array 走 DSH 二进制通道')
    assert.equal(b.bytes.length, b.size, '字节数一致')
    assert.equal(Buffer.from(b.bytes).toString('base64'), readFileSync(fixture).toString('base64'), '字节内容一致')
    // base64 默认不附（大文件会撑爆字符串），显式请求才给
    assert.equal(b.base64, undefined, '默认不返回 base64')

    // 老端点继续可用
    const legacy = await svc.getDocxBytes({ docId: open.doc.id })
    assert.equal(legacy.ok, true)
    assert.equal(legacy.kind, 'pdf', '老端点也返回真实 kind，不会骗客户端')
    assert.ok(legacy.bytes instanceof Uint8Array)
  })
})

test('H3 PDF 与 docx 各自的体积上限独立', async () => {
  await withTemp(async () => {
    // maxPdfMb 与 maxDocxMb 是两个独立配置项
    const svc = new DocAnchorViewer({}, { maxPdfMb: 1 })
    assert.equal(svc.config.maxPdfMb, 1)
    assert.equal(svc.config.maxDocxMb, undefined) // 没配就用默认
  })
})

test('H4 pdf 的标记机制与 docx 完全共用', async () => {
  await withTemp(async (dir) => {
    const fixture = writeFixture(dir, 'sample.pdf', sampleBookmarked())
    const svc = new DocAnchorViewer({}, {})
    const r = await svc.openDoc({ filePath: fixture })

    const m = await svc.addMark({
      docId: r.doc.id,
      text: 'Overview A',
      severity: 'P0',
      category: '接口',
    })
    assert.equal(m.ok, true, JSON.stringify(m))
    assert.equal(m.mark.severity, 'P0')
    assert.ok(m.mark.anchor?.index >= 0, '标记要带上锚点')
    const list = await svc.listMarks({ docId: r.doc.id })
    assert.equal(list.marks.length, 1)
  })
})

/* ------------------------------------------------------------------ */
/* C：契约与客户端                                                       */
/* ------------------------------------------------------------------ */

test('C1 REMOTE_METHODS 含通用 getSourceBytes，旧 getDocxBytes 保留', () => {
  assert.ok(REMOTE_METHODS.includes('getSourceBytes'))
  assert.ok(REMOTE_METHODS.includes('getDocxBytes'))
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  assert.ok(/desc\('getSourceBytes',\s*'request'\)/.test(src))
  assert.ok(/desc\('getDocxBytes',\s*'request'\)/.test(src))
  // 逐位一致
  const block = src.slice(src.indexOf('descriptors: ['), src.indexOf('],', src.indexOf('descriptors: [')))
  const names = [...block.matchAll(/desc\('([A-Za-z0-9_]+)'/g)].map((x) => x[1])
  assert.deepEqual(names, REMOTE_METHODS)
})

test('C2 客户端按 kind 分派 docx/pdf 渲染器', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  assert.ok(/function DocView\(/.test(src), '要有渲染器分派')
  assert.ok(/doc\?\.kind === 'pdf'/.test(src), '按 kind 判断')
  assert.ok(/h\(PdfView/.test(src) && /h\(DocxView/.test(src), '两条分支都在')
  // 两个调用点都走分派，不能各自 if
  // 允许分派器内部那一处；但两个面板调用点必须走 DocView
  const docViewCalls = (src.match(/h\(DocView, \{ docId/g) || []).length
  assert.equal(docViewCalls, 2, '面板与标签页都要走 DocView')
})

test('C3 PDF 用 blob worker，锚点用 rect 绝对定位', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  assert.ok(/PDFJS_WORKER_SOURCE/.test(src), '内联 worker 源码')
  assert.ok(/URL\.createObjectURL\(new Blob/.test(src), 'worker 转 blob URL')
  assert.ok(/GlobalWorkerOptions\.workerSrc/.test(src), '要设给 PDF.js')
  assert.ok(/dav-pdf-anchor/.test(src), '要有绝对定位的锚点热区')
  assert.ok(/paragraphMeta/.test(src), '客户端用段落坐标')
  assert.ok(/vp\.transform/.test(src), 'PDF 坐标要过 viewport.transform（含旋转/CropBox）')
})

test('C4 PDF.js bundle 真的注入了（主线程 + worker）', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  assert.ok(src.includes('/* PDFJS_IIFE_BEGIN */'))
  assert.ok(src.includes('/* PDFJS_IIFE_END */'))
  const block = src.slice(src.indexOf('/* PDFJS_IIFE_BEGIN */'), src.indexOf('/* PDFJS_IIFE_END */'))
  assert.ok(block.length > 400_000, 'bundle 应该在（主线程 438KB + worker 1.2MB）')
  assert.ok(/getDocument/.test(block), '主线程 API')
  assert.ok(/PDFJS_WORKER_SOURCE =/.test(block), 'worker 源码')
})

test('C5 侧栏认领 *.pdf，文件选择框也接受 pdf', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  assert.ok(/patterns:\s*\['\*\.docx',\s*'\*\.pdf'\]/.test(src))
  assert.ok(/accept: '\.docx,\.pdf'/.test(src), '文件选择框要接受 pdf')
  // 「打开」直接弹文件选择器，两处各有一个隐藏 file input
  assert.ok((src.match(/accept: '\.docx,\.pdf'/g) || []).length >= 2, '两处都能选 pdf')
})

test('C6 页签描述同时提到 docx 与 pdf', () => {
  const src = readFileSync(new URL('../lib/index.js', import.meta.url), 'utf8')
  const m = /name: 'doc_viewer',\s*\n\s*description: '([^']+)/.exec(src)
  assert.ok(m, '要有 doc_viewer 工具')
  // description 是多段拼接，整段取出来判断
  const block = src.slice(m.index, m.index + 900)
  assert.ok(block.includes('.docx') && block.includes('.pdf'))
})


/* ------------------------------------------------------------------ */
/* 锚点坐标数学                                                        */
/* ------------------------------------------------------------------ */

test('P6 PDF 坐标 → CSS 定位：y 必须翻转（PDF 原点左下，CSS 原点左上）', () => {
  // 这是客户端摆锚点的核心公式，单独验算避免符号写反。
  const vp0 = { width: 600, height: 800 }
  const boxW = 500
  const scale = boxW / vp0.width // 0.8333

  const rect = { x: 100, y: 700, w: 200, h: 14 } // 靠近页面顶部的一行
  const left = rect.x * scale
  const top = (vp0.height - rect.y) * scale - rect.h * scale * 0.9

  assert.equal(Math.round(left), 83, 'x 直接按 scale 缩放')
  assert.ok(top >= 0 && top < 100, '靠近顶部的行，翻转 y 后应该落在页面上方，实际 ' + top)

  // 靠近底部的行
  const bottom = { x: 100, y: 50, w: 200, h: 14 }
  const top2 = (vp0.height - bottom.y) * scale - bottom.h * scale * 0.9
  assert.ok(top2 > 500, '靠近底部的行，翻转后应落在页面下方，实际 ' + top2)
})

test('P7 锚点热区最小尺寸：再小就点不到', () => {
  const scale = 0.5
  const r = { x: 10, y: 20, w: 8, h: 6 }
  const w = Math.max(12, Math.round(r.w * scale))
  const h = Math.max(10, Math.round(r.h * scale))
  assert.equal(w, 12, '宽度至少 12px')
  assert.equal(h, 10, '高度至少 10px')
})

/* ------------------------------------------------------------------ */
/* 高 DPI 渲染                                                         */
/* ------------------------------------------------------------------ */

test('P8 canvas 后备像素与 render viewport 必须同倍率放大（DPR 一致性）', () => {
  // PR review 抓到的真 bug：以前只把 canvas.width/height 乘了 DPR，
  // render 仍用未放大的 vp → DPR=2 时内容只画进左上四分之一，锚点错位。
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  const i = src.indexOf('const dpr = window.devicePixelRatio')
  assert.ok(i > 0, '必须读取 devicePixelRatio')
  const block = src.slice(i, i + 900)

  // render 必须用放大后的 viewport，不能用原来的 vp
  assert.ok(/renderVp = dpr === 1 \? vp : page\.getViewport\(\{ scale: scale \* dpr \}\)/.test(block),
    'render viewport 必须按 DPR 放大')
  assert.ok(/canvas\.width = Math\.floor\(renderVp\.width\)/.test(block), 'canvas 后备宽用 renderVp')
  assert.ok(/canvas\.height = Math\.floor\(renderVp\.height\)/.test(block), 'canvas 后备高用 renderVp')
  assert.ok(/canvas\.style\.width = Math\.floor\(vp\.width\)/.test(block), 'CSS 宽保持逻辑像素')
  assert.ok(/canvas\.style\.height = Math\.floor\(vp\.height\)/.test(block), 'CSS 高保持逻辑像素')
  assert.ok(/page\.render\(\{ canvasContext: ctx, viewport: renderVp \}\)/.test(block),
    'render 必须传 renderVp（不是 vp）')

  // 锚点坐标必须用逻辑 scale（不是 DPR 放大后的），否则会飘到画布外。
  // 投影逻辑已抽到 placePdfAnchors，限定在 helper 内检查（不再跨到 render 代码）。
  const helper = src.slice(src.indexOf('function placePdfAnchors'), src.indexOf('function bytesFromResult'))
  assert.ok(!/dpr/.test(helper), '锚点定位不能掺入 DPR')
  assert.ok(/const t = transform/.test(helper), '锚点用 transform 投影')
})


/* ------------------------------------------------------------------ */
/* 打标入口：只保留「选中文字打标」，不再有「标记当前段落」            */
/* ------------------------------------------------------------------ */

test('P9 「标记当前段落」已移除，打标统一走选中文字', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')

  // 旧的按钮、回调、helper 都要清掉
  assert.ok(!src.includes('onMarkCurrent'), '不能再有 onMarkCurrent 回调')
  assert.ok(!src.includes('标记当前段落'), '不能再有「标记当前段落」按钮/提示')
  assert.ok(!src.includes('anchorNearestCenter'), '不能再有 anchorNearestCenter helper')
  assert.ok(!src.includes('dav-tab-ft'), '侧栏那块专用页脚样式也要清掉')

  // 打标统一走选中文字
  assert.ok(src.includes('function resolveSelectionForMark'), '要有选区解析')
  const calls = (src.match(/onMouseUp: onBodyMouseUp/g) || []).length
  assert.equal(calls, 2, '主面板与侧栏标签页都从 mouseup 取选区，实际 ' + calls)
})

test('P9b PDF 可选文本层：选中文字也能打标（PR review 要求）', () => {
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')

  // CSS：文本层最小子集（字透明、可选中）
  assert.ok(src.includes('.dav-pdf-text{'), '要有 PDF 文本层样式')
  assert.ok(src.includes('.dav-pdf-text span,.dav-pdf-text br'), 'span/br 要透明但可选')
  assert.ok(src.includes('user-select:text'), '文本层可选中')

  // 渲染：用 PDF.js TextLayer，且设了 --total-scale-factor
  const pv = src.slice(src.indexOf('function PdfView'), src.indexOf('function DocView'))
  assert.ok(pv.includes('new lib.TextLayer('), '每页渲染 TextLayer')
  assert.ok(pv.includes("textContentSource: await page.getTextContent()"), '喂 getTextContent')
  assert.ok(pv.includes("setProperty('--total-scale-factor'"), '按缩放设定文本层比例')
  assert.ok(pv.includes("className = 'dav-pdf-text'"), '文本层容器带样式类')

  // 选区解析：PDF 分支用选区矩形匹配最近的 paragraphMeta 热区
  const fn = src.slice(src.indexOf('function resolveSelectionForMark'), src.indexOf('function bytesFromResult'))
  assert.ok(fn.includes(".dav-pdf-text"), '认得 PDF 文本层里的选区')
  assert.ok(fn.includes("doc?.kind === 'pdf'"), '有 PDF 分支')
  assert.ok(fn.includes('getRangeAt(0)') && fn.includes('getBoundingClientRect'), '取选区矩形')
  assert.ok(fn.includes('.dav-pdf-anchor[data-anchor]'), '匹配段落热区拿 index')
  assert.ok(fn.includes('paragraphMeta'), '从 paragraphMeta 取完整原文做锚点')
})


/* ------------------------------------------------------------------ */
/* 旋转页 / CropBox 的锚点投影                                         */
/* ------------------------------------------------------------------ */

test('P10 锚点通过 viewport.transform 投影，而不是裸 scale + 翻 y', () => {
  // PR review 抓到：旋转页或 CropBox 非零原点时，
  // 只做 x*scale + (H-y)*scale 会把锚点放错位置。
  const src = readFileSync(new URL('../lib/client.js', import.meta.url), 'utf8')
  // 投影逻辑已抽到 placePdfAnchors（缓存命中也要用），从 helper 里取
  const i = src.indexOf('function placePdfAnchors')
  assert.ok(i > 0, '要有 placePdfAnchors helper')
  const hi = src.indexOf('const t = transform', i)
  assert.ok(hi > i, '必须取 viewport.transform（缓存时存成数组）')
  const block = src.slice(hi, hi + 1200)

  assert.ok(/const project = \(x, y\) => \(\{/.test(block), '要有投影函数')
  assert.ok(/t\[0\] \* x \+ t\[2\] \* y \+ t\[4\]/.test(block), 'vx 用 transform 前三个分量')
  assert.ok(/t\[1\] \* x \+ t\[3\] \* y \+ t\[5\]/.test(block), 'vy 用 transform 后三个分量')

  // 两个角都要投影，再用 min/max 得包围盒（旋转后 x/y 意义互换）
  assert.ok(/project\(r\.x, r\.y\)/.test(block))
  assert.ok(/project\(r\.x \+ r\.w, r\.y - r\.h\)/.test(block))
  assert.ok(/Math\.min\(c1\.x, c2\.x\)/.test(block), '要用包围盒')

  // 不能再有旧的裸公式
  assert.ok(!/r\.x \* scale/.test(block), '不能有只按 scale 缩放的旧写法')
  assert.ok(!/vp0\.height - r\.y/.test(block), '不能有只翻 y 的旧写法')
})

test('P11 transform 投影数学：旋转与 CropBox 偏移都正确', () => {
  const project = (t, x, y) => ({ x: t[0]*x + t[2]*y + t[4], y: t[1]*x + t[3]*y + t[5] })
  const box = (t, r) => {
    const a = project(t, r.x, r.y)
    const b = project(t, r.x + r.w, r.y - r.h)
    return { left: Math.min(a.x,b.x), top: Math.min(a.y,b.y), w: Math.abs(b.x-a.x), h: Math.abs(b.y-a.y) }
  }
  const r = { x: 100, y: 700, w: 200, h: 14 }

  // 未旋转（从真实 PDF 读到的 transform）
  const t0 = [1,0,0,-1,0,792]
  const b0 = box(t0, r)
  assert.equal(b0.left, 100)
  assert.equal(b0.top, 92)
  assert.equal(b0.w, 200)
  assert.equal(b0.h, 14)

  // 旋转 90°：横向文字变成竖向，包围盒 14×200
  const t90 = [0,1,1,0,0,0]
  const b90 = box(t90, r)
  assert.equal(b90.left, 686)
  assert.equal(b90.top, 100)
  assert.equal(b90.w, 14, '旋转后宽度是原行高')
  assert.equal(b90.h, 200, '旋转后高度是原行宽')

  // CropBox 原点偏移 (e,f) 必须被带入
  const tc = [1,0,0,-1,50,30]
  assert.equal(box(tc, r).left, 150, 'x 偏移 +50')
  assert.equal(box(tc, r).top, -670, 'y 偏移 +30')
})


/* ------------------------------------------------------------------ */
/* 格式判定：显示名不能影响体积上限                                    */
/* ------------------------------------------------------------------ */

test('P12 有 filePath 时按真实扩展名判格式，title 不能覆盖（PR review）', async () => {
  const src = readFileSync(new URL('../lib/index.js', import.meta.url), 'utf8')
  const i = src.indexOf('async openDoc(request)')
  const block = src.slice(i, i + 900)

  assert.ok(/filePath\s*\n?\s*\? path\.basename\(filePath\)/.test(block)
    || /filePath\s*\? path\.basename\(filePath\)/.test(block),
    '有 filePath 时必须用它的 basename 判格式')
  // nameHint 的三元：filePath 分支在前，fileName/title 只在 else（上传）分支
  const ternary = block.slice(block.indexOf('const nameHint'), block.indexOf('const isPdfHint'))
  const filePathPart = ternary.slice(0, ternary.indexOf(':'))
  assert.ok(!/title|fileName/.test(filePathPart), 'filePath 分支不能掺入 title/fileName')

  // 行为验证：体积上限已全部移除（路径与 base64 都不限），
  // 所以只验证「超大 base64 载荷不再被体积拒绝」——它会走到解析阶段，
  // 但错误信息不再是 file-too-large。
  await withTemp(async (dir) => {
    const svc = new DocAnchorViewer({}, { maxDocxMb: 1, maxPdfMb: 1 })
    const b64 = Buffer.alloc(2 * 1024 * 1024, 0x25).toString('base64')
    const r = await svc.openDoc({ base64: b64, fileName: 'real.pdf', title: 'Report' })
    assert.notEqual(r.error?.code, 'doc/file-too-large',
      'base64 上传不再有体积上限：' + JSON.stringify(r.error))
  })
})


/* ------------------------------------------------------------------ */
/* 空白 span 是词分隔符                                                */
/* ------------------------------------------------------------------ */

test('P13 纯空白文本项保留为词间分隔符（PR review）', () => {
  // review 原话：groupLines 把 "Hello", " ", "world" 拼成 "Helloworld"
  const items = [
    { str: 'Hello', transform: [1,0,0,1,10,700], height: 12, width: 36 },
    { str: ' ',     transform: [1,0,0,1,46,700], height: 12, width: 4 },
    { str: 'world', transform: [1,0,0,1,50,700], height: 12, width: 36 },
  ]
  const lines = groupLines(items)
  assert.equal(lines.length, 1)
  assert.equal(lines[0].text, 'Hello world', '原文必须保留词间空格')
  assert.equal(normText(lines[0].text), 'Helloworld', '归一化时才去空白，与 docx 一致')
})

test('P14 真正的空串仍被跳过；纯空白行不产生幽灵段落', () => {
  const items = [
    { str: '', transform: [1,0,0,1,10,700], height: 12 },
    { str: '   ', transform: [1,0,0,1,10,670], height: 12 },
    { str: '正文', transform: [1,0,0,1,10,640], height: 12 },
  ]
  const lines = groupLines(items)
  assert.equal(lines.length, 1, '纯空白行 trim 后为空，不应成为段落')
  assert.equal(lines[0].text, '正文')
})


/* ------------------------------------------------------------------ */
/* getDigest 大纲边界                                                  */
/* ------------------------------------------------------------------ */

test('P15 getDigest 对乱序/重复大纲排序去重，不产生空节（PR review）', async () => {
  await withTemp(async () => {
    const svc = new DocAnchorViewer({}, {})
    const paras = Array.from({ length: 15 }, (_, i) => ({
      index: i, text: 'para' + i, norm: 'para' + i, heading: false, level: 0,
    }))
    await svc.store.saveDoc({
      schemaVersion: 1, id: 'dtest', kind: 'pdf', path: 'x.pdf', title: 't',
      size: 1, mtimeMs: 0, openedAt: '', stats: { paragraphs: 15, headings: 3 },
      paragraphs: paras,
      outline: [
        { index: 10, title: 'Sec10', text: 'para10', norm: 'para10', level: 1, page: 1, occurrence: 0 },
        { index: 0,  title: 'Sec0',  text: 'para0',  norm: 'para0',  level: 1, page: 1, occurrence: 0 },
        { index: 10, title: 'Sec10dup', text: 'para10', norm: 'para10', level: 2, page: 1, occurrence: 0 },
      ],
      occurrence: {}, marks: [],
    })
    const r = await svc.getDigest({ docId: 'dtest' })
    assert.equal(r.sections.length, 2, '乱序 [10,0] + 重复 10 应归并成 2 节')
    assert.deepEqual(r.sections.map((s) => s.anchorIndex), [0, 10], '边界要按 index 升序去重')
    // review 还要求「keeping each heading paired with its boundary」：
    // 排序后标题/层级必须跟着自己的边界走，不能 boundary=0 却挂 Sec10
    assert.deepEqual(r.sections.map((s) => s.title), ['Sec0', 'Sec10'], '标题要与边界配对')
    assert.deepEqual(r.sections.map((s) => s.level), [1, 1], '层级要与边界配对')
    assert.ok(r.sections.every((s) => s.text.length > 0), '不能有空节')
    assert.ok(r.sections[0].text.includes('para1'))
    assert.ok(r.sections[1].text.includes('para11'))
    // 原 outline 供导航用，长度不变
    assert.equal(r.outlineCount, 3)
  })
})


test('P16 书签递归不受深度限制：4 级全保留，层级准确（PR review）', async () => {
  // review 原文：traversal stops at immediate child bookmarks，
  // 三级及更深全丢。这里专门造 4 层深，钉死递归。
  const buf = makePdf({
    pages: [[
      { text: 'L1', x: 72, y: 760, size: 20 },
      { text: 'L2', x: 72, y: 720, size: 18 },
      { text: 'L3', x: 72, y: 680, size: 16 },
      { text: 'L4', x: 72, y: 640, size: 14 },
    ]],
    outlines: [{ title: 'L1', page: 1, x: 72, y: 760, items: [
      { title: 'L2', page: 1, x: 72, y: 720, items: [
        { title: 'L3', page: 1, x: 72, y: 680, items: [
          { title: 'L4', page: 1, x: 72, y: 640 },
        ] },
      ] },
    ] }],
  })
  const r = await parsePdf(buf)
  assert.equal(r.outline.length, 4, '4 层书签一条都不能丢')
  assert.deepEqual(r.outline.map((o) => o.title), ['L1', 'L2', 'L3', 'L4'])
  assert.deepEqual(r.outline.map((o) => o.level), [1, 2, 3, 4], '层级要逐级递增')
})


test('P17 PDF 测试完全自包含，不依赖开发者本机文件（PR review，CI 守卫）', () => {
  // review 原话：clean checkout reports passing tests without testing PDF。
  // 这条守卫防止以后有人重新引入「按文件存在与否跳过」的模式或本机路径。
  const src = readFileSync(new URL('./pdf.mjs', import.meta.url), 'utf8')
  // 用拼接避免匹配到本测试自己的断言字符串（自指陷阱）
  const bad1 = 'exists' + 'Sync'
  const bad2 = 'makeTiny' + 'Pdf'
  const bad3 = 'C:' + String.fromCharCode(92, 92) + 'Users'
  assert.ok(!src.includes(bad1), '不能按文件存在与否跳过')
  assert.ok(!src.includes(bad3), '不能有开发者本机 Windows 路径')
  assert.ok(!src.includes(bad2), '废弃的临时夹具函数不应复活')
  assert.ok(/from '\.\/pdffixture\.mjs'/.test(src), '要用可移植夹具')

  // 夹具生成器本身要能独立产出可解析的 PDF
  const fixture = makePdf({ pages: [[{ text: 'CI', x: 72, y: 700 }]] })
  assert.ok(fixture.length > 100, '夹具要是有效字节')
  assert.equal(fixture.subarray(0, 5).toString('latin1'), '%PDF-', '夹具是真正的 PDF')
})


/* ------------------------------------------------------------------ */
/* 二进制传输通道                                                      */
/* ------------------------------------------------------------------ */

test('P18 getSourceBytes 返回 Uint8Array，不返回 base64（无一GB字符串上限）', async () => {
  await withTemp(async (dir) => {
    const fixture = writeFixture(dir, 'sample.pdf', sampleBookmarked())
    const svc = new DocAnchorViewer({}, {})
    const open = await svc.openDoc({ filePath: fixture })
    const b = await svc.getSourceBytes({ docId: open.doc.id })
    assert.ok(b.bytes instanceof Uint8Array, '主通道必须是 Uint8Array')
    assert.equal(b.base64, undefined, '默认不生成 base64（大文件会超字符串上限）')
    // 显式请求才给 base64，且有上限保护
    const withB64 = await svc.getSourceBytes({ docId: open.doc.id, includeBase64: true })
    assert.equal(typeof withB64.base64, 'string', '显式请求给 base64')
  })
})

test('P19 openDoc 路径与 base64 都不再受体积上限', async () => {
  await withTemp(async (dir) => {
    // 造一个 2MB 的假 pdf（内容无所谓，只测体积门槛）
    const big = join(dir, 'big.pdf')
    writeFileSync(big, Buffer.alloc(2 * 1024 * 1024, 0x25))
    const svc = new DocAnchorViewer({}, { maxPdfMb: 1 })

    // 路径打开：超过 maxPdfMb 也不该被体积拒绝
    const r = await svc.openDoc({ filePath: big })
    assert.notEqual(r.error?.code, 'doc/file-too-large', '路径打开不受体积上限')

    // base64 上传：同样不受限（面板与 Agent 都走二进制，这分支只做 API 兼容）
    const r2 = await svc.openDoc({ base64: Buffer.alloc(2*1024*1024,0x25).toString('base64'), fileName: 'big.pdf' })
    assert.notEqual(r2.error?.code, 'doc/file-too-large', 'base64 上传也不受体积上限')
  })
})


/* ------------------------------------------------------------------ */
/* 面板选文件的二进制上传路由                                          */
/* ------------------------------------------------------------------ */

test('P20 二进制上传路由：流式落盘 + 按路径登记（40MB+ 不经 base64）', async () => {
  const src = readFileSync(new URL('../lib/index.js', import.meta.url), 'utf8')
  assert.ok(src.includes('UPLOAD_ROUTE'), '要有上传路由常量')
  assert.ok(src.includes('handleUploadRequest'), '要有上传 handler')
  assert.ok(src.includes("requestBody: 'streaming'"), '路由要用流式 body')
  assert.ok(src.includes("application/octet-stream"), '要收原始字节')

  await withTemp(async (dir) => {
    const svc = new DocAnchorViewer({}, {})
    const fixture = sampleBookmarked()
    // 模拟浏览器 POST 原始字节：new Request + ReadableStream body
    const stream = new ReadableStream({
      start(c) { c.enqueue(new Uint8Array(fixture)); c.close() },
    })
    const req = new Request('http://localhost/api/doc-anchor/upload?name=scan.pdf&title=扫描件', {
      method: 'POST',
      headers: { 'content-type': 'application/octet-stream' },
      body: stream,
      duplex: 'half',
    })
    const resp = await svc.handleUploadRequest(req)
    assert.equal(resp.status, 200)
    const body = await resp.json()
    assert.equal(body.ok, true, JSON.stringify(body))
    assert.ok(body.doc?.id, '要返回 docId')

    // 走的是 pdf 登记（kind=pdf），且源文件已落盘
    const d = await svc.getDoc({ docId: body.doc.id })
    assert.equal(d.doc.kind, 'pdf')
    const b = await svc.getSourceBytes({ docId: body.doc.id })
    assert.ok(b.bytes instanceof Uint8Array)
    assert.equal(b.bytes.length, fixture.length, '落盘字节与上传一致')
  })
})

test('P21 上传路由校验：GET 与非 octet-stream 被拒', async () => {
  await withTemp(async () => {
    const svc = new DocAnchorViewer({}, {})
    const get = await svc.handleUploadRequest(new Request('http://localhost/api/doc-anchor/upload', { method: 'GET' }))
    assert.equal(get.status, 405)
    const bad = await svc.handleUploadRequest(new Request('http://localhost/api/doc-anchor/upload', {
      method: 'POST', headers: { 'content-type': 'text/plain' }, body: 'x',
    }))
    assert.equal(bad.status, 415)
  })
})


test('P22 超长 docx 的 document.xml 解压上限放宽，不被误判为压缩炸弹', async () => {
  const src = readFileSync(new URL('../lib/index.js', import.meta.url), 'utf8')
  const i = src.indexOf('_analyze(buf)')
  const block = src.slice(i, i + 600)
  assert.ok(block.includes('maxOutputLength: 512 * 1024 * 1024'), '单条目上限要放宽到 512MB')
  assert.ok(block.includes('maxTotalBytes: 768 * 1024 * 1024'), '总预算要放宽到 768MB')

  // 行为验证：造一个 document.xml 解压后 >64MB 的 docx（旧上限会拒）
  await withTemp(async (dir) => {
    const { makeDocx, stylesXml, para } = await import('./fixtures.mjs')
    // 5000 段，每段 ~16KB → document.xml >80MB
    const paras = Array.from({ length: 5000 }, (_, i) => para('段落'+i+' '+'x'.repeat(15000)))
    const big = join(dir, 'long.docx')
    writeFileSync(big, makeDocx(paras, stylesXml([])))
    const svc = new DocAnchorViewer({}, {})
    const r = await svc.openDoc({ filePath: big })
    assert.equal(r.ok, true, '超长文档不该被误判为压缩炸弹：' + JSON.stringify(r.error))
    assert.ok(r.doc.stats.paragraphs >= 5000)
  })
})


test('P23 上传流式写失败 → 返回业务错误，不产生 unhandled stream error（PR review）', async () => {
  const src = readFileSync(new URL('../lib/index.js', import.meta.url), 'utf8')
  // 源码守卫：必须用 pipeline（统一管理读写端错误），不能手写 read 循环
  const i = src.indexOf('async handleUploadRequest')
  const fn = src.slice(i, i + 2200)
  assert.ok(/await pipeline\(/.test(fn), '必须用 pipeline 管理流错误')
  assert.ok(/Readable\.fromWeb/.test(fn), 'WHATWG body 要转成 Node 流')
  assert.ok(!/out\.once\('drain'/.test(fn), '不能有裸 drain 等待（无错误监听会挂死）')

  // 行为验证：source 流读取中途抛错 → 必须返回 upload/write-failed，
  // 而不是 unhandled error 终止宿主（pipeline 会把源端错误传到这里）。
  await withTemp(async () => {
    const svc = new DocAnchorViewer({}, {})
    const boom = new ReadableStream({
      start(c) { c.enqueue(new Uint8Array([1,2,3])) },
      pull() { throw new Error('simulated source failure') },
    })
    const req = new Request('http://localhost/api/doc-anchor/upload?name=x.docx', {
      method: 'POST', headers: { 'content-type': 'application/octet-stream' },
      body: boom, duplex: 'half',
    })
    const resp = await svc.handleUploadRequest(req)
    assert.equal(resp.status, 500)
    const body = await resp.json()
    assert.equal(body.ok, false)
    assert.equal(body.error.code, 'upload/write-failed')
  })
})


test('P24 重复上传相同内容 → 同一 docId，标记不丢（PR review）', async () => {
  const src = readFileSync(new URL('../lib/index.js', import.meta.url), 'utf8')
  const i = src.indexOf('const finalName = hash.digest')
  const block = src.slice(i, i + 500)
  assert.ok(block.includes('linkSync'), '必须用 linkSync 做原子去重')
  assert.ok(block.includes("'EEXIST'"), 'EEXIST 时要保留原文件')
  assert.ok(!/renameSync\(tmpPath, filePath\)/.test(block), '不能无条件 rename 覆盖')

  await withTemp(async () => {
    const svc = new DocAnchorViewer({}, {})
    const fixture = sampleBookmarked()
    const upload = async () => {
      const stream = new ReadableStream({ start(c) { c.enqueue(new Uint8Array(fixture)); c.close() } })
      const req = new Request('http://localhost/api/doc-anchor/upload?name=same.pdf&title=same', {
        method: 'POST', headers: { 'content-type': 'application/octet-stream' },
        body: stream, duplex: 'half',
      })
      const resp = await svc.handleUploadRequest(req)
      assert.equal(resp.status, 200, '上传要成功')
      return (await resp.json()).doc.id
    }

    const id1 = await upload()
    // 用 addMark 带锚点标记（避免依赖 outline）
    await svc.addMark({ docId: id1, text: 'Overview', severity: 'P0', category: '测试' })
    const before = await svc.listMarks({ docId: id1 })
    assert.equal(before.marks.length, 1)

    const id2 = await upload()
    assert.equal(id2, id1, '重复上传相同内容必须复用同一 docId')
    const after = await svc.listMarks({ docId: id2 })
    assert.equal(after.marks.length, 1, '标记不能丢')
  })
})


test('P25 上传失败时清理 incoming-* 临时文件，不堆积磁盘垃圾（PR review）', async () => {
  const src = readFileSync(new URL('../lib/index.js', import.meta.url), 'utf8')
  const i = src.indexOf('async handleUploadRequest')
  const fn = src.slice(i, i + 4000)
  assert.ok(/finally\s*\{/.test(fn), '必须有 finally 清理')
  assert.ok(/tmpPath/.test(fn.slice(fn.indexOf('finally'))), 'finally 里要清理 tmpPath')
  assert.ok(/request\.body\?\.cancel/.test(fn), '失败时要 cancel request body')

  await withTemp(async (dir) => {
    const svc = new DocAnchorViewer({}, {})
    // 源流中途失败
    const boom = new ReadableStream({
      start(c) { c.enqueue(new Uint8Array([1,2,3])) },
      pull() { throw new Error('simulated disconnect') },
    })
    const req = new Request('http://localhost/api/doc-anchor/upload?name=x.docx', {
      method: 'POST', headers: { 'content-type': 'application/octet-stream' },
      body: boom, duplex: 'half',
    })
    const resp = await svc.handleUploadRequest(req)
    assert.equal(resp.status, 500)

    // 检查 uploads 目录没有残留 incoming-* 文件
    const { readdirSync } = await import('node:fs')
    const uploads = join(dir, 'uploads')
    let leftovers = []
    try { leftovers = readdirSync(uploads).filter(n => n.startsWith('incoming-')) } catch {}
    assert.deepEqual(leftovers, [], '失败后不能残留 incoming-* 临时文件')
  })
})
