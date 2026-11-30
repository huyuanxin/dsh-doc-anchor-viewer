/**
 * 把 docx-preview 打成自包含 IIFE，注入到 lib/client.js 的标记区。
 *
 * 为什么内联而不是 npm 依赖 / 外部脚本：
 *   DSH Client 通过 window.__ModuleLoader__.load({factory(require)}) 加载，
 *   require 只提供 react 与平台模块，不解析插件自己的 node_modules；
 *   浏览器页面也没有可引用的插件静态资源 URL。把库内联进 client.js 是
 *   唯一不依赖外部服务、刷新即可生效的方式。
 *
 * 引擎：docx-preview（官方版）
 *   ⚠️ 曾试过 @file-viewer/docx（Worker 解析加固 fork），但实测它对
 *   「大量手动分页符 + 跨页大表格」的文档会在正确表格前凭空多出空表格
 *   残片（groupByPageBreaks 过滤"无页面内容"页的副作用）。Word 与官方
 *   docx-preview 都正确，所以保真优先，回退到官方引擎。
 *
 * 用法：node scripts/build-docx-preview.mjs
 *   （client.js 里必须有 BEGIN / END 标记注释）
 */
import { build } from 'esbuild'
import { readFileSync, writeFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'

const root = join(dirname(fileURLToPath(import.meta.url)), '..')
const clientPath = join(root, 'lib', 'client.js')

const MAIN_BEGIN = '/* DOCX_PREVIEW_IIFE_BEGIN */'
const MAIN_END = '/* DOCX_PREVIEW_IIFE_END */'

const result = await build({
  entryPoints: [join(root, 'node_modules', 'docx-preview', 'dist', 'docx-preview.mjs')],
  bundle: true,
  write: false,
  format: 'iife',
  globalName: 'DOCX_PREVIEW',
  platform: 'browser',
  target: ['chrome100', 'firefox100', 'safari15'],
  minify: true,
  legalComments: 'none',
  logLevel: 'warning',
})
const iife = result.outputFiles[0].text

const src = readFileSync(clientPath, 'utf8')
const i = src.indexOf(MAIN_BEGIN)
const j = src.indexOf(MAIN_END)
if (i < 0 || j < 0) throw new Error('client.js 里找不到 DOCX_PREVIEW_IIFE 标记对')
const out = src.slice(0, i + MAIN_BEGIN.length) + '\n' + iife + '\n' + src.slice(j)
writeFileSync(clientPath, out)
console.log(`docx-preview IIFE 注入完成：${(iife.length / 1024).toFixed(1)} KB`)
