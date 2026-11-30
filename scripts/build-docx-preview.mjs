/**
 * 把 docx 渲染引擎打成自包含 IIFE，注入到 lib/client.js 的标记区。
 *
 * 为什么内联而不是 npm 依赖 / 外部脚本：
 *   DSH Client 通过 window.__ModuleLoader__.load({factory(require)}) 加载，
 *   require 只提供 react 与平台模块，不解析插件自己的 node_modules；
 *   浏览器页面也没有可引用的插件静态资源 URL。把库内联进 client.js 是
 *   唯一不依赖外部服务、刷新即可生效的方式。
 *
 * 引擎：@file-viewer/docx（docx-preview 的大文档加固 fork）
 *   实测（38MB / 5 万段）证明它值得引入：
 *     · 旧引擎 parseAsync 在主线程 15.7s → 页面冻结 15 秒
 *     · 新引擎 parseAsyncInWorker 10.6s → **主线程不阻塞**，能显示进度
 *   关键配置：只用 Worker 解析，关掉 awaitLayout 动态分页（实测它会让
 *   38MB 文件跑 3 分钟以上），renderDocument 由我们分帧插入。
 *
 * 两个 bundle：
 *   1. DOCX_PREVIEW  —— 主线程 API（parseAsyncInWorker / renderDocument）
 *   2. DOCX_WORKER_SOURCE —— worker 源码，运行时转 blob URL 给 workerFactory
 *
 * 用法：node scripts/build-docx-preview.mjs
 *   （client.js 里必须有 BEGIN / END 两对标记注释）
 */
import { build } from 'esbuild'
import { readFileSync, writeFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'

const root = join(dirname(fileURLToPath(import.meta.url)), '..')
const clientPath = join(root, 'lib', 'client.js')

const MAIN_BEGIN = '/* DOCX_PREVIEW_IIFE_BEGIN */'
const MAIN_END = '/* DOCX_PREVIEW_IIFE_END */'
const WORKER_BEGIN = '/* DOCX_WORKER_SOURCE_BEGIN */'
const WORKER_END = '/* DOCX_WORKER_SOURCE_END */'

const common = {
  bundle: true, write: false, format: 'iife', platform: 'browser',
  target: ['chrome100', 'firefox100', 'safari15'],
  minify: true, legalComments: 'none', logLevel: 'warning',
}

const main = await build({
  ...common,
  entryPoints: [join(root, 'node_modules', '@file-viewer', 'docx', 'dist', 'docx-preview.mjs')],
  globalName: 'DOCX_PREVIEW',
})
const mainCode = main.outputFiles[0].text

const worker = await build({
  ...common,
  entryPoints: [join(root, 'node_modules', '@file-viewer', 'docx', 'dist', 'docx-preview.worker.js')],
})
const workerCode = worker.outputFiles[0].text

let src = readFileSync(clientPath, 'utf8')

// 主线程 bundle
const mi = src.indexOf(MAIN_BEGIN)
const mj = src.indexOf(MAIN_END)
if (mi < 0 || mj < 0) throw new Error('client.js 里找不到 DOCX_PREVIEW_IIFE 标记对')
src = src.slice(0, mi + MAIN_BEGIN.length) + '\n' + mainCode + '\n' + src.slice(mj)

// Worker bundle（标记对首次自动创建，放在主线程 END 之后）
const workerBlock = WORKER_BEGIN + '\nvar DOCX_WORKER_SOURCE = ' + JSON.stringify(workerCode) + ';\n' + WORKER_END
let wi = src.indexOf(WORKER_BEGIN)
let wj = src.indexOf(WORKER_END)
if (wi < 0 || wj < 0) {
  const insertAt = src.indexOf(MAIN_END) + MAIN_END.length
  src = src.slice(0, insertAt) + '\n' + workerBlock + src.slice(insertAt)
} else {
  src = src.slice(0, wi) + workerBlock + src.slice(wj + WORKER_END.length)
}

writeFileSync(clientPath, src)
console.log(`docx 引擎注入完成：主线程 ${(mainCode.length / 1024).toFixed(1)} KB，worker ${(workerCode.length / 1024).toFixed(1)} KB`)
