/**
 * 把 PDF.js 打成自包含 IIFE，注入到 lib/client.js 的标记区。
 *
 * 为什么内联：
 *   DSH Client 通过 window.__ModuleLoader__.load({factory(require)}) 加载，
 *   require 只提供 react 与平台模块，不解析插件自己的 node_modules；
 *   浏览器页面也没有可引用的插件静态资源 URL。和 docx-preview 一样，
 *   内联是唯一刷新即生效的方式（dsh-univer-office 也是 1MB 级内联 bundle）。
 *
 * 两个 bundle：
 *   1. PDFJS       —— 主线程 API（getDocument / getPage / render）
 *   2. Worker 源码  —— 转成 blob URL 后交给 GlobalWorkerOptions.workerSrc
 *
 * 为什么 worker 也要内联：
 *   PDF.js 默认从 CDN 或相对路径加载 worker。插件没有静态资源目录，
 *   而且跨域 CDN 在 DSH 的 CSP 下未必可用。把 worker 打包成 IIFE 文本、
 *   运行时 new Blob([...]) 造出 blob: URL，是零外部依赖的做法。
 *
 * 用法：node scripts/build-pdfjs.mjs
 *   （client.js 里必须存在 BEGIN / END 两个标记注释）
 */
import { build } from 'esbuild'
import { readFileSync, writeFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'

const root = join(dirname(fileURLToPath(import.meta.url)), '..')
const clientPath = join(root, 'lib', 'client.js')

const BEGIN = '/* PDFJS_IIFE_BEGIN */'
const END = '/* PDFJS_IIFE_END */'

const common = {
  bundle: true,
  write: false,
  format: 'iife',
  platform: 'browser',
  target: ['chrome100', 'firefox100', 'safari15'],
  minify: true,
  legalComments: 'none',
  logLevel: 'warning',
}

// 主线程 API
const main = await build({
  ...common,
  entryPoints: [join(root, 'node_modules', 'pdfjs-dist', 'build', 'pdf.mjs')],
  globalName: 'PDFJS',
})
const mainCode = main.outputFiles[0].text

// Worker：也打成 IIFE，运行时用 blob URL 加载
const worker = await build({
  ...common,
  entryPoints: [join(root, 'node_modules', 'pdfjs-dist', 'build', 'pdf.worker.mjs')],
  // worker 不需要 globalName，它是自执行脚本
})
const workerCode = worker.outputFiles[0].text

// 注入时必须先转成字符串字面量，避免 </script> 之类破坏宿主页面
const workerLiteral = JSON.stringify(workerCode)

const block = [
  BEGIN,
  mainCode,
  // 暴露一个全局：把 worker 源码变成 blob URL 并设置给 PDF.js
  'var PDFJS_WORKER_SOURCE = ' + workerLiteral + ';',
  END,
].join('\n')

const src = readFileSync(clientPath, 'utf8')
const i = src.indexOf(BEGIN)
const j = src.indexOf(END)
if (i < 0 || j < 0 || j <= i) throw new Error('client.js 里找不到 PDFJS_IIFE 标记对')
const out = src.slice(0, i) + block + src.slice(j + END.length)
writeFileSync(clientPath, out)

console.log(
  `PDF.js 注入完成：主线程 ${(mainCode.length / 1024).toFixed(1)} KB，worker ${(workerCode.length / 1024).toFixed(1)} KB`,
)
