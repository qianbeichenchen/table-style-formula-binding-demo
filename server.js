const http = require('node:http')
const fs = require('node:fs')
const path = require('node:path')
const { unzipSync, zipSync, strFromU8, strToU8 } = require('fflate')

const projectRoot = __dirname
const publicRoot = path.join(projectRoot, 'public')
const localFiles = new Set([
  '删除多余的样式.sjs',
  'data_50.json',
  'data_100.json',
  'data_200.json',
  'data_500.json'
])
const port = Number(process.env.PORT || 5178)
const mime = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8'
}

function resolveFile(urlPath) {
  const pathname = decodeURIComponent(urlPath === '/' ? '/index.html' : urlPath)
  if (pathname.startsWith('/local-files/')) {
    const name = pathname.slice('/local-files/'.length)
    return localFiles.has(name) ? path.join(projectRoot, 'docs', 'files', name) : null
  }
  const isNodeModule = pathname.startsWith('/node_modules/')
  const base = isNodeModule ? projectRoot : publicRoot
  const relativePath = isNodeModule ? pathname.slice(1) : pathname.replace(/^\/+/, '')
  const filePath = path.resolve(base, relativePath)
  return filePath === base || filePath.startsWith(`${base}${path.sep}`) ? filePath : null
}

http.createServer((req, res) => {
  const requestUrl = new URL(req.url, `http://127.0.0.1:${port}`)
  if (requestUrl.pathname === '/local-template.sjs') {
    const rows = requestUrl.searchParams.get('rows') || '50'
    if (!['50', '100', '200', '500'].includes(rows)) {
      res.writeHead(400)
      res.end('Unsupported data size')
      return
    }
    fs.readFile(path.join(projectRoot, 'docs', 'files', '删除多余的样式.sjs'), (error, source) => {
      if (error) { res.writeHead(404); res.end('Local template not found'); return }
      try {
        // 仅在响应内生成测试副本，避免导入时原 getColumns 等接口先于页面代码执行。
        const entries = unzipSync(source)
        const workbook = JSON.parse(strFromU8(entries['workbook.json']))
        let found = false
        for (const table of workbook.lossless.dataManager.tables) {
          const options = table.dataSourceOption
          if (!options) continue
          options.autoSync = false
          delete options.remote
          options.data = []
          if (table.name === '3.5 运营方资产折旧测算表-账面资产') {
            found = true
            delete options.data
            options.remote = { read: { url: `http://127.0.0.1:${port}/local-files/data_${rows}.json`, method: 'GET' } }
          }
        }
        if (!found) throw new Error('Target table missing')
        entries['workbook.json'] = strToU8(JSON.stringify(workbook))
        res.writeHead(200, { 'Content-Type': 'application/octet-stream', 'Cache-Control': 'no-store' })
        res.end(Buffer.from(zipSync(entries, { level: 1 })))
      } catch (error) {
        res.writeHead(500)
        res.end('Unable to prepare local template')
      }
    })
    return
  }
  const filePath = resolveFile(requestUrl.pathname)
  if (!filePath) {
    res.writeHead(403)
    res.end('Forbidden')
    return
  }

  fs.readFile(filePath, (error, data) => {
    if (error) {
      res.writeHead(404)
      res.end('Not found')
      return
    }
    res.writeHead(200, {
      'Content-Type': mime[path.extname(filePath).toLowerCase()] || 'application/octet-stream',
      'Cache-Control': 'no-store'
    })
    res.end(data)
  })
}).listen(port, '127.0.0.1', () => {
  console.log(`Table 样式与公式继承 Demo: http://localhost:${port}`)
})
