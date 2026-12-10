const http = require('node:http')
const fs = require('node:fs')
const path = require('node:path')

const projectRoot = __dirname
const publicRoot = path.join(projectRoot, 'public')
const port = Number(process.env.PORT || 5179)
const mime = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8'
}

function resolveFile(urlPath) {
  const pathname = decodeURIComponent(urlPath === '/' ? '/index.html' : urlPath)
  const isNodeModule = pathname.startsWith('/node_modules/')
  const base = isNodeModule ? projectRoot : publicRoot
  const relativePath = isNodeModule ? pathname.slice(1) : pathname.replace(/^\/+/, '')
  const filePath = path.resolve(base, relativePath)
  return filePath === base || filePath.startsWith(`${base}${path.sep}`) ? filePath : null
}

http.createServer((req, res) => {
  const filePath = resolveFile(new URL(req.url, `http://localhost:${port}`).pathname)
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
