// Tiny static server for the browser checks: node tests/serve.js  ->  http://localhost:8765/
const http = require('http'), fs = require('fs'), path = require('path');
const root = path.join(__dirname, '..');
http.createServer((req, res) => {
  const u = decodeURIComponent(req.url.split('?')[0]);
  const f = path.join(root, u === '/' ? 'record-check.html' : u);
  if (!f.startsWith(root) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) { res.writeHead(404); return res.end('not found'); }
  res.writeHead(200, { 'Content-Type': f.endsWith('.html') ? 'text/html; charset=utf-8' : 'application/octet-stream' });
  fs.createReadStream(f).pipe(res);
}).listen(8765, '127.0.0.1', () => console.log('http://localhost:8765/'));
