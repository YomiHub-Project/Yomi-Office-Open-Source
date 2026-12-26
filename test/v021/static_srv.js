// Yomi-Office v0.1.9 — máy chủ tĩnh cho kiểm thử headless: node static_srv.js <thư mục web> <cổng> [thư mục tệp thử → /_t/]
const http = require('http'), fs = require('fs'), path = require('path');
const [root, port, tdir] = [process.argv[2], +process.argv[3] || 8799, process.argv[4]];
const MIME = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript', '.css': 'text/css', '.json': 'application/json', '.png': 'image/png', '.svg': 'image/svg+xml', '.wasm': 'application/wasm', '.woff2': 'font/woff2', '.traineddata': 'application/octet-stream' };
http.createServer((req, res) => {
  let u = decodeURIComponent(req.url.split('?')[0].split('#')[0]); if (u === '/') u = '/index.html';
  const base = (tdir && u.indexOf('/_t/') === 0) ? tdir : root; const rel = (base === tdir) ? u.slice(3) : u;
  const f = path.resolve(base, '.' + rel);
  if (f.indexOf(path.resolve(base)) !== 0 || !fs.existsSync(f) || fs.statSync(f).isDirectory()) { res.writeHead(404); return res.end('404'); }
  res.writeHead(200, { 'Content-Type': MIME[path.extname(f).toLowerCase()] || 'application/octet-stream' }); fs.createReadStream(f).pipe(res);
}).listen(port, '127.0.0.1', () => console.log('serving ' + root + ' on ' + port));
