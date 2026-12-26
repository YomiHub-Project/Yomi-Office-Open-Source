// Yomi-Office v0.2.1 — node run_selftest.js <thư mục web> [ảnh] : chạy #selftest trong Chrome headless
const { launch } = require('./cdp'), http = require('http'), fs = require('fs'), path = require('path');
const root = path.resolve(process.argv[2]), M = { '.js': 'text/javascript', '.html': 'text/html; charset=utf-8', '.css': 'text/css', '.json': 'application/json', '.wasm': 'application/wasm', '.svg': 'image/svg+xml', '.png': 'image/png' };
const srv = http.createServer((q, r) => { let u = decodeURIComponent(q.url.split('?')[0]); if (u === '/') u = '/index.html'; const f = path.join(root, u); if (!f.startsWith(root) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) { r.statusCode = 404; return r.end(); } r.setHeader('content-type', M[path.extname(f)] || 'application/octet-stream'); fs.createReadStream(f).pipe(r); }).listen(0, '127.0.0.1', async () => {
  // chạy 5 phần độc lập cùng lúc, mỗi phần một Chrome riêng
  const parts = (process.env.PARTS || 'core,word,ppt,shared,excel').split(','); const t0 = Date.now(); let P = 0, F = 0, stuck = 0; const shot = process.argv[3];
  await Promise.all(parts.map(async part => {
    const b = await launch(); let done = false;
    b.on((m, p) => { if (m === 'Runtime.consoleAPICalled') { const t = p.args.map(a => a.value).join(' '); if (/^OOSTEST (PASS|FAIL|DONE)/.test(t)) { if (/DONE/.test(t)) { const q = /(\d+) passed, (\d+) failed/.exec(t); P += +q[1]; F += +q[2]; done = true; } else console.log(part + ' ' + t.slice(8, 420)); } } if (m === 'Runtime.exceptionThrown') console.log(part + ' EXC ' + ((p.exceptionDetails.exception || {}).description || p.exceptionDetails.text).slice(0, 300)); });
    await b.goto('http://127.0.0.1:' + srv.address().port + '/index.html#selftest=' + part); while (!done && Date.now() - t0 < 90000) await new Promise(r => setTimeout(r, 200));
    if (!done) { stuck++; console.log('KẸT ' + part); } const lim = p => Promise.race([Promise.resolve(p).catch(() => {}), new Promise(r => setTimeout(r, 8000))]); if (shot && part === 'core') await lim(b.shot(shot)); await lim(b.close());   // ảnh/đóng Chrome có lúc treo
  }));
  console.log('OOSTEST DONE | ' + P + ' passed, ' + F + ' failed, ' + stuck + ' kẹt | ' + Math.round((Date.now() - t0) / 1000) + ' s'); setTimeout(() => process.exit(F || stuck ? 1 : 0), 500);
});
