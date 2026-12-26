// Yomi-Office v0.2.1 — node tour_video.js <web> <thư mục tệp công khai> <thư mục khung>: quay riêng khung ứng dụng (không quay màn hình máy), mở tệp thật và đi qua từng tính năng
const { launch } = require('./cdp'), http = require('http'), fs = require('fs'), path = require('path');
const [root, DOCS, OUT] = process.argv.slice(2).map(p => path.resolve(p)); fs.mkdirSync(OUT, { recursive: true });
const M = { '.js': 'text/javascript', '.html': 'text/html; charset=utf-8', '.css': 'text/css', '.json': 'application/json', '.wasm': 'application/wasm', '.svg': 'image/svg+xml', '.png': 'image/png' };
const sleep = ms => new Promise(r => setTimeout(r, ms));
const srv = http.createServer((q, r) => { let u = decodeURIComponent(q.url.split('?')[0]); if (u === '/') u = '/index.html'; const f = path.join(root, u); if (!f.startsWith(root) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) { r.statusCode = 404; return r.end(); } r.setHeader('content-type', M[path.extname(f)] || 'application/octet-stream'); fs.createReadStream(f).pipe(r); });
srv.listen(0, '127.0.0.1', async () => {
  const b = await launch({ size: '1280,800' }); let n = 0, last = 0; const list = []; let files = [], bad = 0;
  b.on((m, p) => {
    if (m === 'Page.fileChooserOpened') b.send('DOM.setFileInputFiles', { files, backendNodeId: p.backendNodeId }).catch(() => {});
    if (m === 'Page.screencastFrame') { const f = 'c' + String(++n).padStart(5, '0') + '.jpg'; fs.writeFileSync(path.join(OUT, f), Buffer.from(p.data, 'base64')); list.push([f, Date.now()]); b.send('Page.screencastFrameAck', { sessionId: p.sessionId }).catch(() => {}); }
  });
  await b.send('Page.setInterceptFileChooserDialog', { enabled: true });
  await b.send('Page.startScreencast', { format: 'jpeg', quality: 80, maxWidth: 1280, maxHeight: 800 });
  const base = 'http://127.0.0.1:' + srv.address().port + '/index.html';
  const until = async (e, s) => { for (let i = 0; i < s * 5; i++) { try { const v = await b.ev(e); if (v) return v; } catch (x) {} await sleep(200); } return null; };
  const go = async h => { await b.goto('about:blank'); await sleep(150); await b.goto(base + h); await until('!!window.OOS', 20); await sleep(900); };
  const say = async t => { await b.ev(`(()=>{let d=document.getElementById('__cap');if(!d){d=document.createElement('div');d.id='__cap';d.style.cssText='position:fixed;left:50%;bottom:34px;transform:translateX(-50%);background:#111d;color:#fff;font:600 16px Segoe UI;padding:8px 18px;border-radius:8px;z-index:999999;pointer-events:none';document.body.appendChild(d)}d.textContent=${JSON.stringify(t)}})()`); };
  const step = async (name, f) => { try { const r = await f(); if (r === false) throw new Error('không đạt'); console.log('PASS ' + name + (typeof r === 'string' ? ' | ' + r : '')); } catch (e) { bad++; console.log('FAIL ' + name + ' | ' + e.message); } };
  const tabs = async () => { const T = await b.ev(`[...document.querySelectorAll('.rb-tab')].filter(x=>x.offsetParent).length`); for (let i = 1; i < T; i++) { await b.ev(`(()=>{const t=[...document.querySelectorAll('.rb-tab')].filter(x=>x.offsetParent)[${i}];if(t&&!/^Tệp$/.test(t.textContent.trim()))t.click()})()`); await sleep(550); } return T; };
  const openDoc = async f => { files = [path.join(DOCS, f)]; await go(''); await say('Mở tệp: ' + f); await b.send('Runtime.evaluate', { expression: 'OOS.openDialog();1', userGesture: true }); const ok = await until(`OOS.cur&&(OOS.cur.name||'').normalize('NFC').startsWith(${JSON.stringify(f.replace(/\.\w+$/, ''))})?OOS.cur.name:null`, 25); if (!ok) return false; await sleep(1500); return ok; };
  for (const [h, t] of [['', 'Trang chủ 0.2.1'], ['#tool=ai', 'Trợ lý A.I'], ['#tool=scan', 'Quét tài liệu'], ['#new=mathtype', 'Công thức toán'], ['#dex=desktop', 'Bàn làm việc DeX'], ['#dex=presenter', 'Chế độ diễn giả']]) await step(t, async () => { await go(h); await say(t); await sleep(1600); await b.shot(path.join(OUT, 's_' + (h.replace(/[^a-z]/g, '') || 'home') + '.png')); });
  for (const f of ['Word-02 Bao cao dai co muc luc va section ngang.docx', 'Word-06 Da ngon ngu va cong thuc toan.docx', 'Excel-05 Bieu do cot duong tron.xlsx', 'Excel-06 Ham Excel nhieu nhom.xlsx', 'PowerPoint-02 Bang va bieu do.pptx', 'PowerPoint-03 Anh va hinh khoi.pptx']) await step(f, async () => { const ok = await openDoc(f); if (!ok) return false; await say('Đi qua từng thẻ lệnh: ' + f); const T = await tabs(); await b.shot(path.join(OUT, 's_' + f.slice(0, 13).replace(/\W/g, '') + '.png')); return T + ' thẻ lệnh'; });
  await b.send('Page.stopScreencast'); const end = Date.now(); let o = '';
  list.forEach(([f, t], i) => { const d = Math.min(3, Math.max(0.04, ((i + 1 < list.length ? list[i + 1][1] : end) - t) / 1000)); o += `file '${f}'\nduration ${d.toFixed(3)}\n`; }); fs.writeFileSync(path.join(OUT, 'list.txt'), o);
  console.log('khung: ' + n + ', lỗi: ' + bad); await b.close(); srv.close(); setTimeout(() => process.exit(bad ? 1 : 0), 900);
});
