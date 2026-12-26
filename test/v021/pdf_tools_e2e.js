// Yomi-Office v0.2.1 — node pdf_tools_e2e.js <web> <a.pdf> <b.pdf> <anh.png> <thư mục ảnh>: bấm nút PDF thật với tệp thật
const { launch } = require('./cdp'), http = require('http'), fs = require('fs'), path = require('path');
const [root, A, B, IMG, OUT] = process.argv.slice(2).map(p => path.resolve(p));
const M = { '.js': 'text/javascript', '.html': 'text/html; charset=utf-8', '.css': 'text/css', '.json': 'application/json', '.wasm': 'application/wasm', '.svg': 'image/svg+xml', '.png': 'image/png' };
const sleep = ms => new Promise(r => setTimeout(r, ms));
const srv = http.createServer((q, r) => { let u = decodeURIComponent(q.url.split('?')[0]); if (u === '/') u = '/index.html'; const f = path.join(root, u); if (!f.startsWith(root) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) { r.statusCode = 404; return r.end(); } r.setHeader('content-type', M[path.extname(f)] || 'application/octet-stream'); fs.createReadStream(f).pipe(r); });
srv.listen(0, '127.0.0.1', async () => {
  let bad = 0; const b = await launch(); let files = [];
  b.on((m, p) => { if (m === 'Page.fileChooserOpened') b.send('DOM.setFileInputFiles', { files, backendNodeId: p.backendNodeId }).catch(e => console.log('chooser', e.message)); });
  await b.send('Page.setInterceptFileChooserDialog', { enabled: true });
  const until = async (e, s) => { for (let i = 0; i < s * 4; i++) { try { const v = await b.ev(e); if (v) return v; } catch (x) {} await sleep(250); } return null; };
  const tap = async t => { const r = await b.send('Runtime.evaluate', { userGesture: true, returnByValue: true, expression: `(()=>{const T=${JSON.stringify(t)};const n=[...document.querySelectorAll('button,.rb-btn,.rb-item,.menu-item,.ctx-item,[role=menuitem],.rb-tab')].filter(x=>x.offsetParent&&x.textContent.replace(/\\s+/g,"").startsWith(T.replace(/\\s+/g,""))).sort((x,y)=>x.textContent.length-y.textContent.length)[0];if(!n)return false;n.click();return true})()` }); if (!r.result.value) console.log('   không thấy nút:', t); await sleep(400); return r.result.value; };
  const pages = `(window.OOS&&OOS.cur&&OOS.cur.pdf)?OOS.cur.pdf.numPages:0`;
  const chk = async (n, ok, d) => { if (!ok) bad++; console.log((ok ? 'PASS ' : 'FAIL ') + n + ' | ' + d); await b.shot(path.join(OUT, n.split(' ')[0] + '.png')); };
  const blob = async (re, s) => until(`(async()=>{const x=(window.__dl||[]).filter(d=>${re}.test(d.type+d.size)).pop();if(!x)return null;const u=new Uint8Array(await x.arrayBuffer());let n=0,s='';for(let i=0;i<u.length-4;i++)if(u[i]==80&&u[i+1]==75&&u[i+2]==1&&u[i+3]==2)n++;return JSON.stringify({type:x.type,size:x.size,entries:n})})()`, s);
  const fresh = async () => { await b.goto('about:blank'); await sleep(200); await b.goto('http://127.0.0.1:' + srv.address().port + '/index.html#new=pdf'); await until(`document.body&&/Ghép PDF/.test(document.body.innerText)`, 20); await b.ev(`(()=>{window.__dl=[];const o=URL.createObjectURL.bind(URL);URL.createObjectURL=x=>{if(x&&x.size)__dl.push(x);return o(x)};})()`); };
  try {
    await fresh(); files = [A, B]; await tap('Ghép PDF'); let n = await until(pages, 20); const na = n; await chk('20_pdf_ghep', n >= 2, 'số trang sau khi ghép 2 tệp: ' + n);
    await b.ev('__dl.length=0'); await tap('Chuyển đổi'); await tap('PDF → Ảnh'); await tap('PNG'); let z = JSON.parse(await blob('/zip/', 30) || '{}'); await chk('21_pdf_sang_anh', z.entries === na, JSON.stringify(z));
    await b.ev('__dl.length=0'); await tap('Công cụ'); await tap('Trích ảnh'); z = JSON.parse(await blob('/zip/', 20) || '{}'); await chk('22_pdf_trich_anh', z.entries >= 1, JSON.stringify(z));
    await fresh(); files = [IMG]; await tap('Ảnh → PDF'); n = await until(pages, 20); await chk('23_anh_sang_pdf', n === 1, 'số trang: ' + n);
    await tap('OCR nhận dạng chữ'); await sleep(500); await b.shot(path.join(OUT, '24a_ocr_hop_thoai.png')); (await tap('OK')) || (await tap('Đồng ý')) || (await tap('Áp dụng'));
    const t = await until(`(()=>{const o=OOS.cur.ocrText||{};return o[0]||null})()`, 45); await sleep(800); await chk('24_ocr', !!t && /VIỆT NAM/i.test(t) && /Hạnh phúc/i.test(t), JSON.stringify((t || '').slice(0, 220)));
  } catch (e) { bad++; console.log('LỖI ' + e.message); }
  await b.close(); srv.close(); console.log('XONG, lỗi: ' + bad); setTimeout(() => process.exit(bad ? 1 : 0), 900);
});
