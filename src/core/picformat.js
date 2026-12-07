// v0.2.0: Công cụ Định dạng Ảnh dùng chung Word/Excel/PowerPoint (A6 dùng chung #20, P0): Cắt (theo lề %, theo tỉ lệ, theo hình),
// Nén ảnh, Xóa nền (đơn giản, ngoại tuyến), Đổi ảnh, Đặt lại ảnh, nhập Cao/Rộng giữ tỉ lệ. Chạy hoàn toàn trên máy (canvas), không cần mạng.
// Ảnh gốc giữ ở o.origSrc khi sửa lần đầu → "Đặt lại ảnh" khôi phục.
import { toast, formDlg } from './ui.js';
import { bytesToDataUrl } from './util.js';
import Host from './host.js';

function load(src) { return new Promise((res, rej) => { const im = new Image(); im.onload = () => res(im); im.onerror = () => rej(new Error('Không đọc được ảnh')); im.src = src; }); }
function canvas(w, h) { const c = document.createElement('canvas'); c.width = Math.max(1, Math.round(w)); c.height = Math.max(1, Math.round(h)); return c; }
const isPng = src => /^data:image\/(png|gif|webp)/.test(src || '');
function out(c, src, q) { return isPng(src) ? c.toDataURL('image/png') : c.toDataURL('image/jpeg', q || 0.9); }

// Cắt theo lề phần trăm { l, t, r, b } (0–95)
export async function crop(src, m) {
  const im = await load(src); const W = im.naturalWidth, H = im.naturalHeight;
  const l = W * (m.l || 0) / 100, t = H * (m.t || 0) / 100, w = W - l - W * (m.r || 0) / 100, h = H - t - H * (m.b || 0) / 100;
  if (w < 2 || h < 2) throw new Error('Vùng cắt quá nhỏ');
  const c = canvas(w, h); c.getContext('2d').drawImage(im, l, t, w, h, 0, 0, w, h); return { src: out(c, src), w: c.width, h: c.height };
}
// Cắt giữa theo tỉ lệ (vd 1, 4/3, 16/9)
export async function cropRatio(src, ratio) {
  const im = await load(src); const W = im.naturalWidth, H = im.naturalHeight; let w = W, h = W / ratio; if (h > H) { h = H; w = H * ratio; }
  const c = canvas(w, h); c.getContext('2d').drawImage(im, (W - w) / 2, (H - h) / 2, w, h, 0, 0, w, h); return { src: out(c, src), w: c.width, h: c.height };
}
// Cắt theo hình: ellipse | roundRect | triangle | diamond | hexagon (nền trong suốt → PNG)
export async function cropShape(src, shape) {
  const im = await load(src); const W = im.naturalWidth, H = im.naturalHeight; const c = canvas(W, H); const x = c.getContext('2d');
  x.beginPath();
  if (shape === 'ellipse') { if (x.ellipse) x.ellipse(W / 2, H / 2, W / 2, H / 2, 0, 0, Math.PI * 2); else { x.save(); x.scale(1, H / W); x.arc(W / 2, W / 2, W / 2, 0, Math.PI * 2); x.restore(); } }
  else if (shape === 'roundRect') { const r = Math.min(W, H) * 0.12; x.moveTo(r, 0); x.lineTo(W - r, 0); x.quadraticCurveTo(W, 0, W, r); x.lineTo(W, H - r); x.quadraticCurveTo(W, H, W - r, H); x.lineTo(r, H); x.quadraticCurveTo(0, H, 0, H - r); x.lineTo(0, r); x.quadraticCurveTo(0, 0, r, 0); }
  else if (shape === 'triangle') { x.moveTo(W / 2, 0); x.lineTo(W, H); x.lineTo(0, H); }
  else if (shape === 'diamond') { x.moveTo(W / 2, 0); x.lineTo(W, H / 2); x.lineTo(W / 2, H); x.lineTo(0, H / 2); }
  else { x.moveTo(W * 0.25, 0); x.lineTo(W * 0.75, 0); x.lineTo(W, H / 2); x.lineTo(W * 0.75, H); x.lineTo(W * 0.25, H); x.lineTo(0, H / 2); } // hexagon
  x.closePath(); x.clip(); x.drawImage(im, 0, 0); return { src: c.toDataURL('image/png'), w: W, h: H };
}
// Nén: cạnh dài tối đa maxPx, JPEG chất lượng q (ảnh có nền trong suốt giữ PNG nhưng vẫn thu nhỏ)
export async function compress(src, maxPx, q) {
  const im = await load(src); const W = im.naturalWidth, H = im.naturalHeight; const k = Math.min(1, (maxPx || 1600) / Math.max(W, H));
  const c = canvas(W * k, H * k); const x = c.getContext('2d'); if (!isPng(src)) { x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); } x.drawImage(im, 0, 0, c.width, c.height);
  const r = isPng(src) && hasAlpha(x, c) ? c.toDataURL('image/png') : c.toDataURL('image/jpeg', q || 0.82);
  return { src: r.length < src.length ? r : src, w: c.width, h: c.height, before: src.length, after: Math.min(r.length, src.length) };
}
function hasAlpha(x, c) { try { const d = x.getImageData(0, 0, c.width, c.height).data; for (let i = 3; i < d.length; i += 16) if (d[i] < 250) return true; } catch (e) {} return false; }
// Xóa nền đơn giản: loang từ 4 cạnh, điểm ảnh gần màu nền (sai số tol 0–255) → trong suốt. Hợp với ảnh chụp/logo nền đơn sắc.
export async function removeBackground(src, tol) {
  tol = tol == null ? 40 : tol; const im = await load(src); const W = im.naturalWidth, H = im.naturalHeight;
  const k = Math.min(1, 1600 / Math.max(W, H)); const c = canvas(W * k, H * k); const x = c.getContext('2d'); x.drawImage(im, 0, 0, c.width, c.height);
  const img = x.getImageData(0, 0, c.width, c.height), d = img.data, w = c.width, h = c.height;
  const seen = new Uint8Array(w * h), stack = [];
  const edge = []; for (let i = 0; i < w; i++) { edge.push(i, (h - 1) * w + i); } for (let j = 0; j < h; j++) { edge.push(j * w, j * w + w - 1); }
  // màu nền = trung vị màu các điểm cạnh
  const pick = ch => { const v = edge.map(p => d[p * 4 + ch]).sort((a, b) => a - b); return v[v.length >> 1]; }; const br = pick(0), bg = pick(1), bb = pick(2);
  const near = p => Math.abs(d[p * 4] - br) + Math.abs(d[p * 4 + 1] - bg) + Math.abs(d[p * 4 + 2] - bb) <= tol * 3;
  edge.forEach(p => { if (!seen[p] && near(p)) { seen[p] = 1; stack.push(p); } });
  let n = 0; while (stack.length) { const p = stack.pop(); d[p * 4 + 3] = 0; n++; const px = p % w, py = (p / w) | 0;
    if (px > 0 && !seen[p - 1] && near(p - 1)) { seen[p - 1] = 1; stack.push(p - 1); } if (px < w - 1 && !seen[p + 1] && near(p + 1)) { seen[p + 1] = 1; stack.push(p + 1); }
    if (py > 0 && !seen[p - w] && near(p - w)) { seen[p - w] = 1; stack.push(p - w); } if (py < h - 1 && !seen[p + w] && near(p + w)) { seen[p + w] = 1; stack.push(p + w); } }
  x.putImageData(img, 0, 0); return { src: c.toDataURL('image/png'), removed: n / (w * h) };
}

// Nhóm Ribbon "Công cụ Ảnh" dùng chung. getO() trả đối tượng ảnh đang chọn ({src,w,h}); mutate(label, fn) ghi có hoàn tác.
export function pictureToolsGroup(getO, mutate) {
  const run = (label, job) => async () => {
    const o = getO(); if (!o || !o.src) return toast('Chọn một ảnh', 'err');
    try { const r = await job(o); if (!r) return; mutate(label, () => { if (!o.origSrc) o.origSrc = o.src; o.src = r.src; if (r.keepSize !== true && r.w && r.h) o.h = Math.round(o.w * r.h / r.w); /* cắt: giữ chiều rộng, chiều cao theo tỉ lệ mới */ }); if (r.msg) toast(r.msg); }
    catch (e) { toast(label + ': ' + e.message, 'err'); }
  };
  const ask = () => formDlg('Cắt ảnh (phần trăm mỗi cạnh)', [{ key: 'l', type: 'number', label: 'Trái %', value: 0 }, { key: 't', type: 'number', label: 'Trên %', value: 0 }, { key: 'r', type: 'number', label: 'Phải %', value: 0 }, { key: 'b', type: 'number', label: 'Dưới %', value: 0 }], { cols: true });
  return { label: 'Công cụ Ảnh', items: [
    { type: 'drop', big: true, label: 'Cắt', icon: 'crop', menu: () => [
      { label: 'Cắt theo lề…', run: run('Cắt ảnh', async o => { const v = await ask(); if (!v) return null; return crop(o.src, { l: +v.l, t: +v.t, r: +v.r, b: +v.b }); }) },
      { label: 'Tỉ lệ 1:1 (vuông)', run: run('Cắt 1:1', o => cropRatio(o.src, 1)) }, { label: 'Tỉ lệ 4:3', run: run('Cắt 4:3', o => cropRatio(o.src, 4 / 3)) }, { label: 'Tỉ lệ 16:9', run: run('Cắt 16:9', o => cropRatio(o.src, 16 / 9)) },
      { label: 'Cắt theo hình', sub: [['ellipse', 'Elip/Tròn'], ['roundRect', 'Chữ nhật bo góc'], ['triangle', 'Tam giác'], ['diamond', 'Hình thoi'], ['hexagon', 'Lục giác']].map(s => ({ label: s[1], run: run('Cắt theo hình', async o => Object.assign(await cropShape(o.src, s[0]), { keepSize: true })) })) }
    ] },
    { type: 'col', items: [
      { type: 'btn', label: 'Nén ảnh', icon: 'minimize-2', run: run('Nén ảnh', async o => { const r = await compress(o.src, 1600, 0.82); r.keepSize = true; r.msg = 'Đã nén: ' + Math.round(r.before * 0.75 / 1024) + ' KB → ' + Math.round(r.after * 0.75 / 1024) + ' KB'; return r; }) },
      { type: 'btn', label: 'Xóa nền', icon: 'eraser', run: run('Xóa nền', async o => { const r = await removeBackground(o.src, 40); r.keepSize = true; r.msg = 'Đã xóa ' + Math.round(r.removed * 100) + '% nền (nền đơn sắc). Không vừa ý: Hoàn tác (Ctrl+Z).'; return r; }) },
      { type: 'btn', label: 'Đổi ảnh', icon: 'image-plus', run: run('Đổi ảnh', async o => { const f = (await Host.openFiles('image/*', false) || [])[0]; if (!f) return null; const ext = (f.name.split('.').pop() || 'png').toLowerCase(); return { src: bytesToDataUrl(f.bytes, 'image/' + (ext === 'jpg' ? 'jpeg' : ext)), keepSize: true }; }) }
    ] },
    { type: 'col', items: [
      { type: 'btn', label: 'Đặt lại ảnh', icon: 'rotate-ccw', run: () => { const o = getO(); if (!o || !o.origSrc) return toast('Ảnh chưa bị sửa'); mutate('Đặt lại ảnh', () => { o.src = o.origSrc; delete o.origSrc; o.filter = ''; }); } },
      { type: 'btn', label: 'Kích thước…', icon: 'scaling', run: async () => { const o = getO(); if (!o) return toast('Chọn một ảnh', 'err'); const v = await formDlg('Kích thước ảnh', [{ key: 'h', type: 'number', label: 'Cao (px)', value: Math.round(o.h) }, { key: 'w', type: 'number', label: 'Rộng (px)', value: Math.round(o.w) }, { key: 'lock', type: 'checkbox', label: 'Khóa tỉ lệ', value: true }]); if (!v) return; const nh = +v.h || o.h, nw = +v.w || o.w; mutate('Kích thước', () => { if (v.lock) { if (nw !== Math.round(o.w)) { o.h = Math.round(o.h * nw / o.w); o.w = nw; } else { o.w = Math.round(o.w * nh / o.h); o.h = nh; } } else { o.w = nw; o.h = nh; } }); } }
    ] }
  ] };
}
