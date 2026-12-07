// v0.2.0: In nâng cao dùng chung (A6 dùng chung #3, P0): phạm vi trang (tất cả / trang hiện tại / "1-3,5" / chỉ lẻ / chỉ chẵn),
// số trang trên một tờ (1, 2, 4, 6, 9), in 2 mặt thủ công (lẻ trước, chẵn sau). Bản sao, ghép bộ, 2 mặt tự động, chọn máy in: hộp thoại in hệ thống.
// Áp dụng cho tài liệu có trang tách rời khi in: Excel (.xl-pg), PowerPoint (.pslide), PDF (.pdf-print-sheet). Word (văn bản chảy) chọn trang trong hộp thoại hệ thống.
import { h } from './util.js';
const SEL = '.xl-pg, .pslide, .pdf-print-sheet';
export function defaults() { return { range: 'all', custom: '', perSheet: 1, current: 0 }; }
export function parseRange(txt, n) {
  const out = []; String(txt || '').split(/[,;]\s*/).forEach(part => { const m = /^\s*(\d+)\s*(?:-\s*(\d+))?\s*$/.exec(part); if (!m) return; let a = +m[1], b = m[2] ? +m[2] : a; if (a > b) { const t = a; a = b; b = t; } for (let i = Math.max(1, a); i <= Math.min(n, b); i++) if (out.indexOf(i) < 0) out.push(i); });
  return out.sort((x, y) => x - y);
}
export function pickPages(opt, n) {
  const all = []; for (let i = 1; i <= n; i++) all.push(i);
  if (opt.range === 'current') return [Math.min(n, Math.max(1, (opt.current || 0) + 1))];
  if (opt.range === 'custom') { const r = parseRange(opt.custom, n); return r.length ? r : all; }
  if (opt.range === 'odd') return all.filter(i => i % 2 === 1);
  if (opt.range === 'even') return all.filter(i => i % 2 === 0);
  return all;
}
// Sau khi renderPrint: ẩn trang không in, gộp N trang/tờ. Trả số trang sẽ in (hoặc -1 nếu tài liệu không có trang tách rời).
export function applyToArea(area, opt) {
  const pages = Array.prototype.slice.call(area.querySelectorAll(SEL)); if (!pages.length) return -1;
  const keep = pickPages(opt, pages.length); pages.forEach((p, i) => { if (keep.indexOf(i + 1) < 0) p.parentNode.removeChild(p); });
  const N = +opt.perSheet || 1; if (N <= 1) return keep.length;
  const cols = N === 2 ? 1 : N === 4 ? 2 : N === 6 ? 2 : 3, rows = Math.ceil(N / cols);
  const left = Array.prototype.slice.call(area.querySelectorAll(SEL)); const first = left[0]; if (!first) return 0;
  const W = first.offsetWidth || 1123, H = first.offsetHeight || 794; const k = Math.min(1 / cols, 1 / rows) * 0.96;
  for (let i = 0; i < left.length; i += N) {
    const sheet = h('div.print-nup', { style: { width: W + 'px', height: H + 'px', display: 'grid', gridTemplateColumns: 'repeat(' + cols + ', 1fr)', gridTemplateRows: 'repeat(' + rows + ', 1fr)', alignItems: 'center', justifyItems: 'center', pageBreakAfter: 'always', breakAfter: 'page', overflow: 'hidden' } });
    left[i].parentNode.insertBefore(sheet, left[i]);
    left.slice(i, i + N).forEach(p => { const cell = h('div', { style: { width: (W * k) + 'px', height: (H * k) + 'px', overflow: 'hidden', border: '1px solid #ccc', position: 'relative' } }); p.style.webkitTransform = p.style.transform = 'scale(' + k + ')'; p.style.transformOrigin = '0 0'; p.style.pageBreakAfter = 'auto'; p.style.breakAfter = 'auto'; cell.appendChild(p); sheet.appendChild(cell); });
  }
  return Math.ceil(keep.length / N);
}
// Bảng tùy chọn trong Backstage › In
export function panel(opt, onChange) {
  const sel = (label, key, options) => { const s = h('select', options.map(o => h('option', { value: o[0] }, o[1]))); s.value = String(opt[key]); s.addEventListener('change', () => { opt[key] = /^\d+$/.test(s.value) ? +s.value : s.value; cust.style.display = opt.range === 'custom' ? '' : 'none'; onChange && onChange(); }); return h('label.print-opt', h('span', label), s); };
  const cust = h('input', { type: 'text', placeholder: 'vd 1-3, 5, 8-10', value: opt.custom || '', style: { display: opt.range === 'custom' ? '' : 'none' } }); cust.addEventListener('input', () => { opt.custom = cust.value; onChange && onChange(); });
  return h('div.print-adv',
    sel('Phạm vi', 'range', [['all', 'In tất cả các trang'], ['current', 'In trang hiện tại'], ['custom', 'Phạm vi tùy chỉnh…'], ['odd', 'Chỉ in trang lẻ'], ['even', 'Chỉ in trang chẵn']]), cust,
    sel('Số trang mỗi tờ', 'perSheet', [['1', '1 trang/tờ'], ['2', '2 trang/tờ'], ['4', '4 trang/tờ'], ['6', '6 trang/tờ'], ['9', '9 trang/tờ']]),
    h('div.muted', 'In 2 mặt thủ công: in "Chỉ trang lẻ", lật giấy, rồi in "Chỉ trang chẵn". Bản sao, ghép bộ, 2 mặt tự động và máy in: chọn trong hộp thoại in của hệ thống.'));
}
