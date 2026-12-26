// v0.2.1: hợp nhất hình, sửa điểm uốn, mực thành hình, khoanh vùng, phát lại nét vẽ, ngăn Chọn (PowerPoint), ngăn Bảng tạm, dòng chữ ký, kiểm tra tương thích
import { h, ic, uid, esc, $, $$ } from './util.js';
import { toast, dialog, formDlg } from './ui.js';
import * as G from './geom.js';

// ---- lớp trung gian cho PowerPoint / Excel
const list = d => d.kind === 'excel' ? d.wb.cur.objects : d.slide.objects;
const change = (d, t, fn) => { if (d.kind === 'excel') d.objects.mutate(t, fn); else d.change(t, fn); };
const curObj = d => d.kind === 'excel' ? d.objects.selected : d.selectedObj;
const picked = d => { const L = list(d), m = d.kind === 'excel' ? L.filter(o => (d.objects.selectedIds || []).indexOf(o.id) >= 0) : (d.multi || []).filter(o => L.indexOf(o) >= 0); return m.length ? m : curObj(d) ? [curObj(d)] : []; };
const elOf = (d, o) => (d.kind === 'excel' ? d.objects.inner : d.canvas).querySelector('[data-id="' + o.id + '"]');
const isGeo = o => o && o.type === 'shape' && !/^(line|arrowLine)$/.test(o.shape);
const setCur = (d, o) => { if (d.kind === 'excel') { d.objects.selected = o; d.objects.selectedIds = o ? [o.id] : []; d.objects.render(); d.updateContextualTabs && d.updateContextualTabs(); } else { d.selectedObj = o; d.multi = []; d.renderSlide(); d.onSelection(); } };

export const MERGE = [['union', 'Hợp (Union)'], ['combine', 'Kết hợp (Combine)'], ['fragment', 'Phân mảnh (Fragment)'], ['intersect', 'Giao (Intersect)'], ['subtract', 'Trừ (Subtract)']];
export function doMerge(d, L, kind) {
  const base = L[0], r = G.mergeShapes(L, kind); if (!r.length) { toast('Các hình không có phần chung', 'err'); return null; } const all = list(d), at = Math.max.apply(null, L.map(o => all.indexOf(o))); const N = r.map(g => { const o = JSON.parse(JSON.stringify(base)); delete o.rot; delete o.grp; return Object.assign(o, g, { id: uid('o') }); });
  if (N.length > 1) N.slice(1).forEach(o => { delete o.text; }); change(d, 'Hợp nhất hình', () => { const a = list(d), rest = a.slice(0, at + 1).filter(o => !L.some(q => q.id === o.id)).concat(N, a.slice(at + 1)); a.length = 0; rest.forEach(o => a.push(o)); }); setCur(d, list(d).find(o => o.id === N[0].id)); return N;
}
export async function mergeCmd(d, kind) {
  let L = picked(d).filter(isGeo); if (L.length < 2) { const A = list(d).filter(isGeo); if (A.length < 2) return toast('Cần ít nhất hai hình trên trang', 'err'); const cb = A.map(o => h('input', { type: 'checkbox', checked: L.indexOf(o) >= 0 })); const ok = await dialog({ title: 'Chọn hình để hợp nhất', width: 420, body: h('div', { style: { maxHeight: '55vh', overflow: 'auto' } }, A.map((o, i) => h('label.chk', cb[i], h('span', nameOf(o, list(d).indexOf(o)))))), buttons: [{ label: 'Hủy', value: false }, { label: 'Hợp nhất', value: true, primary: true }] }); if (!ok) return; L = A.filter((o, i) => cb[i].checked); }
  if (L.length < 2) return toast('Hãy chọn từ hai hình trở lên', 'err'); const c = curObj(d); if (c && L.indexOf(c) > 0) L = [c].concat(L.filter(o => o !== c)); doMerge(d, L, kind);
}
export const mergeMenu = d => MERGE.map(m => ({ label: m[1], run: () => mergeCmd(d, m[0]) }));
export function editPointsCmd(d) {
  const o = curObj(d); if (!isGeo(o)) return toast('Hãy chọn một hình (không phải đường thẳng)', 'err'); const el = elOf(d, o); if (!el) return; toast('Kéo điểm đen để uốn hình, bấm điểm tròn để thêm, bấm đúp để xóa. Nhấn Esc hoặc bấm ra ngoài khi xong.', 'info', 5000);
  return G.editPoints(o, el, r => { if (!r) return; const id = o.id; change(d, 'Sửa điểm uốn', () => { const t = list(d).find(x => x.id === id); if (t) Object.assign(t, r); }); });
}

// ---- mực
export const strokesOf = d => d.kind === 'excel' ? d.wb.cur.ink : d.kind === 'ppt' ? (d.slide.ink = d.slide.ink || []) : (d.wordInk = d.wordInk || []);
export function inkToShape(d) {
  const S = strokesOf(d), sel = S.filter(s => s.sel), src = sel.length ? sel : S.filter(s => !s.hl); if (!src.length) return toast('Chưa có nét vẽ nào', 'err'); let n = 0;
  if (d.kind === 'word') { d.pushHistory(); src.forEach(s => { const c = G.cleanStroke(s.pts); if (c) { s.pts = c; s.poly = true; n++; } }); d.pushHistory(); d.markDirty(); d.renderInk(); }
  else { const add = [], used = []; src.forEach(s => { const r = G.recognize(s.pts); if (!r) return; n++; used.push(s); const o = { id: uid('o'), type: 'shape', shape: r.shape, x: r.x, y: r.y, w: r.w, h: r.h, fill: 'none', stroke: s.color, strokeW: s.width }; if (r.rot) o.rot = r.rot; if (r.line) o.fill = s.color; add.push(o); }); if (n) { const run = () => { add.forEach(o => list(d).push(o)); }; if (d.kind === 'excel') { const s = d.wb.cur, i0 = JSON.stringify(s.ink), o0 = JSON.stringify(s.objects); run(); s.ink = s.ink.filter(x => used.indexOf(x) < 0); const i1 = JSON.stringify(s.ink), o1 = JSON.stringify(s.objects), set = (i, o) => () => { s.ink = JSON.parse(i); s.objects = JSON.parse(o); d.objects.selected = null; d.objects.render(); }; d.undoStack.push({ label: 'Mực thành hình', undo: set(i0, o0), redo: set(i1, o1), sheet: s }); d.redoStack = []; d.markDirty(); d.objects.render(); } else d.change('Mực thành hình', () => { run(); d.slide.ink = d.slide.ink.filter(x => used.indexOf(x) < 0); }); } }
  toast(n ? 'Đã chuyển ' + n + '/' + src.length + ' nét thành hình' : 'Không nhận ra hình nào', n ? 'ok' : 'err'); return n;
}
export const inkSvg = d => d.kind === 'excel' ? d.objects.inkSvg : d._inkSvg;
export function replayInk(d) {
  const svg = inkSvg(d); if (!svg || !strokesOf(d).length) return toast('Chưa có nét vẽ nào', 'err'); d.inkHidden = false; (d.renderInk ? d.renderInk() : d.objects.renderInk()); setTimeout(() => { const P = $$('path[data-i]', svg); let t = 0; P.forEach(p => { const L = p.getTotalLength ? p.getTotalLength() : 0, ms = Math.max(200, Math.min(1500, L * 2)); p.style.strokeDasharray = L + ' ' + (L + 50); p.style.strokeDashoffset = L; setTimeout(() => { p.style.transition = p.style.webkitTransition = 'stroke-dashoffset ' + ms + 'ms linear'; p.style.strokeDashoffset = 0; setTimeout(() => { p.style.strokeDasharray = p.style.strokeDashoffset = p.style.transition = p.style.webkitTransition = ''; }, ms + 60); }, t); t += ms + 80; }); }, 60);
}

// ---- ngăn Chọn cho PowerPoint
const T = { text: 'Hộp chữ', shape: 'Hình', image: 'Ảnh', chart: 'Biểu đồ', table: 'Bảng', equation: 'Phương trình', video: 'Âm thanh/Video' };
export const nameOf = (o, i) => o.name && o.type !== 'video' ? o.name : (T[o.type] || o.type) + ' ' + (i + 1) + (o.html || o.text ? ': ' + String(o.html || o.text).replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').trim().slice(0, 24) : '');
export function pptPane(d, force) {
  const old = $('.pp-selpane', d.el); if (old) { old.remove(); if (!force) return null; } const body = h('div.pane-body'), pane = h('div.pane.pp-selpane', h('div.pane-head', h('span.t', 'Ngăn Chọn'), h('button.pane-x', { title: 'Đóng', onclick: () => pane.remove() }, ic('x', 16))), body);
  const btn = (t, i, fn) => h('button.btn', { title: t, onclick: e => { e.stopPropagation(); fn(); draw(); } }, ic(i, 14)), draw = () => {
    body.innerHTML = ''; const L = d.slide.objects; body.appendChild(h('div', { style: { display: 'flex', gap: '6px', marginBottom: '8px' } }, h('button.btn', { onclick: () => { d.change('Hiện tất cả', () => L.forEach(o => { delete o.hidden; })); draw(); } }, 'Hiện tất cả'), h('button.btn', { onclick: () => { d.change('Ẩn tất cả', () => L.forEach(o => { o.hidden = true; })); draw(); } }, 'Ẩn tất cả'))); if (!L.length) body.appendChild(h('div.muted', 'Trang chưa có đối tượng nào.'));
    for (let i = L.length - 1; i >= 0; i--) { const o = L[i], on = d.selectedObj === o || (d.multi || []).indexOf(o) >= 0; body.appendChild(h('div.cm-card', { style: { display: 'flex', alignItems: 'center', gap: '4px', padding: '5px 6px', background: on ? '#fbe9e3' : '' } }, h('span', { style: { flex: '1', cursor: 'pointer', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', opacity: o.hidden ? 0.5 : 1 }, onclick: () => { d.selectedObj = o; d.renderSlide(); d.onSelection(); draw(); } }, nameOf(o, i)), btn(o.hidden ? 'Hiện' : 'Ẩn', o.hidden ? 'eye-off' : 'eye', () => d.change('Ẩn/hiện', () => { if (o.hidden) delete o.hidden; else o.hidden = true; })), btn('Lên trên', 'arrow-up', () => { if (i < L.length - 1) d.change('Thứ tự', () => { L.splice(i, 1); L.splice(i + 1, 0, o); }); }), btn('Xuống dưới', 'arrow-down', () => { if (i) d.change('Thứ tự', () => { L.splice(i, 1); L.splice(i - 1, 0, o); }); }))); }
  }; pane._draw = draw; draw(); d.el.appendChild(pane); return pane;
}

// ---- ngăn Bảng tạm: 24 mục gần nhất sao chép trong ứng dụng (chỉ giữ trong bộ nhớ)
const clips = []; let hooked = false; const panes = [];
export function pushClip(html, text) { text = String(text || ''); if (!html && !text) return; const k = clips.findIndex(c => c.text === text && c.html === html); if (k >= 0) clips.splice(k, 1); clips.unshift({ html: html || '', text, at: Date.now() }); if (clips.length > 24) clips.pop(); panes.forEach(p => p()); }
export function hookClipboard() {
  if (hooked) return; hooked = true; const on = e => { if (/^(password)$/i.test(e.target && e.target.type || '')) return; let html = '', text = ''; try { html = e.clipboardData.getData('text/html'); text = e.clipboardData.getData('text/plain'); } catch (x) { } if (!html && !text) { const t = e.target; if (t && /^(INPUT|TEXTAREA)$/.test(t.tagName)) text = String(t.value).slice(t.selectionStart, t.selectionEnd); else { const s = getSelection(); if (s.rangeCount && !s.isCollapsed) { const b = h('div'); b.appendChild(s.getRangeAt(0).cloneContents()); html = b.innerHTML; text = s.toString(); } } } pushClip(html.length > 3e6 ? '' : html, text.slice(0, 1e6)); }; document.addEventListener('copy', on); document.addEventListener('cut', on);
}
export async function pasteClip(d, c) {
  const clean = async s => { const v = (await import('../word/cmds.js')).sanitize(s); return typeof v === 'string' ? v : v.innerHTML; }; if (d.kind === 'word') { const W = await import('../word/cmds.js'); d.pushHistory(); d.focus(); W.insertHtml(d, c.html ? await clean(c.html) : esc(c.text).replace(/\r?\n/g, '<br>')); d.pushHistory(); return; }
  if (d.kind === 'excel') { const X = await import('../excel/cmds.js'); X.pasteFromEvent(d, { preventDefault() { }, clipboardData: { items: [], files: [], types: ['text/plain', 'text/html'], getData: t => t === 'text/html' ? c.html : t === 'text/plain' ? c.text : '' } }); return; }
  if (d.kind === 'ppt') { const P = await import('../ppt/cmds.js'); P.addObj(d, { type: 'text', x: 240, y: 260, w: 640, h: 120, html: c.html ? await clean(c.html) : esc(c.text).replace(/\r?\n/g, '<br>'), fontSize: 20 }); }
}
export function clipPane(d) {
  const old = $('.oos-clippane', d.el); if (old) { old._close(); return null; } const body = h('div.pane-body'), pane = h('div.pane.oos-clippane', h('div.pane-head', h('span.t', 'Bảng tạm'), h('button.pane-x', { title: 'Đóng', onclick: () => pane._close() }, ic('x', 16))), body); const draw = () => { if (!pane.parentNode && pane._on) return pane._close(); body.innerHTML = ''; body.appendChild(h('button.btn', { style: { marginBottom: '8px' }, onclick: () => { clips.length = 0; panes.forEach(p => p()); } }, 'Xóa tất cả')); if (!clips.length) body.appendChild(h('div.muted', 'Chưa có mục nào. Các mục sao chép trong ứng dụng sẽ hiện ở đây.')); clips.forEach(c => body.appendChild(h('div.cm-card', { style: { cursor: 'pointer', maxHeight: '72px', overflow: 'hidden' }, title: 'Bấm để dán', onmousedown: e => e.preventDefault(), onclick: () => pasteClip(d, c) }, c.text.trim() ? c.text.slice(0, 160) : '(ảnh hoặc đối tượng)'))); };
  pane._close = () => { const i = panes.indexOf(draw); if (i >= 0) panes.splice(i, 1); if (pane.parentNode) pane.parentNode.removeChild(pane); }; panes.push(draw); draw(); d.el.appendChild(pane); pane._on = true; return pane;
}

// ---- dòng chữ ký
export async function signatureLine(d, v) {
  v = v || await formDlg('Dòng chữ ký', [{ key: 'n', label: 'Người ký' }, { key: 't', label: 'Chức danh' }, { key: 'm', label: 'Email' }, { key: 'd', type: 'checkbox', label: 'Hiện chỗ ghi ngày ký', value: true }]); if (!v) return; const L = [v.n, v.t, v.m].filter(Boolean);
  if (d.kind === 'word') { const W = await import('../word/cmds.js'); W.insertHtml(d, '<table class="wd-table" style="border:none;width:290px"><tbody><tr><td style="border:none;border-bottom:1px solid #000;height:60px;vertical-align:bottom;font-size:16pt">X</td></tr><tr><td style="border:none">' + (L.map(esc).join('<br>') || '<br>') + (v.d ? '<br>Ngày: ____/____/______' : '') + '</td></tr></tbody></table><p><br></p>'); return; }
  const text = 'X ______________________________\n' + L.join('\n') + (v.d ? '\nNgày: ____/____/______' : ''), H = 56 + 20 * (L.length + (v.d ? 1 : 0)); if (d.kind === 'excel') { const g = d.grid; const x = 60 + (d.grid.scroller.scrollLeft || 0) / g.z, y = 60 + (d.grid.scroller.scrollTop || 0) / g.z; change(d, 'Dòng chữ ký', () => list(d).push({ id: uid('o'), type: 'textbox', text, x, y, w: 290, h: H, fill: 'transparent', noBorder: true, sz: 11 })); } else { const P = await import('../ppt/cmds.js'); P.addObj(d, { type: 'text', x: 780, y: 540, w: 420, h: H, html: esc(text).replace(/\n/g, '<br>'), fontSize: 14 }); }
}

// ---- kiểm tra tương thích với Office 97–2003
const NEWFN = /\b(XLOOKUP|XMATCH|FILTER|SORT|SORTBY|UNIQUE|SEQUENCE|RANDARRAY|LET|LAMBDA|MAP|REDUCE|SCAN|BYROW|BYCOL|MAKEARRAY|TEXTSPLIT|TEXTBEFORE|TEXTAFTER|VSTACK|HSTACK|TOROW|TOCOL|WRAPROWS|WRAPCOLS|TAKE|DROP|EXPAND|CHOOSEROWS|CHOOSECOLS|GROUPBY|PIVOTBY|TEXTJOIN|CONCAT|IFS|SWITCH|MAXIFS|MINIFS)\(/i, F07 = /\b(IFERROR|SUMIFS|COUNTIFS|AVERAGEIFS?)\(/i;
export function compatList(d) {
  const o = [], add = (n, t, r) => { if (n) o.push([n, t, r]); };
  if (d.kind === 'word') { const q = s => $$(s, d.body).length; add(q('.wd-eq'), 'phương trình', 'thành ảnh, không sửa được trong Word 97–2003'); add(q('.wd-chart'), 'biểu đồ', 'thành ảnh'); add(q('.wd-shape'), 'hình vẽ', 'mất hiệu ứng mới, hình tự do có thể bị đơn giản hóa'); add(q('[data-sdt],.wd-cc'), 'điều khiển nội dung', 'thành văn bản thường'); add((d.wordInk || []).length, 'nét vẽ tay', 'thành hình vẽ'); add((d.sources || []).length, 'nguồn trích dẫn', 'danh sách nguồn không được giữ'); }
  else if (d.kind === 'excel') { let R = 0, C = 0, N = 0, S7 = 0; const cols = {}; d.wb.sheets.forEach(s => { s.cells.forEach((c, k) => { const r = Math.floor(k / 20000), cc = k % 20000; if (r >= 65536) R++; if (cc >= 256) C++; if (c.f) { if (NEWFN.test(c.f)) N++; else if (F07.test(c.f)) S7++; } }); }); add(R, 'ô dưới hàng 65.536', 'bị cắt bỏ khi lưu .xls'); add(C, 'ô ngoài cột IV', 'bị cắt bỏ khi lưu .xls'); add(N, 'công thức dùng hàm mới', 'hiện #NAME? trong Excel cũ hơn 2019/365'); add(S7, 'công thức IFERROR/SUMIFS…', 'hiện #NAME? trong Excel 97–2003'); add(d.wb.sheets.reduce((a, s) => a + (s.cf || []).length, 0), 'quy tắc định dạng có điều kiện', 'Excel 97–2003 chỉ giữ tối đa 3 quy tắc mỗi vùng, mất thanh dữ liệu và biểu tượng'); add(d.wb.sheets.reduce((a, s) => a + (s.tables || []).length, 0), 'bảng Excel', 'thành vùng ô thường'); add(d.wb.sheets.reduce((a, s) => a + s.objects.filter(x => x.type === 'slicer' || x.type === 'timeline').length, 0), 'slicer hoặc timeline', 'không dùng được trong Excel 2007 trở về trước'); }
  else if (d.kind === 'ppt') { const c = f => d.slides.reduce((a, s) => a + s.objects.filter(f).length, 0); add(c(x => x.type === 'equation'), 'phương trình', 'thành ảnh'); add(c(x => x.type === 'chart'), 'biểu đồ', 'không sửa được dữ liệu'); add(c(x => x.type === 'video'), 'âm thanh hoặc video', 'có thể không phát được'); add(c(x => G.isPath(x.shape)), 'hình tự do', 'có thể bị đơn giản hóa'); add(d.slides.filter(s => s.transition === 'morph' || s.tr === 'morph').length, 'trang dùng hiệu ứng Morph', 'thành hiệu ứng mờ dần'); }
  return o;
}
export function compatDialog(d) { const L = compatList(d); return dialog({ title: 'Kiểm tra tương thích', width: 520, body: h('div', L.length ? [h('p', 'Khi mở hoặc lưu bằng Office 97–2003, các nội dung sau có thể thay đổi:'), h('ul', L.map(x => h('li', h('b', x[0] + ' ' + x[1]), ': ' + x[2] + '.')))] : h('p', 'Không thấy nội dung nào có thể mất khi dùng Office 97–2003.')), buttons: [{ label: 'Đóng', primary: true, value: 1 }] }); }

// ---- nút trên ribbon
export const inkGroup = (d, ink) => ({ label: 'Chuyển đổi', items: [
  { type: 'big', label: 'Khoanh vùng', icon: 'lasso-select', title: 'Khoanh quanh nét vẽ để chọn, kéo để di chuyển, Delete để xóa', active: () => ink.tool === 'lasso', run: () => { ink.setTool(ink.tool === 'lasso' ? null : 'lasso'); d.refreshUi(); } },
  { type: 'big', label: 'Thước kẻ', icon: 'ruler', title: 'Mọi nét vẽ thành đường thẳng, bắt góc 15 độ', active: () => !!ink.ruler, run: () => { ink.ruler = !ink.ruler; if (ink.ruler && ink.tool !== 'pen') ink.setTool('pen'); d.refreshUi(); } },
  { type: 'big', label: 'Mực thành Hình', icon: 'shapes', title: 'Nhận dạng nét vẽ thành đường thẳng, chữ nhật, elip, tam giác, đa giác', run: () => inkToShape(d) },
  { type: 'big', label: 'Phát lại Mực', icon: 'play', title: 'Vẽ lại từng nét theo thứ tự', run: () => replayInk(d) }
] });
export const editShapeMenu = (d, more) => [{ label: 'Sửa Điểm uốn', icon: 'spline', run: () => editPointsCmd(d) }, { header: 'Hợp nhất Hình' }].concat(mergeMenu(d), more || []);
