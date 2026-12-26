// v0.2.1: SmartArt dùng chung Word / Excel / PowerPoint. Nhập dàn ý (thụt lề = cấp con) → sơ đồ tự co giãn.
// PowerPoint nhận hình gốc sửa được; Word và Excel nhận ảnh nét cao kèm dàn ý để sửa lại.
import { h, esc, uid } from './util.js';
import { dialog, toast } from './ui.js';
import { shapeBody } from './shapes.js';

export const LAYOUTS = [['list', 'Danh sách khối'], ['process', 'Quy trình'], ['timeline', 'Dòng thời gian'], ['cycle', 'Chu trình'], ['hierarchy', 'Sơ đồ tổ chức'], ['pyramid', 'Kim tự tháp'], ['matrix', 'Ma trận'], ['venn', 'Giao nhau (Venn)']];
const PAL = ['#2E75B6', '#ED7D31', '#70AD47', '#7F6000', '#7030A0', '#C00000', '#00808A', '#44546A'];

export function parseOutline(t) {
  const root = { kids: [] }, st = [{ n: root, d: -1 }];
  String(t || '').split(/\r?\n/).forEach(l => { if (!l.trim()) return; const m = /^[ \t]*/.exec(l)[0]; const d = m.replace(/\t/g, '  ').length; const n = { t: l.trim(), kids: [] }; while (st.length > 1 && st[st.length - 1].d >= d) st.pop(); st[st.length - 1].n.kids.push(n); st.push({ n, d }); });
  return root.kids;
}
function wrap(t, w, fs) { const max = Math.max(3, Math.floor(w / (fs * 0.56))); const out = []; String(t).split('\n').forEach(p => { let l = ''; p.split(/\s+/).forEach(x => { while (x.length > max) { if (l) { out.push(l); l = ''; } out.push(x.slice(0, max)); x = x.slice(max); } if (!l) l = x; else if ((l + ' ' + x).length <= max) l += ' ' + x; else { out.push(l); l = x; } }); if (l) out.push(l); }); return out; }
function fit(t, w, hh, top) { let fs = top || 28; while (fs > 7 && wrap(t, w - 10, fs).length * fs * 1.25 > hh - 6) fs--; return fs; }

// → [{shape,x,y,w,h,fill,stroke,color,text,fontSize,rot,opacity}]
export function layout(kind, outline, W, H, colors) {
  const N = typeof outline === 'string' ? parseOutline(outline) : outline; const C = colors && colors.length ? colors : PAL; const col = i => C[i % C.length]; const out = []; const n = N.length; if (!n) return out;
  const full = q => q.t + (q.kids.length ? '\n' + q.kids.map(k => '• ' + k.t).join('\n') : '');
  const box = (shape, x, y, w, hh, fill, text, o) => { const b = Object.assign({ shape, x, y, w, h: hh, fill, stroke: 'none', color: '#ffffff', text: text || '' }, o); if (text) b.fontSize = Math.min((o && o.fontSize) || 28, fit(text, w * ((o && o.tw) || 1), hh)); delete b.tw; out.push(b); return b; };
  const bar = (x1, y1, x2, y2) => box('rect', Math.min(x1, x2) - 1, Math.min(y1, y2) - 1, Math.abs(x2 - x1) + 2, Math.abs(y2 - y1) + 2, '#8497B0');
  if (kind === 'process') {
    const g = Math.min(36, W / n * 0.18), w = (W - g * (n - 1)) / n, hh = Math.min(H, Math.max(H * 0.45, w * 0.7)), y = (H - hh) / 2;
    N.forEach((q, i) => { box('roundRect', i * (w + g), y, w, hh, col(i), full(q)); if (i < n - 1) box('rightArrow', i * (w + g) + w + g * 0.12, H / 2 - g * 0.4, g * 0.76, g * 0.8, '#8497B0'); });
  } else if (kind === 'timeline') {
    const w = W / n; box('rect', 0, H / 2 - 3, W, 6, '#8497B0');
    N.forEach((q, i) => { box('ellipse', w * (i + 0.5) - 10, H / 2 - 10, 20, 20, col(i)); box('roundRect', w * i + 6, i % 2 ? H / 2 + 22 : 0, w - 12, H / 2 - 22, col(i), full(q)); });
  } else if (kind === 'cycle') {
    const R = Math.min(W, H) / 2, bw = Math.min(W * 0.34, n > 1 ? 2.1 * R * Math.sin(Math.PI / n) * 0.78 : W * 0.5), bh = Math.min(H * 0.26, bw * 0.62), rx = (W - bw) / 2, ry = (H - bh) / 2; const p = a => [W / 2 + rx * Math.cos(a), H / 2 + ry * Math.sin(a)];
    N.forEach((q, i) => { const a = -Math.PI / 2 + i * 2 * Math.PI / n, c = p(a); box('roundRect', c[0] - bw / 2, c[1] - bh / 2, bw, bh, col(i), full(q)); if (n > 1) { const m = a + Math.PI / n, k = p(m), z = Math.min(30, bh * 0.5); box('rightArrow', k[0] - z / 2, k[1] - z / 2, z, z, '#8497B0', '', { rot: Math.round(Math.atan2(ry * Math.cos(m), -rx * Math.sin(m)) * 180 / Math.PI) }); } });
  } else if (kind === 'hierarchy') {
    const top = n > 1 ? { t: '', kids: N, ghost: true } : N[0]; let depth = 0, leaf = 0; const walk = (q, d) => { q.d = d; depth = Math.max(depth, d); if (!q.kids.length) q.p = leaf++; else { q.kids.forEach(k => walk(k, d + 1)); q.p = (q.kids[0].p + q.kids[q.kids.length - 1].p) / 2; } }; walk(top, 0);
    const base = top.ghost ? 1 : 0, rows = depth + 1 - base, cw = W / leaf, rh = H / rows, bw = Math.min(cw * 0.88, 260), bh = rh * (rows > 1 ? 0.62 : 0.9);
    const draw = q => { const cx = (q.p + 0.5) * cw, y = (q.d - base) * rh; q.kids.forEach(k => { if (q.ghost) return; const kx = (k.p + 0.5) * cw, my = y + bh + (rh - bh) / 2; bar(cx, y + bh, cx, my); if (Math.abs(kx - cx) > 1) bar(cx, my, kx, my); bar(kx, my, kx, y + rh); }); q.kids.forEach(draw); if (!q.ghost) box('roundRect', cx - bw / 2, y, bw, bh, col(q.d - base), q.t); }; draw(top);
  } else if (kind === 'pyramid') {
    const hh = H / n, tw = W * 0.55; N.forEach((q, i) => { const w1 = tw * (i + 1) / n; box(i ? 'trapezoid' : 'triangle', (tw - w1) / 2, i * hh, w1, hh - 3, col(i)); box('roundRect', tw * 0.62 + i * 0, i * hh + 2, W - tw * 0.62, hh - 8, '#F2F5FA', full(q), { color: '#1F2937', stroke: col(i), fontSize: 22 }); });
  } else if (kind === 'matrix') {
    const c = Math.ceil(Math.sqrt(n)), r = Math.ceil(n / c), g = 10, w = (W - g * (c - 1)) / c, hh = (H - g * (r - 1)) / r; N.forEach((q, i) => box('roundRect', (i % c) * (w + g), Math.floor(i / c) * (hh + g), w, hh, col(i), full(q)));
  } else if (kind === 'venn') {
    const D = n === 1 ? Math.min(W, H) : Math.min(W, H) * 0.6, r = (Math.min(W, H) - D) / 2 * (n === 2 ? 1.1 : 1); N.forEach((q, i) => { const a = (n === 2 ? Math.PI : -Math.PI / 2) + i * 2 * Math.PI / n; box('ellipse', W / 2 + (n > 1 ? r * Math.cos(a) : 0) - D / 2, H / 2 + (n > 1 ? r * Math.sin(a) : 0) - D / 2, D, D, col(i), q.t, { opacity: 0.6, tw: 0.6, fontSize: 24 }); });
  } else {
    const g = 8, hh = (H - g * (n - 1)) / n; N.forEach((q, i) => { const y = i * (hh + g); if (q.kids.length) { box('roundRect', W * 0.3, y, W * 0.7, hh, '#F2F5FA', q.kids.map(k => '• ' + k.t).join('\n'), { color: '#1F2937', stroke: col(i), fontSize: 20 }); box('roundRect', 0, y, W * 0.32, hh, col(i), q.t, { fontSize: 24 }); } else box('roundRect', 0, y, W, hh, col(i), q.t); });
  }
  return out;
}
export function toSvg(items, W, H) {
  return '<svg xmlns="http://www.w3.org/2000/svg" width="' + W + '" height="' + H + '" viewBox="0 0 ' + W + ' ' + H + '">' + items.map(o => {
    let t = ''; if (o.text) { const fs = o.fontSize, L = wrap(o.text, o.w - 10, fs); t = L.map((l, i) => '<text x="' + (o.w / 2).toFixed(1) + '" y="' + (o.h / 2 - (L.length - 1) * fs * 0.625 + i * fs * 1.25 + fs * 0.35).toFixed(1) + '" text-anchor="middle" font-family="Segoe UI, Roboto, Arial, sans-serif" font-size="' + fs + '" stroke="none" fill="' + o.color + '">' + esc(l) + '</text>').join(''); }
    return '<g transform="translate(' + o.x.toFixed(1) + ',' + o.y.toFixed(1) + ')' + (o.rot ? ' rotate(' + o.rot + ' ' + (o.w / 2).toFixed(1) + ' ' + (o.h / 2).toFixed(1) + ')' : '') + '"><g fill="' + o.fill + '" stroke="' + o.stroke + '"' + (o.opacity ? ' fill-opacity="' + o.opacity + '"' : '') + '>' + shapeBody(o.shape, o.w, o.h) + '</g>' + t + '</g>';
  }).join('') + '</svg>';
}
async function toPng(svg) { const d = h('div'); d.innerHTML = svg; const { chartToPng } = await import('../excel/charts.js'); return chartToPng(d.firstChild, 2); }

export async function insert(doc, spec, old) {
  const colors = (doc.theme && doc.theme.colors) || (doc.wb && doc.wb.props && doc.wb.props.themeColors) || null;
  if (doc.kind === 'ppt') {
    const slide = doc.slide, id = (old && old.sa.id) || uid('sa'); let bx = { x: 140, y: 160, w: 1000, h: 480 };
    if (old) { const g = slide.objects.filter(o => o.sa && o.sa.id === id); const x = Math.min.apply(null, g.map(o => o.x)), y = Math.min.apply(null, g.map(o => o.y)); bx = { x, y, w: Math.max.apply(null, g.map(o => o.x + o.w)) - x, h: Math.max.apply(null, g.map(o => o.y + o.h)) - y }; }
    const items = layout(spec.kind, spec.text, bx.w, bx.h, colors);
    doc.change('SmartArt', () => { slide.objects = slide.objects.filter(o => !(o.sa && o.sa.id === id)); items.forEach(o => slide.objects.push(Object.assign({ id: uid('o'), type: 'shape' }, o, { x: o.x + bx.x, y: o.y + bx.y, sa: { id, spec } }))); doc.selectedObj = null; });
    return items.length;
  }
  const W = 640, H = 380, items = layout(spec.kind, spec.text, W, H, colors), url = await toPng(toSvg(items, W, H)); if (!url) throw new Error('Không vẽ được sơ đồ');
  const alt = 'SmartArt: ' + parseOutline(spec.text).map(q => q.t).join(', ');
  if (doc.kind === 'word') {
    const W2 = await import('../word/cmds.js'); const data = encodeURIComponent(JSON.stringify(spec));
    if (old) { old.src = url; old.setAttribute('data-smartart', data); old.alt = alt; doc.markDirty(); } else W2.insertHtml(doc, '<img src="' + url + '" alt="' + esc(alt) + '" data-smartart="' + data + '" style="width:' + Math.min(W, doc.pageW - doc.marg[1] - doc.marg[3]) + 'px;max-width:100%">');
  } else if (old) doc.objects.mutate('SmartArt', () => { old.src = url; old.sa = { spec }; old.alt = alt; }); else doc.objects.add(Object.assign({ id: uid('img'), type: 'image', src: url, alt, sa: { spec } }, doc.objects.defaultPos(W, H)));
  return items.length;
}
function current(doc) {
  if (doc.kind === 'ppt') { const o = doc.selectedObj; return o && o.sa ? { el: o, spec: o.sa.spec } : null; }
  if (doc.kind === 'excel') { const o = doc.objects.selected; return o && o.sa ? { el: o, spec: o.sa.spec } : null; }
  const s = doc._selImg || doc._selObj; if (s && s.getAttribute && s.getAttribute('data-smartart')) try { return { el: s, spec: JSON.parse(decodeURIComponent(s.getAttribute('data-smartart'))) }; } catch (e) {} return null;
}
export function openSmartArt(doc) {
  const cur = current(doc); const spec = Object.assign({ kind: 'process', text: 'Tiếp nhận\nXử lý\n  Kiểm tra\n  Phê duyệt\nHoàn tất' }, cur && cur.spec);
  const rng = doc.kind === 'word' && !cur ? (() => { const s = window.getSelection(); return s.rangeCount && doc.body.contains(s.anchorNode) ? s.getRangeAt(0).cloneRange() : null; })() : null;
  const sel = h('select.inp', LAYOUTS.map(l => h('option', { value: l[0] }, l[1]))); sel.value = spec.kind; const ta = h('textarea.inp', { rows: 9, style: { fontFamily: 'inherit' } }); ta.value = spec.text;
  const pv = h('div', { style: { background: '#fff', border: '1px solid rgba(128,128,128,.4)', padding: '6px', marginTop: '8px' } });
  const draw = () => { const W = 640, H = 340; pv.innerHTML = toSvg(layout(sel.value, ta.value, W, H, doc.theme && doc.theme.colors), W, H); const s = pv.firstChild; s.style.width = '100%'; s.style.height = 'auto'; };
  sel.addEventListener('change', draw); ta.addEventListener('input', draw);
  ta.addEventListener('keydown', e => { if (e.key !== 'Tab') return; e.preventDefault(); const p = ta.selectionStart, a = ta.value.lastIndexOf('\n', p - 1) + 1; if (e.shiftKey) { if (/^ {2}/.test(ta.value.slice(a))) { ta.value = ta.value.slice(0, a) + ta.value.slice(a + 2); ta.selectionStart = ta.selectionEnd = Math.max(a, p - 2); } } else { ta.value = ta.value.slice(0, a) + '  ' + ta.value.slice(a); ta.selectionStart = ta.selectionEnd = p + 2; } draw(); });
  draw();
  return dialog({ title: cur ? 'Sửa SmartArt' : 'Chèn SmartArt', width: 640, body: h('div.form', h('div.form-row', h('label.lbl', 'Kiểu sơ đồ'), sel), h('div.form-row', h('label.lbl', 'Nội dung (mỗi dòng một mục, Tab để thụt vào cấp con)'), ta), pv), buttons: [{ label: cur ? 'Cập nhật' : 'Chèn', primary: true, run: async () => {
    if (!parseOutline(ta.value).length) { toast('Nhập ít nhất một dòng', 'err'); return false; }
    if (rng) { doc.body.focus(); const s = window.getSelection(); s.removeAllRanges(); s.addRange(rng); }
    try { await insert(doc, { kind: sel.value, text: ta.value }, cur && cur.el); } catch (e) { toast('Lỗi: ' + e.message, 'err'); return false; }
  } }, { label: 'Hủy', value: null }] });
}
