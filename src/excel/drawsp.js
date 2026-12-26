// v0.2.1: ghi/đọc hình, hộp văn bản, đường nối của trang tính (xdr:sp / xdr:cxnSp). 0.2.0 bỏ mất chúng khi lưu .xlsx.
import { uid } from '../core/util.js';
import { mapPrst } from '../core/shapes.js';
import { geomXml, readGeom } from '../core/geom.js';

const xe = s => String(s == null ? '' : s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const hex = c => { let m = /^#([0-9a-f]{6})$/i.exec(c || ''); if (m) return m[1].toUpperCase(); m = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/i.exec(c || ''); if (m) return (m[1] + m[1] + m[2] + m[2] + m[3] + m[3]).toUpperCase(); m = /^rgba?\((\d+),\s*(\d+),\s*(\d+)/.exec(c || ''); return m ? [1, 2, 3].map(i => ('0' + (+m[i]).toString(16)).slice(-2)).join('').toUpperCase() : null; };
const solid = (c, op) => '<a:solidFill><a:srgbClr val="' + c + '"' + (op != null && op < 1 ? '><a:alpha val="' + Math.round(op * 100000) + '"/></a:srgbClr>' : '/>') + '</a:solidFill>';
const isLine = o => o.type === 'shape' && (o.shape === 'line' || o.shape === 'arrowLine');

// Excel lưu neo ô của hình xoay 45–135° / 225–315° theo khung đã đổi rộng ↔ cao quanh tâm
export function anchorBox(b, rot) { const r = (((rot || 0) % 360) + 360) % 360; return (r >= 45 && r < 135) || (r >= 225 && r < 315) ? { x: b.x + (b.w - b.h) / 2, y: b.y + (b.h - b.w) / 2, w: b.h, h: b.w } : b; }
export function spXml(o, id, macro) {
  const cx = Math.round(o.w * 9525), cy = Math.round((isLine(o) ? 0 : o.h) * 9525); const xf = '<a:xfrm' + (o.rot ? ' rot="' + Math.round(((o.rot % 360) + 360) % 360 * 60000) + '"' : '') + '><a:off x="' + Math.round(o.x * 9525) + '" y="' + Math.round((o.y + (isLine(o) ? o.h / 2 : 0)) * 9525) + '"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm>';
  const nv = (kind, name, extra) => '<xdr:' + kind + '><xdr:cNvPr id="' + id + '" name="' + xe(name) + '" descr="' + xe(o.alt || '') + '"/>' + extra + '</xdr:' + kind + '>'; const mac = ' macro="' + (macro && o.macro ? xe(o.macro) : '') + '"';
  if (isLine(o)) { const c = hex(o.stroke) || hex(o.fill) || '2F528F'; return '<xdr:cxnSp macro="">' + nv('nvCxnSpPr', 'Line ' + id, '<xdr:cNvCxnSpPr/>') + '<xdr:spPr>' + xf + '<a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="' + Math.round((o.strokeW || 2.25) * 12700) + '">' + solid(c) + (o.shape === 'arrowLine' ? '<a:tailEnd type="triangle"/>' : '') + '</a:ln></xdr:spPr></xdr:cxnSp>'; }
  const tb = o.type !== 'shape'; const fill = tb ? (o.wordart || o.fill === 'none' || o.fill === 'transparent' ? null : hex(o.fill) || 'FFFFFF') : o.fill === 'none' || o.fill === 'transparent' ? null : hex(o.fill) || '4472C4';
  const line = tb ? (o.noBorder || o.wordart ? null : hex(o.stroke) || 'BFBFBF') : o.stroke === 'none' ? null : hex(o.stroke) || '2F528F'; const sz = Math.round((tb ? o.sz || (o.wordart ? 32 : 11) : (o.sz ? o.sz / 0.75 : o.fontSize || 14.67) * 0.75) * 100); const col = hex(o.color) || (tb ? (o.wordart ? '4472C4' : '000000') : 'FFFFFF');
  const rp = 'lang="vi-VN" sz="' + sz + '"' + (o.b || o.wordart ? ' b="1"' : '') + (o.i ? ' i="1"' : ''), font = o.font ? '<a:latin typeface="' + xe(o.font) + '"/>' : '', al = { center: 'ctr', right: 'r', justify: 'just', left: 'l' }[o.align || (tb ? 'left' : 'center')] || 'l';
  const txt = o.text || ''; const paras = String(txt).split(/\r?\n/).map(l => '<a:p><a:pPr algn="' + al + '"/>' + (l ? '<a:r><a:rPr ' + rp + '>' + solid(col) + font + '</a:rPr><a:t>' + xe(l) + '</a:t></a:r>' : '<a:endParaRPr ' + rp + '/>') + '</a:p>').join('');
  return '<xdr:sp' + mac + ' textlink="">' + nv('nvSpPr', (o.wordart ? 'WordArt ' : tb ? 'TextBox ' : 'Shape ') + id, '<xdr:cNvSpPr' + (tb ? ' txBox="1"' : '') + '/>') + '<xdr:spPr>' + xf + geomXml(tb ? 'rect' : o.shape) + (fill ? solid(fill, o.opacity) : '<a:noFill/>') +
    '<a:ln' + (line && o.strokeW ? ' w="' + Math.round(o.strokeW * 12700) + '"' : line ? ' w="9525"' : '') + '>' + (line ? solid(line) : '<a:noFill/>') + '</a:ln></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" wrap="square" rtlCol="0" anchor="' + (tb ? 't' : 'ctr') + '"/><a:lstStyle/>' + paras + '</xdr:txBody></xdr:sp>';
}

const kids = (e, n) => { const o = []; for (let c = e && e.firstChild; c; c = c.nextSibling) if (c.localName === n) o.push(c); return o; }, kid = (e, n) => kids(e, n)[0] || null, find = (e, n) => { const l = e ? e.getElementsByTagNameNS('*', n) : []; return l[0] || null; };
const SCHEME = { bg1: 0, lt1: 0, tx1: 1, dk1: 1, bg2: 2, lt2: 2, tx2: 3, dk2: 3, accent1: 4, accent2: 5, accent3: 6, accent4: 7, accent5: 8, accent6: 9, hlink: 10, folHlink: 11 };
function colorIn(e, theme) {   // e chứa trực tiếp srgbClr | schemeClr | sysClr | prstClr
  if (!e) return null; let c = kid(e, 'srgbClr'), v = null; if (c) v = c.getAttribute('val');
  else if ((c = kid(e, 'schemeClr'))) v = theme[SCHEME[c.getAttribute('val')]]; else if ((c = kid(e, 'sysClr'))) v = c.getAttribute('lastClr'); else if ((c = kid(e, 'prstClr'))) v = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00' }[c.getAttribute('val')];
  if (!v) return null; const g = [0, 2, 4].map(i => parseInt(v.substr(i, 2), 16)); const mod = kid(c, 'lumMod'), off = kid(c, 'lumOff'), shade = kid(c, 'shade'), tint = kid(c, 'tint'); const p = q => +q.getAttribute('val') / 100000;
  let r = g; if (mod || off) { const mx = Math.max(g[0], g[1], g[2]) / 255, mn = Math.min(g[0], g[1], g[2]) / 255, l = (mx + mn) / 2, l2 = Math.max(0, Math.min(1, l * (mod ? p(mod) : 1) + (off ? p(off) : 0))); r = g.map(x => { x /= 255; return 255 * (l2 <= l ? (l ? x * l2 / l : 0) : 1 - (1 - x) * (1 - l2) / (1 - l || 1)); }); }
  if (shade) r = r.map(x => x * p(shade)); if (tint) r = r.map(x => 255 - (255 - x) * p(tint));
  const a = kid(c, 'alpha'); const h = '#' + r.map(x => ('0' + Math.round(Math.max(0, Math.min(255, x))).toString(16)).slice(-2)).join('').toUpperCase(); return { c: h, a: a ? p(a) : null };
}
// box: {x,y,w,h} theo neo ô (đã đổi ra px)
export function readSp(el, theme, box) {
  const cxn = el.localName === 'cxnSp', pr = kid(el, 'spPr'), nv = find(el, 'cNvPr'), name = (nv && nv.getAttribute('name')) || '', descr = (nv && nv.getAttribute('descr')) || ''; if (nv && nv.getAttribute('hidden') === '1') return null;
  const xf = kid(pr, 'xfrm'), rot = xf ? Math.round((+xf.getAttribute('rot') || 0) / 60000) : 0, st = kid(el, 'style'); const g = kid(pr, 'prstGeom'), prst = g ? g.getAttribute('prst') : 'rect';
  const ln = kid(pr, 'ln'), lnC = ln && kid(ln, 'noFill') ? { c: 'none' } : colorIn(kid(ln, 'solidFill'), theme) || (st && +(kid(st, 'lnRef') || el).getAttribute('idx') > 0 ? colorIn(kid(st, 'lnRef'), theme) : null); const w = ln && +ln.getAttribute('w') ? +ln.getAttribute('w') / 12700 : undefined;
  const o = { id: uid('sp'), x: box.x, y: box.y, w: Math.max(1, box.w), h: Math.max(1, box.h) }; if (rot) o.rot = rot; if (descr) o.alt = descr;
  if (cxn || prst === 'line' || /^straightConnector/.test(prst)) {   // hình đường của Yomi nằm ngang giữa khung → đổi sang độ dài + góc xoay
    const len = Math.max(4, Math.sqrt(box.w * box.w + box.h * box.h)), fv = (xf && xf.getAttribute('flipV') === '1') !== (xf && xf.getAttribute('flipH') === '1'), a = Math.round(Math.atan2(box.h, box.w) * 180 / Math.PI) * (fv ? -1 : 1), back = xf && xf.getAttribute('flipH') === '1' ? 180 : 0; const H = 14;
    const arrow = ln && (kid(ln, 'tailEnd') || kid(ln, 'headEnd')), isA = arrow && (arrow.getAttribute('type') || 'none') !== 'none'; Object.assign(o, { type: 'shape', shape: isA ? 'arrowLine' : 'line', x: box.x + box.w / 2 - len / 2, y: box.y + box.h / 2 - H / 2, w: len, h: H, stroke: (lnC && lnC.c) || '#4472C4', fill: (lnC && lnC.c) || '#4472C4' }); const R = ((rot + a + back) % 360 + 360) % 360; if (R) o.rot = R; else delete o.rot; if (w) o.strokeW = w; return o;
  }
  const body = kid(el, 'txBody'), text = kids(body, 'p').map(p => { let s = ''; for (let c = p.firstChild; c; c = c.nextSibling) if (c.localName === 'r' || c.localName === 'fld') { const t = kid(c, 't'); s += t ? t.textContent : ''; } else if (c.localName === 'br') s += '\n'; return s; }).join('\n');
  const rp = find(body, 'rPr') || find(body, 'endParaRPr') || find(body, 'defRPr'), pp = find(body, 'pPr'), sz = rp && +rp.getAttribute('sz') ? +rp.getAttribute('sz') / 100 : 0; const tc = colorIn(kid(rp, 'solidFill'), theme) || (st ? colorIn(kid(st, 'fontRef'), theme) : null), al = { ctr: 'center', r: 'right', just: 'justify', l: 'left' }[pp && pp.getAttribute('algn')];
  const lat = kid(rp, 'latin'), fl = kid(pr, 'noFill') ? { c: 'none' } : colorIn(kid(pr, 'solidFill'), theme) || (kid(pr, 'gradFill') ? colorIn(find(kid(pr, 'gradFill'), 'gs'), theme) : null) || (st && +(kid(st, 'fillRef') || el).getAttribute('idx') > 0 ? colorIn(kid(st, 'fillRef'), theme) : null);
  const mac = el.getAttribute('macro'); if (mac) o.macro = mac; if (tc) o.color = tc.c; if (rp && rp.getAttribute('b') === '1') o.b = true; if (rp && rp.getAttribute('i') === '1') o.i = true; if (al) o.align = al; if (lat && !/^\+/.test(lat.getAttribute('typeface') || '+')) o.font = lat.getAttribute('typeface');
  const cn = find(el, 'cNvSpPr');
  if ((cn && cn.getAttribute('txBox') === '1') || /^WordArt/.test(name)) { Object.assign(o, { type: 'textbox', text, sz: sz || 11, fill: fl ? (fl.c === 'none' ? 'transparent' : fl.c) : 'transparent' }); if (!lnC || lnC.c === 'none') o.noBorder = true; else o.stroke = lnC.c; if (/^WordArt/.test(name)) o.wordart = true; return o; }
  Object.assign(o, { type: 'shape', shape: readGeom(pr, xf && kid(xf, 'ext') && kid(xf, 'ext').getAttribute('cx'), xf && kid(xf, 'ext') && kid(xf, 'ext').getAttribute('cy')), fill: fl ? fl.c : 'none', stroke: lnC ? lnC.c : 'none' }); if (fl && fl.a != null) o.opacity = fl.a; if (w) o.strokeW = w; if (text) { o.text = text; o.fontSize = Math.round((sz || 11) / 0.75 * 100) / 100; }
  if (o.fill === 'none' && o.stroke === 'none' && !text) return null; return o;
}
// ảnh SVG (biểu đồ thu nhỏ, biểu tượng) → PNG vì Excel báo ảnh hỏng nếu ghi SVG dưới tên .png
export function pngOf(src, w, hh) {
  return new Promise(res => { if (!/^data:image\/(svg|webp|bmp)/.test(src || '') || typeof document === 'undefined') return res(src); const im = new Image(); im.onload = () => { try { const k = Math.min(3, 3000 / Math.max(w, hh, 1)), c = document.createElement('canvas'); c.width = Math.max(1, Math.round(w * k)); c.height = Math.max(1, Math.round(hh * k)); c.getContext('2d').drawImage(im, 0, 0, c.width, c.height); res(c.toDataURL('image/png')); } catch (e) { res(src); } }; im.onerror = () => res(src); im.src = src; });
}
