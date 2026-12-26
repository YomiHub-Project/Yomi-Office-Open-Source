// Draw tab: pen / highlighter / eraser ink on an SVG layer (mouse + touch), shared by Word/Excel/PowerPoint
import { h, ic } from './util.js';
import { colorPicker } from './ui.js';
import { inkGroup } from './draw021.js';

export const PENS = [
  { id: 'pen-black', name: 'Bút đen', color: '#000000', width: 2, opacity: 1 },
  { id: 'pen-red', name: 'Bút đỏ', color: '#e81123', width: 2, opacity: 1 },
  { id: 'pen-blue', name: 'Bút xanh', color: '#0063b1', width: 2, opacity: 1 },
  { id: 'pen-green', name: 'Bút xanh lá', color: '#107c10', width: 2, opacity: 1 },
  { id: 'hl-yellow', name: 'Bút tô sáng vàng', color: '#ffff00', width: 14, opacity: 0.45, hl: true },
  { id: 'hl-green', name: 'Bút tô sáng xanh', color: '#00ff00', width: 14, opacity: 0.4, hl: true },
  { id: 'pencil', name: 'Bút chì', color: '#5f5f5f', width: 1.2, opacity: 0.85 }
];
const NS = 'http://www.w3.org/2000/svg';
export function strokePath(pts) {
  if (!pts.length) return '';
  if (pts.length < 3) return 'M' + pts.map(p => p[0].toFixed(1) + ',' + p[1].toFixed(1)).join('L');
  let d = 'M' + pts[0][0].toFixed(1) + ',' + pts[0][1].toFixed(1);
  for (let i = 1; i < pts.length - 1; i++) { const mx = (pts[i][0] + pts[i + 1][0]) / 2, my = (pts[i][1] + pts[i + 1][1]) / 2; d += 'Q' + pts[i][0].toFixed(1) + ',' + pts[i][1].toFixed(1) + ' ' + mx.toFixed(1) + ',' + my.toFixed(1); }
  const l = pts[pts.length - 1]; return d + 'L' + l[0].toFixed(1) + ',' + l[1].toFixed(1);
}
export function renderInk(svg, strokes, scale) {
  while (svg.firstChild) svg.removeChild(svg.firstChild);
  (strokes || []).forEach((s, i) => {
    const p = document.createElementNS(NS, 'path');
    const sp = s.pts.map(q => [q[0] * scale, q[1] * scale]); p.setAttribute('d', s.poly ? 'M' + sp.map(q => q[0].toFixed(1) + ',' + q[1].toFixed(1)).join('L') : strokePath(sp)); if (s.sel) p.setAttribute('class', 'ink-sel');
    p.setAttribute('fill', 'none'); p.setAttribute('stroke', s.color); p.setAttribute('stroke-width', s.width * scale);
    p.setAttribute('stroke-opacity', s.opacity); p.setAttribute('stroke-linecap', 'round'); p.setAttribute('stroke-linejoin', 'round');
    if (s.hl) p.setAttribute('style', 'mix-blend-mode:multiply');
    p.setAttribute('data-i', i);
    svg.appendChild(p);
  });
}
// attach drawing to an element; getStrokes() returns array to mutate; toLocal(e)->[x,y] in unscaled units
export class InkTool {
  constructor(opts) { this.o = opts; this.tool = null; this.pen = PENS[0]; }
  setTool(tool, pen) { if (tool !== 'lasso') this.unsel(); this.tool = tool; if (pen) this.pen = pen; this.o.onMode && this.o.onMode(tool); }
  attach(surface) {
    const down = e => {
      if (!this.tool) return;
      if (e.type === 'mousedown' && e.button !== 0) return;
      e.preventDefault(); e.stopPropagation();
      const touch = e.type === 'touchstart';
      const p0 = this.o.toLocal(touch ? e.touches[0] : e);
      if (this.tool === 'lasso') return this.lasso(p0, touch);
      if (this.tool === 'eraser') { this.erase(p0); }
      const stroke = this.tool === 'eraser' ? null : { color: this.pen.color, width: this.pen.width, opacity: this.pen.opacity, hl: !!this.pen.hl, pts: [p0] };
      if (stroke) { this.o.begin && this.o.begin(); this.o.getStrokes().push(stroke); }
      const mv = ev => { const p = this.o.toLocal(touch ? ev.touches[0] : ev); if (stroke) { if (this.ruler) { stroke.poly = true; const dx = p[0] - p0[0], dy = p[1] - p0[1], L = Math.sqrt(dx * dx + dy * dy); let a = Math.atan2(dy, dx); const s = Math.round(a / (Math.PI / 12)) * (Math.PI / 12); if (Math.abs(a - s) < 0.06) a = s; stroke.pts = [p0, [p0[0] + L * Math.cos(a), p0[1] + L * Math.sin(a)]]; } else stroke.pts.push(p); this.o.redraw(); } else this.erase(p); if (ev.cancelable) ev.preventDefault(); };
      const up = () => { document.removeEventListener(touch ? 'touchmove' : 'mousemove', mv); document.removeEventListener(touch ? 'touchend' : 'mouseup', up); if (stroke && stroke.pts.length === 1) stroke.pts.push([stroke.pts[0][0] + 0.5, stroke.pts[0][1] + 0.5]); this.o.commit && this.o.commit(); this.o.redraw(); };
      document.addEventListener(touch ? 'touchmove' : 'mousemove', mv, touch ? { passive: false } : false); document.addEventListener(touch ? 'touchend' : 'mouseup', up);
    };
    surface.addEventListener('mousedown', down, true);
    surface.addEventListener('touchstart', down, { passive: false, capture: true });
  }
  // v0.2.1: khoanh vùng chọn nét vẽ; kéo trong vùng đã chọn để di chuyển
  unsel() { let n = 0; (this.o.getStrokes() || []).forEach(s => { if (s.sel) { delete s.sel; n++; } }); if (this._key) { document.removeEventListener('keydown', this._key, true); this._key = null; } if (n) this.o.redraw(); }
  selBox() { let b = null; this.o.getStrokes().forEach(s => { if (s.sel) s.pts.forEach(p => { b = b ? [Math.min(b[0], p[0]), Math.min(b[1], p[1]), Math.max(b[2], p[0]), Math.max(b[3], p[1])] : [p[0], p[1], p[0], p[1]]; }); }); return b; }
  lasso(p0, touch) {
    const b = this.selBox(), drag = b && p0[0] > b[0] - 8 && p0[0] < b[2] + 8 && p0[1] > b[1] - 8 && p0[1] < b[3] + 8, path = { color: '#0f6cbd', width: 1.2, opacity: 0.9, poly: true, pts: [p0] }; let last = p0, moved = false, S = this.o.getStrokes(); if (!drag) { this.unsel(); S.push(path); }
    const mv = e => { const p = this.o.toLocal(touch ? e.touches[0] : e); if (drag) { if (!moved) { this.o.begin && this.o.begin(); moved = true; S = this.o.getStrokes(); } S.forEach(s => { if (s.sel) s.pts = s.pts.map(q => [q[0] + p[0] - last[0], q[1] + p[1] - last[1]]); }); last = p; } else path.pts.push(p); this.o.redraw(); if (e.cancelable) e.preventDefault(); };
    const up = () => { document.removeEventListener(touch ? 'touchmove' : 'mousemove', mv); document.removeEventListener(touch ? 'touchend' : 'mouseup', up); if (drag) { if (moved) { this.o.commit && this.o.commit(); } } else { const i = S.indexOf(path); if (i >= 0) S.splice(i, 1); this.pick(path.pts); } this.o.redraw(); };
    document.addEventListener(touch ? 'touchmove' : 'mousemove', mv, touch ? { passive: false } : false); document.addEventListener(touch ? 'touchend' : 'mouseup', up);
  }
  pick(R) {
    if (R.length < 3) return 0; const inside = q => { let c = false; for (let i = 0, j = R.length - 1; i < R.length; j = i++) if ((R[i][1] > q[1]) !== (R[j][1] > q[1]) && q[0] < (R[j][0] - R[i][0]) * (q[1] - R[i][1]) / (R[j][1] - R[i][1]) + R[i][0]) c = !c; return c; }; let n = 0; this.o.getStrokes().forEach(s => { if (s.pts.filter(inside).length * 2 >= s.pts.length) { s.sel = true; n++; } });
    if (n && !this._key) { this._key = e => { if (e.key !== 'Delete' && e.key !== 'Backspace' && e.keyCode !== 46) return; if (/^(INPUT|TEXTAREA|SELECT)$/.test(e.target.tagName)) return; e.preventDefault(); e.stopPropagation(); this.delSel(); }; document.addEventListener('keydown', this._key, true); } return n;
  }
  delSel() { this.o.begin && this.o.begin(); const S = this.o.getStrokes(); for (let i = S.length - 1; i >= 0; i--) if (S[i].sel) S.splice(i, 1); this.o.commit && this.o.commit(); this.unsel(); this.o.redraw(); }
  erase(p) {
    const strokes = this.o.getStrokes(); const r = 8 / (this.o.scale ? this.o.scale() : 1);
    for (let i = strokes.length - 1; i >= 0; i--) { if (strokes[i].pts.some(q => Math.abs(q[0] - p[0]) < r && Math.abs(q[1] - p[1]) < r)) { this.o.begin && this.o.begin(); strokes.splice(i, 1); this.o.redraw(); } }
  }
}
// standard Draw ribbon tab
export function drawTab(app, ink) {
  const penBtn = pen => ({ type: 'btn', big: true, label: pen.name.replace('Bút ', '').replace('tô sáng ', 'Tô '), icon: pen.hl ? 'highlighter' : pen.id === 'pencil' ? 'pencil' : 'pen-tool', iconCls: 'pen-' + pen.id, active: () => ink.tool === 'pen' && ink.pen.id === pen.id, run: () => { ink.setTool(ink.tool === 'pen' && ink.pen.id === pen.id ? null : 'pen', pen); app.refreshUi(); } });
  return { id: 'draw', label: 'Vẽ', en: 'Draw', groups: [
    { label: 'Công cụ vẽ', items: [
      { type: 'big', label: 'Chọn', icon: 'mouse-pointer-2', active: () => !ink.tool, run: () => { ink.setTool(null); app.refreshUi(); } },
      { type: 'big', label: 'Tẩy', icon: 'eraser', active: () => ink.tool === 'eraser', run: () => { ink.setTool(ink.tool === 'eraser' ? null : 'eraser'); app.refreshUi(); } }
    ].concat(PENS.map(penBtn)).concat([
      { type: 'color', label: 'Màu bút', icon: 'palette', colorBar: () => ink.pen.color, run: () => {}, pick: (a, c) => { ink.pen = Object.assign({}, ink.pen, { color: c, id: 'custom' }); ink.setTool('pen'); } },
      { type: 'drop', label: 'Độ dày', icon: 'minus', menu: () => [1, 2, 3, 5, 8, 12, 18].map(w => ({ label: w + ' pt', checked: ink.pen.width === w || undefined, run: () => { ink.pen = Object.assign({}, ink.pen, { width: w, id: 'custom' }); ink.setTool('pen'); } })) }
    ]) },
    { label: 'Chỉnh sửa', items: [
      { type: 'big', label: 'Xóa mọi nét vẽ', icon: 'trash-2', run: () => { app.clearInk && app.clearInk(); } },
      { type: 'big', label: (app.inkHidden ? 'Hiện' : 'Ẩn') + ' nét vẽ', icon: 'eye-off', active: () => app.inkHidden, run: () => { app.inkHidden = !app.inkHidden; app.renderInk && app.renderInk(); } }
    ] },
    inkGroup(app, ink),
    { label: 'Trợ giúp', items: [{ type: 'btn', label: 'Vẽ bằng chuột hoặc chạm. Chọn "Chọn" để thoát chế độ vẽ.', icon: 'info', run: () => {} }] }
  ] };
}
