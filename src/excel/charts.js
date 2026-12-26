// SVG chart renderer (column, bar, line, area, pie, doughnut, scatter, stacked) shared by Excel, Word and PowerPoint
import { parseRangeAddr, Err } from './model.js';
import { format } from './numfmt.js';

export const PALETTE = ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47', '#264478', '#9E480E', '#636363', '#997300'];
export const CHART_TYPES = [
  ['column', 'Cột nhóm (Clustered Column)', 'chart-column'], ['column-stacked', 'Cột chồng (Stacked Column)', 'chart-column-stacked'], ['bar', 'Thanh ngang (Bar)', 'chart-bar'], ['line', 'Đường (Line)', 'chart-line'], ['area', 'Vùng (Area)', 'chart-area'],
  ['pie', 'Tròn (Pie)', 'chart-pie'], ['doughnut', 'Vành khuyên (Doughnut)', 'circle-dot'], ['scatter', 'Phân tán (Scatter XY)', 'chart-scatter'], ['combo', 'Kết hợp cột + đường', 'chart-column'],
  ['radar', 'Radar (Mạng nhện)', 'compass'], ['stock', 'Cổ phiếu (Stock HLC/OHLC)', 'chart-candlestick'], ['histogram', 'Histogram (Phân phối tần suất)', 'chart-column'],
  ['boxwhisker', 'Box & Whisker (Hộp & Râu)', 'sliders'], ['treemap', 'Treemap (Bản đồ cây)', 'layout-grid'], ['sunburst', 'Sunburst (Bùng sáng)', 'sun'],
  ['waterfall', 'Thác nước (Waterfall)', 'chart-column-big'], ['funnel', 'Phễu (Funnel)', 'filter']
];
const NS = 'http://www.w3.org/2000/svg';
function el(tag, attrs, parent) { const e = document.createElementNS(NS, tag); for (const k in attrs) e.setAttribute(k, attrs[k]); if (parent) parent.appendChild(e); return e; }
function txt(parent, x, y, s, attrs) { const t = el('text', Object.assign({ x, y, 'font-size': 11, fill: '#595959', 'font-family': 'Segoe UI, Roboto, Arial, sans-serif' }, attrs || {}), parent); t.textContent = s; return t; }
function niceScale(min, max, ticks) {
  if (min === max) { max = min + 1; min = min - 1; }
  const range = max - min; const rough = range / (ticks || 5); const p = Math.pow(10, Math.floor(Math.log(rough) / Math.LN10)); const f = rough / p;
  const step = (f < 1.5 ? 1 : f < 3 ? 2 : f < 7 ? 5 : 10) * p;
  return { min: Math.floor(min / step) * step, max: Math.ceil(max / step) * step, step };
}
// extract chart data from a sheet range: {cats:[], series:[{name, values:[]}] , nf}
export function chartData(sheet, src, opts) {
  const rg = parseRangeAddr(src || ''); if (!rg) return { cats: [], series: [] };
  const v = (r, c) => { const x = sheet.value(r, c); return x instanceof Err ? null : x; };
  const firstRowText = (() => { let n = 0; for (let c = rg.c1; c <= rg.c2; c++) if (typeof v(rg.r1, c) === 'string') n++; return n >= Math.max(1, rg.c2 - rg.c1); })();
  const firstColText = (() => { for (let r = rg.r1 + (firstRowText ? 1 : 0); r <= rg.r2; r++) { const x = v(r, rg.c1); if (x != null && typeof x !== 'number') return true; } return false; })() || (opts && opts.kind === 'scatter');
  const byCol = !(opts && opts.byRow);
  const dr1 = rg.r1 + (firstRowText ? 1 : 0), dc1 = rg.c1 + (firstColText ? 1 : 0);
  const out = { cats: [], series: [] };
  const st = sheet.styleAt(dr1, dc1); out.nf = st && st.nf;
  const catNf = (sheet.styleAt(dr1, rg.c1) || {}).nf;
  if (byCol) {
    for (let r = dr1; r <= rg.r2; r++) out.cats.push(firstColText ? fmtCat(v(r, rg.c1), catNf) : String(r - dr1 + 1));
    for (let c = dc1; c <= rg.c2; c++) { const vals = []; for (let r = dr1; r <= rg.r2; r++) { const x = v(r, c); vals.push(typeof x === 'number' ? x : null); } out.series.push({ name: firstRowText ? String(v(rg.r1, c) == null ? '' : v(rg.r1, c)) : 'Chuỗi ' + (c - dc1 + 1), values: vals }); }
    if (opts && opts.kind === 'scatter') { out.xs = []; for (let r = dr1; r <= rg.r2; r++) { const x = v(r, rg.c1); out.xs.push(typeof x === 'number' ? x : r - dr1 + 1); } }
  } else {
    for (let c = dc1; c <= rg.c2; c++) out.cats.push(firstRowText ? fmtCat(v(rg.r1, c)) : String(c - dc1 + 1));
    for (let r = dr1; r <= rg.r2; r++) { const vals = []; for (let c = dc1; c <= rg.c2; c++) { const x = v(r, c); vals.push(typeof x === 'number' ? x : null); } out.series.push({ name: firstColText ? String(v(r, rg.c1)) : 'Chuỗi ' + (r - dr1 + 1), values: vals }); }
  }
  return out;
}
function fmtCat(x, nf) { if (x == null) return ''; if (typeof x === 'number' && nf) return format(x, nf).t; return String(x); }
function fmtVal(v, nf) { if (v == null) return ''; if (nf && !/[dmyhs]/i.test(nf.replace(/"[^"]*"/g, ''))) return format(v, nf).t; const a = Math.abs(v); if (a >= 1e9) return (v / 1e9).toFixed(1).replace(/\.0$/, '') + ' tỷ'; if (a >= 1e6) return (v / 1e6).toFixed(1).replace(/\.0$/, '') + ' tr'; if (a >= 1e4) return (v / 1e3).toFixed(0) + 'k'; return format(v, '#,##0.##').t.replace(/\.$/, ''); }

// render into container element (svg sized to container)
export function renderChart(container, data, o) {
  container.innerHTML = '';
  const W = Math.max(120, o.w || container.clientWidth || 480), H = Math.max(90, o.h || container.clientHeight || 300);
  const svg = el('svg', { width: W, height: H, viewBox: '0 0 ' + W + ' ' + H, xmlns: NS }, container);
  el('rect', { x: 0, y: 0, width: W, height: H, fill: o.bg || '#fff', stroke: o.border === false ? 'none' : '#d9d9d9' }, svg);
  const pal = o.colors || PALETTE;
  const kind = o.kind || 'column';
  let top = 10, bottom = H - 10, left = 10, right = W - 10;
  if (o.title !== '' && o.title !== false) { txt(svg, W / 2, 24, o.title || (data.series.length === 1 ? data.series[0].name : 'Tiêu đề biểu đồ'), { 'text-anchor': 'middle', 'font-size': 15, fill: '#404040' }); top = 38; }
  const series = data.series.filter(s => s.values.some(v => v != null));
  if (!series.length) { txt(svg, W / 2, H / 2, 'Không có dữ liệu số trong vùng nguồn', { 'text-anchor': 'middle' }); return svg; }
  // legend
  const showLegend = o.legend !== false && (series.length > 1 || kind === 'pie' || kind === 'doughnut');
  if (showLegend) {
    const items = kind === 'pie' || kind === 'doughnut' ? data.cats : series.map(s => s.name);
    if (kind === 'pie' || kind === 'doughnut') {
      const lx = W - Math.min(170, W * 0.35); let ly = top + 6; right = lx - 8;
      items.slice(0, 14).forEach((n, i) => { el('rect', { x: lx, y: ly, width: 10, height: 10, fill: pal[i % pal.length] }, svg); txt(svg, lx + 15, ly + 9, String(n).slice(0, 22)); ly += 17; });
    } else {
      let lx = left + 10, ly = bottom - 4; const parts = [];
      items.forEach((n, i) => parts.push([n, i]));
      const totalW = parts.reduce((a, p) => a + 26 + String(p[0]).slice(0, 20).length * 6.2, 0); lx = Math.max(left, (W - totalW) / 2);
      parts.forEach(([n, i]) => { el('rect', { x: lx, y: ly - 9, width: 10, height: 10, fill: pal[i % pal.length] }, svg); txt(svg, lx + 14, ly, String(n).slice(0, 20)); lx += 26 + String(n).slice(0, 20).length * 6.2; });
      bottom -= 22;
    }
  }
  if (kind === 'pie' || kind === 'doughnut') {
    const vals = series[0].values.map(v => Math.max(0, v || 0)); const tot = vals.reduce((a, b) => a + b, 0) || 1;
    const cx = (left + right) / 2, cy = (top + bottom) / 2, R = Math.max(10, Math.min(right - left, bottom - top) / 2 - 6), r0 = kind === 'doughnut' ? R * 0.55 : 0;
    let a0 = -Math.PI / 2;
    vals.forEach((v, i) => {
      const a1 = a0 + v / tot * Math.PI * 2; const large = a1 - a0 > Math.PI ? 1 : 0;
      const p = (a, rr) => [cx + rr * Math.cos(a), cy + rr * Math.sin(a)];
      const [x1, y1] = p(a0, R), [x2, y2] = p(a1, R), [x3, y3] = p(a1, r0), [x4, y4] = p(a0, r0);
      const d = vals.filter(x => x > 0).length === 1 && v > 0 ? 'M' + (cx - R) + ',' + cy + 'a' + R + ',' + R + ' 0 1,0 ' + 2 * R + ',0a' + R + ',' + R + ' 0 1,0 ' + (-2 * R) + ',0' : 'M' + x1 + ',' + y1 + 'A' + R + ',' + R + ' 0 ' + large + ',1 ' + x2 + ',' + y2 + (r0 ? 'L' + x3 + ',' + y3 + 'A' + r0 + ',' + r0 + ' 0 ' + large + ',0 ' + x4 + ',' + y4 + 'Z' : 'L' + cx + ',' + cy + 'Z');
      el('path', { d, fill: pal[i % pal.length], stroke: '#fff', 'stroke-width': 1.5 }, svg);
      if (v / tot > 0.04 && o.labels !== false) { const [lx, ly] = p((a0 + a1) / 2, r0 ? (R + r0) / 2 : R * 0.65); txt(svg, lx, ly + 4, Math.round(v / tot * 100) + '%', { 'text-anchor': 'middle', fill: '#fff', 'font-weight': 'bold' }); }
      a0 = a1;
    });
    return svg;
  }
  // v0.2.1 (A6 P1 #2): 8 new chart types
  if (kind === 'radar') {
    var rCats = data.cats.length ? data.cats : ['1'];
    var rn = rCats.length;
    var rmax = 0;
    series.forEach(function (s) { s.values.forEach(function (v) { if (v != null && v > rmax) rmax = v; }); });
    if (rmax <= 0) rmax = 1;
    var rcx = (left + right) / 2, rcy = (top + bottom) / 2;
    var radR = Math.max(16, Math.min(right - left, bottom - top) / 2 - 22);
    for (var lv = 1; lv <= 4; lv++) {
      var rr = radR * lv / 4;
      var ringPts = [];
      for (var ri = 0; ri < rn; ri++) {
        var ang = -Math.PI / 2 + ri * Math.PI * 2 / rn;
        ringPts.push((rcx + rr * Math.cos(ang)).toFixed(1) + ',' + (rcy + rr * Math.sin(ang)).toFixed(1));
      }
      el('polygon', { points: ringPts.join(' '), fill: 'none', stroke: '#d9d9d9', 'stroke-width': 1 }, svg);
    }
    for (var si0 = 0; si0 < rn; si0++) {
      var a = -Math.PI / 2 + si0 * Math.PI * 2 / rn;
      el('line', { x1: rcx, y1: rcy, x2: rcx + radR * Math.cos(a), y2: rcy + radR * Math.sin(a), stroke: '#d9d9d9', 'stroke-width': 1 }, svg);
      var lx = rcx + (radR + 13) * Math.cos(a), ly = rcy + (radR + 13) * Math.sin(a);
      txt(svg, lx, ly + 3, String(rCats[si0]).slice(0, 12), { 'text-anchor': Math.cos(a) > 0.2 ? 'start' : (Math.cos(a) < -0.2 ? 'end' : 'middle'), 'font-size': 10 });
    }
    series.forEach(function (s, idx) {
      var col = pal[idx % pal.length];
      var pts = [];
      for (var i = 0; i < rn; i++) {
        var val = Math.max(0, s.values[i] || 0);
        var f = val / rmax;
        var a2 = -Math.PI / 2 + i * Math.PI * 2 / rn;
        pts.push([rcx + radR * f * Math.cos(a2), rcy + radR * f * Math.sin(a2)]);
      }
      el('polygon', { points: pts.map(function (p) { return p[0].toFixed(1) + ',' + p[1].toFixed(1); }).join(' '), fill: col, 'fill-opacity': 0.16, stroke: col, 'stroke-width': 2 }, svg);
      pts.forEach(function (p) { el('circle', { cx: p[0], cy: p[1], r: 3, fill: col }, svg); });
    });
    return svg;
  }
  if (kind === 'stock') {
    var stCats = data.cats.length ? data.cats : ['1'];
    var hasOHLC = series.length >= 4;
    var sOpen = hasOHLC ? series[0].values : null;
    var sHigh = (hasOHLC ? series[1] : series[0]).values;
    var sLow = (hasOHLC ? series[2] : (series[1] || series[0])).values;
    var sClose = (hasOHLC ? series[3] : (series[2] || series[0])).values;
    var stMin = Infinity, stMax = -Infinity;
    for (var sti = 0; sti < stCats.length; sti++) {
      [sOpen && sOpen[sti], sHigh[sti], sLow[sti], sClose[sti]].forEach(function (v) {
        if (typeof v === 'number' && isFinite(v)) { if (v < stMin) stMin = v; if (v > stMax) stMax = v; }
      });
    }
    if (!isFinite(stMin)) { stMin = 0; stMax = 1; }
    var stSc = niceScale(stMin, stMax, 5);
    var stL = left + 46, stB = bottom - 20, stW = Math.max(10, right - stL), stH = Math.max(10, stB - top);
    var stY = function (v) { return stB - (v - stSc.min) / (stSc.max - stSc.min || 1) * stH; };
    for (var sv = stSc.min; sv <= stSc.max + stSc.step / 2; sv += stSc.step) {
      var py = stY(sv);
      if (o.grid !== false) el('line', { x1: stL, y1: py, x2: right, y2: py, stroke: '#e5e5e5' }, svg);
      txt(svg, stL - 5, py + 4, fmtVal(+sv.toPrecision(10), data.nf), { 'text-anchor': 'end', 'font-size': 10 });
    }
    var stBand = stW / Math.max(1, stCats.length);
    for (var k = 0; k < stCats.length; k++) {
      var hi = sHigh[k], lo = sLow[k], cl = sClose[k], op = sOpen ? sOpen[k] : null;
      if (hi == null || lo == null) continue;
      var cx = stL + stBand * (k + 0.5);
      var up = op == null ? true : (cl >= op);
      var colS = up ? '#1f9d55' : '#c00000';
      el('line', { x1: cx, y1: stY(hi), x2: cx, y2: stY(lo), stroke: '#404040', 'stroke-width': 1.5 }, svg);
      var bw = Math.max(4, Math.min(18, stBand * 0.45));
      if (op != null && cl != null) {
        var y1 = stY(Math.max(op, cl)), y2 = stY(Math.min(op, cl));
        el('rect', { x: cx - bw / 2, y: y1, width: bw, height: Math.max(2, y2 - y1), fill: colS, stroke: colS }, svg);
      } else if (cl != null) {
        el('line', { x1: cx, y1: stY(cl), x2: cx + bw / 2 + 2, y2: stY(cl), stroke: pal[0], 'stroke-width': 2 }, svg);
      }
      if (k % Math.max(1, Math.ceil(stCats.length / 8)) === 0) txt(svg, cx, stB + 14, String(stCats[k]).slice(0, 10), { 'text-anchor': 'middle', 'font-size': 10 });
    }
    return svg;
  }
  if (kind === 'histogram') {
    var hVals = [];
    series[0].values.forEach(function (v) { if (typeof v === 'number' && isFinite(v)) hVals.push(v); });
    if (!hVals.length) { txt(svg, W / 2, H / 2, 'Không có dữ liệu số', { 'text-anchor': 'middle' }); return svg; }
    var hMin = Math.min.apply(null, hVals), hMax = Math.max.apply(null, hVals);
    var bins = Math.max(3, Math.min(15, Math.ceil(Math.sqrt(hVals.length))));
    if (hMax === hMin) { hMax = hMin + 1; bins = 1; }
    var stepH = (hMax - hMin) / bins;
    var counts = [];
    for (var bi = 0; bi < bins; bi++) counts.push(0);
    hVals.forEach(function (v) {
      var idx = Math.floor((v - hMin) / stepH);
      if (idx >= bins) idx = bins - 1;
      if (idx < 0) idx = 0;
      counts[idx]++;
    });
    var hSc = niceScale(0, Math.max.apply(null, counts), 5);
    var hL = left + 38, hB = bottom - 22, hW = Math.max(10, right - hL), hH = Math.max(10, hB - top);
    var hy = function (v) { return hB - (v - hSc.min) / (hSc.max - hSc.min || 1) * hH; };
    for (var hv = hSc.min; hv <= hSc.max + hSc.step / 2; hv += hSc.step) {
      var yLine = hy(hv);
      if (o.grid !== false) el('line', { x1: hL, y1: yLine, x2: right, y2: yLine, stroke: '#e5e5e5' }, svg);
      txt(svg, hL - 5, yLine + 4, String(Math.round(hv)), { 'text-anchor': 'end', 'font-size': 10 });
    }
    var hBand = hW / bins;
    counts.forEach(function (cnt, i) {
      var x0 = hL + i * hBand;
      var y0 = hy(cnt);
      el('rect', { x: x0 + 1, y: y0, width: Math.max(1, hBand - 2), height: Math.max(0, hB - y0), fill: pal[0], stroke: '#ffffff', 'stroke-width': 0.5 }, svg);
      var lbl = (hMin + i * stepH).toFixed(1).replace(/\.0$/, '') + '-' + (hMin + (i + 1) * stepH).toFixed(1).replace(/\.0$/, '');
      if (o.labels !== false && cnt > 0) txt(svg, x0 + hBand / 2, y0 - 3, String(cnt), { 'text-anchor': 'middle', 'font-size': 9 });
      txt(svg, x0 + hBand / 2, hB + 14, lbl, { 'text-anchor': 'middle', 'font-size': 9 });
    });
    return svg;
  }
  if (kind === 'boxwhisker') {
    var bL = left + 42, bB = bottom - 22, bW = Math.max(10, right - bL), bH = Math.max(10, bB - top);
    var stats = series.map(function (s) {
      var arr = s.values.filter(function (v) { return typeof v === 'number' && isFinite(v); }).sort(function (a, b) { return a - b; });
      if (!arr.length) return null;
      var qAt = function (p) { var pos = (arr.length - 1) * p; var lo = Math.floor(pos), hi = Math.ceil(pos); return arr[lo] + (arr[hi] - arr[lo]) * (pos - lo); };
      var q1 = qAt(0.25), med = qAt(0.5), q3 = qAt(0.75);
      var iqr = q3 - q1;
      var loFence = q1 - 1.5 * iqr, hiFence = q3 + 1.5 * iqr;
      var wMin = arr[0], wMax = arr[arr.length - 1], outliers = [];
      for (var i = 0; i < arr.length; i++) {
        if (arr[i] < loFence || arr[i] > hiFence) outliers.push(arr[i]);
      }
      var inliers = arr.filter(function (x) { return x >= loFence && x <= hiFence; });
      if (inliers.length) { wMin = inliers[0]; wMax = inliers[inliers.length - 1]; }
      var mean = arr.reduce(function (a, b) { return a + b; }, 0) / arr.length;
      return { name: s.name, q1: q1, med: med, q3: q3, min: wMin, max: wMax, mean: mean, outliers: outliers, absMin: arr[0], absMax: arr[arr.length - 1] };
    }).filter(Boolean);
    if (!stats.length) { txt(svg, W / 2, H / 2, 'Không có dữ liệu số', { 'text-anchor': 'middle' }); return svg; }
    var gMin = Math.min.apply(null, stats.map(function (x) { return x.absMin; }));
    var gMax = Math.max.apply(null, stats.map(function (x) { return x.absMax; }));
    var bwSc = niceScale(gMin, gMax, 5);
    var bY = function (v) { return bB - (v - bwSc.min) / (bwSc.max - bwSc.min || 1) * bH; };
    for (var bv = bwSc.min; bv <= bwSc.max + bwSc.step / 2; bv += bwSc.step) {
      var by0 = bY(bv);
      if (o.grid !== false) el('line', { x1: bL, y1: by0, x2: right, y2: by0, stroke: '#e5e5e5' }, svg);
      txt(svg, bL - 5, by0 + 4, fmtVal(+bv.toPrecision(10), data.nf), { 'text-anchor': 'end', 'font-size': 10 });
    }
    var bBand = bW / stats.length;
    stats.forEach(function (st, i) {
      var cx = bL + bBand * (i + 0.5);
      var boxW = Math.min(54, bBand * 0.52);
      var col = pal[i % pal.length];
      el('line', { x1: cx, y1: bY(st.max), x2: cx, y2: bY(st.min), stroke: '#595959', 'stroke-width': 1.5 }, svg);
      el('line', { x1: cx - boxW * 0.3, y1: bY(st.max), x2: cx + boxW * 0.3, y2: bY(st.max), stroke: '#595959', 'stroke-width': 1.5 }, svg);
      el('line', { x1: cx - boxW * 0.3, y1: bY(st.min), x2: cx + boxW * 0.3, y2: bY(st.min), stroke: '#595959', 'stroke-width': 1.5 }, svg);
      el('rect', { x: cx - boxW / 2, y: bY(st.q3), width: boxW, height: Math.max(2, bY(st.q1) - bY(st.q3)), fill: col, 'fill-opacity': 0.72, stroke: '#2f528f', 'stroke-width': 1.2 }, svg);
      el('line', { x1: cx - boxW / 2, y1: bY(st.med), x2: cx + boxW / 2, y2: bY(st.med), stroke: '#ffffff', 'stroke-width': 2 }, svg);
      txt(svg, cx, bY(st.mean) + 4, '×', { 'text-anchor': 'middle', fill: '#1f3864', 'font-size': 12, 'font-weight': 'bold' });
      st.outliers.forEach(function (ov) { el('circle', { cx: cx, cy: bY(ov), r: 3, fill: '#c00000' }, svg); });
      txt(svg, cx, bB + 14, String(st.name).slice(0, 14), { 'text-anchor': 'middle', 'font-size': 10 });
    });
    return svg;
  }
  if (kind === 'treemap') {
    var tmItems = [];
    series[0].values.forEach(function (v, i) { if (typeof v === 'number' && v > 0) tmItems.push({ label: data.cats[i] || String(i + 1), v: v, i: i }); });
    tmItems.sort(function (a, b) { return b.v - a.v; });
    var tmTotal = tmItems.reduce(function (a, b) { return a + b.v; }, 0) || 1;
    var sliceLayout = function (items, x, y, w, h) {
      if (!items.length || w <= 1 || h <= 1) return;
      if (items.length === 1) {
        var it = items[0];
        var col = pal[it.i % pal.length];
        el('rect', { x: x + 1, y: y + 1, width: Math.max(1, w - 2), height: Math.max(1, h - 2), fill: col, stroke: '#ffffff', 'stroke-width': 1.5 }, svg);
        if (w > 40 && h > 22) {
          txt(svg, x + 6, y + 15, String(it.label).slice(0, Math.floor((w - 10) / 6.5)), { fill: '#ffffff', 'font-size': 11, 'font-weight': 'bold' });
          if (h > 36) txt(svg, x + 6, y + 30, fmtVal(it.v, data.nf), { fill: '#f2f2f2', 'font-size': 10 });
        }
        return;
      }
      var sum = items.reduce(function (a, b) { return a + b.v; }, 0);
      var acc = 0, split = 0;
      for (var i = 0; i < items.length - 1; i++) {
        acc += items[i].v;
        split = i + 1;
        if (acc >= sum / 2) break;
      }
      var partA = items.slice(0, split), partB = items.slice(split);
      var ratio = acc / (sum || 1);
      if (w >= h) {
        sliceLayout(partA, x, y, w * ratio, h);
        sliceLayout(partB, x + w * ratio, y, w * (1 - ratio), h);
      } else {
        sliceLayout(partA, x, y, w, h * ratio);
        sliceLayout(partB, x, y + h * ratio, w, h * (1 - ratio));
      }
    };
    sliceLayout(tmItems, left + 4, top + 4, Math.max(10, right - left - 8), Math.max(10, bottom - top - 8));
    return svg;
  }
  if (kind === 'sunburst') {
    var sbCx = (left + right) / 2, sbCy = (top + bottom) / 2;
    var sbMaxR = Math.max(20, Math.min(right - left, bottom - top) / 2 - 10);
    var sbLevels = series.length > 1 ? series.slice(0, 3) : series;
    var sbInner = sbMaxR * 0.22;
    var sbRingW = (sbMaxR - sbInner) / sbLevels.length;
    sbLevels.forEach(function (ser, li) {
      var vals = ser.values.map(function (v) { return Math.max(0, v || 0); });
      var tot = vals.reduce(function (a, b) { return a + b; }, 0) || 1;
      var r0 = sbInner + li * sbRingW, r1 = r0 + sbRingW - 1.5;
      var ang = -Math.PI / 2;
      vals.forEach(function (v, i) {
        if (v <= 0) return;
        var a1 = ang + v / tot * Math.PI * 2;
        var large = (a1 - ang) > Math.PI ? 1 : 0;
        var pt2 = function (a, rr) { return [sbCx + rr * Math.cos(a), sbCy + rr * Math.sin(a)]; };
        var p1 = pt2(ang, r1), p2 = pt2(a1, r1), p3 = pt2(a1, r0), p4 = pt2(ang, r0);
        var d = (v / tot >= 0.999)
          ? ('M' + (sbCx - r1) + ',' + sbCy + 'a' + r1 + ',' + r1 + ' 0 1,0 ' + 2 * r1 + ',0a' + r1 + ',' + r1 + ' 0 1,0 ' + (-2 * r1) + ',0M' + (sbCx - r0) + ',' + sbCy + 'a' + r0 + ',' + r0 + ' 0 1,1 ' + 2 * r0 + ',0a' + r0 + ',' + r0 + ' 0 1,1 ' + (-2 * r0) + ',0')
          : ('M' + p1[0] + ',' + p1[1] + 'A' + r1 + ',' + r1 + ' 0 ' + large + ',1 ' + p2[0] + ',' + p2[1] + 'L' + p3[0] + ',' + p3[1] + 'A' + r0 + ',' + r0 + ' 0 ' + large + ',0 ' + p4[0] + ',' + p4[1] + 'Z');
        el('path', { d: d, fill: pal[i % pal.length], 'fill-opacity': Math.max(0.55, 1 - li * 0.18), stroke: '#ffffff', 'stroke-width': 1.2 }, svg);
        if (v / tot > 0.08 && sbRingW > 20) {
          var lp = pt2((ang + a1) / 2, (r0 + r1) / 2);
          txt(svg, lp[0], lp[1] + 3, String(data.cats[i] || '').slice(0, 8), { 'text-anchor': 'middle', fill: '#ffffff', 'font-size': 9, 'font-weight': 'bold' });
        }
        ang = a1;
      });
    });
    return svg;
  }
  if (kind === 'waterfall') {
    var wfVals = series[0].values.map(function (v) { return typeof v === 'number' ? v : 0; });
    var wfCats = data.cats.slice();
    var bars = [];
    var running = 0, wfMin = 0, wfMax = 0;
    wfVals.forEach(function (v, i) {
      var isTotal = /tổng|total/i.test(String(wfCats[i] || ''));
      var a = isTotal ? 0 : running;
      var b = isTotal ? running : running + v;
      if (!isTotal) running = b;
      bars.push({ label: wfCats[i] || String(i + 1), a: a, b: b, v: isTotal ? b : v, total: isTotal });
      wfMin = Math.min(wfMin, a, b);
      wfMax = Math.max(wfMax, a, b);
    });
    if (bars.length && !bars[bars.length - 1].total) {
      bars.push({ label: 'Tổng', a: 0, b: running, v: running, total: true });
      wfMax = Math.max(wfMax, running);
      wfMin = Math.min(wfMin, running);
    }
    var wfSc = niceScale(wfMin, wfMax, 5);
    var wfL = left + 46, wfB = bottom - 22, wfW = Math.max(10, right - wfL), wfH = Math.max(10, wfB - top);
    var wfY = function (v) { return wfB - (v - wfSc.min) / (wfSc.max - wfSc.min || 1) * wfH; };
    for (var wv = wfSc.min; wv <= wfSc.max + wfSc.step / 2; wv += wfSc.step) {
      var wy = wfY(wv);
      if (o.grid !== false) el('line', { x1: wfL, y1: wy, x2: right, y2: wy, stroke: '#e5e5e5' }, svg);
      txt(svg, wfL - 5, wy + 4, fmtVal(+wv.toPrecision(10), data.nf), { 'text-anchor': 'end', 'font-size': 10 });
    }
    var wfBand = wfW / Math.max(1, bars.length);
    bars.forEach(function (br, i) {
      var x = wfL + wfBand * i + wfBand * 0.16;
      var bw = wfBand * 0.68;
      var y1 = wfY(Math.max(br.a, br.b)), y2 = wfY(Math.min(br.a, br.b));
      var col = br.total ? '#4472c4' : (br.v >= 0 ? '#70ad47' : '#ed7d31');
      el('rect', { x: x, y: y1, width: bw, height: Math.max(1, y2 - y1), fill: col }, svg);
      if (i < bars.length - 1) {
        var cy = wfY(br.b);
        el('line', { x1: x + bw, y1: cy, x2: wfL + wfBand * (i + 1) + wfBand * 0.16, y2: cy, stroke: '#a6a6a6', 'stroke-dasharray': '3,2', 'stroke-width': 1 }, svg);
      }
      if (o.labels !== false) txt(svg, x + bw / 2, y1 - 3, fmtVal(br.v, data.nf), { 'text-anchor': 'middle', 'font-size': 9 });
      txt(svg, x + bw / 2, wfB + 14, String(br.label).slice(0, 12), { 'text-anchor': 'middle', 'font-size': 10 });
    });
    return svg;
  }
  if (kind === 'funnel') {
    var fnItems = series[0].values.map(function (v, i) { return { label: data.cats[i] || String(i + 1), v: Math.max(0, v || 0) }; });
    if (!fnItems.length) return svg;
    var fnMax = Math.max.apply(null, fnItems.map(function (x) { return x.v; })) || 1;
    var fnL = left + 10, fnR = right - 10, fnW = Math.max(20, fnR - fnL), fnH = Math.max(20, bottom - top - 8);
    var rowH = fnH / fnItems.length;
    var midX = (fnL + fnR) / 2;
    fnItems.forEach(function (it, i) {
      var wTop = fnW * 0.85 * (it.v / fnMax);
      var nextV = i + 1 < fnItems.length ? fnItems[i + 1].v : it.v * 0.82;
      var wBot = fnW * 0.85 * (nextV / fnMax);
      var y0 = top + 4 + i * rowH;
      var y1 = y0 + Math.max(4, rowH - 3);
      var pts = (midX - wTop / 2) + ',' + y0 + ' ' + (midX + wTop / 2) + ',' + y0 + ' ' + (midX + wBot / 2) + ',' + y1 + ' ' + (midX - wBot / 2) + ',' + y1;
      el('polygon', { points: pts, fill: pal[i % pal.length], stroke: '#ffffff', 'stroke-width': 1 }, svg);
      var pct = Math.round(it.v / fnMax * 100);
      txt(svg, midX, (y0 + y1) / 2 + 4, String(it.label).slice(0, 18) + ': ' + fmtVal(it.v, data.nf) + ' (' + pct + '%)', { 'text-anchor': 'middle', fill: '#1f2937', 'font-size': 10, 'font-weight': 'bold' });
    });
    return svg;
  }
  const stacked = /stacked/.test(kind) || o.stacked;
  const horiz = kind === 'bar';
  // value range
  let vmin = 0, vmax = 0;
  if (stacked) { data.cats.forEach((_, i) => { let p = 0, n = 0; series.forEach(s => { const v = s.values[i] || 0; if (v >= 0) p += v; else n += v; }); vmax = Math.max(vmax, p); vmin = Math.min(vmin, n); }); }
  else series.forEach(s => s.values.forEach(v => { if (v == null) return; if (v > vmax) vmax = v; if (v < vmin) vmin = v; }));
  if (kind === 'line' || kind === 'scatter') { const all = [].concat.apply([], series.map(s => s.values.filter(v => v != null))); const mn = Math.min.apply(null, all); if (mn > 0 && mn > (vmax - mn) * 0.5) vmin = mn - (vmax - mn) * 0.1; }
  const sc = niceScale(vmin, vmax, 5);
  // v0.2.0: tiêu đề trục (Thêm Thành phần › Tiêu đề trục) chừa chỗ ở lề trái/dưới
  if (o.yTitle) left += 18; if (o.xTitle) bottom -= 16;
  // axes area
  const labelW = Math.max.apply(null, [sc.min, sc.max].map(v => fmtVal(v, data.nf).length)) * 6.5 + 8;
  left += horiz ? Math.min(140, Math.max.apply(null, data.cats.map(c => String(c).length)) * 6.3 + 8) : labelW;
  bottom -= horiz ? 18 : 20;
  const pw = Math.max(10, right - left), ph = Math.max(10, bottom - top);
  const vy = v => horiz ? left + (v - sc.min) / (sc.max - sc.min) * pw : bottom - (v - sc.min) / (sc.max - sc.min) * ph;
  // gridlines + value labels
  for (let v = sc.min; v <= sc.max + sc.step / 2; v += sc.step) {
    const p = vy(v);
    if (horiz) { if (o.grid !== false) el('line', { x1: p, y1: top, x2: p, y2: bottom, stroke: '#e5e5e5' }, svg); txt(svg, p, bottom + 14, fmtVal(+v.toPrecision(10), data.nf), { 'text-anchor': 'middle', 'font-size': 10 }); }
    else { if (o.grid !== false) el('line', { x1: left, y1: p, x2: right, y2: p, stroke: '#e5e5e5' }, svg); txt(svg, left - 5, p + 4, fmtVal(+v.toPrecision(10), data.nf), { 'text-anchor': 'end', 'font-size': 10 }); }
  }
  const n = data.cats.length || 1;
  const band = (horiz ? ph : pw) / n;
  // category labels
  const every = Math.max(1, Math.ceil(n / Math.max(1, (horiz ? ph / 16 : pw / 60))));
  data.cats.forEach((c, i) => { if (i % every) return; if (horiz) txt(svg, left - 5, top + band * (i + 0.5) + 4, String(c).slice(0, 22), { 'text-anchor': 'end', 'font-size': 10 }); else if (kind !== 'scatter') txt(svg, left + band * (i + 0.5), bottom + 14, String(c).slice(0, 14), { 'text-anchor': 'middle', 'font-size': 10 }); });
  el('line', horiz ? { x1: left, y1: top, x2: left, y2: bottom, stroke: '#bfbfbf' } : { x1: left, y1: vy(Math.max(0, sc.min)), x2: right, y2: vy(Math.max(0, sc.min)), stroke: '#bfbfbf' }, svg);
  const zero = vy(Math.max(sc.min, Math.min(0, sc.max)));
  // v0.2.0: tiêu đề trục
  if (o.yTitle) { const t = txt(svg, 0, 0, String(o.yTitle), { 'text-anchor': 'middle', 'font-size': 11, fill: '#595959' }); t.setAttribute('transform', 'translate(' + (horiz ? 12 : 12) + ',' + ((top + bottom) / 2) + ') rotate(-90)'); }
  if (o.xTitle) txt(svg, (left + right) / 2, bottom + 32, String(o.xTitle), { 'text-anchor': 'middle', 'font-size': 11, fill: '#595959' });
  // v0.2.0: đường xu hướng tuyến tính (bình phương tối thiểu) cho chuỗi đầu tiên — Thêm Thành phần › Đường xu hướng
  const drawTrend = () => {
    if (!o.trend || horiz || !series.length) return; const s0 = series[0]; const P = []; s0.values.forEach((v, i) => { if (v != null && isFinite(v)) P.push([kind === 'scatter' && data.xs ? data.xs[i] : i, v]); });
    if (P.length < 2) return; const nn = P.length; let sx = 0, sy = 0, sxy = 0, sxx = 0; P.forEach(q => { sx += q[0]; sy += q[1]; sxy += q[0] * q[1]; sxx += q[0] * q[0]; });
    const den = nn * sxx - sx * sx; if (!den) return; const m = (nn * sxy - sx * sy) / den, b = (sy - m * sx) / nn;
    const X = i => kind === 'scatter' && data.xs ? null : left + band * (i + 0.5); const x0 = P[0][0], x1 = P[nn - 1][0];
    let ax, bx; if (kind === 'scatter' && data.xs) { const xs2 = niceScale(Math.min.apply(null, data.xs), Math.max.apply(null, data.xs), 6); ax = left + (x0 - xs2.min) / (xs2.max - xs2.min) * pw; bx = left + (x1 - xs2.min) / (xs2.max - xs2.min) * pw; } else { ax = X(x0); bx = X(x1); }
    const ln = el('line', { x1: ax, y1: vy(m * x0 + b), x2: bx, y2: vy(m * x1 + b), stroke: pal[0], 'stroke-width': 1.5, 'stroke-dasharray': '5,4' }, svg); el('title', {}, ln).textContent = 'Xu hướng: y = ' + (+m.toPrecision(4)) + 'x + ' + (+b.toPrecision(4));
  };
  const isBar = kind === 'column' || kind === 'bar' || kind === 'column-stacked' || kind === 'combo';
  if (isBar) {
    const barSeries = kind === 'combo' ? series.slice(0, Math.max(1, series.length - 1)) : series;
    const groupW = band * 0.68; const bw = stacked ? groupW : groupW / barSeries.length;
    const pos = data.cats.map(() => 0), neg = data.cats.map(() => 0);
    barSeries.forEach((s, si) => s.values.forEach((v, i) => {
      if (v == null) return;
      let a, b;
      if (stacked) { if (v >= 0) { a = pos[i]; pos[i] += v; b = pos[i]; } else { a = neg[i]; neg[i] += v; b = neg[i]; } }
      else { a = 0; b = v; }
      const p1 = vy(Math.max(sc.min, Math.min(a, b))), p2 = vy(Math.min(sc.max, Math.max(a, b)));
      const off = band * i + (band - groupW) / 2 + (stacked ? 0 : bw * si);
      const r = horiz ? { x: Math.min(p1, p2), y: top + off, width: Math.abs(p2 - p1), height: bw * 0.92 } : { x: left + off, y: Math.min(p1, p2), width: bw * 0.92, height: Math.abs(p2 - p1) };
      const rect = el('rect', Object.assign(r, { fill: pal[si % pal.length] }), svg);
      el('title', {}, rect).textContent = s.name + ' — ' + data.cats[i] + ': ' + fmtVal(v, data.nf);
      if (o.labels) txt(svg, horiz ? r.x + r.width + 3 : r.x + r.width / 2, horiz ? r.y + r.height / 2 + 4 : r.y - 3, fmtVal(v, data.nf), { 'text-anchor': horiz ? 'start' : 'middle', 'font-size': 9 });
    }));
    if (kind !== 'combo') { drawTrend(); return svg; }
  }
  const lineSeries = kind === 'combo' ? series.slice(-1) : series;
  const xs = kind === 'scatter' && data.xs ? data.xs : null;
  let xsc = null; if (xs) { xsc = niceScale(Math.min.apply(null, xs), Math.max.apply(null, xs), 6); for (let v = xsc.min; v <= xsc.max + xsc.step / 2; v += xsc.step) txt(svg, left + (v - xsc.min) / (xsc.max - xsc.min) * pw, bottom + 14, fmtVal(+v.toPrecision(10)), { 'text-anchor': 'middle', 'font-size': 10 }); }
  const px = i => xs ? left + (xs[i] - xsc.min) / (xsc.max - xsc.min) * pw : left + band * (i + 0.5);
  lineSeries.forEach((s, si0) => {
    const si = kind === 'combo' ? series.length - 1 : si0; const col = pal[si % pal.length];
    const pts = []; s.values.forEach((v, i) => { if (v != null) pts.push([px(i), vy(v)]); });
    if (!pts.length) return;
    if (kind === 'area') el('path', { d: 'M' + pts[0][0] + ',' + zero + pts.map(p => 'L' + p[0] + ',' + p[1]).join('') + 'L' + pts[pts.length - 1][0] + ',' + zero + 'Z', fill: col, 'fill-opacity': 0.55, stroke: col }, svg);
    else if (kind !== 'scatter') el('path', { d: pts.map((p, i) => (i ? 'L' : 'M') + p[0] + ',' + p[1]).join(''), fill: 'none', stroke: col, 'stroke-width': 2.25, 'stroke-linejoin': 'round' }, svg);
    pts.forEach((p, i) => { const c = el('circle', { cx: p[0], cy: p[1], r: kind === 'scatter' ? 4 : 3, fill: kind === 'scatter' ? col : '#fff', stroke: col, 'stroke-width': 1.5 }, svg); if (o.labels) txt(svg, p[0], p[1] - 7, fmtVal(s.values[i], data.nf), { 'text-anchor': 'middle', 'font-size': 9 }); });
  });
  drawTrend();
  return svg;
}
// rasterize SVG chart to PNG data URL (for DOCX/PPTX/print fallbacks)
export function chartToPng(svg, scale) {
  return new Promise(res => {
    const xml = new XMLSerializer().serializeToString(svg);
    const img = new Image(); const w = +svg.getAttribute('width'), hh = +svg.getAttribute('height'); scale = scale || 2;
    img.onload = () => { const c = document.createElement('canvas'); c.width = w * scale; c.height = hh * scale; const ctx = c.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height); ctx.drawImage(img, 0, 0, c.width, c.height); res(c.toDataURL('image/png')); };
    img.onerror = () => res(null);
    img.src = 'data:image/svg+xml;base64,' + btoa(unescape(encodeURIComponent(xml)));
  });
}
