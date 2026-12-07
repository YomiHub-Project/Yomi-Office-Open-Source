// v0.2.0: Nút nhóm outline (+/−) ở lề trái (hàng) và lề trên (cột) như Microsoft Excel — tồn đọng v0.1.9 (test-doc-03 "Theo dõi kho").
// Mô hình: s.outlineR[r] / s.outlineC[c] = cấp nhóm 1..7 (đọc/ghi .xlsx outlineLevel); s.olColR / s.olColC = { chỉ số hàng/cột tổng: true } khi nhóm đang thu gọn
// (xlsx collapsed="1"); s.olBelow / s.olRight = false khi hàng/cột tổng nằm TRÊN/TRÁI nhóm (sheetPr/outlinePr summaryBelow/summaryRight="0").
// Vùng lề: rộng (cấp lớn nhất + 1) × 16 px; góc trái trên có các nút cấp 1, 2, 3…
const STEP = 16, BTN = 11;

export function maxLevel(s, axis) { const m = axis === 'r' ? s.outlineR : s.outlineC; let L = 0; if (m) for (const k in m) if (m[k] > L) L = m[k]; return Math.min(7, L); }
export function gutter(s, axis, z) { const L = maxLevel(s, axis); return L ? Math.round(((L + 1) * STEP + 2) * (z || 1)) : 0; }

// các đoạn liên tiếp có cấp >= L (thưa: chỉ duyệt các khóa có trong outlineR/outlineC)
export function runs(s, axis, L) {
  const m = axis === 'r' ? s.outlineR : s.outlineC; const keys = Object.keys(m || {}).map(Number).filter(k => m[k] >= L).sort((a, b) => a - b);
  const out = []; let a = null, b = null;
  for (const k of keys) { if (a === null) { a = b = k; } else if (k === b + 1) b = k; else { out.push([a, b]); a = b = k; } }
  if (a !== null) out.push([a, b]);
  return out;
}
const below = (s, axis) => axis === 'r' ? s.olBelow !== false : s.olRight !== false;
export function summaryOf(s, axis, run) { return below(s, axis) ? run[1] + 1 : Math.max(0, run[0] - 1); }
const hidMap = (s, axis) => axis === 'r' ? s.hiddenR : s.hiddenC;
const colMap = (s, axis) => { const k = axis === 'r' ? 'olColR' : 'olColC'; if (!s[k]) s[k] = {}; return s[k]; };
export function isCollapsed(s, axis, run) {
  const sum = summaryOf(s, axis, run); const cm = axis === 'r' ? s.olColR : s.olColC; if (cm && cm[sum]) return true;
  const hm = hidMap(s, axis); for (let i = run[0]; i <= run[1]; i++) if (!hm[i]) return false; return true;
}

// Thu gọn / mở rộng một nhóm. Mở rộng: hiện mọi hàng trong nhóm, trừ các nhóm con đang thu gọn (giống Excel).
export function setGroup(s, axis, L, run, collapse) {
  const hm = hidMap(s, axis), cm = colMap(s, axis), sum = summaryOf(s, axis, run);
  if (collapse) { for (let i = run[0]; i <= run[1]; i++) hm[i] = true; cm[sum] = true; return; }
  delete cm[sum]; for (let i = run[0]; i <= run[1]; i++) delete hm[i];
  const ML = maxLevel(s, axis);
  for (let k = L + 1; k <= ML; k++) for (const sub of runs(s, axis, k)) { if (sub[0] < run[0] || sub[1] > run[1]) continue; if (cm[summaryOf(s, axis, sub)]) for (let i = sub[0]; i <= sub[1]; i++) hm[i] = true; }
}
// Nút cấp N: hiện mọi hàng có cấp < N, ẩn các hàng có cấp >= N
export function showLevel(s, axis, N) {
  const m = axis === 'r' ? s.outlineR : s.outlineC, hm = hidMap(s, axis), cm = colMap(s, axis), ML = maxLevel(s, axis);
  for (const k in m) { if (m[k] >= N) hm[k] = true; else delete hm[k]; }
  for (let L = 1; L <= ML; L++) for (const run of runs(s, axis, L)) { const sum = summaryOf(s, axis, run); if (L >= N) cm[sum] = true; else delete cm[sum]; }
}

// Vẽ lề outline (gọi từ Grid.draw sau drawHeaders). Lưu vị trí nút vào g._olHits để bấm chuột.
export function drawOutline(g, vis, hw, hh, fw, fh, sx, sy) {
  const s = g.sheet, z = g.z, ctx = g.ctx; const gw = g.olW(), gh = g.olH(); g._olHits = [];
  if (!gw && !gh) return;
  const step = STEP * z, bs = Math.round(BTN * z), fr = s.freeze;
  ctx.save(); ctx.font = (9 * z).toFixed(1) + 'px "Segoe UI", Roboto, Arial, sans-serif'; ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
  const btn = (x, y, txt, hit) => { // ô vuông có dấu +/− hoặc số cấp
    const bx = Math.round(x - bs / 2) + 0.5, by = Math.round(y - bs / 2) + 0.5;
    ctx.fillStyle = '#fff'; ctx.fillRect(bx, by, bs, bs); ctx.strokeStyle = '#7a7a7a'; ctx.lineWidth = 1; ctx.strokeRect(bx, by, bs, bs);
    ctx.fillStyle = '#333';
    if (txt === '+' || txt === '-') { const c = Math.round(bs / 2), d = Math.max(2, Math.round(bs / 2) - 3); ctx.fillRect(bx + c - d, by + c - 0.5, d * 2, 1); if (txt === '+') ctx.fillRect(bx + c - 0.5, by + c - d, 1, d * 2); }
    else ctx.fillText(txt, bx + bs / 2, by + bs / 2 + 0.5);
    g._olHits.push(Object.assign({ x: bx - 2, y: by - 2, w: bs + 4, h: bs + 4 }, hit));
  };
  // ---- hàng (lề trái)
  if (gw) {
    ctx.fillStyle = '#f3f3f3'; ctx.fillRect(0, hh, gw, g.H); ctx.fillStyle = '#d4d4d4'; ctx.fillRect(gw - 1, hh, 1, g.H);
    ctx.save(); ctx.beginPath(); ctx.rect(0, hh, gw, g.H - hh); ctx.clip();
    const yOf = r => hh + g.rowY(r) - (r >= fr.r ? sy : 0);
    const ML = maxLevel(s, 'r');
    for (let L = 1; L <= ML; L++) {
      const x = (L - 0.5) * step + 2 * z;
      for (const run of runs(s, 'r', L)) {
        const sum = summaryOf(s, 'r', run); if (sum > vis.r2 + 1 && run[0] > vis.r2) continue; if (Math.max(sum, run[1]) < Math.min(vis.r1, fr.r ? 0 : vis.r1)) continue;
        const col = isCollapsed(s, 'r', run);
        if (!col) { // đường dọc kèm móc ở đầu xa
          const y1 = yOf(run[0]) + 2, y2 = yOf(run[1] + 1) - 2;
          ctx.fillStyle = '#7a7a7a'; ctx.fillRect(Math.round(x) - 0.5, y1, 1, Math.max(0, y2 - y1));
          if (below(s, 'r')) ctx.fillRect(Math.round(x) - 0.5, y1, Math.round(4 * z), 1); else ctx.fillRect(Math.round(x) - 0.5, y2, Math.round(4 * z), 1);
        }
        const sh = g.rowH(sum); const sy2 = yOf(sum) + (sh ? sh / 2 : 0);
        btn(x, sy2, col ? '+' : '-', { axis: 'r', L, run });
      }
    }
    ctx.restore();
  }
  // ---- cột (lề trên)
  if (gh) {
    ctx.fillStyle = '#f3f3f3'; ctx.fillRect(hw, 0, g.W, gh); ctx.fillStyle = '#d4d4d4'; ctx.fillRect(hw, gh - 1, g.W, 1);
    ctx.save(); ctx.beginPath(); ctx.rect(hw, 0, g.W - hw, gh); ctx.clip();
    const xOf = c => hw + g.colX(c) - (c >= fr.c ? sx : 0);
    const ML = maxLevel(s, 'c');
    for (let L = 1; L <= ML; L++) {
      const y = (L - 0.5) * step + 2 * z;
      for (const run of runs(s, 'c', L)) {
        const sum = summaryOf(s, 'c', run); if (run[0] > vis.c2 + 1) continue;
        const col = isCollapsed(s, 'c', run);
        if (!col) { const x1 = xOf(run[0]) + 2, x2 = xOf(run[1] + 1) - 2; ctx.fillStyle = '#7a7a7a'; ctx.fillRect(x1, Math.round(y) - 0.5, Math.max(0, x2 - x1), 1); if (below(s, 'c')) ctx.fillRect(x1, Math.round(y) - 0.5, 1, Math.round(4 * z)); else ctx.fillRect(x2, Math.round(y) - 0.5, 1, Math.round(4 * z)); }
        const cw = g.colW(sum); btn(xOf(sum) + (cw ? cw / 2 : 0), y, col ? '+' : '-', { axis: 'c', L, run });
      }
    }
    ctx.restore();
  }
  // ---- góc: nút cấp 1..N+1
  ctx.fillStyle = '#f3f3f3'; ctx.fillRect(0, 0, hw, gh || 0); ctx.fillRect(0, 0, gw || 0, hh);
  const MR = maxLevel(s, 'r'), MC = maxLevel(s, 'c');
  if (MR) for (let n = 1; n <= MR + 1; n++) btn((n - 0.5) * step + 2 * z, gh ? gh + (hh - gh) / 2 : hh / 2, String(n), { axis: 'r', level: n });
  if (MC) for (let n = 1; n <= MC + 1; n++) btn(gw ? gw + (hw - gw) / 2 : hw / 2, (n - 0.5) * step + 2 * z, String(n), { axis: 'c', level: n });
  ctx.restore();
}

// Bấm chuột trong vùng lề. Trả true nếu đã xử lý.
export function clickOutline(g, x, y) {
  const hit = (g._olHits || []).find(b => x >= b.x && x <= b.x + b.w && y >= b.y && y <= b.y + b.h); if (!hit) return false;
  const s = g.sheet, doc = g.doc;
  if (hit.level) doc.change('Hiện cấp ' + hit.level, s, 'props', () => showLevel(s, hit.axis, hit.level));
  else { const col = isCollapsed(s, hit.axis, hit.run); doc.change(col ? 'Hiện chi tiết' : 'Ẩn chi tiết', s, 'props', () => setGroup(s, hit.axis, hit.L, hit.run, !col)); }
  if (g.invalidateAxes) g.invalidateAxes(); g.redraw(); return true;
}
