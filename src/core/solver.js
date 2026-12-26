// v0.2.1: bộ giải Solver thật cho Excel (0.2.0 chỉ hiện thông báo thành công mà không tính).
//  * Mô hình tuyến tính: đơn hình hai pha + nhánh cận cho biến nguyên / nhị phân.
//  * Mô hình phi tuyến: Nelder–Mead nhiều điểm xuất phát + hàm phạt, làm tròn và dò lân cận cho biến nguyên.
import { h, ic } from './util.js';
import { dialog, toast } from './ui.js';
import { parseRangeAddr, addr, key, Err } from '../excel/model.js';

const EPS = 1e-9;

// min c·x, rows [{a:[], op:'<='|'>='|'=', b}], x >= 0
export function simplex(c, rows) {
  const n = c.length, m = rows.length;
  const R = rows.map(r => r.b < 0 ? { a: r.a.map(v => -v), op: r.op === '<=' ? '>=' : r.op === '>=' ? '<=' : '=', b: -r.b } : { a: r.a.slice(), op: r.op, b: r.b });
  let slack = 0, art = 0; R.forEach(r => { if (r.op !== '=') slack++; if (r.op !== '<=') art++; });
  const N = n + slack + art, T = [], basis = []; let si = n, ai = n + slack;
  R.forEach((r, i) => {
    const row = new Array(N + 1).fill(0); for (let j = 0; j < n; j++) row[j] = r.a[j]; row[N] = r.b;
    if (r.op === '<=') { row[si] = 1; basis[i] = si++; } else { if (r.op === '>=') row[si++] = -1; row[ai] = 1; basis[i] = ai++; }
    T.push(row);
  });
  const run = (cost, lim) => {
    const z = new Array(N + 1).fill(0); for (let j = 0; j < N; j++) z[j] = cost[j] || 0;
    for (let i = 0; i < m; i++) { const cb = cost[basis[i]] || 0; if (cb) for (let j = 0; j <= N; j++) z[j] -= cb * T[i][j]; }
    for (let it = 0; it < 20000; it++) {
      let e = -1; if (it < 2000) { let best = -1e-9; for (let j = 0; j < lim; j++) if (z[j] < best) { best = z[j]; e = j; } } else for (let j = 0; j < lim; j++) if (z[j] < -1e-9) { e = j; break; }
      if (e < 0) return { ok: true, v: -z[N] };
      let l = -1, q = Infinity;
      for (let i = 0; i < m; i++) if (T[i][e] > EPS) { const t = T[i][N] / T[i][e]; if (t < q - 1e-12 || (Math.abs(t - q) <= 1e-12 && basis[i] < basis[l])) { q = t; l = i; } }
      if (l < 0) return { ok: false, unbounded: true };
      const p = T[l][e]; for (let j = 0; j <= N; j++) T[l][j] /= p;
      for (let i = 0; i < m; i++) if (i !== l) { const f = T[i][e]; if (f) for (let j = 0; j <= N; j++) T[i][j] -= f * T[l][j]; }
      const f = z[e]; for (let j = 0; j <= N; j++) z[j] -= f * T[l][j];
      basis[l] = e;
    }
    return { ok: false, limit: true };
  };
  if (art) {
    const c1 = new Array(N).fill(0); for (let j = n + slack; j < N; j++) c1[j] = 1;
    const r1 = run(c1, N); if (!r1.ok) return { status: 'limit' };
    if (r1.v > 1e-7 * (1 + Math.max.apply(null, R.map(r => Math.abs(r.b)).concat([0])))) return { status: 'infeasible' };
    for (let i = 0; i < m; i++) if (basis[i] >= n + slack) {   // đẩy biến giả còn sót ra khỏi cơ sở
      let e = -1; for (let j = 0; j < n + slack; j++) if (Math.abs(T[i][j]) > 1e-9) { e = j; break; }
      if (e < 0) continue;
      const p = T[i][e]; for (let j = 0; j <= N; j++) T[i][j] /= p;
      for (let k = 0; k < m; k++) if (k !== i) { const f = T[k][e]; if (f) for (let j = 0; j <= N; j++) T[k][j] -= f * T[i][j]; }
      basis[i] = e;
    }
  }
  const r2 = run(c, n + slack);
  if (!r2.ok) return { status: r2.unbounded ? 'unbounded' : 'limit' };
  const x = new Array(n).fill(0); for (let i = 0; i < m; i++) if (basis[i] < n) x[basis[i]] = T[i][N];
  return { status: 'ok', x, v: r2.v };
}

// biến tự do = x⁺ − x⁻; ints: chỉ số biến nguyên → nhánh cận
export function solveLinear(c, rows, opts) {
  const n = c.length, nonneg = opts.nonneg, ints = opts.ints || [], deadline = opts.deadline || Infinity;
  const ex = a => { if (nonneg) return a.slice(); const o = []; a.forEach(v => { o.push(v, -v); }); return o; };
  const lp = extra => { const r = simplex(ex(c), rows.concat(extra).map(q => ({ a: ex(q.a), op: q.op, b: q.b }))); if (r.status === 'ok' && !nonneg) { const x = []; for (let i = 0; i < n; i++) x.push(r.x[2 * i] - r.x[2 * i + 1]); r.x = x; } return r; };
  const root = lp([]); if (root.status !== 'ok' || !ints.length) return root;
  let best = null, cut = false; const stack = [{ ex: [], r: root }];
  while (stack.length) {
    if (Date.now() > deadline) { cut = true; break; }
    const nd = stack.pop(); const r = nd.r || lp(nd.ex); if (r.status !== 'ok') { if (r.status === 'limit') cut = true; continue; }
    if (best && r.v >= best.v - 1e-9) continue;
    let bi = -1, bf = 1e-6; ints.forEach(i => { const f = Math.abs(r.x[i] - Math.round(r.x[i])); if (f > bf) { bf = f; bi = i; } });
    if (bi < 0) { ints.forEach(i => { r.x[i] = Math.round(r.x[i]); }); best = r; continue; }
    const a = new Array(n).fill(0); a[bi] = 1; const f = Math.floor(r.x[bi]);
    stack.push({ ex: nd.ex.concat([{ a, op: '>=', b: f + 1 }]) }, { ex: nd.ex.concat([{ a, op: '<=', b: f }]) });
  }
  if (!best) return { status: cut ? 'limit' : 'infeasible' };
  best.partial = cut; return best;
}

export function nelderMead(f, x0, opt) {
  const n = x0.length, dead = opt.deadline; let S = [{ x: x0.slice(), v: f(x0) }];
  for (let i = 0; i < n; i++) { const x = x0.slice(); x[i] += opt.step ? opt.step[i] : (Math.abs(x[i]) * 0.1 || 1); S.push({ x, v: f(x) }); }
  for (let it = 0; it < (opt.iter || 400 * n); it++) {
    S.sort((a, b) => a.v - b.v);
    if (Date.now() > dead) break;
    if (Math.abs(S[n].v - S[0].v) <= 1e-13 * (1 + Math.abs(S[0].v)) && S.every(s => s.x.every((v, i) => Math.abs(v - S[0].x[i]) <= 1e-9 * (1 + Math.abs(v))))) break;
    const c = new Array(n).fill(0); for (let i = 0; i < n; i++) S[i].x.forEach((v, j) => { c[j] += v / n; });
    const pt = t => { const x = c.map((v, j) => v + t * (S[n].x[j] - v)); return { x, v: f(x) }; };
    const r = pt(-1);
    if (r.v < S[0].v) { const e = pt(-2); S[n] = e.v < r.v ? e : r; } else if (r.v < S[n - 1].v) S[n] = r;
    else { const k = pt(r.v < S[n].v ? -0.5 : 0.5); if (k.v < Math.min(r.v, S[n].v)) S[n] = k; else for (let i = 1; i <= n; i++) { const x = S[i].x.map((v, j) => S[0].x[j] + 0.5 * (v - S[0].x[j])); S[i] = { x, v: f(x) }; } }
  }
  S.sort((a, b) => a.v - b.v); return S[0];
}

const cellsOf = (txt) => { const out = []; String(txt).split(/[,;]/).forEach(p => { p = p.trim().replace(/\$/g, ''); if (!p) return; const g = parseRangeAddr(p); if (!g) throw new Error('Địa chỉ không hợp lệ: ' + p); for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) { if (out.length >= 200) throw new Error('Tối đa 200 ô'); out.push([r, c]); } }); return out; };

/* spec: {target:'D5', goal:'max'|'min'|'val', value, vars:'B1:B3', nonneg, cons:[{cell, op:'<='|'>='|'='|'int'|'bin', val}], seconds}
   → {status:'ok'|'infeasible'|'unbounded'|'limit', x, obj, method, feasible}. Ô được trả về giá trị cũ; caller áp dụng kết quả qua doc.change. */
export function solve(doc, spec) {
  const s = doc.wb.cur, calc = doc.calc, t0 = Date.now(), deadline = t0 + (spec.seconds || 30) * 1000;
  const T = cellsOf(spec.target); if (T.length !== 1) throw new Error('Ô mục tiêu phải là một ô');
  const V = cellsOf(spec.vars); if (!V.length) throw new Error('Chưa có ô biến');
  const vi = {}; V.forEach(([r, c], i) => { const x = s.get(r, c); if (x && x.f) throw new Error('Ô biến ' + addr(r, c) + ' đang chứa công thức'); vi[key(r, c)] = i; });
  const tc = s.get(T[0][0], T[0][1]); if (!tc || !tc.f) throw new Error('Ô mục tiêu phải chứa công thức phụ thuộc các ô biến');
  const ints = {}, C = [];
  (spec.cons || []).forEach(k => {
    const L = cellsOf(k.cell);
    if (k.op === 'int' || k.op === 'bin') { L.forEach(([r, c]) => { const i = vi[key(r, c)]; if (i == null) throw new Error('Ràng buộc nguyên/nhị phân chỉ áp dụng cho ô biến: ' + addr(r, c)); ints[i] = 1; if (k.op === 'bin') C.push({ l: [r, c], op: '<=', n: 1 }, { l: [r, c], op: '>=', n: 0 }); }); return; }
    const op = { '<=': '<=', '≤': '<=', '>=': '>=', '≥': '>=', '=': '=' }[k.op]; if (!op) throw new Error('Toán tử không hợp lệ: ' + k.op);
    const txt = String(k.val).trim(); const num = +txt.replace(',', '.'); let Rr = null;
    if (txt === '' ) throw new Error('Ràng buộc thiếu giá trị'); if (!isFinite(num)) { Rr = cellsOf(txt); if (Rr.length !== 1 && Rr.length !== L.length) throw new Error('Hai vế ràng buộc khác kích thước'); }
    L.forEach((q, i) => C.push({ l: q, op, n: Rr ? null : num, rr: Rr && (Rr.length === 1 ? Rr[0] : Rr[i]) }));
  });
  const old = V.map(([r, c]) => { const x = s.get(r, c); return x ? Object.assign({}, x) : null; });
  const val = ([r, c]) => { const v = s.value(r, c); if (v instanceof Err) return NaN; return v == null || v === '' ? 0 : +v; };
  let evals = 0;
  const F = x => {   // [mục tiêu, vế trái − vế phải của từng ràng buộc]
    evals++; V.forEach(([r, c], i) => { const k = key(r, c); const o = s.cells.get(k); s.cells.set(k, Object.assign({}, o, { v: x[i] })); });
    calc.recalc(); return [val(T[0])].concat(C.map(q => val(q.l) - (q.rr ? val(q.rr) : q.n)));
  };
  const n = V.length, intL = Object.keys(ints).map(Number), sign = spec.goal === 'max' ? -1 : 1;
  const viol = (g, scale) => C.reduce((a, q, i) => { const d = g[i + 1]; const e = q.op === '<=' ? Math.max(0, d) : q.op === '>=' ? Math.max(0, -d) : Math.abs(d); return a + (scale ? e * e : (e > 1e-6 * (1 + Math.abs(q.n || 0)) ? e : 0)); }, 0);
  try {
    const x0 = old.map(o => (o && typeof o.v === 'number' ? o.v : 0));
    // ---- thử mô hình tuyến tính
    const g0 = F(new Array(n).fill(0)); let lin = g0.every(isFinite); const M = g0.map(() => new Array(n).fill(0));
    if (lin) for (let i = 0; i < n && lin; i++) { const e = new Array(n).fill(0); e[i] = 1; const g = F(e); g.forEach((v, j) => { M[j][i] = v - g0[j]; }); if (!g.every(isFinite)) lin = false; }
    if (lin) for (const m of [3.7, -11.3, 1234.5]) { const x = V.map((_, i) => m * (1 + ((i * 7) % 5) / 3)); const g = F(x); if (!g.every((v, j) => { let p = g0[j]; for (let i = 0; i < n; i++) p += M[j][i] * x[i]; return isFinite(v) && Math.abs(v - p) <= 1e-7 * (1 + Math.abs(p) + Math.abs(g0[j])); })) { lin = false; break; } }
    let out;
    if (lin) {
      const rows = C.map((q, i) => ({ a: M[i + 1], op: q.op, b: -g0[i + 1] })); let c = M[0].map(v => v * sign);
      if (spec.goal === 'val') { rows.push({ a: M[0], op: '=', b: spec.value - g0[0] }); c = c.map(() => 0); }
      out = solveLinear(c, rows, { nonneg: spec.nonneg, ints: intL, deadline }); out.method = intL.length ? 'Đơn hình + nhánh cận' : 'Đơn hình (LP)';
    } else {
      const fit = x => { let p = 0; if (spec.nonneg) x.forEach(v => { if (v < 0) p += v * v; }); const y = spec.nonneg ? x.map(v => Math.max(0, v)) : x; const g = F(y); if (!g.every(isFinite)) return 1e300; return { o: spec.goal === 'val' ? Math.pow(g[0] - spec.value, 2) : sign * g[0], p: p + viol(g, true) }; };
      const starts = [x0, V.map(() => 1), V.map(() => 0), V.map((_, i) => 10 * (1 + i % 3)), x0.map((v, i) => v + (i % 2 ? -5 : 5))]; let best = null;
      starts.forEach(st => {
        let x = st; for (const mu of [1, 1e2, 1e4, 1e6, 1e8]) { if (Date.now() > deadline) break; x = nelderMead(z => { const q = fit(z); return q === 1e300 ? q : q.o + mu * q.p; }, x, { deadline, iter: 150 * n }).x; }
        if (spec.nonneg) x = x.map(v => Math.max(0, v));
        if (intL.length) { intL.forEach(i => { x[i] = Math.round(x[i]); }); let go = true; const sc = z => { const q = fit(z); return q === 1e300 ? q : q.o + 1e8 * q.p; }; let cur = sc(x); while (go && Date.now() < deadline) { go = false; for (const i of intL) for (const d of [1, -1]) { const z = x.slice(); z[i] += d; const v = sc(z); if (v < cur - 1e-9) { x = z; cur = v; go = true; } } } }
        const g = F(x); const bad = viol(g, false); const o = spec.goal === 'val' ? Math.abs(g[0] - spec.value) : sign * g[0];
        if (g.every(isFinite) && (!best || (bad < best.bad - 1e-9) || (Math.abs(bad - best.bad) <= 1e-9 && o < best.o))) best = { x, bad, o };
      });
      const cut = Date.now() > deadline;
      if (!best) out = { status: 'infeasible' };
      else if (best.bad > 1e-4) out = { status: 'infeasible', x: best.x };
      else if (spec.goal !== 'val' && best.x.some(v => Math.abs(v) > 1e12)) out = { status: 'unbounded' };
      else if (spec.goal === 'val' && best.o > 1e-5 * (1 + Math.abs(spec.value))) out = { status: 'infeasible', x: best.x };
      else out = { status: 'ok', x: best.x, partial: cut };
      out.method = 'Phi tuyến (Nelder–Mead)'; out.local = true;
    }
    if (out.status === 'ok') { out.x = out.x.map(v => { const r = Math.round(v * 1e9) / 1e9; return Math.abs(r) < 1e-9 ? 0 : r; }); const g = F(out.x); out.obj = g[0]; out.feasible = viol(g, false) <= 1e-3; }
    out.evals = evals; out.ms = Date.now() - t0; out.vars = V; return out;
  } finally {
    V.forEach(([r, c], i) => { const k = key(r, c); if (old[i]) s.cells.set(k, old[i]); else s.cells.delete(k); });
    calc.recalc();
  }
}

export function applySolution(doc, out) {
  const s = doc.wb.cur; doc.change('Solver', s, 'sheet', () => out.vars.forEach(([r, c], i) => { const k = key(r, c); s.cells.set(k, Object.assign({}, s.cells.get(k), { v: out.x[i] })); }));
}

export function openSolverDialog(doc) {
  if (doc.kind !== 'excel') return toast('Solver chỉ dành cho bảng tính', 'warn');
  const s = doc.wb.cur, P = s._solver || { target: addr(s.sel.r, s.sel.c), goal: 'max', value: 0, vars: '', nonneg: true, cons: [] };
  const inp = (v, ph) => h('input.inp', { value: v == null ? '' : v, placeholder: ph || '' });
  const target = inp(P.target), vars = inp(P.vars, 'ví dụ: B2:B4 hoặc B2, D2'), value = inp(P.value); value.type = 'number'; value.style.width = '110px';
  const goal = h('select.inp', [['max', 'Lớn nhất (Max)'], ['min', 'Nhỏ nhất (Min)'], ['val', 'Bằng giá trị']].map(o => h('option', { value: o[0] }, o[1]))); goal.value = P.goal; goal.style.width = '170px';
  const nonneg = h('input', { type: 'checkbox' }); nonneg.checked = P.nonneg;
  const list = h('div'), cons = P.cons.map(c => Object.assign({}, c));
  const draw = () => {
    list.innerHTML = '';
    cons.forEach((c, i) => {
      const a = inp(c.cell, 'Ô / vùng'), b = inp(c.val, 'Số hoặc ô'), op = h('select.inp', ['<=', '>=', '=', 'int', 'bin'].map(o => h('option', { value: o }, o === 'int' ? 'số nguyên' : o === 'bin' ? 'nhị phân 0/1' : o))); op.value = c.op;
      b.style.visibility = /int|bin/.test(c.op) ? 'hidden' : '';
      a.addEventListener('input', () => { c.cell = a.value; }); b.addEventListener('input', () => { c.val = b.value; }); op.addEventListener('change', () => { c.op = op.value; b.style.visibility = /int|bin/.test(c.op) ? 'hidden' : ''; });
      list.appendChild(h('div', { style: { display: 'flex', marginBottom: '4px' } }, a, op, b, h('button.btn', { title: 'Xóa ràng buộc', onclick: () => { cons.splice(i, 1); draw(); } }, ic('x', 14))));
    });
    if (!cons.length) list.appendChild(h('div.hint', 'Chưa có ràng buộc.'));
  };
  draw();
  const res = h('div.hint', { role: 'status' });
  const body = h('div.form', h('div.form-row', h('label.lbl', 'Ô mục tiêu (chứa công thức)'), target), h('div.form-row', h('label.lbl', 'Mục tiêu'), h('div', { style: { display: 'flex' } }, goal, value)), h('div.form-row', h('label.lbl', 'Các ô biến'), vars),
    h('div.form-row', h('label.lbl', 'Ràng buộc'), list, h('button.btn', { onclick: () => { cons.push({ cell: '', op: '<=', val: '' }); draw(); } }, ic('plus', 14), ' Thêm ràng buộc')), h('label.chk', nonneg, h('span', 'Biến không âm')), res);
  return dialog({ title: 'Bộ giải Solver', width: 540, body, enterKey: false, buttons: [{ label: 'Giải', primary: true, run: async (b, close) => {
    const spec = { target: target.value, goal: goal.value, value: +value.value || 0, vars: vars.value, nonneg: nonneg.checked, cons }; s._solver = JSON.parse(JSON.stringify(spec));
    res.textContent = 'Đang giải…'; await new Promise(r => setTimeout(r, 30));
    let o; try { o = solve(doc, spec); } catch (e) { res.textContent = e.message || String(e); return false; }
    if (o.status !== 'ok') { res.textContent = { infeasible: 'Không tìm thấy lời giải thỏa mãn mọi ràng buộc.', unbounded: 'Mục tiêu không bị chặn: hãy thêm ràng buộc.', limit: 'Hết thời gian mà chưa có lời giải.' }[o.status] + ' (' + o.method + ')'; return false; }
    applySolution(doc, o);
    const txt = 'Mục tiêu = ' + (+o.obj.toPrecision(12)) + '. ' + o.vars.map((v, i) => addr(v[0], v[1]) + ' = ' + o.x[i]).slice(0, 12).join('; ') + (o.vars.length > 12 ? '…' : '') + '. Cách giải: ' + o.method + ', ' + o.ms + ' ms.' + (o.local ? ' Đây có thể là cực trị địa phương.' : '') + (o.partial ? ' Dừng vì hết thời gian, kết quả có thể chưa tối ưu.' : '');
    close(true); dialog({ title: 'Kết quả Solver', width: 460, body: h('div.dlg-msg', txt), buttons: [{ label: 'Giữ kết quả', primary: true, value: true }, { label: 'Khôi phục giá trị cũ', run: () => { doc.undo(); } }] });
    return false;
  } }, { label: 'Đóng', value: null }] });
}
