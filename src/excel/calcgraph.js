// v0.2.1 — Tính lại tăng dần cho sổ lớn: chỉ tính ô đã đổi và các ô phụ thuộc (trước đây mỗi lần sửa một ô tính lại cả sổ).
// Cách nhận biết thay đổi: sau mỗi lượt, mỗi ô nhớ giá trị/công thức/khóa lần trước (_lv/_lf/_lk); lượt sau so lại toàn bộ (vài chục ms cho 300.000 ô).
import { key } from './model.js';
export const BIG = 2000;   // số công thức tối thiểu để bật tính tăng dần
// luôn tính lại: hàm biến động, hàm phụ thuộc trạng thái ẩn hàng, hàm trả tham chiếu động
const ALWAYS = /^(RAND|RANDBETWEEN|RANDARRAY|NOW|TODAY|CELL|INFO|SUBTOTAL|AGGREGATE)$/;
const WIDE = 64;
export const MISSING = {};   // đánh dấu ô công thức chưa có giá trị lưu
export function sameVal(a, b) { return a === b || (a !== a && b !== b) || !!(a && b && a.code && a.code === b.code); }   // NaN = NaN, lỗi cùng mã = nhau

export class Graph {
  constructor(calc, FN, parse, Ref) { this.calc = calc; this.FN = FN; this.parse = parse; this.Ref = Ref; this.by = new Map(); this.recs = new Map(); this.always = new Set(); this.ext = new Set(); this.sig = Graph.sig(calc.wb); }
  // cấu trúc sổ: đổi tên/thứ tự trang, bảng, tên định nghĩa → dựng lại từ đầu
  static sig(wb) { return JSON.stringify([wb.sheets.map(s => [s.name, (s.tables || []).map(t => [t.name, t.r1, t.c1, t.r2, t.c2, t.header, t.totals, t.cols])]), Object.keys(wb.names || {}).map(k => { const d = wb.names[k]; return [k, d && typeof d === 'object' ? d.f : String(d)]; })]); }
  slot(sheet) { let o = this.by.get(sheet); if (!o) this.by.set(sheet, o = { cells: new Map(), cols: new Map(), wide: [], ranges: new Map() }); return o; }
  addRef(sheet, r1, c1, r2, c2, rec) {
    const o = this.slot(sheet);
    if (r1 === r2 && c1 === c2) { const k = key(r1, c1); const a = o.cells.get(k); if (a) a.push(rec); else o.cells.set(k, [rec]); return; }
    const id = r1 + ',' + c1 + ',' + r2 + ',' + c2; let g = o.ranges.get(id);
    if (!g) {
      o.ranges.set(id, g = { r1, c1, r2, c2, recs: [], fired: 0 });
      if (c2 - c1 >= WIDE) o.wide.push(g); else for (let c = c1; c <= c2; c++) { const a = o.cols.get(c); if (a) a.push(g); else o.cols.set(c, [g]); }
    }
    if (g.recs[g.recs.length - 1] !== rec) g.recs.push(rec);
  }
  add(s, k, x) {
    const rec = { s, k, dead: false, mark: 0 }; let m = this.recs.get(s); if (!m) this.recs.set(s, m = new Map()); const old = m.get(k); if (old) this.kill(old); m.set(k, rec);
    if (!x._ast || x._src !== x.f) { const src0 = x._src; try { x._ast = this.parse(x.f); } catch (e) { x._ast = { t: 'err', v: e }; } if (src0 !== undefined || x._rs !== undefined) x._src = x.f; else x._pre = true; }
    this.walk(x._ast, { sheet: s, r: Math.floor(k / 20000), c: k % 20000, env: null }, rec, 0);
    return rec;
  }
  kill(rec) { rec.dead = true; this.always.delete(rec); this.ext.delete(rec); }
  walk(n, ctx, rec, depth) {
    if (!n || typeof n !== 'object') return;
    if (depth > 60) { this.always.add(rec); return; }
    switch (n.t) {
      case 'num': case 'str': case 'bool': case 'err': case 'missing': case 'arr': case 'val': return;
      case 'ref': case 'sref': {
        const c = this.calc, e0 = c._ext; c._ext = false;
        try { const R = n.t === 'ref' ? c.toRef(n, ctx) : c.structRef(n, ctx); (R.sheets && R.sheets.length ? R.sheets : [R.sheet]).forEach(sh => this.addRef(sh, R.r1, R.c1, R.r2, R.c2, rec)); if (R.sheet._lazyLoad) this.always.add(rec); }
        catch (e) { if (c._ext) this.ext.add(rec); else if (n.t === 'sref') this.always.add(rec); }
        c._ext = e0; return;
      }
      case 'name': {
        const names = this.calc.wb.names, d = names[n.n.toUpperCase()] || names[n.n]; if (d == null) { if (!this.FN[n.n.toUpperCase()]) this.always.add(rec); return; }
        try { this.walk(typeof d === 'object' && d.f ? (d._ast || (d._ast = this.parse(d.f))) : this.parse(String(d).replace(/^=/, '')), ctx, rec, depth + 1); } catch (e) { this.always.add(rec); } return;
      }
      case 'range':   // Sheet!$A$1:Sheet!$S$9 — hai đầu tĩnh → một vùng tĩnh
        if (n.a.t === 'ref' && n.b.t === 'ref') { const c = this.calc, e0 = c._ext; c._ext = false; try { const R = c.eval(n, ctx); this.addRef(R.sheet, R.r1, R.c1, R.r2, R.c2, rec); if (R.sheet._lazyLoad) this.always.add(rec); } catch (e) { if (c._ext) this.ext.add(rec); } c._ext = e0; return; }
        this.always.add(rec); this.walk(n.a, ctx, rec, depth + 1); this.walk(n.b, ctx, rec, depth + 1); return;
      case 'fn': { const f = n.n.replace(/^_XLFN\./, '').replace(/^_XLWS\./, '');
        if (f === 'INDIRECT' || f === 'OFFSET') {   // đích hiện tại được ghi vào đồ thị; khi đối số đổi, công thức được tính lại rồi ghi lại đích mới (rec.dyn)
          const c = this.calc, e0 = c._ext; rec.dyn = true;
          try { const R = c.eval(n, ctx); if (R instanceof this.Ref) { R.sheets.forEach(sh => this.addRef(sh, R.r1, R.c1, R.r2, R.c2, rec)); if (R.sheet._lazyLoad) this.always.add(rec); } else this.always.add(rec); } catch (e) { if (!e || !e.code) this.always.add(rec); }   // lỗi #REF! chỉ phụ thuộc đối số (đã theo dõi) và danh sách trang (sig)
          c._ext = e0;
        } if (!this.FN[f] || ALWAYS.test(f)) this.always.add(rec); for (let i = 0; i < n.args.length; i++) this.walk(n.args[i], ctx, rec, depth + 1); return; }
      case 'invoke': this.walk(n.f, ctx, rec, depth + 1); n.args.forEach(a => this.walk(a, ctx, rec, depth + 1)); return;
      default: this.walk(n.a, ctx, rec, depth + 1); this.walk(n.b, ctx, rec, depth + 1);
    }
  }
  build() { for (const s of this.calc.wb.sheets) s.cells.forEach((x, k) => { if (x.f) this.add(s, k, x); }); return this; }
  // từ danh sách ô đã đổi [sheet, key] → danh sách bản ghi công thức phải tính lại
  affected(changed, seedRecs) {
    const tag = ++Graph.tag; const out = [], q = changed.slice();
    const hit = rec => { if (rec.dead || rec.mark === tag) return; rec.mark = tag; out.push(rec); q.push([rec.s, rec.k]); };
    seedRecs.forEach(hit);
    for (let i = 0; i < q.length; i++) {
      const o = this.by.get(q[i][0]); if (!o) continue; const k = q[i][1];
      const a = o.cells.get(k); if (a) for (let j = 0; j < a.length; j++) hit(a[j]);
      const r = Math.floor(k / 20000), c = k % 20000;
      const chk = g => { if (g.fired !== tag && r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) { g.fired = tag; for (let j = 0; j < g.recs.length; j++) hit(g.recs[j]); } };
      const l = o.cols.get(c); if (l) for (let j = 0; j < l.length; j++) chk(l[j]);
      for (let j = 0; j < o.wide.length; j++) chk(o.wide[j]);
    }
    return out;
  }
}
Graph.tag = 0;

// ghi nhớ trạng thái mọi ô sau một lượt tính
export function snapshot(wb) {
  for (const s of wb.sheets) { const ks = new Array(s.cells.size); let i = 0; s.cells.forEach((x, k) => { x._lk = k; x._lv = x.v; x._lf = x.f; ks[i++] = k; }); s._snap = ks; }
}
// so với lần ghi nhớ trước → { cells: [[sheet, key]…], forms: [[sheet, key, x]…] công thức mới/đổi, gone: [[sheet, key]…] }; null khi thay đổi quá nhiều
export function diff(wb, max) {
  const cells = [], forms = [], gone = []; let over = false;
  for (const s of wb.sheets) {
    if (!s._snap) return null; let same = 0;
    s.cells.forEach((x, k) => {
      if (x._lk !== k) { cells.push([s, k]); if (x.f) forms.push([s, k, x]); if (cells.length > max) over = true; return; }
      same++; const fc = x._lf !== x.f; if (fc || !sameVal(x._lv, x.v)) { cells.push([s, k]); if (x.f) forms.push([s, k, x]); else if (fc) gone.push([s, k]); }
    });
    if (over || cells.length > max) return null;
    if (same < s._snap.length) { for (let i = 0; i < s._snap.length; i++) { const x = s.cells.get(s._snap[i]); if (!x) { cells.push([s, s._snap[i]]); gone.push([s, s._snap[i]]); } else if (x._lk !== s._snap[i] && !x.f) gone.push([s, s._snap[i]]); } if (cells.length > max) return null; }
  }
  return { cells, forms, gone };
}
