// Formula engine: tokenizer, Pratt parser, evaluator, reference shifting, calculation (with dynamic-array spill)
import { Err, E, errOf, isErr, colIndex, colName, key, MAX_ROWS, MAX_COLS, parseAddr } from './model.js';
import { generalNumber, parseInput } from './numfmt.js';
import { Graph, BIG, snapshot, diff, sameVal, MISSING } from './calcgraph.js';

// ------------------------------------------------------------------ tokenizer
const RE_ERR = /^#(DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|SPILL!|CALC!)/i;
export function tokenize(src) {
  const toks = []; let i = 0; const n = src.length;
  const push = (t, v, extra) => toks.push(Object.assign({ t, v, p: i }, extra || {}));
  while (i < n) {
    const ch = src[i];
    if (ch === ' ' || ch === '\n' || ch === '\r' || ch === '\t') { i++; continue; }
    const st = i;   // v0.1.9: vị trí BẮT ĐẦU của token (shiftFormula/formulaRefs dùng t.p làm điểm bắt đầu — trước đây ghi vị trí kết thúc → R12 dịch thành "R12R13")
    if (ch === '"') { let j = i + 1, s = ''; while (j < n) { if (src[j] === '"') { if (src[j + 1] === '"') { s += '"'; j += 2; continue; } break; } s += src[j++]; } push('str', s); i = j + 1; continue; }
    // v0.1.9: hàm/trường dấu chấm (A2.Team, A2.SetFields(…), (30).SetFields(…)) — chỉ khi '.' đứng ngay sau một giá trị
    if (ch === '.' && toks.length && /^(ref|rp|sref|str)$/.test(toks[toks.length - 1].t) && /[A-Za-z_À-ỹ]/.test(src[i + 1] || '')) { push('dot'); i++; continue; }
    if (ch === '#' && toks.length && toks[toks.length - 1].t === 'ref' && toks[toks.length - 1].v.kind === 'cell' && !/[A-Za-z]/.test(src[i + 1] || '')) { push('hash'); i++; continue; }   // v0.2.1: A1# = cả vùng tràn
    if (ch === '#') { const m = RE_ERR.exec(src.slice(i)); if (m) { push('err', m[0].toUpperCase()); i += m[0].length; continue; } }
    // sheet-qualified reference: 'My Sheet'!A1 or Sheet1!A1:B2 or [Book.xlsx]Sheet1!A1
    let sheet = null, j = i;
    if (ch === "'") { let k = i + 1, s = ''; while (k < n) { if (src[k] === "'") { if (src[k + 1] === "'") { s += "'"; k += 2; continue; } break; } s += src[k++]; } if (src[k + 1] === '!') { sheet = s; j = k + 2; } }
    else { const m = /^((?:\[[^\]\r\n]+\])?[A-Za-z_À-ỹ][\w.À-ỹ]*(?::(?:\[[^\]\r\n]+\])?[A-Za-z_À-ỹ][\w.À-ỹ]*)?)!/.exec(src.slice(i)); if (m) { sheet = m[1]; j = i + m[0].length; } }
    const rest = src.slice(j);
    let m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?::(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7}))?(?![\w(])/.exec(rest);
    if (m && colIndex(m[2]) < MAX_COLS && +m[4] >= 1) {
      const r1 = +m[4] - 1, c1 = colIndex(m[2]);
      const ref = { sheet, r1, c1, r2: r1, c2: c1, ar1: !!m[3], ac1: !!m[1], ar2: !!m[3], ac2: !!m[1], kind: 'cell' };
      if (m[6]) { ref.r2 = +m[8] - 1; ref.c2 = colIndex(m[6]); ref.ar2 = !!m[7]; ref.ac2 = !!m[5]; ref.kind = 'range'; }
      i = j + m[0].length; push('ref', ref, { p: st }); continue;
    }
    m = /^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![\w(])/.exec(rest);
    if (m) {
      const c1 = colIndex(m[2]), c2 = colIndex(m[4]);
      if (c1 < MAX_COLS && c2 < MAX_COLS) { i = j + m[0].length; push('ref', { sheet, r1: 0, c1, r2: MAX_ROWS - 1, c2, ar1: true, ar2: true, ac1: !!m[1], ac2: !!m[3], kind: 'col' }, { p: st }); continue; }
    }
    m = /^(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![\w(])/.exec(rest);
    if (m && (sheet || toks.length === 0 || /^(op|lp|fn|at|comma|semi)$/.test(toks[toks.length - 1].t))) { i = j + m[0].length; push('ref', { sheet, r1: +m[2] - 1, c1: 0, r2: +m[4] - 1, c2: MAX_COLS - 1, ar1: !!m[1], ar2: !!m[3], ac1: true, ac2: true, kind: 'row' }, { p: st }); continue; }
    if (sheet) { // Sheet!Name
      if (/^#REF!/i.test(rest)) { push('err', '#REF!'); i = j + 5; continue; }   // v0.2.1: Sheet!#REF! (ô nguồn đã bị xóa) → #REF!, không phải #NAME?
      const mm = /^[A-Za-z_\\][\w.]*/.exec(rest); if (mm) { push('name', mm[0], { sheet }); i = j + mm[0].length; continue; }
    }
    m = /^(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?/.exec(src.slice(i));
    if (m) { push('num', +m[0]); i += m[0].length; continue; }
    m = /^([A-Za-z_\\À-ỹ][\w.À-ỹ]*)(\s*\()?/.exec(src.slice(i));
    if (m) {
      const word = m[1];
      // structured reference Table1[Col]
      if (src[i + word.length] === '[') {
        let depth = 0, k = i + word.length; for (; k < n; k++) { if (src[k] === '[') depth++; else if (src[k] === ']') { depth--; if (!depth) break; } }
        push('sref', word, { spec: src.slice(i + word.length + 1, k) }); i = k + 1; continue;
      }
      if (m[2]) { push('fn', word.toUpperCase()); i += m[0].length; continue; }
      if (/^(TRUE|FALSE)$/i.test(word)) { push('bool', /^TRUE$/i.test(word)); i += word.length; continue; }
      push('name', word); i += word.length; continue;
    }
    const two = src.substr(i, 2);
    if (two === '<=' || two === '>=' || two === '<>') { push('op', two); i += 2; continue; }
    if ('+-*/^&=<>%:'.indexOf(ch) >= 0) { push('op', ch); i++; continue; }
    if (ch === '(') { push('lp'); i++; continue; }
    if (ch === ')') { push('rp'); i++; continue; }
    if (ch === ',') { push('comma'); i++; continue; }
    if (ch === ';') { push('semi'); i++; continue; }
    if (ch === '{') { push('lb'); i++; continue; }
    if (ch === '}') { push('rb'); i++; continue; }
    if (ch === '@') { push('at'); i++; continue; }   // v0.2.1: giao ngầm — lấy ô cùng hàng/cột (trước đây bỏ qua nên =@A1:A6 tràn thành mảng)
    throw new Err('#NAME?');
  }
  return toks;
}

// ------------------------------------------------------------------ parser
const BIN = { ':': 9, '^': 6, '*': 5, '/': 5, '+': 4, '-': 4, '&': 3, '=': 2, '<>': 2, '<': 2, '>': 2, '<=': 2, '>=': 2 };
export function parse(src) {
  const toks = tokenize(src); let p = 0;
  const peek = () => toks[p]; const next = () => toks[p++];
  function expr(minPrec) {
    let left = unary();
    for (;;) {
      const t = peek();
      if (!t) break;
      if (t.t === 'op' && t.v === '%') { next(); left = { t: 'pct', a: left }; continue; }
      if (t.t !== 'op' || BIN[t.v] === undefined || BIN[t.v] < minPrec) break;
      next();
      const prec = BIN[t.v];
      const right = expr(t.v === '^' ? prec : prec + 1);
      left = t.v === ':' ? { t: 'range', a: left, b: right } : { t: 'bin', op: t.v, a: left, b: right };
    }
    return left;
  }
  function unary() {
    const t = peek();
    if (t && t.t === 'op' && (t.v === '-' || t.v === '+')) { next(); const a = expr(7); return t.v === '-' ? { t: 'neg', a } : a; }
    if (t && t.t === 'at') { next(); const a = expr(BIN[':']); return { t: 'single', a, p: t.p, q: toks[p] ? endOf(p) : src.replace(/\s+$/, "").length }; }
    return primary();
  }
  function endOf(i) { let e = toks[i].p; while (e > 0 && /\s/.test(src[e - 1])) e--; return e; }
  function primary() {
    let node = primary0();
    for (;;) {
      const pk = peek(); if (!pk) break;
      if (pk.t === 'lp' && (node.t === 'fn' || node.t === 'paren' || node.t === 'name' || node.t === 'invoke')) { next(); node = { t: 'invoke', f: node, args: callArgs() }; continue; }
      if (pk.t === 'hash') { next(); node = { t: 'anchor', a: node, p: node.p, q: pk.p }; continue; }
      if (pk.t === 'dot') {   // v0.1.9: value.Func(args) → .FUNC(value, args); value.Field → FIELDVALUE(value, "Field")
        next(); const t2 = peek(); if (!t2) throw E.VALUE;
        if (t2.t === 'fn') { const call = primary0(); node = { t: 'fn', n: '.' + call.n, args: [node].concat(call.args) }; continue; }
        if (t2.t === 'name') { next(); t2.v.split('.').forEach(fld => { node = { t: 'fn', n: 'FIELDVALUE', args: [node, { t: 'str', v: fld }] }; }); continue; }
        throw E.NAME;
      }
      break;
    }
    return node;
  }
  function primary0() {
    const t = next();
    if (!t) throw E.VALUE;
    switch (t.t) {
      case 'num': return { t: 'num', v: t.v };
      case 'str': return { t: 'str', v: t.v };
      case 'bool': return { t: 'bool', v: t.v };
      case 'err': return { t: 'err', v: errOf(t.v) };
      case 'ref': return { t: 'ref', ref: t.v, p: t.p };
      case 'sref': return { t: 'sref', table: t.v, spec: t.spec, p: t.p };
      case 'name': return { t: 'name', n: t.v, sheet: t.sheet || null, p: t.p };
      case 'lp': { const e = expr(0); if (!peek() || peek().t !== 'rp') throw E.VALUE; next(); return { t: 'paren', a: e }; }
      case 'lb': {
        const rows = [[]];
        for (;;) {
          const x = peek(); if (!x) throw E.VALUE;
          if (x.t === 'rb') { next(); break; }
          if (x.t === 'comma') { next(); continue; }
          if (x.t === 'semi') { next(); rows.push([]); continue; }
          const neg = x.t === 'op' && x.v === '-'; if (neg) next();
          const v = next(); let val = v.t === 'num' ? v.v : v.t === 'str' ? v.v : v.t === 'bool' ? v.v : v.t === 'err' ? errOf(v.v) : null;
          if (neg && typeof val === 'number') val = -val;
          rows[rows.length - 1].push(val);
        }
        return { t: 'arr', v: rows };
      }
      case 'fn': {
        const args = [];
        if (peek() && peek().t === 'rp') { next(); return { t: 'fn', n: t.v, args }; }
        for (;;) {
          const x = peek();
          if (x && (x.t === 'comma' || x.t === 'rp')) args.push({ t: 'missing' });
          else args.push(expr(0));
          const sep = next();
          if (!sep) throw E.VALUE;
          if (sep.t === 'rp') break;
          if (sep.t !== 'comma') throw E.VALUE;
          if (peek() && peek().t === 'rp') { next(); args.push({ t: 'missing' }); break; }
        }
        return { t: 'fn', n: t.v, args };
      }
    }
    throw E.VALUE;
  }
  const ast = expr(0);
  if (p < toks.length) throw E.VALUE;
  return ast;
  function callArgs() {
    const args = [];
    if (peek() && peek().t === 'rp') { next(); return args; }
    for (;;) { const x = peek(); if (x && (x.t === 'comma' || x.t === 'rp')) args.push({ t: 'missing' }); else args.push(expr(0)); const sep = next(); if (!sep) throw E.VALUE; if (sep.t === 'rp') break; if (sep.t !== 'comma') throw E.VALUE; }
    return args;
  }
  return ast;
}

// v0.2.1: định dạng có điều kiện / kiểm tra dữ liệu phân tích lại cùng một công thức cho từng ô mỗi lần vẽ → giữ cây cú pháp và công thức đã dịch
let PC = new Map(), SC = new Map();
export function parseCached(src) { let a = PC.get(src); if (a === undefined) { if (PC.size > 20000) PC = new Map(); a = parse(src); PC.set(src, a); } return a; }
export function shiftCached(f, dr, dc) { if (!dr && !dc) return f; const k = dr + ',' + dc + ',' + f; let a = SC.get(k); if (a === undefined) { if (SC.size > 20000) SC = new Map(); a = shiftFormula(f, dr, dc); SC.set(k, a); } return a; }

// ------------------------------------------------------------------ values
export class Ref { constructor(sheet, r1, c1, r2, c2, sheets) { this.sheet = sheet; this.r1 = r1; this.c1 = c1; this.r2 = r2; this.c2 = c2; this.sheets = sheets || (sheet ? [sheet] : []); } get rows() { return this.r2 - this.r1 + 1; } get cols() { return this.c2 - this.c1 + 1; } }
export class Lambda { constructor(params, body, env) { this.params = params; this.body = body; this.env = env; } }
export function isArr(v) { return Array.isArray(v); }

// ------------------------------------------------------------------ coercion helpers (exported for functions)
export function num(v) {
  if (typeof v === 'number') return v;
  if (v == null) return 0;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (v instanceof Err) return v;
  if (typeof v === 'string') { if (v.trim() === '') return E.VALUE; if (/^\s*0\d+\s*$/.test(v)) return +v; const p = parseInput(v); return typeof p.v === 'number' ? p.v : E.VALUE; }
  if (v && v._entity) return v.basic !== undefined ? num(v.basic) : E.VALUE;   // v0.1.9: số có thêm trường vẫn tính được; thực thể → #VALUE!
  return E.VALUE;
}
export function str(v) {
  if (v == null) return '';
  if (typeof v === 'string') return v;
  if (typeof v === 'number') return generalNumber(v);
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (v instanceof Err) return v;
  if (v && v._entity) return v.basic !== undefined ? str(v.basic) : E.VALUE;   // v0.1.9: nối chuỗi với thực thể → #VALUE! như Excel (dùng VALUETOTEXT)
  return String(v);
}
export function bool(v) {
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (v == null) return false;
  if (v instanceof Err) return v;
  if (typeof v === 'string') { const u = v.toUpperCase(); if (u === 'TRUE') return true; if (u === 'FALSE') return false; return E.VALUE; }
  return E.VALUE;
}
const typeRank = v => typeof v === 'number' ? 1 : typeof v === 'string' ? 2 : typeof v === 'boolean' ? 3 : 0;
export function cmp(a, b) {
  if (a == null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b == null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  const ta = typeRank(a), tb = typeRank(b);
  if (ta !== tb) return ta - tb;
  if (ta === 2) { const x = a.toLowerCase(), y = b.toLowerCase(); return x < y ? -1 : x > y ? 1 : 0; }
  if (ta === 3) return (a ? 1 : 0) - (b ? 1 : 0);
  return a < b ? -1 : a > b ? 1 : 0;
}

// ------------------------------------------------------------------ function registry
export const FN = {};
export function defFn(name, f, opts) { FN[name] = Object.assign({ f }, opts || {}); }

// ------------------------------------------------------------------ evaluation
// v0.2.1: trạng thái tính nằm ngay trên ô (x._rs = số lượt·2 + 1 đang tính / + 2 đã xong), thay cho Map khóa chuỗi "Sheet!key" — nhanh hơn nhiều với sổ > 50.000 công thức
let RUN = 0;
const VEC_MAX = 3e6;   // tổng số phần tử cột được giữ trong bộ nhớ đệm tra cứu của một lượt tính
export class Calc {
  constructor(wb) { this.wb = wb; this.stack = []; this.run = ++RUN; this.circular = null; this.pass = 0; this.volatileHit = false; this._used = null; this._vec = null; this._vecN = 0; this._circN = 0; this._ext = false; this.inc = false; this.graph = null; this.lastMode = ''; }
  // công thức chạm tới trang tính chưa nạp: giữ giá trị đã lưu, ghi lại để ExcelDoc.recalc nạp trang rồi tính lại
  lazyHit(s) { (this.needLoad = this.needLoad || new Set()).add(s); this._ext = true; }
  // vùng đã dùng của trang tính; trong một lượt tính chỉ quét một lần (trước đây mỗi VLOOKUP/SUMIFS quét lại cả trang)
  usedOf(sheet) { if (!this._used) return sheet.used(); let u = this._used.get(sheet); if (!u) this._used.set(sheet, u = sheet.used()); return u; }
  // giá trị một cột (r1..r2) dạng mảng phẳng, dùng lại trong cùng lượt tính. KHÔNG được sửa mảng trả về.
  colVec(sheet, c, r1, r2) {
    const u = this.usedOf(sheet); r2 = Math.min(r2, Math.max(u.r2, r1));
    const m = this._vec; let bySheet = null, k = null;
    if (m) { bySheet = m.get(sheet); if (!bySheet) m.set(sheet, bySheet = new Map()); k = c + ':' + r1 + ':' + r2; const hit = bySheet.get(k); if (hit) { hit.n++; return hit; } }
    const c0 = this._circN; const v = new Array(r2 - r1 + 1); for (let r = r1; r <= r2; r++) v[r - r1] = this.cellValue(sheet, r, c);
    const o = { v, n: 1, ix: null };
    if (m && c0 === this._circN && this._vec === m) { if (this._vecN + v.length > VEC_MAX) { m.clear(); this._vecN = 0; bySheet = new Map(); m.set(sheet, bySheet); } this._vecN += v.length; bySheet.set(k, o); }   // có tham chiếu vòng → không giữ
    return o;
  }
  // chỉ mục giá trị → danh sách vị trí (chữ không phân biệt hoa thường; chuỗi số có thêm khóa số); null khi cột mới dùng ít lần
  vecIndex(o) {
    if (o.ix || o.n < 3) return o.ix;
    const ix = o.ix = new Map(); const add = (k, i) => { const a = ix.get(k); if (a) a.push(i); else ix.set(k, [i]); };
    for (let i = 0; i < o.v.length; i++) { const x = o.v[i]; if (typeof x === 'number') add(x, i); else if (typeof x === 'string') { add(x.toLowerCase(), i); if (x.trim() !== '' && !isNaN(+x)) add(+x, i); } }
    return ix;
  }
  sheetOf(name, ctx) {
    if (!name) return ctx.sheet;
    let targetWb = this.wb;
    let cleanName = name.replace(/^'|'$/g, '').trim();
    // Support cross-workbook references [Book.xlsx]Sheet or 'C:\path\[Book.xlsx]Sheet'
    const wbMatch = /^(\[[^\]]+\]|.+?\[[^\]]+\])(.*)$/.exec(cleanName);
    if (wbMatch) {
      const wbSpec = wbMatch[1];
      cleanName = wbMatch[2].trim().replace(/^'|'$/g, '');
      const bMatch = /\[([^\]]+)\]/.exec(wbSpec);
      const rawWbName = bMatch ? bMatch[1] : wbSpec;
      const baseWb = rawWbName.replace(/\.xlsx?$|\.xlsm$/i, '').toLowerCase();
      if (typeof window !== 'undefined' && window.OOS && Array.isArray(window.OOS.docs)) {
        const foundDoc = window.OOS.docs.find(d => {
          if (d.kind !== 'excel' || !d.wb) return false;
          const dn = (d.name || '').toLowerCase();
          const fn = (d.path ? d.path.split(/[\\/]/).pop() : '').toLowerCase();
          return dn === baseWb || dn === rawWbName.toLowerCase() || fn === rawWbName.toLowerCase();
        });
        if (foundDoc && foundDoc.wb) targetWb = foundDoc.wb;
      }
      if (targetWb === this.wb && typeof window !== 'undefined' && window.OOS_EXTERNAL_WORKBOOKS && window.OOS_EXTERNAL_WORKBOOKS[rawWbName]) {
        targetWb = window.OOS_EXTERNAL_WORKBOOKS[rawWbName];
      }
      if (targetWb === this.wb) { this._ext = true; throw E.REF; }   // v0.2.1: sổ ngoài chưa mở → computeCell giữ giá trị đã lưu như Excel
    }
    if (!cleanName && targetWb !== this.wb && targetWb.sheets && targetWb.sheets.length) {
      return targetWb.sheets[0];
    }
    if (cleanName.indexOf(':') >= 0) {
      const parts = cleanName.split(':');
      const s1 = targetWb.sheet(parts[0].replace(/^'|'$/g, '').trim());
      const s2 = targetWb.sheet(parts[1].replace(/^'|'$/g, '').trim());
      if (!s1 || !s2) throw E.REF;
      const idx1 = targetWb.sheets.indexOf(s1), idx2 = targetWb.sheets.indexOf(s2);
      if (idx1 < 0 || idx2 < 0) throw E.REF;
      const sheets = targetWb.sheets.slice(Math.min(idx1, idx2), Math.max(idx1, idx2) + 1);
      s1._3dSheets = sheets;
      return s1;
    }
    const s = targetWb.sheet(cleanName);
    if (!s) throw E.REF;
    if (s._lazyLoad) this.lazyHit(s);
    return s;
  }
  // value of a cell, computing formulas on demand
  cellValue(sheet, r, c) {
    const x = sheet.cells.get(key(r, c));
    if (!x) { const sp = sheet.spill.get(key(r, c)); return sp ? sp.v : null; }
    if (x.f) {
      const st = x._rs;
      if (st === this.run * 2 + 2) return x.v === undefined ? null : x.v;
      if (this.inc && !x._d && st !== undefined) return x.v === undefined ? null : x.v;   // v0.2.1: tính tăng dần — ô không bị ảnh hưởng giữ nguyên
      if (st === this.run * 2 + 1) { this._circN++; this.circular = this.circular || { sheet: sheet.name, r, c }; return 0; }
      this.computeCell(sheet, r, c, x);
    }
    return x.v === undefined ? null : x.v;
  }
  computeCell(sheet, r, c, x) {
    x._rs = this.run * 2 + 1; if (x._d) x._d = false;
    const ext0 = this._ext, keep = x.v != null && (x._src === undefined || x._src === x.f || x._pre); if (x._pre) x._pre = false; this._ext = false;
    let v;
    try {
      if (!x._ast || x._src !== x.f) { x._src = x.f; try { x._ast = parse(x.f); } catch (e) { x._ast = { t: 'err', v: e instanceof Err ? e : E.NAME }; } }
      v = this.eval(x._ast, { sheet, r, c, env: null });
      if (v instanceof Ref) v = this.deref(v, true);
      if (v instanceof Lambda) v = E.CALC;
      if (isArr(v)) v = this.spill(sheet, r, c, v);
      if (v == null) v = 0;   // v0.2.1: =A1 với A1 trống cho 0 như Excel (trước đây để trống)
    } catch (e) { v = e instanceof Err ? e : (console.warn(e), E.VALUE); }
    if (this._ext && keep) v = x.v;
    this._ext = ext0;
    x.v = v;
    x._rs = this.run * 2 + 2;
    return v;
  }
  spill(sheet, r, c, arr) {
    const rows = arr.length, cols = arr[0] ? arr[0].length : 0;
    if (rows === 1 && cols === 1) return arr[0][0];
    if (!rows || !cols) return E.CALC;
    // blocked?
    for (let i = 0; i < rows; i++) for (let j = 0; j < cols; j++) {
      if (!i && !j) continue;
      const k = key(r + i, c + j); const o = sheet.cells.get(k);
      if (o && (o.v != null || o.f)) return E.SPILL;
      const sp = sheet.spill.get(k); if (sp && sp.src !== key(r, c)) return E.SPILL;
    }
    const src = key(r, c);
    for (let i = 0; i < rows; i++) for (let j = 0; j < cols; j++) { if (!i && !j) continue; let v = arr[i][j]; if (v instanceof Ref) v = this.deref(v, true); sheet.spill.set(key(r + i, c + j), { src, v: v == null ? null : v }); }
    const c0 = sheet.cells.get(src); if (c0) c0.spillTo = { r2: r + rows - 1, c2: c + cols - 1 };
    let v0 = arr[0][0]; if (v0 instanceof Ref) v0 = this.deref(v0, true);
    return v0 == null ? 0 : v0;
  }
  // Sổ lớn vừa mở từ .xlsx: tin giá trị đã lưu như Excel, chỉ tính ô thiếu giá trị và hàm biến động
  adopt() {
    let n = 0; for (const s of this.wb.sheets) s.cells.forEach(x => { if (x.f) n++; }); if (n < BIG) return false;
    for (const s of this.wb.sheets) s.cells.forEach(x => { if (x.f) x._rs = 0; });
    snapshot(this.wb); for (const s of this.wb.sheets) s.cells.forEach(x => { if (x.f && x.v == null) x._lv = MISSING; });
    this.inc = true; this.graph = null; return true;
  }
  recalcInc() {
    if (!this.inc && !this.graph) return false;
    if (this.circular || this.wb.sheets.some(s => s.spill.size)) return false;
    const d = diff(this.wb, 20000); if (!d) return false;
    let G = this.graph; if (G && G.sig !== Graph.sig(this.wb)) return false;
    if (!G) G = this.graph = new Graph(this, FN, parse, Ref).build();
    else { d.gone.forEach(a => { const m = G.recs.get(a[0]), r = m && m.get(a[1]); if (r) { G.kill(r); m.delete(a[1]); } }); d.forms.forEach(a => G.add(a[0], a[1], a[2])); }
    const forms = []; d.forms.forEach(a => { const m = G.recs.get(a[0]), r = m && m.get(a[1]); if (r) forms.push(r); });
    const always = Array.from(G.always);
    if (G.ext.size && typeof window !== 'undefined' && (window.OOS_EXTERNAL_WORKBOOKS || (window.OOS && (window.OOS.docs || []).filter(x => x.kind === 'excel').length > 1))) G.ext.forEach(r => always.push(r));
    this.inc = true; let total = 0;
    const compute = list => {   // mỗi đợt một lượt chạy riêng để không đọc lại bộ đệm cột cũ
      this.run = ++RUN; this._used = new Map(); this._vec = new Map(); this._vecN = 0; total += list.length;
      list.forEach(r => { const x = r.s.cells.get(r.k); if (x && x.f) x._d = true; });
      list.forEach(r => { const x = r.s.cells.get(r.k); if (x && x._d) this.computeCell(r.s, Math.floor(r.k / 20000), r.k % 20000, x); });
      list.forEach(r => { if (r.dyn && !r.dead) { const x = r.s.cells.get(r.k), al = G.always.has(r); if (x && x.f) { G.add(r.s, r.k, x); if (!al && G.always.size) { const n2 = G.recs.get(r.s).get(r.k); if (G.always.has(n2) && always.indexOf(n2) < 0) always.push(n2); } } } });
    };
    let settled = false;
    try {
      const first = G.affected(d.cells, forms); if (first.length) compute(first);
      // hàm biến động / INDIRECT: tính lại, chỉ lan tiếp khi giá trị thật sự đổi; lặp tới khi ổn định
      for (let i = 0; i < 8 && !settled; i++) {
        if (!always.length) { settled = true; break; }
        const old = always.map(r => { const x = r.s.cells.get(r.k); return x && x.v; }); compute(always);
        const ch = []; always.forEach((r, j) => { const x = r.s.cells.get(r.k); if (x && !sameVal(x.v, old[j])) ch.push([r.s, r.k]); });
        if (!ch.length) { settled = true; break; }
        const next = G.affected(ch, []); if (!next.length) { settled = true; break; } compute(next);
        if (always.every(r => /^(RAND|NOW|TODAY)/i.test((r.s.cells.get(r.k) || {}).f || ''))) settled = true;
      }
    } finally { this._used = null; this._vec = null; this._vecN = 0; }
    if (!settled) return false;
    if (this.wb.sheets.some(s => s.spill.size)) return false;   // vừa sinh mảng động → tính đủ như cũ
    snapshot(this.wb); this.lastMode = 'inc:' + total; return true;
  }
  recalc(full) {
    if (!full && this.recalcInc()) return this.circular;
    this.inc = false; this.graph = null; this.lastMode = 'full'; let nf = 0;
    this.circular = null;
    const prevSpill = this.wb.sheets.some(s => s.spill.size);
    for (const s of this.wb.sheets) { s.spill = new Map(); s.cells.forEach(x => { if (x.spillTo) delete x.spillTo; }); }
    try {
      for (let pass = 0; pass < 6; pass++) {
        this.run = ++RUN; this._used = new Map(); this._vec = new Map(); this._vecN = 0;
        const done = this.run * 2 + 2; let computedAny = false;
        for (const s of this.wb.sheets) s.cells.forEach((x, k) => { if (x.f && x._rs !== done) { nf++; this.computeCell(s, Math.floor(k / 20000), k % 20000, x); computedAny = true; } });
        if (!computedAny) break;
        if (!prevSpill && !this.wb.sheets.some(s => s.spill.size)) break;   // v0.2.1: chỉ lặp thêm khi có mảng động (trước đây luôn tính 2 lần)
      }
    } finally { this._used = null; this._vec = null; this._vecN = 0; }
    if (nf >= BIG && !this.circular && !this.wb.sheets.some(s => s.spill.size)) { snapshot(this.wb); this.inc = true; }   // lượt sau chỉ tính phần thay đổi
    return this.circular;
  }
  // evaluate a formula string in a context (used by data validation / conditional formatting / name box)
  evalFormula(src, sheet, r, c) {
    try { const v = this.eval(parseCached(src), { sheet, r: r || 0, c: c || 0, env: null }); return v instanceof Ref ? this.deref(v, true) : v; } catch (e) { return e instanceof Err ? e : E.VALUE; }
  }
  // materialize a Ref as 2D array (clipped to used area unless keepShape)
  deref(ref, toScalarIfSingle) {
    if (!(ref instanceof Ref)) return ref;
    if (ref.r1 === ref.r2 && ref.c1 === ref.c2) { const v = this.cellValue(ref.sheet, ref.r1, ref.c1); return toScalarIfSingle ? v : [[v]]; }
    let { r1, c1, r2, c2 } = ref;
    if (r2 - r1 > 5000 || c2 - c1 > 500) { const u = this.usedOf(ref.sheet); r2 = Math.min(r2, Math.max(u.r2, r1)); c2 = Math.min(c2, Math.max(u.c2, c1)); }
    const out = [];
    for (let r = r1; r <= r2; r++) { const row = []; for (let c = c1; c <= c2; c++) row.push(this.cellValue(ref.sheet, r, c)); out.push(row); }
    return out;
  }
  // iterate values in a Ref without allocating (skips empty cells when sparse)
  eachIn(ref, fn) {
    const sheets = (ref.sheets && ref.sheets.length) ? ref.sheets : [ref.sheet];
    for (let si = 0; si < sheets.length; si++) {
      const sheet = sheets[si];
      const area = (ref.r2 - ref.r1 + 1) * (ref.c2 - ref.c1 + 1);
      if (area > sheet.cells.size * 4 + 64) {
        const ks = [];
        sheet.cells.forEach((x, k) => { const r = Math.floor(k / 20000), c = k % 20000; if (r >= ref.r1 && r <= ref.r2 && c >= ref.c1 && c <= ref.c2) ks.push(k); });
        sheet.spill.forEach((x, k) => { const r = Math.floor(k / 20000), c = k % 20000; if (r >= ref.r1 && r <= ref.r2 && c >= ref.c1 && c <= ref.c2) ks.push(k); });
        ks.sort((a, b) => a - b);
        for (const k of ks) { const r = Math.floor(k / 20000), c = k % 20000; fn(this.cellValue(sheet, r, c), r, c, sheet); }
      } else {
        for (let r = ref.r1; r <= ref.r2; r++) for (let c = ref.c1; c <= ref.c2; c++) fn(this.cellValue(sheet, r, c), r, c, sheet);
      }
    }
  }
  toRef(node, ctx) {
    const R = node.ref; const sheet = this.sheetOf(R.sheet, ctx);
    const sheets = (sheet && sheet._3dSheets) ? sheet._3dSheets : (sheet ? [sheet] : []);
    if (sheet) delete sheet._3dSheets;
    return new Ref(sheet, Math.min(R.r1, R.r2), Math.min(R.c1, R.c2), Math.max(R.r1, R.r2), Math.max(R.c1, R.c2), sheets);
  }
  eval(node, ctx) {
    switch (node.t) {
      case 'num': case 'str': case 'bool': return node.v;
      case 'err': throw node.v;
      case 'missing': return null;
      case 'paren': return this.eval(node.a, ctx);
      case 'arr': return node.v;
      case 'ref': return this.toRef(node, ctx);
      case 'sref': return this.structRef(node, ctx);
      case 'range': {
        const a = this.eval(node.a, ctx), b = this.eval(node.b, ctx);
        if (!(a instanceof Ref) || !(b instanceof Ref)) throw E.VALUE;
        return new Ref(a.sheet, Math.min(a.r1, b.r1), Math.min(a.c1, b.c1), Math.max(a.r2, b.r2), Math.max(a.c2, b.c2));
      }
      case 'name': {
        if (ctx.env) { let e = ctx.env; while (e) { if (Object.prototype.hasOwnProperty.call(e.vars, node.n.toUpperCase())) return e.vars[node.n.toUpperCase()]; e = e.parent; } }
        const def = this.wb.names[node.n.toUpperCase()] || this.wb.names[node.n];
        if (def == null) {
          // v0.0.6: eta-reduced lambdas — a bare function name used as a value (GROUPBY(..., SUM), MAP(x, ABS), PIVOTBY(..., AVERAGE))
          // v0.1.9: tên bảng trần (ROWS(Table1), SUM(Table1)) = vùng dữ liệu của bảng, như Table1[#Data]
          if (!node.sheet && ctx.sheet && ctx.sheet.wb && ctx.sheet.wb.sheets.some(sh => (sh.tables || []).some(x => x.name.toLowerCase() === node.n.toLowerCase()))) return this.structRef({ t: 'sref', table: node.n, spec: '' }, ctx);
          const fnName = node.n.toUpperCase();
          if (FN[fnName]) return new Lambda(['_ETA1', '_ETA2', '_ETA3'], { t: 'eta', n: fnName }, null);
          // v0.1.9: x.Team (x là biến LET/tên định nghĩa giữ thực thể) → FIELDVALUE
          if (node.n.indexOf('.') > 0 && FN.FIELDVALUE) { const parts = node.n.split('.'); let nd = { t: 'name', n: parts[0], sheet: node.sheet }; parts.slice(1).forEach(fld => { nd = { t: 'fn', n: 'FIELDVALUE', args: [nd, { t: 'str', v: fld }] }; }); return this.eval(nd, ctx); }
          throw E.NAME;
        }
        if (typeof def === 'object' && def.f) return this.eval(def._ast || (def._ast = parse(def.f)), ctx);
        return this.eval(parse(String(def).replace(/^=/, '')), ctx);
      }
      case 'single': {
        const v = this.eval(node.a, ctx); if (!(v instanceof Ref)) return isArr(v) ? v[0][0] : v;
        if (v.r1 === v.r2 && v.c1 === v.c2) return v;
        const r = v.r1 === v.r2 ? v.r1 : ctx.r, c = v.c1 === v.c2 ? v.c1 : ctx.c; if (r < v.r1 || r > v.r2 || c < v.c1 || c > v.c2) throw E.VALUE; return new Ref(v.sheet, r, c, r, c);
      }
      case 'anchor': {
        const v = this.eval(node.a, ctx); if (!(v instanceof Ref)) throw E.REF; const x = v.sheet.cells.get(key(v.r1, v.c1)); if (!x || !x.f) throw E.REF; this.cellValue(v.sheet, v.r1, v.c1);
        const t = x.spillTo; if (!t && x.v === E.SPILL) throw E.REF; return t ? new Ref(v.sheet, v.r1, v.c1, t.r2, t.c2) : v;
      }
      case 'neg': return this.unop(this.eval(node.a, ctx), v => { const n = num(v); return n instanceof Err ? n : -n; });
      case 'pct': return this.unop(this.eval(node.a, ctx), v => { const n = num(v); return n instanceof Err ? n : n / 100; });
      case 'bin': return this.binop(node.op, this.eval(node.a, ctx), this.eval(node.b, ctx));
      case 'fn': return this.call(node, ctx);
      case 'eta': { const args = []; const env = ctx.env; ['_ETA1', '_ETA2', '_ETA3'].forEach(k => { if (env && env.vars[k] !== null && env.vars[k] !== undefined) args.push({ t: 'val', v: env.vars[k] }); }); return this.call({ t: 'fn', n: node.n, args }, ctx); }
      case 'val': return node.v;
      case 'invoke': { const f = this.eval(node.f, ctx); if (!(f instanceof Lambda)) throw E.VALUE; return this.applyLambda(f, node.args.map(a => this.eval(a, ctx)), ctx); }
    }
    throw E.VALUE;
  }
  structRef(node, ctx) {
    const t = (ctx.sheet.wb.sheets.reduce((acc, s) => acc || s.tables.find(x => x.name.toLowerCase() === node.table.toLowerCase()) && { s, x: s.tables.find(x => x.name.toLowerCase() === node.table.toLowerCase()) }, null));
    if (!t) throw E.REF;
    const { s, x } = t; const spec = node.spec.replace(/[\[\]]/g, '').split(',').map(z => z.trim());
    let r1 = x.r1 + (x.header === false ? 0 : 1), r2 = x.r2 - (x.totals ? 1 : 0), c1 = x.c1, c2 = x.c2;   // v0.1.9: bảng không tiêu đề / có hàng tổng
    for (const sp of spec) {
      if (/^#all$/i.test(sp)) { r1 = x.r1; r2 = x.r2; } else if (/^#totals$/i.test(sp)) { r1 = r2 = x.r2; } else if (/^#headers$/i.test(sp)) { r1 = r2 = x.r1; } else if (/^#data$/i.test(sp)) { /* default */ }
      else if (/^#this row$/i.test(sp) || /^@/.test(sp)) { r1 = r2 = ctx.r; const col = /^@/.test(sp) ? sp.slice(1).trim() : ''; if (col) { const ci = this.tableCol(s, x, col); c1 = c2 = ci; } }   // v0.1.9: [#This Row] không phải tên cột (trước đây → #REF!)
      else if (sp) { const ci = this.tableCol(s, x, sp); c1 = c2 = ci; }
    }
    return new Ref(s, r1, c1, r2, c2);
  }
  tableCol(s, x, name) { if (x.cols) { const i = x.cols.findIndex(n => String(n).toLowerCase() === String(name).toLowerCase()); if (i >= 0) return x.c1 + i; } for (let c = x.c1; c <= x.c2; c++) if (String(s.value(x.r1, c)).toLowerCase() === name.toLowerCase()) return c; throw E.REF; }
  unop(v, f) {
    if (v instanceof Ref) v = this.deref(v, true);
    if (isArr(v)) return v.map(row => row.map(x => x instanceof Err ? x : f(x)));
    if (v instanceof Err) return v;
    return f(v);
  }
  binop(op, a, b) {
    if (a instanceof Ref) a = this.deref(a, true);
    if (b instanceof Ref) b = this.deref(b, true);
    if (isArr(a) || isArr(b)) {
      const A = isArr(a) ? a : [[a]], B = isArr(b) ? b : [[b]];
      const rows = Math.max(A.length, B.length), cols = Math.max(A[0].length, B[0].length);
      const out = [];
      for (let i = 0; i < rows; i++) {
        const row = [];
        for (let j = 0; j < cols; j++) {
          const x = A.length === 1 ? A[0] : A[i], y = B.length === 1 ? B[0] : B[i];
          const xv = x ? (x.length === 1 ? x[0] : x[j]) : undefined, yv = y ? (y.length === 1 ? y[0] : y[j]) : undefined;
          row.push(xv === undefined || yv === undefined ? E.NA : this.scalarOp(op, xv, yv));
        }
        out.push(row);
      }
      return out;
    }
    return this.scalarOp(op, a, b);
  }
  scalarOp(op, a, b) {
    if (a instanceof Err) return a; if (b instanceof Err) return b;
    switch (op) {
      case '&': { const x = str(a), y = str(b); if (x instanceof Err) return x; if (y instanceof Err) return y; return x + y; }
      case '=': return cmp(a, b) === 0;
      case '<>': return cmp(a, b) !== 0;
      case '<': return cmp(a, b) < 0;
      case '>': return cmp(a, b) > 0;
      case '<=': return cmp(a, b) <= 0;
      case '>=': return cmp(a, b) >= 0;
    }
    const x = num(a); if (x instanceof Err) return x; const y = num(b); if (y instanceof Err) return y;
    switch (op) {
      case '+': return fix(x + y);
      case '-': return fix(x - y);
      case '*': return x * y;
      case '/': return y === 0 ? E.DIV0 : x / y;
      case '^': { if (x === 0 && y === 0) return E.NUM; const r = Math.pow(x, y); return isFinite(r) && !isNaN(r) ? r : E.NUM; }
    }
    return E.VALUE;
  }
  call(node, ctx) {
    const name = node.n.replace(/^_XLFN\./, '').replace(/^_XLWS\./, '');
    // LAMBDA invocation of a name or LET variable
    let def = FN[name];
    if (!def) {
      let lam = null;
      if (ctx.env) { let e = ctx.env; while (e && !lam) { if (e.vars[name] instanceof Lambda) lam = e.vars[name]; e = e.parent; } }
      if (!lam && this.wb.names[name]) { const v = this.eval({ t: 'name', n: name }, ctx); if (v instanceof Lambda) lam = v; }
      if (lam) return this.applyLambda(lam, node.args.map(a => this.eval(a, ctx)), ctx);
      throw E.NAME;
    }
    if (def.special) return def.f(node.args, ctx, this);
    const args = node.args.map(def.errArgs ? a => { try { return this.eval(a, ctx); } catch (e) { if (e instanceof Err) return e; throw e; } } : a => this.eval(a, ctx));
    if (def.min != null && args.length < def.min) throw E.VALUE;
    // lift scalar functions over array/range args (dynamic arrays)
    if (def.scalar) {
      const shapeIdx = []; let rows = 1, cols = 1;
      for (let i = 0; i < args.length; i++) {
        if (def.scalar === 'first' && i > 0) break;
        let v = args[i];
        if (v instanceof Ref && !(v.r1 === v.r2 && v.c1 === v.c2)) { v = args[i] = this.deref(v); }
        else if (v instanceof Ref) { args[i] = this.cellValue(v.sheet, v.r1, v.c1); continue; }
        if (isArr(v)) { shapeIdx.push(i); rows = Math.max(rows, v.length); cols = Math.max(cols, v[0].length); }
      }
      for (let i = 0; i < args.length; i++) if (args[i] instanceof Ref) args[i] = this.deref(args[i], true);
      if (shapeIdx.length) {
        const out = [];
        for (let r = 0; r < rows; r++) {
          const row = [];
          for (let c = 0; c < cols; c++) {
            let outside = false; // v0.2.0: vị trí nằm ngoài kích thước của một mảng đối số (vd {1,2}+{1,2,3}) → #N/A như Excel
            const a2 = args.map((v, i) => { if (shapeIdx.indexOf(i) < 0) return v; const z = (v[v.length === 1 ? 0 : r] || [])[v[0].length === 1 ? 0 : c]; if (z === undefined) outside = true; return z; });
            if (outside) { row.push(E.NA); continue; }
            try { row.push(def.f(a2, ctx, this)); } catch (e) { row.push(e instanceof Err ? e : E.VALUE); }
          }
          out.push(row);
        }
        return out;
      }
    }
    return def.f(args, ctx, this);
  }
  applyLambda(lam, vals, ctx) {
    if (vals.length > lam.params.length) throw E.VALUE;
    const vars = {}; lam.params.forEach((p, i) => { vars[p] = vals[i] === undefined ? null : vals[i]; });
    return this.eval(lam.body, Object.assign({}, ctx, { env: { vars, parent: lam.env } }));
  }
}
function fix(v) { return Math.abs(v) < 1e-15 ? 0 : +v.toPrecision(15); }

// ------------------------------------------------------------------ formula text utilities
// shift relative references (copy / fill / move). dr, dc = offset
export function shiftFormula(f, dr, dc) {
  if (!dr && !dc) return f;
  try {
    const toks = tokenize(f);
    let out = '', last = 0;
    for (const t of toks) {
      if (t.t !== 'ref') continue;
      const R = t.v; const start = srcPosOf(f, t, last);
      if (start < 0) continue;
      const len = refLen(f, start);
      out += f.slice(last, start) + refText(R, dr, dc);
      last = start + len;
    }
    return out + f.slice(last);
  } catch (e) { return f; }
}
function srcPosOf(f, t, from) { return t.p >= from ? t.p : -1; }
function refLen(f, start) {
  const m = /^(?:'(?:[^']|'')*'!|[A-Za-z_À-ỹ][\w.À-ỹ]*!)?(?:\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+)/.exec(f.slice(start));
  return m ? m[0].length : 0;
}
export function refText(R, dr, dc) {
  const sh = R.sheet ? ((/^[A-Za-z_][\w]*$/.test(R.sheet) && !/^[A-Za-z]{1,3}\d+$/.test(R.sheet)) ? R.sheet : "'" + R.sheet.replace(/'/g, "''") + "'") + '!' : '';   // v0.1.9: tên có dấu chấm / giống địa chỉ ô → đặt trong nháy như Excel
  const sr = (r, a) => a ? r : r + (dr || 0), sc = (c, a) => a ? c : c + (dc || 0);
  const bad = v => v < 0;
  if (R.kind === 'col') { const c1 = sc(R.c1, R.ac1), c2 = sc(R.c2, R.ac2); if (bad(c1) || bad(c2)) return '#REF!'; return sh + (R.ac1 ? '$' : '') + colName(c1) + ':' + (R.ac2 ? '$' : '') + colName(c2); }
  if (R.kind === 'row') { const r1 = sr(R.r1, R.ar1), r2 = sr(R.r2, R.ar2); if (bad(r1) || bad(r2)) return '#REF!'; return sh + (R.ar1 ? '$' : '') + (r1 + 1) + ':' + (R.ar2 ? '$' : '') + (r2 + 1); }
  const r1 = sr(R.r1, R.ar1), c1 = sc(R.c1, R.ac1);
  if (bad(r1) || bad(c1)) return '#REF!';
  let s = sh + (R.ac1 ? '$' : '') + colName(c1) + (R.ar1 ? '$' : '') + (r1 + 1);
  if (R.kind === 'range') { const r2 = sr(R.r2, R.ar2), c2 = sc(R.c2, R.ac2); if (bad(r2) || bad(c2)) return '#REF!'; s += ':' + (R.ac2 ? '$' : '') + colName(c2) + (R.ar2 ? '$' : '') + (r2 + 1); }
  return s;
}
// adjust references for inserted/deleted rows or columns on `sheetName`.
// axis 'r' | 'c', at index, n (positive insert, negative delete)
// band {lo, hi}: chỉ dịch một dải cột (axis 'r') hoặc dải hàng (axis 'c') — "Chèn ô / Xóa ô"; tham chiếu không nằm trọn trong dải thì giữ nguyên như Excel.
export function adjustFormulaForInsert(f, formulaSheet, sheetName, axis, at, n, band) {
  try {
    const toks = tokenize(f);
    let out = '', last = 0;
    for (const t of toks) {
      if (t.t !== 'ref') continue;
      const R = Object.assign({}, t.v);
      const target = R.sheet || formulaSheet;
      if (target.toLowerCase() !== sheetName.toLowerCase()) continue;
      if (band && (R.kind === 'col' || R.kind === 'row' || (axis === 'r' ? R.c1 < band.lo || R.c2 > band.hi : R.r1 < band.lo || R.r2 > band.hi))) continue;
      const start = t.p, len = refLen(f, start);
      let dead = false;
      const mv = (v, isEnd) => {
        if (n > 0) return v >= at ? v + n : v;
        const delEnd = at - n - 1; // deleting [at, delEnd]
        if (v < at) return v;
        if (v > delEnd) return v + n;
        return isEnd ? at - 1 : at; // inside deleted block
      };
      if (axis === 'r' && R.kind !== 'col') {
        if (n < 0 && R.r1 >= at && R.r2 <= at - n - 1) dead = true;
        R.r1 = mv(R.r1, false); R.r2 = mv(R.r2, true);
        if (R.r2 < R.r1) dead = true;
      }
      if (axis === 'c' && R.kind !== 'row') {
        if (n < 0 && R.c1 >= at && R.c2 <= at - n - 1) dead = true;
        R.c1 = mv(R.c1, false); R.c2 = mv(R.c2, true);
        if (R.c2 < R.c1) dead = true;
      }
      out += f.slice(last, start) + (dead ? '#REF!' : refText(R, 0, 0));
      last = start + len;
    }
    return out + f.slice(last);
  } catch (e) { return f; }
}
// references in a formula (for highlighting while editing & tracing precedents)
export function formulaRefs(f) {
  try { return tokenize(f).filter(t => t.t === 'ref').map(t => ({ ref: t.v, p: t.p, len: refLen(f, t.p) })); } catch (e) { return []; }
}
// toggle $ on the reference at caret (F4)
export function cycleAbs(text, caret) {
  const refs = formulaRefs(text.replace(/^=/, ''));
  const off = text[0] === '=' ? 1 : 0;
  for (const r of refs) {
    const s = r.p + off, e = s + r.len;
    if (caret >= s && caret <= e) {
      const seg = text.slice(s, e);
      const m = /^(.*!)?(\$?)([A-Z]{1,3})(\$?)(\d+)(.*)$/i.exec(seg); if (!m) return null;
      const state = (m[2] ? 2 : 0) + (m[4] ? 1 : 0); // 0 rel, 1 row abs, 2 col abs, 3 both
      const nextState = { 0: 3, 3: 1, 1: 2, 2: 0 }[state];
      const rep = (m[1] || '') + (nextState & 2 ? '$' : '') + m[3] + (nextState & 1 ? '$' : '') + m[5] + (m[6] || '');
      return { text: text.slice(0, s) + rep + text.slice(e), caret: s + rep.length };
    }
  }
  return null;
}
