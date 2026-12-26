// v0.2.1 — Công thức giữa ứng dụng và tệp .xlsx: tiền tố _xlfn / _xlws / _xlpm / _xleta, toán tử @ và A1#, công thức mảng.
// Trước đây LET/LAMBDA ghi thiếu _xlpm. nên Excel từ chối cả tệp; SUM(IF(vùng>0;…)) ghi như công thức thường nên Excel tính ra kết quả khác.
import { tokenize, parse, parseCached, FN } from './formula.js';

const WS = { FILTER: 1, SORT: 1 };
let NEW = {};
export function setNewFns(list) { NEW = {}; list.forEach(n => { NEW[n] = 1; }); }
const DYN = /^(?:FILTER|SORT|SORTBY|UNIQUE|SEQUENCE|RANDARRAY|LET|LAMBDA|MAP|REDUCE|SCAN|BYROW|BYCOL|MAKEARRAY|TEXTSPLIT|VSTACK|HSTACK|TOCOL|TOROW|WRAPROWS|WRAPCOLS|TAKE|DROP|CHOOSECOLS|CHOOSEROWS|EXPAND|GROUPBY|PIVOTBY|TRIMRANGE)$/;
const ARRAY_ARGS = /^(?:SUMPRODUCT|MMULT|MINVERSE|MDETERM|FREQUENCY|LOOKUP|SUMX2MY2|SUMX2PY2|SUMXMY2)$/;   // tự tính theo mảng, không cần công thức mảng
const NEEDS = /^(?:IF|IFERROR|IFNA|CHOOSE|IFS|SWITCH|INDEX)$/;                                            // trừ khi bên trong là các hàm này
const VALUE_ARG = { IF: i => i === 0, VLOOKUP: i => i !== 1, HLOOKUP: i => i !== 1, MATCH: i => i === 0, LOOKUP: i => i === 0, XLOOKUP: i => i === 0, XMATCH: i => i === 0, INDEX: i => i > 0, COUNTIF: i => i === 1, SUMIF: i => i === 1, AVERAGEIF: i => i === 1, COUNTIFS: i => i % 2 === 1, SUMIFS: i => i > 1 && i % 2 === 0, AVERAGEIFS: i => i > 1 && i % 2 === 0, MAXIFS: i => i > 1 && i % 2 === 0, MINIFS: i => i > 1 && i % 2 === 0, LARGE: i => i === 1, SMALL: i => i === 1, IFS: () => true, SWITCH: () => true, IFERROR: i => i === 0, IFNA: i => i === 0 };

// Duyệt cây: hit(nút) cho mỗi vùng/mảng đứng ở chỗ cần một giá trị. Trả về true khi nút cho ra vùng/mảng nhiều ô.
function scan(n, wb, hit, inArr, depth) {
  if (!n || depth > 60) return false; const go = (a, ia) => scan(a, wb, hit, ia, depth + 1);
  const need = (a, ia, force) => { const m = go(a, ia); if (m && (!ia || force)) return !hit(a); return m; };
  switch (n.t) {
    case 'ref': return n.ref.kind !== 'cell';
    case 'sref': return !/@|#this row|#totals/i.test(n.spec || '');
    case 'arr': return n.v.length > 1 || n.v[0].length > 1;
    case 'range': case 'anchor': return true;
    case 'name': { const d = wb && (wb.names[n.n.toUpperCase()] || wb.names[n.n]); if (!d) return false; try { return scan(parseCached(String(d.f || d).replace(/^=/, '')), wb, () => true, true, depth + 1); } catch (e) { return false; } }
    case 'single': go(n.a, true); return false;
    case 'paren': return go(n.a, inArr);
    case 'neg': case 'pct': return need(n.a, inArr);
    case 'bin': { const a = need(n.a, inArr), b = need(n.b, inArr); return a || b; }
    case 'invoke': n.args.forEach(a => go(a, false)); return false;
    case 'fn': {
      const f = n.n.replace(/^_XLFN\./, '').replace(/^_XLWS\./, ''), def = FN[f], va = VALUE_ARG[f] || (def && def.scalar ? i => def.scalar !== 'first' || i === 0 : null), nd = NEEDS.test(f); let m = DYN.test(f);
      if (m) hit(n);
      n.args.forEach((a, i) => { const ia = ARRAY_ARGS.test(f) || (inArr && !nd); if (va && va(i)) { if (need(a, ia, nd)) m = true; } else { const g = go(a, ia); if (g && (f === 'IF' || f === 'IFERROR' || f === 'IFNA')) m = true; } });
      return m;
    }
  }
  return false;
}

// Công thức trong ứng dụng → công thức ghi vào tệp. arr = phải ghi thành công thức mảng động (t="array" cm="1")
export function toFile(f, wb, spilled, plain) {
  let toks, ast; try { toks = tokenize(f); ast = parse(f); } catch (e) { return { f: f.replace(/("(?:[^"]|"")*")|\b([A-Z][A-Z0-9.]*)(?=\()/g, (m, s, n) => (s ? s : NEW[n] ? '_xlfn.' + (WS[n] ? '_xlws.' : '') + n : n)), arr: !!spilled }; }
  let arr = !!spilled; const ed = [];
  if (!plain && !arr) { const top = scan(ast, wb, () => { arr = true; return false; }, false, 0); if (top) arr = true; }
  // tên biến của LET / LAMBDA theo phạm vi
  const st = []; const known = v => { const u = v.toUpperCase(); return st.some(x => x && x.names[u]); };
  toks.forEach((t, i) => {
    const top = st[st.length - 1], nx = toks[i + 1], start = i > 0 && (toks[i - 1].t === 'fn' || toks[i - 1].t === 'comma');
    if (t.t === 'fn') { if (known(t.v)) ed.push([t.p, 0, '_xlpm.']); else if (NEW[t.v]) ed.push([t.p, 0, '_xlfn.' + (WS[t.v] ? '_xlws.' : '')]); st.push({ n: t.v, i: 0, names: {} }); }
    else if (t.t === 'lp' || t.t === 'lb') st.push(null);
    else if (t.t === 'rp' || t.t === 'rb') st.pop();
    else if (t.t === 'comma') { if (top) top.i++; }
    else if (t.t === 'name' && !t.sheet) {
      if (top && start && nx && nx.t === 'comma' && ((top.n === 'LET' && top.i % 2 === 0) || top.n === 'LAMBDA')) top.names[t.v.toUpperCase()] = 1;
      const base = t.v.split('.')[0]; if (known(t.v) || (base !== t.v && known(base))) ed.push([t.p, 0, '_xlpm.']);
      else if (top && start && nx && (nx.t === 'comma' || nx.t === 'rp') && FN[t.v.toUpperCase()] && !(wb && wb.names[t.v.toUpperCase()])) ed.push([t.p, t.v.length, (NEW[t.v.toUpperCase()] ? '_xlfn.' : '') + '_xleta.' + t.v.toUpperCase()]);
    }
  });
  // @ và #
  (function walk(n, scalar) {
    if (!n || typeof n !== 'object') return;
    if (n.t === 'single') { if (arr || !scalar) { ed.push([n.p, 1, '_xlfn.SINGLE(']); ed.push([n.q, 0, ')']); } else ed.push([n.p, 1, '']); walk(n.a, false); return; }
    if (n.t === 'anchor') { ed.push([n.p, 0, '_xlfn.ANCHORARRAY(']); ed.push([n.q, 1, ')']); return; }
    if (n.t === 'fn') { const def = FN[n.n], va = VALUE_ARG[n.n] || (def && def.scalar ? i => def.scalar !== 'first' || i === 0 : null); n.args.forEach((a, i) => walk(a, !!(va && va(i)))); return; }
    if (n.t === 'invoke') { walk(n.f, false); n.args.forEach(a => walk(a, false)); return; }
    if (n.t === 'paren') { walk(n.a, scalar); return; }
    walk(n.a, true); walk(n.b, true);
  })(ast, true);
  ed.map((x, i) => [x, i]).sort((a, b) => b[0][0] - a[0][0] || b[1] - a[1]).forEach(p => { const x = p[0]; f = f.slice(0, x[0]) + x[2] + f.slice(x[0] + x[1]); });
  return { f, arr };
}

export function strip(f) {
  if (f.indexOf('_xl') < 0) return f;
  return f.replace(/_xlfn\.ANCHORARRAY\(((?:'(?:[^']|'')*'|[^()'!]+)?!?\$?[A-Z]{1,3}\$?\d+)\)/g, '$1#').replace(/_xlfn\.SINGLE\(((?:'(?:[^']|'')*'!|[^()'!,]+!)?[$\w.:\u00c0-\u1ef9]+(?:\[[^()]*\])?)\)/g, '@$1').replace(/_xlfn\.(_xlws\.)?/g, '').replace(/_xl(?:pm|eta)\./g, '');
}
// Công thức thường (không phải mảng) trong tệp: vùng đứng ở chỗ cần một giá trị được Excel lấy theo hàng/cột của ô (giao ngầm) → thêm @ như Excel hiển thị
const RISK = /:|\[|[A-Za-z_\u00c0-\u1ef9]{2}/;
export function legacy(f, wb) {
  if (!RISK.test(f)) return f;
  try {
    const at = []; const ast = parse(f);
    const pick = n => { while (n.t === 'paren') n = n.a; if ((n.t === 'ref' || n.t === 'sref' || n.t === 'name') && n.p != null) { at.push(n.p); return true; } return false; };
    if (scan(ast, wb, pick, false, 0)) pick(ast);
    at.filter((p, i) => at.indexOf(p) === i).sort((a, b) => b - a).forEach(p => { f = f.slice(0, p) + '@' + f.slice(p); });
  } catch (e) { /* giữ nguyên */ }
  return f;
}
