// v0.2.1: LaTeX → MathML (KaTeX) → OMML, để Word / Excel / PowerPoint mở ra phương trình thật, sửa được.
// 0.2.0 ghi nguyên mã LaTeX thành chữ trong tệp Office.
import { KaTeX } from '../core/util.js';
import { ommlToLatex } from '../word/omml.js';

export const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const xe = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const RP = { w: '<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>', a: '<a:rPr lang="en-US" i="1"><a:latin typeface="Cambria Math"/></a:rPr>' };
const NARY = '∑∏∐∫∬∭∮∯⋃⋂⋁⋀⨁⨂', STOP = /^[=<>≤≥≠≈≡∈→⇒⇔,;]$/;
const ACC = { '^': '̂', 'ˆ': '̂', '~': '̃', '˜': '̃', '˙': '̇', '¨': '̈', '→': '⃗', '⃗': '⃗', 'ˉ': '̅', '´': '́', '`': '̀', '˘': '̆', 'ˇ': '̌' };
const els = n => { const o = []; for (let c = n && n.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && c.localName !== 'annotation') o.push(c); return o; };
const T = n => (n ? n.textContent : '').replace(/[\u2061-\u2064\u200b]/g, '');
const core = n => { let k; while (n && /^(mrow|mstyle|mpadded|semantics|math)$/.test(n.localName) && (k = els(n)).length === 1) n = k[0]; return n; };

function conv(rp) {
  const R = (s, pr) => s ? '<m:r>' + (pr ? '<m:rPr>' + pr + '</m:rPr>' : '') + rp + '<m:t xml:space="preserve">' + xe(s) + '</m:t></m:r>' : '';
  const E = (tag, n) => '<m:' + tag + '>' + (n == null ? '' : typeof n === 'string' ? n : seq([n])) + '</m:' + tag + '>';
  const isN = n => { const c = core(n); return c && c.localName === 'mo' && T(c).length === 1 && NARY.indexOf(T(c)) >= 0; };
  const fence = n => n && n.localName === 'mo' && n.getAttribute('fence') === 'true';
  function nary(base, sub, sup, rest, i, under) {
    const body = []; let j = i + 1; while (j < rest.length && !(rest[j].localName === 'mo' && STOP.test(T(rest[j])))) body.push(rest[j++]);
    return [ '<m:nary><m:naryPr><m:chr m:val="' + xe(T(core(base))) + '"/><m:limLoc m:val="' + (under ? 'undOvr' : 'subSup') + '"/>' + (sub ? '' : '<m:subHide m:val="1"/>') + (sup ? '' : '<m:supHide m:val="1"/>') + '</m:naryPr>' + E('sub', sub) + E('sup', sup) + '<m:e>' + seq(body) + '</m:e></m:nary>', j - 1 ];
  }
  function seq(a) {
    let o = '';
    for (let i = 0; i < a.length; i++) {
      const n = a[i], k = els(n), t = n.localName; const scr = /^(msub|msup|msubsup|munder|mover|munderover)$/.test(t);
      if (scr && isN(k[0])) { const r = nary(k[0], /^(msub|msubsup|munder|munderover)$/.test(t) ? k[1] : null, t === 'msup' || t === 'mover' ? k[1] : k[2] || null, a, i, /^mu|^mover/.test(t)); o += r[0]; i = r[1]; continue; }
      if (isN(n) && i + 1 < a.length) { const r = nary(n, null, null, a, i, false); o += r[0]; i = r[1]; continue; }
      if (fence(n) && T(n) !== '|') { let d = 0, j = i; for (; j < a.length; j++) if (fence(a[j])) { const post = a[j].getAttribute('form'); d += post === 'postfix' || (j > i && post !== 'prefix' && j === a.length - 1) ? -1 : post === 'prefix' || j === i ? 1 : 0; if (d <= 0 && j > i) break; } if (j < a.length && j > i) { o += delim(T(n), T(a[j]), seq(a.slice(i + 1, j))); i = j; continue; } if (i === 0 && a.length > 1 && /^[{[(]$/.test(T(n))) return delim(T(n), '', seq(a.slice(1))); }   // \begin{cases}: chỉ có ngoặc mở
      o += one(n, k, t);
    }
    return o;
  }
  const delim = (b, e, x) => '<m:d><m:dPr><m:begChr m:val="' + xe(b === '∣' ? '|' : b) + '"/><m:endChr m:val="' + xe(e === '∣' ? '|' : e) + '"/></m:dPr><m:e>' + x + '</m:e></m:d>';
  function one(n, k, t) {
    switch (t) {
      case 'mrow': { const f = k[0], l = k[k.length - 1]; if (k.length > 2 && fence(f) && fence(l)) return delim(T(f), T(l), seq(k.slice(1, -1))); return seq(k); }
      case 'math': case 'semantics': case 'mstyle': case 'mpadded': case 'merror': return seq(k);
      case 'mi': { const v = n.getAttribute('mathvariant'), s = T(n); return R(s, v === 'bold' ? '<m:sty m:val="b"/>' : v === 'bold-italic' ? '<m:sty m:val="bi"/>' : v === 'double-struck' ? '<m:scr m:val="double-struck"/>' : v === 'script' ? '<m:scr m:val="script"/>' : v === 'fraktur' ? '<m:scr m:val="fraktur"/>' : v === 'normal' || s.length > 1 ? '<m:sty m:val="p"/>' : ''); }
      case 'mn': return R(T(n)); case 'mo': return R(T(n)); case 'ms': case 'mtext': return R(T(n), '<m:nor/>');
      case 'mspace': return parseFloat(n.getAttribute('width')) >= 0.9 ? R('\u2003') : '';
      case 'mfrac': return '<m:f>' + (/^0(\D|$)/.test(n.getAttribute('linethickness') || '') ? '<m:fPr><m:type m:val="noBar"/></m:fPr>' : '') + E('num', k[0]) + E('den', k[1]) + '</m:f>';
      case 'msqrt': return '<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>' + seq(k) + '</m:e></m:rad>';
      case 'mroot': return '<m:rad>' + E('deg', k[1]) + E('e', k[0]) + '</m:rad>';
      case 'msup': return '<m:sSup>' + E('e', k[0]) + E('sup', k[1]) + '</m:sSup>'; case 'msub': return '<m:sSub>' + E('e', k[0]) + E('sub', k[1]) + '</m:sSub>';
      case 'msubsup': return '<m:sSubSup>' + E('e', k[0]) + E('sub', k[1]) + E('sup', k[2]) + '</m:sSubSup>';
      case 'munder': { const s = T(k[1]); if (s === '⏟' || s === '⎵') return '<m:groupChr><m:groupChrPr><m:chr m:val="' + s + '"/><m:pos m:val="bot"/><m:vertJc m:val="top"/></m:groupChrPr>' + E('e', k[0]) + '</m:groupChr>'; if (/^[‾_―\u0332]$/.test(s)) return '<m:bar><m:barPr><m:pos m:val="bot"/></m:barPr>' + E('e', k[0]) + '</m:bar>'; return '<m:limLow>' + E('e', k[0]) + E('lim', k[1]) + '</m:limLow>'; }
      case 'mover': { const s = T(k[1]); if (s === '⏞' || s === '⎴') return '<m:groupChr><m:groupChrPr><m:chr m:val="' + s + '"/><m:pos m:val="top"/><m:vertJc m:val="bot"/></m:groupChrPr>' + E('e', k[0]) + '</m:groupChr>'; if (/^[‾―¯]$/.test(s)) return '<m:bar><m:barPr><m:pos m:val="top"/></m:barPr>' + E('e', k[0]) + '</m:bar>'; if (ACC[s] && core(k[1]).localName === 'mo') return '<m:acc><m:accPr><m:chr m:val="' + ACC[s] + '"/></m:accPr>' + E('e', k[0]) + '</m:acc>'; return '<m:limUpp>' + E('e', k[0]) + E('lim', k[1]) + '</m:limUpp>'; }
      case 'munderover': return '<m:limUpp><m:e><m:limLow>' + E('e', k[0]) + E('lim', k[1]) + '</m:limLow></m:e>' + E('lim', k[2]) + '</m:limUpp>';
      case 'mtable': { const rows = k.map(els), nc = Math.max.apply(null, rows.map(r => r.length).concat(1)); return '<m:m><m:mPr><m:mcs><m:mc><m:mcPr><m:count m:val="' + nc + '"/><m:mcJc m:val="' + (/^left/.test(n.getAttribute('columnalign') || '') ? 'left' : 'center') + '"/></m:mcPr></m:mc></m:mcs></m:mPr>' + rows.map(r => { let s = ''; for (let i = 0; i < nc; i++) s += '<m:e>' + (r[i] ? seq(els(r[i])) : '') + '</m:e>'; return '<m:mr>' + s + '</m:mr>'; }).join('') + '</m:m>'; }
      case 'menclose': return '<m:borderBox><m:e>' + seq(k) + '</m:e></m:borderBox>'; case 'mphantom': return '<m:phant><m:phantPr><m:show m:val="0"/></m:phantPr><m:e>' + seq(k) + '</m:e></m:phant>';
      default: return k.length ? seq(k) : R(T(n));
    }
  }
  return seq;
}
// trả về hàm đồng bộ (latex, 'w'|'a') → '<m:oMath>…'; lỗi cú pháp thì giữ nguyên chữ
export async function ommlWriter() {
  const K = await KaTeX(); return (latex, kind) => {
    const rp = RP[kind || 'w']; let body = '';
    try { const h = K.renderToString(latex || '', { output: 'mathml', displayMode: true, throwOnError: true, strict: false, trust: false }); const x = new DOMParser().parseFromString(h.replace(/&nbsp;/g, '&#160;'), 'application/xml'); const m = x.getElementsByTagNameNS('*', 'math')[0]; if (m) body = conv(rp)([m]); } catch (e) { }
    return '<m:oMath>' + (body || '<m:r>' + rp + '<m:t xml:space="preserve">' + xe(latex || '') + '</m:t></m:r>') + '</m:oMath>';
  };
}
const sig = s => { let h = 5381; s = s.replace(/\s+/g, ''); for (let i = 0; i < s.length; i++) h = ((h * 33) ^ s.charCodeAt(i)) >>> 0; return h.toString(36); };
const textOf = xml => xml.replace(/<[^>]+>/g, '').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&');
// dạng chữ một dòng cho phần mềm không vẽ được a14:m (LibreOffice, trình xem): x=(-b±√(b²-4ac))/(2a) thay vì mã LaTeX
const SUP = '0123456789+-=()ni', SU = '⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁿⁱ', SB = '₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎ₙᵢ';
export function plainEq(omml) {
  const x = new DOMParser().parseFromString('<r xmlns:m="' + M_NS + '" xmlns:w="u:w" xmlns:a="u:a">' + omml + '</r>', 'application/xml'), kids = e => [].slice.call(e.childNodes).filter(n => n.nodeType === 1), k = (e, n) => kids(e).filter(c => c.localName === n)[0];
  const val = (e, pr, n, d) => { const q = k(e, pr), v = q && k(q, n); return v ? v.getAttributeNS(M_NS, 'val') || v.getAttribute('m:val') || '' : d; }, all = e => e ? kids(e).map(go).join('') : '', wrap = t => t.length > 1 && !/^\w+$/.test(t) ? '(' + t + ')' : t;
  const small = (t, map, c) => { t = t.replace(/−/g, '-').replace(/\s/g, ''); if (!t) return ''; let o = ''; for (const ch of t) { const i = SUP.indexOf(ch); if (i < 0) return c + wrap(t); o += map[i]; } return o; };
  const go = e => { const n = e.localName, sb = () => small(all(k(e, 'sub')), SB, '_'), sp = () => small(all(k(e, 'sup')), SU, '^');
    if (n === 't') return e.textContent; if (/Pr$/.test(n)) return ''; if (n === 'f') return wrap(all(k(e, 'num'))) + '/' + wrap(all(k(e, 'den'))); if (n === 'rad') { const d = all(k(e, 'deg')).trim(); return small(d, SU, '') + '√' + wrap(all(k(e, 'e'))); }
    if (n === 'sSup') return all(k(e, 'e')) + sp(); if (n === 'sSub') return all(k(e, 'e')) + sb(); if (n === 'sSubSup') return all(k(e, 'e')) + sb() + sp(); if (n === 'nary') return val(e, 'naryPr', 'chr', '∫') + sb() + sp() + ' ' + all(k(e, 'e')); if (n === 'limLow') return all(k(e, 'e')) + '_' + wrap(all(k(e, 'lim'))) + ' '; if (n === 'limUpp') return all(k(e, 'e')) + '^' + wrap(all(k(e, 'lim')));
    if (n === 'd') return val(e, 'dPr', 'begChr', '(') + kids(e).filter(c => c.localName === 'e').map(all).join(val(e, 'dPr', 'sepChr', '|')) + val(e, 'dPr', 'endChr', ')'); if (n === 'm') return kids(e).filter(c => c.localName === 'mr').map(r => kids(r).map(all).join('  ')).join('; '); if (n === 'eqArr') return kids(e).filter(c => c.localName === 'e').map(all).join('; '); return all(e); };
  return all(x.documentElement).replace(/[\u2061-\u2064\u200b]/g, '').trim();
}
// DrawingML (.xlsx/.pptx): hình chữ nhật chứa a14:m; p = tiền tố 'xdr' | 'p'; geom = <a:xfrm>…
export function eqShapeXml(p, id, latex, omml, geom) {
  const nv = '<' + p + ':nvSpPr><' + p + ':cNvPr id="' + id + '" name="Equation ' + id + '" descr="' + xe('yomi-eq:' + latex) + '" title="' + sig(textOf(omml)) + '"/><' + p + ':cNvSpPr txBox="1"/>' + (p === 'p' ? '<p:nvPr/>' : '') + '</' + p + ':nvSpPr>', sp = '<' + p + ':spPr>' + geom + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></' + p + ':spPr>', at = p === 'xdr' ? ' macro="" textlink=""' : '';
  const box = x => '<' + p + ':sp' + at + '>' + nv + sp + '<' + p + ':txBody><a:bodyPr wrap="square" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/>' + x + '</a:p></' + p + ':txBody></' + p + ':sp>';
  return '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">' + box('<a14:m><m:oMathPara xmlns:m="' + M_NS + '"><m:oMathParaPr><m:jc m:val="centerGroup"/></m:oMathParaPr>' + omml + '</m:oMathPara></a14:m>') + '</mc:Choice><mc:Fallback>' + box('<a:r><a:rPr lang="en-US"/><a:t>' + xe(plainEq(omml) || latex) + '</a:t></a:r>') + '</mc:Fallback></mc:AlternateContent>';
}
// phần tử hình chứa phương trình → LaTeX (ưu tiên mã gốc nếu Office chưa sửa); null = không phải phương trình
export function eqLatexOf(el) {
  const m = el.getElementsByTagNameNS(M_NS, 'oMath'), nv = el.getElementsByTagNameNS('*', 'cNvPr')[0], d = (nv && nv.getAttribute('descr')) || ''; const own = d.indexOf('yomi-eq:') === 0 ? d.slice(8) : null;
  if (!m.length) return own; const t = el.getElementsByTagNameNS('*', 't'); let plain = ''; for (let i = 0; i < t.length; i++) if (t[i].namespaceURI !== M_NS) plain += t[i].textContent; if (plain.trim() && own == null) return null;
  let s = ''; for (let i = 0; i < m.length; i++) s += m[i].textContent; if (own != null && nv.getAttribute('title') === sig(s)) return own; return [].map.call(m, ommlToLatex).join(' \\\\ ');
}
// bỏ nhánh dự phòng mc:Fallback để không đọc trùng đối tượng
export function dropFallback(xmlDoc) { const l = [].slice.call(xmlDoc.getElementsByTagNameNS('http://schemas.openxmlformats.org/markup-compatibility/2006', 'Fallback')); l.forEach(f => { const ac = f.parentNode; let ch = null; for (let c = ac.firstChild; c; c = c.nextSibling) if (c.localName === 'Choice' && c.childNodes.length) { ch = c; break; } if (ch) ac.removeChild(f); }); return xmlDoc; }
