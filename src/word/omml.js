// v0.1.9: OMML (Office Math Markup Language, <m:oMath>) → LaTeX để hiển thị phương trình Word bằng KaTeX (cùng bộ vẽ với MathType)
// Hỗ trợ: r/t, f (phân số), rad (căn), sSup/sSub/sSubSup/sPre, nary (∑ ∏ ∫ …), d (ngoặc), func, limLow/limUpp, acc, bar, groupChr,
// m (ma trận), eqArr (hệ), box/borderBox, phant, e/num/den/deg/sub/sup/lim/fName.
function kid(el, n) { if (!el) return null; for (let c = el.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && c.localName === n) return c; return null; }
function kids(el, n) { const o = []; if (!el) return o; for (let c = el.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && c.localName === n) o.push(c); return o; }
function val(el) { if (!el) return null; for (let i = 0; i < el.attributes.length; i++) if (el.attributes[i].localName === 'val') return el.attributes[i].value; return null; }
function prop(el, prName, child) { return val(kid(kid(el, prName), child)); }

const CHAR = {
  '±': '\\pm ', '∓': '\\mp ', '×': '\\times ', '÷': '\\div ', '·': '\\cdot ', '≤': '\\leq ', '≥': '\\geq ', '≠': '\\neq ', '≈': '\\approx ', '≡': '\\equiv ',
  '∞': '\\infty ', '∂': '\\partial ', '∇': '\\nabla ', '∈': '\\in ', '∉': '\\notin ', '⊂': '\\subset ', '⊆': '\\subseteq ', '∪': '\\cup ', '∩': '\\cap ', '∅': '\\emptyset ',
  '→': '\\to ', '←': '\\leftarrow ', '⇒': '\\Rightarrow ', '⇔': '\\Leftrightarrow ', '∀': '\\forall ', '∃': '\\exists ', '°': '^{\\circ}', '…': '\\ldots ', '⋯': '\\cdots ',
  'α': '\\alpha ', 'β': '\\beta ', 'γ': '\\gamma ', 'δ': '\\delta ', 'ε': '\\varepsilon ', 'θ': '\\theta ', 'λ': '\\lambda ', 'μ': '\\mu ', 'π': '\\pi ', 'ρ': '\\rho ',
  'σ': '\\sigma ', 'τ': '\\tau ', 'φ': '\\varphi ', 'ω': '\\omega ', 'Δ': '\\Delta ', 'Σ': '\\Sigma ', 'Ω': '\\Omega ', 'Π': '\\Pi ', 'Φ': '\\Phi ', 'Γ': '\\Gamma ',
  '{': '\\{', '}': '\\}', '%': '\\%', '#': '\\#', '&': '\\&', '$': '\\$', '_': '\\_', '\\': '\\backslash '
};
const NARY = { '∑': '\\sum', '∏': '\\prod', '∐': '\\coprod', '∫': '\\int', '∬': '\\iint', '∭': '\\iiint', '∮': '\\oint', '⋃': '\\bigcup', '⋂': '\\bigcap', '⋁': '\\bigvee', '⋀': '\\bigwedge' };
const ACC = { '̂': '\\hat', '̄': '\\bar', '⃗': '\\vec', '̇': '\\dot', '̈': '\\ddot', '̃': '\\tilde', '́': '\\acute', '̀': '\\grave', '̌': '\\check', '̆': '\\breve' };
const DELIM = { '(': '(', ')': ')', '[': '[', ']': ']', '{': '\\{', '}': '\\}', '|': '|', '‖': '\\|', '⟨': '\\langle', '⟩': '\\rangle', '⌊': '\\lfloor', '⌋': '\\rfloor', '⌈': '\\lceil', '⌉': '\\rceil', '': '.' };
const FUNCS = /^(sin|cos|tan|cot|sec|csc|arcsin|arccos|arctan|sinh|cosh|tanh|log|ln|lg|exp|lim|max|min|sup|inf|det|gcd|deg|arg|dim|ker)$/;

function text(s) { let o = ''; for (const ch of s) o += CHAR[ch] !== undefined ? CHAR[ch] : ch; return o; }
function g(s) { s = s.trim(); return s.length === 1 ? s : '{' + s + '}'; }

export function ommlToLatex(el) {
  if (!el) return '';
  let out = '';
  for (let c = el.firstChild; c; c = c.nextSibling) if (c.nodeType === 1) out += node(c);
  return out.replace(/\s+/g, ' ').trim();
}
function node(n) {
  const L = ommlToLatex;
  switch (n.localName) {
    case 'oMathPara': return kids(n, 'oMath').map(L).join(' \\\\ ');
    case 'oMath': case 'e': case 'num': case 'den': case 'deg': case 'sub': case 'sup': case 'lim': case 'fName': case 'box': case 'borderBox': case 'phant': return L(n);
    case 'r': { const t = kids(n, 't').map(x => x.textContent).join(''); const nor = kid(kid(n, 'rPr'), 'nor'); if (FUNCS.test(t.trim())) return '\\' + t.trim() + ' '; return nor ? '\\text{' + t + '}' : text(t); }
    case 'f': { const typ = prop(n, 'fPr', 'type'); const a = L(kid(n, 'num')), b = L(kid(n, 'den')); return typ === 'lin' ? g(a) + '/' + g(b) : typ === 'noBar' ? '\\genfrac{}{}{0pt}{}{' + a + '}{' + b + '}' : '\\frac{' + a + '}{' + b + '}'; }
    case 'rad': { const hide = prop(n, 'radPr', 'degHide'); const d = L(kid(n, 'deg')); return (d && hide !== '1' && hide !== 'on' ? '\\sqrt[' + d + ']{' : '\\sqrt{') + L(kid(n, 'e')) + '}'; }
    case 'sSup': return g(L(kid(n, 'e'))) + '^' + g(L(kid(n, 'sup')));
    case 'sSub': return g(L(kid(n, 'e'))) + '_' + g(L(kid(n, 'sub')));
    case 'sSubSup': return g(L(kid(n, 'e'))) + '_' + g(L(kid(n, 'sub'))) + '^' + g(L(kid(n, 'sup')));
    case 'sPre': return '{}_' + g(L(kid(n, 'sub'))) + '^' + g(L(kid(n, 'sup'))) + g(L(kid(n, 'e')));
    case 'nary': {
      const ch = prop(n, 'naryPr', 'chr') || '∫'; const op = NARY[ch] || text(ch);
      const sub = L(kid(n, 'sub')), sup = L(kid(n, 'sup'));
      return op + (sub ? '_' + g(sub) : '') + (sup ? '^' + g(sup) : '') + ' ' + L(kid(n, 'e'));
    }
    case 'd': {
      const pr = kid(n, 'dPr'); const beg = prop(n, 'dPr', 'begChr'), end = prop(n, 'dPr', 'endChr'), sep = prop(n, 'dPr', 'sepChr');
      const b = beg == null ? '(' : beg, e = end == null ? ')' : end; void pr;
      return '\\left' + (DELIM[b] !== undefined ? DELIM[b] : b) + ' ' + kids(n, 'e').map(L).join(sep ? text(sep) : ',') + ' \\right' + (DELIM[e] !== undefined ? DELIM[e] : e);
    }
    case 'func': return L(kid(n, 'fName')) + ' ' + L(kid(n, 'e'));
    case 'limLow': return '\\underset{' + L(kid(n, 'lim')) + '}{' + L(kid(n, 'e')) + '}';
    case 'limUpp': return '\\overset{' + L(kid(n, 'lim')) + '}{' + L(kid(n, 'e')) + '}';
    case 'acc': { const ch = prop(n, 'accPr', 'chr') || '̂'; return (ACC[ch] || '\\hat') + '{' + L(kid(n, 'e')) + '}'; }
    case 'bar': return (prop(n, 'barPr', 'pos') === 'bot' ? '\\underline{' : '\\overline{') + L(kid(n, 'e')) + '}';
    case 'groupChr': return (prop(n, 'groupChrPr', 'pos') === 'top' ? '\\overbrace{' : '\\underbrace{') + L(kid(n, 'e')) + '}';
    case 'm': return '\\begin{matrix}' + kids(n, 'mr').map(r => kids(r, 'e').map(L).join(' & ')).join(' \\\\ ') + '\\end{matrix}';
    case 'eqArr': return '\\begin{aligned}' + kids(n, 'e').map(L).join(' \\\\ ') + '\\end{aligned}';
    case 'rPr': case 'ctrlPr': case 'oMathParaPr': return '';
    default: return /Pr$/.test(n.localName) ? '' : L(n);
  }
}
