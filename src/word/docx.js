// DOCX read/write (Office Open XML WordprocessingML) + Markdown/HTML conversion
import { JSZipLib, utf8Decode, utf8Encode, esc, extOf, bytesToDataUrl, dataUrlToBytes, b64FromBytes } from '../core/util.js';
import { ommlToLatex } from './omml.js';   // v0.1.9: phương trình Word (OMML)
let _eqs = [];

function parseXml(t) { return new DOMParser().parseFromString(t, 'application/xml'); }
function all(el, n) { if (!el) return []; return Array.prototype.slice.call(el.getElementsByTagNameNS('*', n)); }
function kids(el, n) { const o = []; if (!el) return o; for (let c = el.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && c.localName === n) o.push(c); return o; }
function kid(el, n) { if (!el) return null; for (let c = el.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && c.localName === n) return c; return null; }
function at(el, n) { if (!el) return null; for (let i = 0; i < el.attributes.length; i++) { const a = el.attributes[i]; if (a.localName === n) return a.value; } return null; }
const EMU = 9525, TW = 1440 / 96, CM_TW = 1440 / 2.54; // twips per px / cm

function cssLenToTw(v) {
  if (v == null || v === '') return 0;
  const s = String(v).trim(); const n = parseFloat(s);
  if (!isFinite(n)) return 0;
  if (/cm$/i.test(s)) return Math.round(n * CM_TW);
  if (/mm$/i.test(s)) return Math.round(n * CM_TW / 10);
  if (/in$/i.test(s)) return Math.round(n * 1440);
  if (/pt$/i.test(s)) return Math.round(n * 20);
  return Math.round(n * TW);
}
function cssLenToPt20(v) {
  if (v == null || v === '') return 0;
  const s = String(v).trim(); const n = parseFloat(s);
  if (!isFinite(n)) return 0;
  if (/pt$/i.test(s)) return Math.round(n * 20);
  if (/cm$/i.test(s)) return Math.round(n * CM_TW);
  if (/in$/i.test(s)) return Math.round(n * 1440);
  return Math.round(n * TW);
}

// ================================================================ READ
export async function readDocx(bytes) {
  const JSZip = await JSZipLib(); const zip = await JSZip.loadAsync(bytes);
  const txt = async p => { const f = zip.file(p); return f ? f.async('string') : null; };
  const relsText = await txt('word/_rels/document.xml.rels');
  const rels = {}; if (relsText) all(parseXml(relsText), 'Relationship').forEach(r => { rels[at(r, 'Id')] = { target: at(r, 'Target'), type: at(r, 'Type'), ext: at(r, 'TargetMode') === 'External' }; });
  const stylesText = await txt('word/styles.xml');
  const styleMap = {}; let defaults = { font: 'Calibri', size: 11 };
  if (stylesText) { const sx = parseXml(stylesText); const dr = kid(kid(sx.documentElement, 'docDefaults'), 'rPrDefault'); if (dr) { const rpr = kid(dr, 'rPr'); const rf = kid(rpr, 'rFonts'); if (rf && at(rf, 'ascii')) defaults.font = at(rf, 'ascii'); const sz = kid(rpr, 'sz'); if (sz) defaults.size = +at(sz, 'val') / 2; } all(sx, 'style').forEach(st => { styleMap[at(st, 'styleId')] = { name: (kid(st, 'name') && at(kid(st, 'name'), 'val')) || at(st, 'styleId'), type: at(st, 'type') }; }); }
  const settingsText = await txt('word/settings.xml');
  let differentOddEven = false;
  if (settingsText) {
    const stx = parseXml(settingsText);
    const eoh = kid(stx.documentElement, 'evenAndOddHeaders');
    if (eoh && at(eoh, 'val') !== '0' && at(eoh, 'val') !== 'false') differentOddEven = true;
  }
  const docText = await txt('word/document.xml'); if (!docText) throw new Error('Không tìm thấy nội dung document.xml');
  const doc = parseXml(docText);
  const numbering = await txt('word/numbering.xml');
  const commentsText = await txt('word/comments.xml');
  const comments = [];
  if (commentsText) all(parseXml(commentsText), 'comment').forEach(c => comments.push({ id: at(c, 'id'), author: at(c, 'author') || '', time: (at(c, 'date') || '').slice(0, 16).replace('T', ' '), text: all(c, 't').map(x => x.textContent).join(''), anchor: '' }));
  // images: preload (memory-safe Blob URL to handle massive documents like 277MB docx without base64 string expansion)
  const imgCache = {};
  const canBlob = typeof URL !== 'undefined' && typeof URL.createObjectURL === 'function' && typeof Blob === 'function';
  for (const id in rels) {
    if (/image/.test(rels[id].type) && !rels[id].ext) {
      const p = 'word/' + rels[id].target.replace(/^\.\.\//, '').replace(/^\//, '');
      const f = zip.file(p) || zip.file(rels[id].target.replace(/^\//, ''));
      if (f) {
        const ext = extOf(p);
        const mime = ext === 'png' ? 'image/png' : ext === 'gif' ? 'image/gif' : ext === 'svg' ? 'image/svg+xml' : ext === 'emf' || ext === 'wmf' ? 'image/png' : 'image/jpeg';
        const b = await f.async('uint8array');
        imgCache[id] = canBlob ? URL.createObjectURL(new Blob([b], { type: mime })) : bytesToDataUrl(b, mime);
      }
    }
  }
  _eqs = [];
  const body = kid(doc.documentElement, 'body');
  let html = ''; let sectPr = null;
  const sections = [];
  const commentState = { open: {}, comments };
  for (let node = body.firstChild; node; node = node.nextSibling) {
    if (node.nodeType !== 1) continue;
    if (node.localName === 'p') {
      html += renderP(node, styleMap, rels, imgCache, numbering, commentState);
      const ppr = kid(node, 'pPr');
      const pSect = ppr && kid(ppr, 'sectPr');
      if (pSect) {
        const ps = await parseSect(pSect, rels, txt, sections.length > 0);
        sections.push(ps);
        html += '<div class="wd-sectionbreak" contenteditable="false"></div>';
      }
    }
    else if (node.localName === 'tbl') html += renderTbl(node, styleMap, rels, imgCache, commentState);
    else if (node.localName === 'sectPr') {
      sectPr = await parseSect(node, rels, txt, sections.length > 0);
      sections.push(sectPr);
    }
  }
  if (!sections.length) {
    sections.push({ linkToPrev: false, differentFirst: false, headerDist: 1.25, footerDist: 1.25, header: { default: '', first: '', even: '' }, footer: { default: '', first: '', even: '' } });
  }
  const lastSec = sections[sections.length - 1];
  const hf = {
    differentFirst: sections.some(s => !!s.differentFirst),
    differentOddEven: differentOddEven,
    headerDist: lastSec.headerDist != null ? lastSec.headerDist : 1.25,
    footerDist: lastSec.footerDist != null ? lastSec.footerDist : 1.25,
    sections: sections.map((s, idx) => ({
      linkToPrev: idx === 0 ? false : !!s.linkToPrev,
      header: s.header || { default: '', first: '', even: '' },
      footer: s.footer || { default: '', first: '', even: '' }
    }))
  };
  // v0.1.9: vẽ phương trình OMML bằng KaTeX (trước đây bỏ qua <m:oMath> → vùng trống)
  if (_eqs.length) {
    let render = null; try { render = (await import('../math/math.js')).renderInline; } catch (e) { }
    const out = [];
    for (const q of _eqs) { let inner = esc(q.latex); if (render) { try { inner = await render(q.latex); } catch (e) { } } out.push('<span class="wd-eq' + (q.block ? ' wd-eq-block' : '') + '" contenteditable="false" data-latex="' + esc(q.latex) + '"' + (q.block ? ' style="display:block;text-align:center;margin:.3em 0"' : '') + '>' + inner + '</span>'); }
    html = html.replace(/<!--oos-eq-(\d+)-->/g, (m, i) => out[+i] || '');
  }
  // v0.0.6: Word VBA (.docm/.dotm) — read the module sources of word/vbaProject.bin
  let vba = null;
  const vrel = Object.keys(rels).map(k => rels[k]).find(r => /vbaProject$/.test(r.type));
  const vf = zip.file(vrel ? 'word/' + vrel.target.replace(/^\//, '').replace(/^word\//, '') : 'word/vbaProject.bin') || zip.file('word/vbaProject.bin');
  if (vf) { try { const { readVbaProject } = await import('../excel/vba/ovba.js'); const { vbaToJsa } = await import('../excel/vba/jsa.js'); const pj = readVbaProject(await vf.async('uint8array')); pj.modules.forEach(m => { const js = vbaToJsa(m.code); if (js != null) { m.type = 'jsa'; m.code = js; } }); { const sf = zip.file('oos/vba-source.json'); if (sf) { const { applySidecar } = await import('../excel/vba/ovba.js'); pj.modules = applySidecar(pj.modules, await sf.async('string')); } } pj.modules.forEach(m => { delete m.rawCode; }); vba = { modules: pj.modules, shortcuts: {}, codepage: pj.codepage }; } catch (e) { console.warn('VBA', e); vba = { modules: [], shortcuts: {}, error: String(e.message || e) }; } }
  return { html: html || '<p><br></p>', defaults, sectPr, hf, comments, vba };
}

async function readHfPart(rid, rels, txt) {
  if (!rid || !rels[rid]) return '';
  let target = rels[rid].target.replace(/^\.\.\//, '').replace(/^\//, '');
  if (!/^word\//i.test(target)) target = 'word/' + target;
  const xml = await txt(target);
  if (!xml) return '';
  const d = parseXml(xml);
  const ps = kids(d.documentElement, 'p');
  if (!ps.length) return d.documentElement.textContent.trim();
  const lines = ps.map(p => {
    let s = '';
    let inFld = false, fldCode = '';
    for (let n = p.firstChild; n; n = n.nextSibling) {
      if (n.nodeType !== 1) continue;
      if (n.localName === 'fldSimple') {
        const instr = at(n, 'instr') || '';
        if (/\bPAGE\b/i.test(instr)) s += '{PAGE}';
        else if (/\bNUMPAGES\b/i.test(instr)) s += '{NUMPAGES}';
        else if (/\bDATE\b/i.test(instr)) s += '{DATE}';
        else s += all(n, 't').map(x => x.textContent).join('');
      } else if (n.localName === 'r') {
        const fc = kid(n, 'fldChar');
        if (fc) {
          const ft = at(fc, 'fldCharType');
          if (ft === 'begin') { inFld = true; fldCode = ''; }
          else if (ft === 'separate') { inFld = 'sep'; }
          else if (ft === 'end') {
            if (/\bPAGE\b/i.test(fldCode)) s += '{PAGE}';
            else if (/\bNUMPAGES\b/i.test(fldCode)) s += '{NUMPAGES}';
            else if (/\bDATE\b/i.test(fldCode)) s += '{DATE}';
            inFld = false; fldCode = '';
          }
          continue;
        }
        const it = kid(n, 'instrText');
        if (it && inFld === true) { fldCode += it.textContent; continue; }
        if (inFld === 'sep' && (/\b(PAGE|NUMPAGES|DATE)\b/i.test(fldCode))) continue;
        for (let c = n.firstChild; c; c = c.nextSibling) {
          if (c.nodeType !== 1) continue;
          if (c.localName === 't') s += c.textContent;
          else if (c.localName === 'tab') s += '\t';
          else if (c.localName === 'br' || c.localName === 'cr') s += '\n';
        }
      }
    }
    return s;
  });
  return lines.join('\n').trim();
}

async function parseSect(sp, rels, txt, hasPrev) {
  const sz = kid(sp, 'pgSz'); const mar = kid(sp, 'pgMar');
  const out = { header: { default: '', first: '', even: '' }, footer: { default: '', first: '', even: '' }, headerDist: 1.25, footerDist: 1.25, differentFirst: false, linkToPrev: false };
  if (sz) { const w = +at(sz, 'w'), h = +at(sz, 'h'); out.orientation = at(sz, 'orient') === 'landscape' || w > h ? 'landscape' : 'portrait'; const lw = Math.min(w, h); out.size = Math.abs(lw - 11906) < 200 ? 'A4' : Math.abs(lw - 12240) < 200 ? 'Letter' : Math.abs(lw - 8419) < 200 ? 'A5' : 'A4'; }
  if (mar) {
    const tw = k => +at(mar, k) || 0;
    out.margins = [tw('top'), tw('right'), tw('bottom'), tw('left')].map(x => Math.round(x / 15 * 100) / 100);
    if (at(mar, 'header') != null) out.headerDist = Math.round((+at(mar, 'header') / CM_TW) * 100) / 100;
    if (at(mar, 'footer') != null) out.footerDist = Math.round((+at(mar, 'footer') / CM_TW) * 100) / 100;
  }
  const tp = kid(sp, 'titlePg');
  if (tp && at(tp, 'val') !== '0' && at(tp, 'val') !== 'false') out.differentFirst = true;
  const hRefs = kids(sp, 'headerReference');
  const fRefs = kids(sp, 'footerReference');
  if (hasPrev && hRefs.length === 0 && fRefs.length === 0) out.linkToPrev = true;
  for (let i = 0; i < hRefs.length; i++) {
    const ref = hRefs[i];
    const tpName = at(ref, 'type') || 'default';
    const rid = at(ref, 'id');
    if (tpName === 'first' || tpName === 'even' || tpName === 'default') out.header[tpName] = await readHfPart(rid, rels, txt);
  }
  for (let i = 0; i < fRefs.length; i++) {
    const ref = fRefs[i];
    const tpName = at(ref, 'type') || 'default';
    const rid = at(ref, 'id');
    if (tpName === 'first' || tpName === 'even' || tpName === 'default') out.footer[tpName] = await readHfPart(rid, rels, txt);
  }
  return out;
}

function renderP(p, styleMap, rels, imgCache, numbering, commentState) {
  const ppr = kid(p, 'pPr');
  const styleId = ppr && kid(ppr, 'pStyle') && at(kid(ppr, 'pStyle'), 'val');
  const styleName = styleId && styleMap[styleId] ? styleMap[styleId].name : '';
  let tag = 'p', cls = '', dataStyle = '';
  if (/heading\s*1|Heading1/i.test(styleName) || styleId === 'Heading1') { tag = 'h1'; }
  else if (/heading\s*2|Heading2/i.test(styleName) || styleId === 'Heading2') tag = 'h2';
  else if (/heading\s*3|Heading3/i.test(styleName) || styleId === 'Heading3') tag = 'h3';
  else if (/heading\s*4/i.test(styleName)) tag = 'h4';
  else if (/^Title$/i.test(styleName)) { cls = 'wd-title'; dataStyle = 'Title'; }
  else if (/Subtitle/i.test(styleName)) { cls = 'wd-subtitle'; dataStyle = 'Subtitle'; }
  else if (/Quote/i.test(styleName)) tag = 'blockquote';
  const numPr = ppr && kid(ppr, 'numPr');
  let style = '';
  if (ppr) {
    const jc = kid(ppr, 'jc'); if (jc) { const v = at(jc, 'val'); style += 'text-align:' + (v === 'both' ? 'justify' : v) + ';'; }
    const ind = kid(ppr, 'ind'); if (ind) {
      const l = at(ind, 'left') || at(ind, 'start'); if (l) style += 'margin-left:' + (Math.round((+l / TW) * 100) / 100) + 'px;';
      const r = at(ind, 'right') || at(ind, 'end'); if (r) style += 'margin-right:' + (Math.round((+r / TW) * 100) / 100) + 'px;';
      const fl = at(ind, 'firstLine'); if (fl) style += 'text-indent:' + (Math.round((+fl / TW) * 100) / 100) + 'px;';
      const hg = at(ind, 'hanging'); if (hg && !fl) style += 'text-indent:-' + (Math.round((+hg / TW) * 100) / 100) + 'px;';
    }
    const spc = kid(ppr, 'spacing'); if (spc) { const bf = at(spc, 'before'), af = at(spc, 'after'), ln = at(spc, 'line'); if (bf) style += 'margin-top:' + (+bf / 20) + 'pt;'; if (af) style += 'margin-bottom:' + (+af / 20) + 'pt;'; if (ln && at(spc, 'lineRule') !== 'exact') style += 'line-height:' + (+ln / 240) + ';'; }
  }
  let inner = '';
  for (let n = p.firstChild; n; n = n.nextSibling) {
    if (n.nodeType !== 1) continue;
    if (n.localName === 'commentRangeStart') {
      const cid = at(n, 'id');
      if (commentState && cid != null) { commentState.open[cid] = true; inner += '<span class="wd-comment" data-cid="' + esc(cid) + '">'; }
    } else if (n.localName === 'commentRangeEnd') {
      const cid = at(n, 'id');
      if (commentState && cid != null && commentState.open[cid]) { delete commentState.open[cid]; inner += '</span>'; }
    } else if (n.localName === 'r') {
      const rHtml = renderRun(n, rels, imgCache);
      if (commentState) {
        for (const cid in commentState.open) {
          const cm = commentState.comments.find(x => String(x.id) === String(cid));
          if (cm) cm.anchor += n.textContent || '';
        }
      }
      inner += rHtml;
    } else if (n.localName === 'ins') {
      const auth = at(n, 'author') || '';
      let insInner = '';
      kids(n, 'r').forEach(r => { insInner += renderRun(r, rels, imgCache); });
      if (insInner) inner += '<ins class="wd-ins" data-author="' + esc(auth) + '">' + insInner + '</ins>';
    } else if (n.localName === 'del') {
      const auth = at(n, 'author') || '';
      let delInner = '';
      kids(n, 'r').forEach(r => {
        const dt = kids(r, 'delText').map(x => esc(x.textContent)).join('');
        delInner += dt || renderRun(r, rels, imgCache);
      });
      if (delInner) inner += '<del class="wd-del" data-author="' + esc(auth) + '">' + delInner + '</del>';
    } else if (n.localName === 'oMath' || n.localName === 'oMathPara') {
      const lx = ommlToLatex(n);
      if (lx) { inner += '<!--oos-eq-' + _eqs.length + '-->'; _eqs.push({ latex: lx, block: n.localName === 'oMathPara' }); }
    } else if (n.localName === 'hyperlink') {
      const rid = at(n, 'id'); const url = rid && rels[rid] ? rels[rid].target : (at(n, 'anchor') ? '#' + at(n, 'anchor') : '#');
      inner += '<a href="' + esc(url) + '">' + Array.prototype.map.call(kids(n, 'r'), r => renderRun(r, rels, imgCache)).join('') + '</a>';
    }
  }
  if (!inner) inner = '<br>';
  if (numPr) { return '<li' + (style ? ' style="' + style + '"' : '') + '>' + inner + '</li>'; }
  return '<' + tag + (cls ? ' class="' + cls + '"' : '') + (dataStyle ? ' data-style="' + dataStyle + '"' : '') + (style ? ' style="' + style + '"' : '') + '>' + inner + '</' + tag + '>';
}
function renderRun(r, rels, imgCache) {
  const rpr = kid(r, 'rPr'); let pre = '', post = '';
  if (rpr) {
    if (kid(rpr, 'b') && at(kid(rpr, 'b'), 'val') !== '0' && at(kid(rpr, 'b'), 'val') !== 'false') { pre = '<b>' + pre; post += '</b>'; }
    if (kid(rpr, 'i') && at(kid(rpr, 'i'), 'val') !== '0') { pre = '<i>' + pre; post += '</i>'; }
    if (kid(rpr, 'u') && at(kid(rpr, 'u'), 'val') !== 'none') { pre = '<u>' + pre; post += '</u>'; }
    if (kid(rpr, 'strike')) { pre = '<s>' + pre; post += '</s>'; }
    if (kid(rpr, 'vertAlign')) { const v = at(kid(rpr, 'vertAlign'), 'val'); if (v === 'superscript') { pre = '<sup>' + pre; post += '</sup>'; } else if (v === 'subscript') { pre = '<sub>' + pre; post += '</sub>'; } }
    const inl = [];
    const rf = kid(rpr, 'rFonts'); if (rf && at(rf, 'ascii')) inl.push('font-family:\'' + at(rf, 'ascii') + '\'');
    const sz = kid(rpr, 'sz'); if (sz) inl.push('font-size:' + (+at(sz, 'val') / 2) + 'pt');
    const col = kid(rpr, 'color'); if (col && at(col, 'val') && at(col, 'val') !== 'auto') inl.push('color:#' + at(col, 'val'));
    const hl = kid(rpr, 'highlight'); if (hl) inl.push('background:' + hlColor(at(hl, 'val')));
    const sh = kid(rpr, 'shd'); if (sh && at(sh, 'fill') && at(sh, 'fill') !== 'auto') inl.push('background:#' + at(sh, 'fill'));
    if (inl.length) { pre = '<span style="' + inl.join(';') + '">' + pre; post += '</span>'; }
  }
  let content = '';
  for (let n = r.firstChild; n; n = n.nextSibling) {
    if (n.nodeType !== 1) continue;
    if (n.localName === 't') content += esc(n.textContent);
    else if (n.localName === 'br' || n.localName === 'cr') content += at(n, 'type') === 'page' ? '</p><div class="wd-pagebreak"></div><p>' : '<br>';
    else if (n.localName === 'tab') content += '&#9;';
    else if (n.localName === 'drawing' || n.localName === 'pict') { const blip = all(n, 'blip')[0] || all(n, 'imagedata')[0]; const rid = blip && (at(blip, 'embed') || at(blip, 'id')); if (rid && imgCache[rid]) { const ext = all(n, 'extent')[0]; let w = ext ? +at(ext, 'cx') / EMU : 200; content += '<img src="' + imgCache[rid] + '" style="width:' + Math.round(w) + 'px;max-width:100%" alt="">'; } }
  }
  return content ? pre + content + post : '';
}
function hlColor(v) { return { yellow: '#ffff00', green: '#00ff00', cyan: '#00ffff', magenta: '#ff00ff', red: '#ff0000', blue: '#0000ff', darkYellow: '#808000', darkGreen: '#008000', darkCyan: '#008080', lightGray: '#d3d3d3' }[v] || v; }

const TBL_STYLE_CLASS = {
  TableGrid: 'wd-tbl-grid',
  GridTableLight: 'grid-plain',
  GridTable4Accent1: 'wd-tbl-blue',
  GridTable4Accent6: 'wd-tbl-green',
  GridTable4Accent2: 'wd-tbl-orange',
  GridTable5Dark: 'wd-tbl-dark',
  ListTable4: 'wd-tbl-zebra'
};

function renderTbl(tbl, styleMap, rels, imgCache, commentState) {
  const tblPr = kid(tbl, 'tblPr');
  const tblStyle = tblPr && kid(tblPr, 'tblStyle') ? at(kid(tblPr, 'tblStyle'), 'val') : '';
  const styleCls = TBL_STYLE_CLASS[tblStyle] || '';
  const tblW = tblPr && kid(tblPr, 'tblW');
  const tblLayout = tblPr && kid(tblPr, 'tblLayout');
  let tblCss = '';
  if (tblW && at(tblW, 'type') === 'pct' && +at(tblW, 'w') >= 4900) tblCss += 'width:100%;';
  if (tblLayout && at(tblLayout, 'type') === 'fixed') tblCss += 'table-layout:fixed;';

  const trList = kids(tbl, 'tr');
  const vMergeActive = {}; // col -> cell object
  const parsedRows = [];

  trList.forEach((tr, ri) => {
    const trPr = kid(tr, 'trPr');
    const thNode = trPr && kid(trPr, 'tblHeader');
    const isTblHeader = !!(thNode && at(thNode, 'val') !== '0' && at(thNode, 'val') !== 'false');
    const rowCells = [];
    let col = 0;

    kids(tr, 'tc').forEach(tc => {
      const tcpr = kid(tc, 'tcPr');
      const gs = tcpr && kid(tcpr, 'gridSpan');
      const colSpan = gs ? Math.max(1, parseInt(at(gs, 'val'), 10) || 1) : 1;
      const vm = tcpr && kid(tcpr, 'vMerge');
      const vmVal = vm ? (at(vm, 'val') || 'continue') : null;

      if (vm && vmVal !== 'restart') {
        const anchor = vMergeActive[col];
        if (anchor) anchor.rowSpan = (anchor.rowSpan || 1) + 1;
        col += colSpan;
        return;
      }

      const shd = tcpr && kid(tcpr, 'shd');
      const fill = shd && at(shd, 'fill');
      const va = tcpr && kid(tcpr, 'vAlign') ? at(kid(tcpr, 'vAlign'), 'val') : '';
      const td = tcpr && kid(tcpr, 'textDirection') ? at(kid(tcpr, 'textDirection'), 'val') : '';
      let cstyle = '';
      if (fill && fill !== 'auto') cstyle += 'background:#' + fill + ';';
      if (va) cstyle += 'vertical-align:' + (va === 'center' ? 'middle' : va) + ';';
      if (td === 'tbRl') cstyle += '-webkit-writing-mode:vertical-rl;writing-mode:vertical-rl;';
      else if (td === 'btLr') cstyle += '-webkit-writing-mode:vertical-rl;writing-mode:vertical-rl;-webkit-transform:rotate(180deg);transform:rotate(180deg);';

      const inner = kids(tc, 'p').map(p => {
        const r = renderP(p, styleMap, rels, imgCache, null, commentState);
        return r.replace(/^<p[^>]*>|<\/p>$/g, '');
      }).join('<br>') || '<br>';

      const cellObj = {
        tag: (isTblHeader || ri === 0) ? 'th' : 'td',
        colSpan,
        rowSpan: 1,
        style: cstyle,
        textDir: td || '',
        inner
      };
      rowCells.push(cellObj);
      for (let k = 0; k < colSpan; k++) {
        if (vm && vmVal === 'restart') vMergeActive[col + k] = cellObj;
        else delete vMergeActive[col + k];
      }
      col += colSpan;
    });

    parsedRows.push({ isTblHeader, cells: rowCells });
  });

  let html = '<table class="wd-table' + (styleCls ? ' ' + styleCls : '') + '"' + (tblStyle ? ' data-tbl-style="' + esc(tblStyle) + '"' : '') + (tblCss ? ' style="' + tblCss + '"' : '') + '><tbody>';
  parsedRows.forEach(row => {
    html += '<tr' + (row.isTblHeader ? ' data-tbl-header="1" class="wd-tbl-header"' : '') + '>';
    row.cells.forEach(c => {
      html += '<' + c.tag
        + (c.colSpan > 1 ? ' colspan="' + c.colSpan + '"' : '')
        + (c.rowSpan > 1 ? ' rowspan="' + c.rowSpan + '"' : '')
        + (c.textDir ? ' data-text-dir="' + esc(c.textDir) + '"' : '')
        + (c.style ? ' style="' + c.style + '"' : '')
        + '>' + c.inner + '</' + c.tag + '>';
    });
    html += '</tr>';
  });
  return html + '</tbody></table>';
}

// ================================================================ WRITE
function xmlEsc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, ''); }
const PAGE_TW = { A4: [11906, 16838], A3: [16838, 23811], A5: [8419, 11906], Letter: [12240, 15840], Legal: [12240, 20160] };

function buildHfXml(kind, text) {
  const rootTag = kind === 'header' ? 'w:hdr' : 'w:ftr';
  const lines = String(text || '').split('\n');
  let body = '';
  lines.forEach(line => {
    const tokens = line.split(/(\{PAGE\}|\{NUMPAGES\}|\{DATE\})/g);
    let runs = '';
    tokens.forEach(tk => {
      if (!tk) return;
      if (tk === '{PAGE}' || tk === '{NUMPAGES}' || tk === '{DATE}') {
        const instr = tk === '{PAGE}' ? ' PAGE ' : tk === '{NUMPAGES}' ? ' NUMPAGES ' : ' DATE ';
        runs += '<w:fldSimple w:instr="' + instr + '"><w:r><w:t>1</w:t></w:r></w:fldSimple>';
      } else {
        const parts = tk.split('\t');
        let r = '';
        parts.forEach((p, idx) => { if (idx) r += '<w:tab/>'; if (p) r += '<w:t xml:space="preserve">' + xmlEsc(p) + '</w:t>'; });
        if (r) runs += '<w:r>' + r + '</w:r>';
      }
    });
    body += '<w:p>' + runs + '</w:p>';
  });
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<' + rootTag + ' xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' + (body || '<w:p/>') + '</' + rootTag + '>';
}

export async function writeDocx(doc, opts) {
  const macro = !!(opts && opts.macro);
  const JSZip = await JSZipLib(); const zip = new JSZip();
  const rels = []; const images = []; let relN = 0; const comments = [];
  const nextRel = () => 'rId' + (++relN + 10);

  const hf = doc.hf || {
    differentFirst: false,
    differentOddEven: false,
    headerDist: 1.25,
    footerDist: 1.25,
    sections: [{
      linkToPrev: false,
      header: { default: doc._header || '', first: '', even: '' },
      footer: { default: doc._footer || '', first: '', even: '' }
    }]
  };
  let [w, hh] = PAGE_TW[doc.pageSize] || PAGE_TW.A4; if (doc.orientation === 'landscape') { const t = w; w = hh; hh = t; }
  const mp = doc.marg || [96, 96, 96, 96]; const tw = x => Math.round(x * 15);
  const hDistTw = Math.max(0, Math.round((hf.headerDist != null ? hf.headerDist : 1.25) * CM_TW));
  const fDistTw = Math.max(0, Math.round((hf.footerDist != null ? hf.footerDist : 1.25) * CM_TW));
  const hfParts = [];
  let hfSeq = 0;

  const buildSectXml = secIdx => {
    const sec = (hf.sections && hf.sections[secIdx]) || { linkToPrev: secIdx > 0, header: { default: '', first: '', even: '' }, footer: { default: '', first: '', even: '' } };
    let hRefsXml = '', fRefsXml = '';
    if (secIdx === 0 || !sec.linkToPrev) {
      const slots = ['default'];
      if (hf.differentFirst) slots.push('first');
      if (hf.differentOddEven) slots.push('even');
      slots.forEach(slot => {
        const hTxt = (sec.header && sec.header[slot]) || '';
        const fTxt = (sec.footer && sec.footer[slot]) || '';
        if (hTxt || (slot === 'default' && doc._header && secIdx === 0)) {
          const val = hTxt || doc._header || '';
          const fname = 'header' + (++hfSeq) + '.xml';
          const rid = nextRel();
          hfParts.push({ fname, kind: 'header', xml: buildHfXml('header', val) });
          rels.push('<Relationship Id="' + rid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="' + fname + '"/>');
          hRefsXml += '<w:headerReference w:type="' + slot + '" r:id="' + rid + '"/>';
        }
        if (fTxt || (slot === 'default' && doc._footer && secIdx === 0)) {
          const val = fTxt || doc._footer || '';
          const fname = 'footer' + (++hfSeq) + '.xml';
          const rid = nextRel();
          hfParts.push({ fname, kind: 'footer', xml: buildHfXml('footer', val) });
          rels.push('<Relationship Id="' + rid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="' + fname + '"/>');
          fRefsXml += '<w:footerReference w:type="' + slot + '" r:id="' + rid + '"/>';
        }
      });
    }
    return '<w:sectPr>' + hRefsXml + fRefsXml
      + '<w:pgSz w:w="' + w + '" w:h="' + hh + '"' + (doc.orientation === 'landscape' ? ' w:orient="landscape"' : '') + '/>'
      + '<w:pgMar w:top="' + tw(mp[0]) + '" w:right="' + tw(mp[1]) + '" w:bottom="' + tw(mp[2]) + '" w:left="' + tw(mp[3]) + '" w:header="' + hDistTw + '" w:footer="' + fDistTw + '" w:gutter="0"/>'
      + (hf.differentFirst ? '<w:titlePg/>' : '')
      + '</w:sectPr>';
  };

  let curSecIdx = 0;
  const ctx = {
    rels, images, nextRel, doc, comments,
    commentMap: {},
    onSectionBreak: () => buildSectXml(curSecIdx++)
  };
  (doc.comments || []).forEach((c, i) => { ctx.commentMap[String(c.id)] = i; });

  const bodyXml = convertHtml(doc.body, ctx);
  const finalSect = buildSectXml(curSecIdx);
  const docXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body>' + bodyXml + finalSect + '</w:body></w:document>';
  zip.file('word/document.xml', docXml);
  images.forEach(im => zip.file('word/media/' + im.name, im.bytes));
  hfParts.forEach(p => zip.file('word/' + p.fname, p.xml));

  const relsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>' + rels.join('') + '</Relationships>';
  if (macro) {
    const { writeVbaProject } = await import('../excel/vba/ovba.js'); const { jsaToVba } = await import('../excel/vba/jsa.js');
    const user = ((doc.vba && doc.vba.modules) || []).filter(m => m.name !== '__Immediate');
    const mods = [{ name: 'ThisDocument', type: 'document', code: (user.find(m => m.type === 'document') || {}).code || '' }]
      .concat(user.filter(m => m.type !== 'document').map(m => ({ name: m.name, type: m.type === 'class' ? 'class' : 'module', code: m.type === 'jsa' ? jsaToVba(m.code) : m.code })));
    zip.file('word/vbaProject.bin', writeVbaProject(mods, { name: 'Project' }));
    { const { vbaSidecar } = await import('../excel/vba/ovba.js'); zip.file('oos/vba-source.json', vbaSidecar([{ name: 'ThisDocument', type: 'document', code: mods[0].code }].concat(user.filter(m => m.type !== 'document').map(m => ({ name: m.name, type: m.type || 'module', code: m.code, wcode: m.type === 'jsa' ? jsaToVba(m.code) : m.code }))))); }
  }
  zip.file('word/_rels/document.xml.rels', macro ? relsXml.replace('</Relationships>', '<Relationship Id="rIdVBA" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>') : relsXml);
  zip.file('word/styles.xml', stylesXml(doc));
  zip.file('word/numbering.xml', numberingXml());
  zip.file('word/comments.xml', commentsXml(doc));
  zip.file('word/settings.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:defaultTabStop w:val="720"/>' + (hf.differentOddEven ? '<w:evenAndOddHeaders/>' : '') + '</w:settings>');
  const types = ['<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>', '<Default Extension="xml" ContentType="application/xml"/>', '<Default Extension="png" ContentType="image/png"/>', '<Default Extension="jpeg" ContentType="image/jpeg"/>', '<Default Extension="jpg" ContentType="image/jpeg"/>', '<Default Extension="gif" ContentType="image/gif"/>', '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>', '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>', '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>', '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>', '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>', '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'];
  hfParts.forEach(p => {
    const ct = p.kind === 'header' ? 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml' : 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml';
    types.push('<Override PartName="/word/' + p.fname + '" ContentType="' + ct + '"/>');
  });
  if (macro) { types.push('<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'); types.push('<Default Extension="json" ContentType="application/json"/>'); for (let i = 0; i < types.length; i++) types[i] = types[i].replace('application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml', 'application/vnd.ms-word.document.macroEnabled.main+xml'); }
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' + types.join('') + '</Types>');
  zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>');
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  zip.file('docProps/core.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>' + xmlEsc(doc.name) + '</dc:title><dc:creator>Yomi-Office Open Source</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">' + now + '</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">' + now + '</dcterms:modified></cp:coreProperties>');
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
function cssColor(c) { if (!c) return null; c = c.trim(); if (/^#/.test(c)) return c.slice(1).replace(/^(.)(.)(.)$/, '$1$1$2$2$3$3').toUpperCase(); const m = /rgba?\((\d+),\s*(\d+),\s*(\d+)/.exec(c); if (m) return [m[1], m[2], m[3]].map(x => ('0' + (+x).toString(16)).slice(-2)).join('').toUpperCase(); const named = { black: '000000', red: 'FF0000', blue: '0000FF', green: '008000', white: 'FFFFFF', yellow: 'FFFF00' }; return named[c.toLowerCase()] || null; }
function runProps(st) {
  let p = '';
  if (st.bold) p += '<w:b/>'; if (st.italic) p += '<w:i/>'; if (st.underline) p += '<w:u w:val="single"/>'; if (st.strike) p += '<w:strike/>';
  if (st.sup) p += '<w:vertAlign w:val="superscript"/>'; if (st.sub) p += '<w:vertAlign w:val="subscript"/>';
  if (st.font) p += '<w:rFonts w:ascii="' + xmlEsc(st.font) + '" w:hAnsi="' + xmlEsc(st.font) + '" w:cs="' + xmlEsc(st.font) + '"/>';
  if (st.size) p += '<w:sz w:val="' + Math.round(st.size * 2) + '"/><w:szCs w:val="' + Math.round(st.size * 2) + '"/>';
  if (st.color) { const c = cssColor(st.color); if (c) p += '<w:color w:val="' + c + '"/>'; }
  if (st.bg) { const c = cssColor(st.bg); if (c) p += '<w:highlight w:val="' + nearestHighlight(c) + '"/><w:shd w:val="clear" w:fill="' + c + '"/>'; }
  return p ? '<w:rPr>' + p + '</w:rPr>' : '';
}
function nearestHighlight(hex) { const hl = { yellow: 'FFFF00', green: '00FF00', cyan: '00FFFF', magenta: 'FF00FF', red: 'FF0000', blue: '0000FF', darkYellow: '808000', lightGray: 'D3D3D3' }; let best = 'yellow', bd = 1e9; for (const k in hl) { const a = hl[k]; const d = Math.abs(parseInt(a.slice(0, 2), 16) - parseInt(hex.slice(0, 2), 16)) + Math.abs(parseInt(a.slice(2, 4), 16) - parseInt(hex.slice(2, 4), 16)) + Math.abs(parseInt(a.slice(4, 6), 16) - parseInt(hex.slice(4, 6), 16)); if (d < bd) { bd = d; best = k; } } return best; }
// convert contenteditable HTML -> wml
function convertHtml(root, ctx) {
  let out = '';
  for (let node = root.firstChild; node; node = node.nextSibling) out += convertBlock(node, ctx);
  return out || '<w:p/>';
}
function convertBlock(node, ctx) {
  if (node.nodeType === 3) { const t = node.data.trim(); return t ? '<w:p>' + runXml(node.data, {}, ctx) + '</w:p>' : ''; }
  if (node.nodeType !== 1) return '';
  const tag = node.tagName;
  if (node.classList && node.classList.contains('wd-sectionbreak')) {
    const sectXml = ctx.onSectionBreak ? ctx.onSectionBreak() : '<w:sectPr/>';
    return '<w:p><w:pPr>' + sectXml + '</w:pPr></w:p>';
  }
  if (node.classList && node.classList.contains('wd-pagebreak')) return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
  if (node.classList && node.classList.contains('wd-frames')) return '';
  if (tag === 'TABLE') return convertTable(node, ctx);
  if (tag === 'UL' || tag === 'OL') { let o = ''; kids(node, 'li').forEach(li => { o += paraXml(li, ctx, { numId: tag === 'OL' ? 2 : 1 }); }); return o; }
  if (tag === 'DIV' && (node.classList.contains('wd-toc') || node.classList.contains('wd-lof') || node.classList.contains('wd-cover'))) { let o = ''; Array.prototype.forEach.call(node.childNodes, c => { o += convertBlock(c, ctx); }); return o; }
  if (/^(P|H[1-6]|LI|BLOCKQUOTE|PRE|DIV)$/.test(tag)) return paraXml(node, ctx);
  // inline-only wrapper -> paragraph
  return '<w:p>' + runsFrom(node, {}, ctx) + '</w:p>';
}
function paraXml(el, ctx, opts) {
  opts = opts || {};
  const tag = el.tagName; const cs = el.style || {};
  let ppr = '';
  const styleName = el.getAttribute && el.getAttribute('data-style');
  if (/^H([1-6])$/.test(tag)) ppr += '<w:pStyle w:val="Heading' + tag[1] + '"/>';
  else if (styleName === 'Title') ppr += '<w:pStyle w:val="Title"/>';
  else if (styleName === 'Subtitle') ppr += '<w:pStyle w:val="Subtitle"/>';
  else if (tag === 'BLOCKQUOTE') ppr += '<w:pStyle w:val="Quote"/>';
  if (opts.numId) ppr += '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="' + opts.numId + '"/></w:numPr>';
  const ta = cs.textAlign; if (ta) ppr += '<w:jc w:val="' + (ta === 'justify' ? 'both' : ta) + '"/>';
  let spc = '';
  if (cs.marginTop) spc += ' w:before="' + cssLenToPt20(cs.marginTop) + '"';
  if (cs.marginBottom) spc += ' w:after="' + cssLenToPt20(cs.marginBottom) + '"';
  if (cs.lineHeight && !/px/.test(cs.lineHeight)) spc += ' w:line="' + Math.round(parseFloat(cs.lineHeight) * 240) + '" w:lineRule="auto"';
  if (spc) ppr += '<w:spacing' + spc + '/>';
  const leftTw = cs.marginLeft ? cssLenToTw(cs.marginLeft) : 0;
  const rightTw = cs.marginRight ? cssLenToTw(cs.marginRight) : 0;
  const fiTw = cs.textIndent ? cssLenToTw(cs.textIndent) : 0;
  if (cs.marginLeft || cs.marginRight || cs.textIndent) {
    let ind = '';
    if (cs.marginLeft) ind += ' w:left="' + leftTw + '"';
    if (cs.marginRight) ind += ' w:right="' + rightTw + '"';
    if (fiTw > 0) ind += ' w:firstLine="' + fiTw + '"';
    else if (fiTw < 0) ind += ' w:hanging="' + Math.abs(fiTw) + '"';
    if (ind) ppr += '<w:ind' + ind + '/>';
  }
  const runs = runsFrom(el, {}, ctx);
  return '<w:p>' + (ppr ? '<w:pPr>' + ppr + '</w:pPr>' : '') + runs + '</w:p>';
}
function runsFrom(el, inherit, ctx) {
  let out = '';
  Array.prototype.forEach.call(el.childNodes, n => {
    if (n.nodeType === 3) { out += runXml(n.data, inherit, ctx); return; }
    if (n.nodeType !== 1) return;
    const t = n.tagName;
    if (t === 'BR') { out += '<w:r><w:br/></w:r>'; return; }
    if (n.classList && n.classList.contains('wd-pagebreak')) { out += '<w:r><w:br w:type="page"/></w:r>'; return; }
    if (t === 'SPAN' && n.classList.contains('wd-comment')) {
      const rawId = n.getAttribute('data-cid');
      const cmIdx = ctx.commentMap && rawId in ctx.commentMap ? ctx.commentMap[rawId] : null;
      if (cmIdx != null) {
        out += '<w:commentRangeStart w:id="' + cmIdx + '"/>' + runsFrom(n, inherit, ctx) + '<w:commentRangeEnd w:id="' + cmIdx + '"/><w:r><w:commentReference w:id="' + cmIdx + '"/></w:r>';
        return;
      }
    }
    if (t === 'INS' && n.classList.contains('wd-ins')) {
      const auth = n.getAttribute('data-author') || '';
      out += '<w:ins w:id="' + (++_revSeq) + '" w:author="' + xmlEsc(auth) + '">' + runsFrom(n, inherit, ctx) + '</w:ins>';
      return;
    }
    if (t === 'DEL' && n.classList.contains('wd-del')) {
      const auth = n.getAttribute('data-author') || '';
      out += '<w:del w:id="' + (++_revSeq) + '" w:author="' + xmlEsc(auth) + '"><w:r><w:delText xml:space="preserve">' + xmlEsc(n.textContent) + '</w:delText></w:r></w:del>';
      return;
    }
    const st = Object.assign({}, inherit);
    if (t === 'B' || t === 'STRONG') st.bold = true; if (t === 'I' || t === 'EM') st.italic = true; if (t === 'U') st.underline = true; if (t === 'S' || t === 'STRIKE' || t === 'DEL') st.strike = true;
    if (t === 'SUP') st.sup = true; if (t === 'SUB') st.sub = true;
    const sv = n.style || {}; if (sv.fontWeight === 'bold' || +sv.fontWeight >= 600) st.bold = true; if (sv.fontStyle === 'italic') st.italic = true; if (sv.fontFamily) st.font = sv.fontFamily.replace(/['"]/g, '').split(',')[0]; if (sv.fontSize) st.size = parseFloat(sv.fontSize) * (/pt/.test(sv.fontSize) ? 1 : 0.75); if (sv.color) st.color = sv.color; if (sv.backgroundColor || sv.background) st.bg = sv.backgroundColor || sv.background;
    if (t === 'A') {
      const href = n.getAttribute('href') || n.href || '#';
      if (href.charAt(0) === '#') {
        out += '<w:hyperlink w:anchor="' + xmlEsc(href.slice(1)) + '">' + runsFrom(n, Object.assign({ color: '0563C1', underline: true }, st), ctx) + '</w:hyperlink>';
      } else {
        const rid = ctx.nextRel(); ctx.rels.push('<Relationship Id="' + rid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="' + xmlEsc(href) + '" TargetMode="External"/>');
        out += '<w:hyperlink r:id="' + rid + '">' + runsFrom(n, Object.assign({ color: '0563C1', underline: true }, st), ctx) + '</w:hyperlink>';
      }
      return;
    }
    if (t === 'IMG') { out += imgXml(n, ctx); return; }
    if (t === 'SPAN' && n.classList.contains('wd-eq')) { out += '<m:oMath><m:r><m:t xml:space="preserve">' + xmlEsc(n.getAttribute('data-latex') || '') + '</m:t></m:r></m:oMath>'; return; }   // v0.1.9: ghi thành đối tượng phương trình (dạng tuyến tính LaTeX) thay vì chữ thường
    out += runsFrom(n, st, ctx);
  });
  return out;
}
let _revSeq = 0;
function runXml(text, st, ctx) {
  if (text === '') return '';
  const parts = text.split('\t');
  let o = '';
  parts.forEach((p, i) => { if (i) o += '<w:tab/>'; if (p) o += '<w:t xml:space="preserve">' + xmlEsc(p) + '</w:t>'; });
  return o ? '<w:r>' + runProps(st) + o + '</w:r>' : '';
}
function imgXml(img, ctx) {
  const src = img.src; const m = /^data:image\/(png|jpe?g|gif)/.exec(src); if (!m) return '';
  const ext = m[1] === 'jpg' ? 'jpeg' : m[1]; const name = 'image' + (ctx.images.length + 1) + '.' + ext;
  ctx.images.push({ name, bytes: dataUrlToBytes(src) });
  const rid = ctx.nextRel(); ctx.rels.push('<Relationship Id="' + rid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/' + name + '"/>');
  const w = (parseInt(img.style.width) || img.width || 200), hh = Math.round(w * (img.naturalHeight && img.naturalWidth ? img.naturalHeight / img.naturalWidth : 0.6));
  const cx = Math.round(w * EMU), cy = Math.round(hh * EMU); const id = ctx.images.length;
  return '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="' + cx + '" cy="' + cy + '"/><wp:docPr id="' + id + '" name="Picture ' + id + '" descr="' + xmlEsc(img.alt || '') + '"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="' + id + '" name="' + name + '"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
}
function convertTable(tbl, ctx) {
  const rows = kids(tbl.tBodies[0] || tbl, 'tr');
  let ncol = 1;
  rows.forEach(tr => {
    let cnt = 0;
    Array.prototype.forEach.call(tr.children, td => { cnt += (td.colSpan || 1); });
    if (cnt > ncol) ncol = cnt;
  });
  const tblStyle = tbl.getAttribute('data-tbl-style') || (tbl.classList.contains('grid-plain') ? 'GridTableLight' : 'TableGrid');
  const tblW = tbl.style && tbl.style.width === '100%' ? '<w:tblW w:w="5000" w:type="pct"/>' : '<w:tblW w:w="0" w:type="auto"/>';
  const tblLay = tbl.style && tbl.style.tableLayout === 'fixed' ? '<w:tblLayout w:type="fixed"/>' : '';
  let x = '<w:tbl><w:tblPr><w:tblStyle w:val="' + xmlEsc(tblStyle) + '"/>' + tblW + tblLay + '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(s => '<w:' + s + ' w:val="single" w:sz="4" w:space="0" w:color="auto"/>').join('') + '</w:tblBorders></w:tblPr><w:tblGrid>' + Array(ncol).fill('<w:gridCol w:w="' + Math.round(9000 / ncol) + '"/>').join('') + '</w:tblGrid>';
  const occ = {};
  rows.forEach((tr, ri) => {
    const isHdr = tr.getAttribute('data-tbl-header') === '1' || tr.classList.contains('wd-tbl-header');
    x += '<w:tr>' + (isHdr ? '<w:trPr><w:tblHeader/></w:trPr>' : '');
    let c = 0;
    let domIdx = 0;
    while (c < ncol) {
      const key = ri + ',' + c;
      if (occ[key]) {
        const sp = occ[key].span || 1;
        x += '<w:tc><w:tcPr>' + (sp > 1 ? '<w:gridSpan w:val="' + sp + '"/>' : '') + '<w:vMerge/></w:tcPr><w:p/></w:tc>';
        c += sp;
        continue;
      }
      const td = tr.children[domIdx++];
      if (!td) { x += '<w:tc><w:p/></w:tc>'; c++; continue; }
      const cs = td.colSpan || 1;
      const rs = td.rowSpan || 1;
      const span = cs > 1 ? '<w:gridSpan w:val="' + cs + '"/>' : '';
      let vMerge = '';
      if (rs > 1) {
        vMerge = '<w:vMerge w:val="restart"/>';
        for (let k = 1; k < rs; k++) occ[(ri + k) + ',' + c] = { span: cs };
      }
      const va = td.style && td.style.verticalAlign;
      const vaXml = va ? '<w:vAlign w:val="' + (va === 'middle' ? 'center' : va === 'bottom' ? 'bottom' : 'top') + '"/>' : '';
      const tdir = td.getAttribute('data-text-dir');
      const tdirXml = tdir ? '<w:textDirection w:val="' + xmlEsc(tdir) + '"/>' : '';
      const bg = td.style && (td.style.background || td.style.backgroundColor);
      const shd = bg ? '<w:shd w:val="clear" w:fill="' + (cssColor(bg) || 'auto') + '"/>' : '';
      const bold = td.tagName === 'TH';
      x += '<w:tc><w:tcPr>' + span + vMerge + tdirXml + shd + vaXml + '</w:tcPr>' + (td.innerHTML.trim() ? paraXml(wrapInline(td, bold), ctx) : '<w:p/>') + '</w:tc>';
      c += cs;
    }
    x += '</w:tr>';
  });
  return x + '</w:tbl><w:p/>';
}
function wrapInline(td, bold) { const p = document.createElement('p'); p.innerHTML = td.innerHTML; if (bold) p.style.fontWeight = 'bold'; if (td.style.textAlign) p.style.textAlign = td.style.textAlign; return p; }
function stylesXml(doc) {
  const head = (n, sz, color) => '<w:style w:type="paragraph" w:styleId="Heading' + n + '"><w:name w:val="heading ' + n + '"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="' + (n == 1 ? 240 : 160) + '" w:after="80"/><w:outlineLvl w:val="' + (n - 1) + '"/></w:pPr><w:rPr><w:rFonts w:asciiTheme="majorHAnsi"/><w:b/><w:color w:val="' + color + '"/><w:sz w:val="' + sz + '"/></w:rPr></w:style>';
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="' + (doc.docDefaults && doc.docDefaults.font || 'Calibri') + '" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' + head(1, 32, '2F5496') + head(2, 26, '2F5496') + head(3, 24, '1F3864') + head(4, 22, '2F5496') + '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:after="80"/></w:pPr><w:rPr><w:sz w:val="56"/><w:color w:val="44546A"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:rPr><w:color w:val="595959"/><w:sz w:val="28"/><w:i/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="720"/></w:pPr><w:rPr><w:i/><w:color w:val="404040"/></w:rPr></w:style><w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:color="auto"/><w:left w:val="single" w:sz="4" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:color="auto"/><w:right w:val="single" w:sz="4" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:color="auto"/><w:insideV w:val="single" w:sz="4" w:color="auto"/></w:tblBorders></w:tblPr></w:style></w:styles>';
}
function numberingXml() {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>';
}
function commentsXml(doc) {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' + (doc.comments || []).map((c, i) => '<w:comment w:id="' + i + '" w:author="' + xmlEsc(c.author) + '" w:date="' + new Date().toISOString() + '"><w:p><w:r><w:t xml:space="preserve">' + xmlEsc(c.text) + '</w:t></w:r></w:p></w:comment>').join('') + '</w:comments>';
}

// ================================================================ Markdown
export function mdToHtml(md) {
  const lines = md.replace(/\r\n/g, '\n').split('\n'); let html = '', inList = null, inCode = false;
  const inline = s => esc(s).replace(/`([^`]+)`/g, '<code>$1</code>').replace(/\*\*([^*]+)\*\*/g, '<b>$1</b>').replace(/\*([^*]+)\*/g, '<i>$1</i>').replace(/__([^_]+)__/g, '<b>$1</b>').replace(/~~([^~]+)~~/g, '<s>$1</s>').replace(/\[([^\]]+)\]\(([^)]+)\)/g, '<a href="$2">$1</a>');
  for (let i = 0; i < lines.length; i++) {
    let l = lines[i];
    if (/^```/.test(l)) { if (inCode) { html += '</pre>'; inCode = false; } else { html += '<pre>'; inCode = true; } continue; }
    if (inCode) { html += esc(l) + '\n'; continue; }
    const h = /^(#{1,6})\s+(.*)/.exec(l);
    if (h) { if (inList) { html += '</' + inList + '>'; inList = null; } html += '<h' + h[1].length + '>' + inline(h[2]) + '</h' + h[1].length + '>'; continue; }
    if (/^\s*[-*+]\s+/.test(l)) { if (inList !== 'ul') { if (inList) html += '</' + inList + '>'; html += '<ul>'; inList = 'ul'; } html += '<li>' + inline(l.replace(/^\s*[-*+]\s+/, '')) + '</li>'; continue; }
    if (/^\s*\d+\.\s+/.test(l)) { if (inList !== 'ol') { if (inList) html += '</' + inList + '>'; html += '<ol>'; inList = 'ol'; } html += '<li>' + inline(l.replace(/^\s*\d+\.\s+/, '')) + '</li>'; continue; }
    if (/^>\s?/.test(l)) { html += '<blockquote>' + inline(l.replace(/^>\s?/, '')) + '</blockquote>'; continue; }
    if (/^(\s*[-*_]){3,}\s*$/.test(l)) { html += '<hr>'; continue; }
    if (inList) { html += '</' + inList + '>'; inList = null; }
    if (l.trim() === '') { html += ''; continue; }
    html += '<p>' + inline(l) + '</p>';
  }
  if (inList) html += '</' + inList + '>'; if (inCode) html += '</pre>';
  return html || '<p><br></p>';
}
export function htmlToMd(root) {
  let out = '';
  const inline = node => { let s = ''; Array.prototype.forEach.call(node.childNodes, n => { if (n.nodeType === 3) s += n.data; else if (n.nodeType === 1) { const t = n.tagName; const inner = inline(n); if (t === 'B' || t === 'STRONG') s += '**' + inner + '**'; else if (t === 'I' || t === 'EM') s += '*' + inner + '*'; else if (t === 'S' || t === 'DEL') s += '~~' + inner + '~~'; else if (t === 'CODE') s += '`' + inner + '`'; else if (t === 'A') s += '[' + inner + '](' + n.href + ')'; else if (t === 'BR') s += '  \n'; else s += inner; } }); return s; };
  Array.prototype.forEach.call(root.childNodes, n => {
    if (n.nodeType !== 1) { if (n.nodeType === 3 && n.data.trim()) out += n.data.trim() + '\n\n'; return; }
    const t = n.tagName;
    if (/^H([1-6])$/.test(t)) out += '#'.repeat(+t[1]) + ' ' + inline(n) + '\n\n';
    else if (t === 'UL') { kids(n, 'li').forEach(li => out += '- ' + inline(li) + '\n'); out += '\n'; }
    else if (t === 'OL') { kids(n, 'li').forEach((li, i) => out += (i + 1) + '. ' + inline(li) + '\n'); out += '\n'; }
    else if (t === 'BLOCKQUOTE') out += '> ' + inline(n) + '\n\n';
    else if (t === 'PRE') out += '```\n' + n.textContent + '\n```\n\n';
    else if (t === 'HR' || (n.classList && n.classList.contains('wd-pagebreak'))) out += '\n---\n\n';
    else if (t === 'TABLE') { const rows = n.querySelectorAll('tr'); Array.prototype.forEach.call(rows, (tr, i) => { out += '| ' + Array.prototype.map.call(tr.children, td => inline(td).replace(/\|/g, '\\|')).join(' | ') + ' |\n'; if (i === 0) out += '| ' + Array.prototype.map.call(tr.children, () => '---').join(' | ') + ' |\n'; }); out += '\n'; }
    else { const s = inline(n).trim(); if (s) out += s + '\n\n'; }
  });
  return out.trim() + '\n';
}
