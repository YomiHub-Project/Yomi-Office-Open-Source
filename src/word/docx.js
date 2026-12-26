// DOCX read/write (Office Open XML WordprocessingML) + Markdown/HTML conversion
import { coreXml } from '../core/docinfo.js';
import { JSZipLib, utf8Decode, utf8Encode, esc, extOf, bytesToDataUrl, dataUrlToBytes, b64FromBytes } from '../core/util.js';
import { blobs, prepImages, shapeRun, textboxRun, chartRun, chartHtml, drawingHtml } from './drawx.js';
import { readChartXml, addChartPart } from '../core/chartpart.js';
import { ommlWriter, dropFallback } from '../math/omml_out.js';
import { ommlToLatex } from './omml.js';   // v0.1.9: phương trình Word (OMML)
import { inkObj, inkPlan, putInk } from './wink.js';
import { twOf, sizeName } from './mail021.js';
import { number, wa, writeInto, styleBook, numBook, putSect, joinR, joinP } from './pkg.js';
import { buildCss, themeFonts, fontOf, readNum, numCss, symChar } from './wstyle.js';
let _eqs = [], _dx = { charts: {}, body: null, theme: null };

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
  const thRel = Object.keys(rels).map(k => rels[k]).find(r => /\/theme$/.test(r.type)), thXml = thRel && await txt('word/' + thRel.target.replace(/^\/word\//, '')), tf0 = themeFonts(thXml);
  const styleMap = {}; let defaults = { font: 'Calibri', size: 11 };
  if (stylesText) {
    const sx = parseXml(stylesText);
    const dd = kid(sx.documentElement, 'docDefaults');
    const dr = kid(dd, 'rPrDefault');
    if (dr) {
      const rpr = kid(dr, 'rPr');
      const rf = kid(rpr, 'rFonts'), fn = fontOf(rf, tf0); if (fn) defaults.font = fn;
      const sz = kid(rpr, 'sz'); if (sz && at(sz, 'val')) defaults.size = +at(sz, 'val') / 2;
      const col = kid(rpr, 'color'); if (col && at(col, 'val') && at(col, 'val') !== 'auto') defaults.color = '#' + at(col, 'val');
    }
    const dp = kid(dd, 'pPrDefault');
    if (dp) {
      const dpPr = kid(dp, 'pPr');
      const dspc = kid(dpPr, 'spacing');
      if (dspc) {
        if (at(dspc, 'after') != null) defaults.spaceAfter = Math.round((+at(dspc, 'after') / 20) * 10) / 10;
        if (at(dspc, 'line') != null) defaults.lineHeight = Math.round((+at(dspc, 'line') / 240) * 100) / 100;
      }
    }
    all(sx, 'style').forEach(st => { styleMap[at(st, 'styleId')] = { name: (kid(st, 'name') && at(kid(st, 'name'), 'val')) || at(st, 'styleId'), type: at(st, 'type') }; });
  }
  const settingsText = await txt('word/settings.xml');
  let differentOddEven = false;
  let hyphenation = 'none';
  if (settingsText) {
    const stx = parseXml(settingsText);
    const eoh = kid(stx.documentElement, 'evenAndOddHeaders');
    if (eoh && at(eoh, 'val') !== '0' && at(eoh, 'val') !== 'false') differentOddEven = true;
    const ah = kid(stx.documentElement, 'autoHyphenation');
    if (ah && at(ah, 'val') !== '0' && at(ah, 'val') !== 'false') hyphenation = 'auto';
  }
  const metaText = await txt('customXml/yomiDocMeta.xml');
  let fieldMap = null;
  if (metaText) {
    const mx = parseXml(metaText);
    const rootM = mx.documentElement;
    if (rootM) {
      const hy = at(rootM, 'hyphenation');
      if (hy === 'manual' && hyphenation === 'none') hyphenation = 'manual';
      const fmNode = kid(rootM, 'fieldMap');
      if (fmNode && fmNode.textContent) {
        try { fieldMap = JSON.parse(fmNode.textContent); } catch (e) {}
      }
    }
  }
  const sourcesText = await txt('customXml/yomiSources.xml');
  const sources = [];
  let citationStyle = 'APA';
  if (sourcesText) {
    const srx = parseXml(sourcesText);
    const srRoot = srx.documentElement;
    if (srRoot) {
      const stAttr = at(srRoot, 'style');
      if (stAttr) citationStyle = stAttr;
      kids(srRoot, 'source').forEach(s => {
        sources.push({
          id: at(s, 'id') || '',
          type: at(s, 'type') || 'book',
          author: at(s, 'author') || '',
          title: at(s, 'title') || '',
          year: at(s, 'year') || '',
          publisher: at(s, 'publisher') || '',
          journal: at(s, 'journal') || '',
          city: at(s, 'city') || '',
          url: at(s, 'url') || ''
        });
      });
    }
  }
  const fnXmlText = await txt('word/footnotes.xml');
  const enXmlText = await txt('word/endnotes.xml');
  const noteTextMap = { footnote: {}, endnote: {} };
  if (fnXmlText) {
    all(parseXml(fnXmlText), 'footnote').forEach(fn => {
      const fid = at(fn, 'id');
      if (fid != null && +fid > 0) noteTextMap.footnote[fid] = all(fn, 't').map(x => x.textContent).join('');
    });
  }
  if (enXmlText) {
    all(parseXml(enXmlText), 'endnote').forEach(en => {
      const eid = at(en, 'id');
      if (eid != null && +eid > 0) noteTextMap.endnote[eid] = all(en, 't').map(x => x.textContent).join('');
    });
  }
  const docText = await txt('word/document.xml'); if (!docText) throw new Error('Không tìm thấy nội dung document.xml');
  const doc = dropFallback(parseXml(docText)); number(doc.documentElement);
  const numbering = await txt('word/numbering.xml');
  const commentsText = await txt('word/comments.xml');
  const comments = [];
  if (commentsText) all(parseXml(commentsText), 'comment').forEach(c => comments.push({ id: at(c, 'id'), author: at(c, 'author') || '', time: (at(c, 'date') || '').slice(0, 16).replace('T', ' '), text: all(c, 't').map(x => x.textContent).join(''), anchor: '' }));
  // images: preload (memory-safe Blob URL to handle massive documents like 277MB docx without base64 string expansion)
  const imgCache = {}; let imgBytes = 0;
  const canBlob = typeof URL !== 'undefined' && typeof URL.createObjectURL === 'function' && typeof Blob === 'function';
  for (const id in rels) {
    if (/image/.test(rels[id].type) && !rels[id].ext) {
      const p = 'word/' + rels[id].target.replace(/^\.\.\//, '').replace(/^\//, '');
      const f = zip.file(p) || zip.file(rels[id].target.replace(/^\//, ''));
      if (f) {
        const ext = extOf(p);
        const mime = ext === 'png' ? 'image/png' : ext === 'gif' ? 'image/gif' : ext === 'svg' ? 'image/svg+xml' : ext === 'emf' || ext === 'wmf' ? 'image/png' : 'image/jpeg';
        const b = await f.async('uint8array');
        // v0.2.1: ảnh thường giữ dạng data: để tự lưu/lịch sử phiên bản không mất ảnh; chỉ tài liệu rất nặng mới dùng blob: (nhớ Blob để ghi lại khi lưu)
        imgBytes += b.length; if (canBlob && imgBytes > 24e6) { const bl = new Blob([b], { type: mime }), u = URL.createObjectURL(bl); blobs[u] = bl; imgCache[id] = u; } else imgCache[id] = bytesToDataUrl(b, mime);
      }
    }
  }
  _eqs = []; _dx = { charts: {}, theme: null, body: (sc, cs) => joinLi(blocksHtml(sc, styleMap, rels, imgCache, numbering, cs || null)), tf: tf0, used: {}, cssId: {} };
  _dx.num = {};
  { const st = await txt('word/styles.xml'), by = {}; if (st) all(parseXml(st), 'style').forEach(e => { if (at(e, 'type') === 'table') { by[at(e, 'styleId')] = e; if (at(e, 'default') === '1') by[''] = e; } }); _dx.tblB = id => { for (let e = by[id || ''], n = 0; e && n < 6; n++) { const b = kid(kid(e, 'tblPr'), 'tblBorders'); if (b) return b; const p = kid(e, 'basedOn'); e = p && by[at(p, 'val')]; } return null; }; }
  for (const id in rels) if (/\/chart$/.test(rels[id].type) && !rels[id].ext) { try { const cx = await txt('word/' + rels[id].target.replace(/^\/word\//, '').replace(/^\.\.\//, '')); const o = cx && readChartXml(cx); if (o) _dx.charts[id] = o; } catch (e) { } }
  { const trl = Object.keys(rels).map(k => rels[k]).find(r => /\/theme$/.test(r.type)); const tt = trl && await txt('word/' + trl.target.replace(/^\/word\//, '')); if (tt) { const cs = all(parseXml(tt), 'clrScheme')[0]; if (cs) { const th = _dx.theme = {}; for (let c = cs.firstChild; c; c = c.nextSibling) if (c.nodeType === 1) { const v = kid(c, 'srgbClr') ? at(kid(c, 'srgbClr'), 'val') : kid(c, 'sysClr') ? at(kid(c, 'sysClr'), 'lastClr') : null; if (v) th[c.localName] = '#' + v; } th.bg1 = th.lt1; th.tx1 = th.dk1; th.bg2 = th.lt2; th.tx2 = th.dk2; } } }
  let docCss = ''; { const st = await txt('word/styles.xml'); if (st) { const sx = parseXml(st); if (all(sx, 'style').length > 0 && !all(sx, 'parsererror').length) { const B = buildCss(sx, tf0, _dx.theme); docCss = B.css; _dx.cssId = B.byId; defaults.font = B.def.font || defaults.font; defaults.size = B.def.size || defaults.size; } } }
  _dx.num = readNum(numbering, tf0, _dx.theme);
  const body = kid(doc.documentElement, 'body');
  let html = ''; let sectPr = null; const out = [];
  const sections = [];
  const commentState = { open: {}, comments };
  for (let node = body.firstChild; node; node = node.nextSibling) {
    if (node.nodeType !== 1) continue;
    if (node.localName !== 'sectPr') {
      for (const it of blocksHtml(node, styleMap, rels, imgCache, numbering, commentState, true)) {
        out.push(it.h);
        if (it.sect) { sections.push(await parseSect(it.sect, rels, txt, sections.length > 0)); const ty = kid(it.sect, 'type'); out.push('<div class="wd-sectionbreak" contenteditable="false"' + wa(it.p, 'ws') + (ty && at(ty, 'val') === 'continuous' ? ' data-cont="1"' : '') + '></div>'); }
      }
    }
    else if (node.localName === 'sectPr') {
      sectPr = await parseSect(node, rels, txt, sections.length > 0);
      sections.push(sectPr);
    }
  }
  html = joinLi(out);
  if (!sections.length) {
    sections.push({ linkToPrev: false, differentFirst: false, headerDist: 1.25, footerDist: 1.25, header: { default: '', first: '', even: '' }, footer: { default: '', first: '', even: '' } });
  }
  const lastSec = sections[sections.length - 1];
  if (sectPr) sectPr.cols = sections.every(x => x.cols === lastSec.cols) ? lastSec.cols : 0;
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
    for (const q of _eqs) { let inner = esc(q.latex); if (render) { try { inner = await render(q.latex); } catch (e) { } } out.push('<span class="wd-eq' + (q.block ? ' wd-eq-block' : '') + '"' + q.wi + ' contenteditable="false" data-latex="' + esc(q.latex) + '"' + (q.block ? ' style="display:block;text-align:center;margin:.3em 0"' : '') + '>' + inner + '</span>'); }
    html = html.replace(/<!--oos-eq-(\d+)-->/g, (m, i) => out[+i] || '');
  }
  // v0.0.6: Word VBA (.docm/.dotm) — read the module sources of word/vbaProject.bin
  let vba = null;
  const vrel = Object.keys(rels).map(k => rels[k]).find(r => /vbaProject$/.test(r.type));
  const vf = zip.file(vrel ? 'word/' + vrel.target.replace(/^\//, '').replace(/^word\//, '') : 'word/vbaProject.bin') || zip.file('word/vbaProject.bin');
  if (vf) { try { const { readVbaProject } = await import('../excel/vba/ovba.js'); const { vbaToJsa } = await import('../excel/vba/jsa.js'); const pj = readVbaProject(await vf.async('uint8array')); pj.modules.forEach(m => { const js = vbaToJsa(m.code); if (js != null) { m.type = 'jsa'; m.code = js; } }); { const sf = zip.file('oos/vba-source.json'); if (sf) { const { applySidecar } = await import('../excel/vba/ovba.js'); pj.modules = applySidecar(pj.modules, await sf.async('string')); } } pj.modules.forEach(m => { delete m.rawCode; }); vba = { modules: pj.modules, shortcuts: {}, codepage: pj.codepage }; } catch (e) { console.warn('VBA', e); vba = { modules: [], shortcuts: {}, error: String(e.message || e) }; } }
  Object.keys(noteTextMap.footnote).forEach(fid => {
    html += '<div class="wd-footnote" data-note-id="' + esc(fid) + '">' + esc(noteTextMap.footnote[fid]) + '</div>';
  });
  Object.keys(noteTextMap.endnote).forEach(eid => {
    html += '<div class="wd-endnote" data-note-id="' + esc(eid) + '">' + esc(noteTextMap.endnote[eid]) + '</div>';
  });
  if (docCss) docCss += '\n' + numCss(_dx.num, _dx.used);
  return { docCss, numDef: _dx.num, html: html || '<p><br></p>', defaults, sectPr, hf, comments, vba, hyphenation, sources, citationStyle, fieldMap };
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
  if (sz) { const w = +at(sz, 'w'), h = +at(sz, 'h'); out.orientation = at(sz, 'orient') === 'landscape' || w > h ? 'landscape' : 'portrait'; if (w && h) out.size = sizeName(w, h); }
  if (mar) {
    const tw = k => +at(mar, k) || 0;
    out.margins = [tw('top'), tw('right'), tw('bottom'), tw('left')].map(x => Math.round(x / 15 * 100) / 100);
    if (at(mar, 'header') != null) out.headerDist = Math.round((+at(mar, 'header') / CM_TW) * 100) / 100;
    if (at(mar, 'footer') != null) out.footerDist = Math.round((+at(mar, 'footer') / CM_TW) * 100) / 100;
  }
  const tp = kid(sp, 'titlePg');
  if (tp && at(tp, 'val') !== '0' && at(tp, 'val') !== 'false') out.differentFirst = true;
  const co = kid(sp, 'cols'); if (co && +at(co, 'num') > 1) out.cols = +at(co, 'num');
  const ln = kid(sp, 'lnNumType');
  if (ln) {
    const rs = at(ln, 'restart') || 'continuous';
    out.lineNumbers = rs === 'newPage' ? 'restartPage' : (rs === 'newSection' ? 'restartSection' : 'continuous');
  } else {
    out.lineNumbers = 'none';
  }
  const fnPr = kid(sp, 'footnotePr');
  const enPr = kid(sp, 'endnotePr');
  if (fnPr || enPr) {
    out.noteOptions = {
      footnote: {
        numFmt: (fnPr && kid(fnPr, 'numFmt') && at(kid(fnPr, 'numFmt'), 'val')) || 'decimal',
        start: (fnPr && kid(fnPr, 'numStart') && parseInt(at(kid(fnPr, 'numStart'), 'val'), 10)) || 1,
        restart: (fnPr && kid(fnPr, 'numRestart') && at(kid(fnPr, 'numRestart'), 'val')) || 'continuous'
      },
      endnote: {
        numFmt: (enPr && kid(enPr, 'numFmt') && at(kid(enPr, 'numFmt'), 'val')) || 'lowerRoman',
        start: (enPr && kid(enPr, 'numStart') && parseInt(at(kid(enPr, 'numStart'), 'val'), 10)) || 1,
        restart: (enPr && kid(enPr, 'numRestart') && at(kid(enPr, 'numRestart'), 'val')) || 'continuous'
      }
    };
  }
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
  let tag = 'p', cls = '', dataStyle = '', dataTocLvl = '';
  const hm = /^heading\s*([1-6])$/i.exec(styleName) || /^Heading([1-6])$/.exec(styleId || ''); if (hm) tag = 'h' + hm[1];
  else if (/^Title$/i.test(styleName)) { cls = 'wd-title'; dataStyle = 'Title'; }
  else if (/^Subtitle$/i.test(styleName)) { cls = 'wd-subtitle'; dataStyle = 'Subtitle'; }
  else if (/^Quote$/i.test(styleName)) tag = 'blockquote';
  else if (styleId && styleName && !/^normal$/i.test(styleName)) dataStyle = styleName;
  const sInfo = (styleId && _dx.cssId[styleId]) || {}; if (tag === 'p' && sInfo.lv != null && sInfo.lv <= 2) dataTocLvl = String(sInfo.lv + 1);
  const numPr = ppr && kid(ppr, 'numPr'); let num = ''; { const ni = numPr && kid(numPr, 'numId'), nid = ni ? at(ni, 'val') : sInfo.num && sInfo.num.id, lv = numPr && kid(numPr, 'ilvl') ? at(kid(numPr, 'ilvl'), 'val') : (sInfo.num && sInfo.num.lv) || '0'; if (nid && nid !== '0' && _dx.num[nid]) { num = nid + '/' + lv; if (_dx.used[num] !== 2) _dx.used[num] = !sInfo.ind && tag !== 'p' ? 2 : 1; } }
  let style = '';
  if (ppr) {
    const oLvl = kid(ppr, 'outlineLvl');
    if (oLvl && at(oLvl, 'val') != null) {
      const ov = parseInt(at(oLvl, 'val'), 10);
      if (isFinite(ov) && ov >= 0 && ov <= 2) dataTocLvl = String(ov + 1);
    }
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
  const walk = src => { for (let n = src.firstChild; n; n = n.nextSibling) {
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
    } else if (/^(smartTag|customXml|dir|bdo)$/.test(n.localName)) { walk(n);
    } else if (n.localName === 'ins' || n.localName === 'moveTo') {
      const auth = at(n, 'author') || '';
      let insInner = '';
      { const keep = inner; inner = ''; walk(n); insInner = inner; inner = keep; }
      if (insInner) inner += '<ins class="wd-ins" data-author="' + esc(auth) + '">' + insInner + '</ins>';
    } else if (n.localName === 'del' || n.localName === 'moveFrom') {
      const auth = at(n, 'author') || '';
      let delInner = '';
      kids(n, 'r').forEach(r => {
        const dt = kids(r, 'delText').map(x => esc(x.textContent)).join('');
        delInner += dt || renderRun(r, rels, imgCache);
      });
      if (delInner) inner += '<del class="wd-del" data-author="' + esc(auth) + '">' + delInner + '</del>';
    } else if (n.localName === 'oMath' || n.localName === 'oMathPara') {
      const lx = ommlToLatex(n);
      if (lx) { inner += '<!--oos-eq-' + _eqs.length + '-->'; _eqs.push({ latex: lx, block: n.localName === 'oMathPara', wi: wa(n, 'wi') }); }
    } else if (n.localName === 'fldSimple') {
      const instr = (at(n, 'instr') || '').trim();
      const fText = all(n, 't').map(x => x.textContent).join('');
      const citM = /^CITATION\s+(\S+)/i.exec(instr);
      const mfM = /^MERGEFIELD\s+(.+)$/i.exec(instr);
      const ifM = /^IF\s+(.+)$/i.exec(instr);
      if (citM) {
        inner += '<span class="wd-citation" contenteditable="false" data-src-id="' + esc(citM[1]) + '">' + esc(fText) + '</span>';
      } else if (mfM) {
        const mfName = mfM[1].replace(/^"|"$/g, '').trim();
        inner += '<span class="wd-mergefield" data-mf="' + esc(mfName) + '">' + esc(fText || ('«' + mfName + '»')) + '</span>';
      } else if (ifM) {
        try {
          const rule = JSON.parse(ifM[1]);
          inner += '<span class="wd-mergerule" contenteditable="false" data-rule-field="' + esc(rule.field || '') + '" data-rule-op="' + esc(rule.op || 'eq') + '" data-rule-val="' + esc(rule.value || '') + '" data-rule-then="' + esc(rule.thenText || '') + '" data-rule-else="' + esc(rule.elseText || '') + '">' + esc(fText) + '</span>';
        } catch (e) { inner += esc(fText); }
      } else {
        inner += esc(fText);
      }
    } else if (n.localName === 'sdt') {
      const sdtPr = kid(n, 'sdtPr');
      const tagEl = sdtPr && kid(sdtPr, 'tag');
      const tagVal = tagEl ? (at(tagEl, 'val') || '') : '';
      if (tagVal.indexOf('yomi-mergerule:') === 0) {
        const payload = tagVal.slice('yomi-mergerule:'.length);
        let rule = {};
        try { rule = JSON.parse(payload); } catch (e) {}
        const fText = all(kid(n, 'sdtContent'), 't').map(x => x.textContent).join('');
        inner += '<span class="wd-mergerule" contenteditable="false" data-rule-field="' + esc(rule.field || '') + '" data-rule-op="' + esc(rule.op || 'eq') + '" data-rule-val="' + esc(rule.value || '') + '" data-rule-then="' + esc(rule.thenText || '') + '" data-rule-else="' + esc(rule.elseText || '') + '">' + esc(fText) + '</span>';
      } else {
        const sc = kid(n, 'sdtContent');
        if (sc) walk(sc);
      }
    } else if (n.localName === 'hyperlink') {
      const rid = at(n, 'id'); const url = rid && rels[rid] ? rels[rid].target : (at(n, 'anchor') ? '#' + at(n, 'anchor') : '#');
      { const keep = inner; inner = ''; walk(n); const t = inner; inner = keep + '<a href="' + esc(url) + '">' + t + '</a>'; }
    }
  }
  }; walk(p);
  if (!inner || /<br>(<\/\w+>)*$/.test(inner)) inner += '<br>';   // <br> cuối đoạn chỉ là chỗ giữ dòng
  const li = !!num && tag === 'p';
  if (li) { tag = 'li'; if (cls) cls = ''; } else if (/class="wd-textbox/.test(inner)) { tag = 'div'; cls = (cls ? cls + ' ' : '') + 'wd-para'; }   // <p> không chứa được khối bên trong
  const open = '<' + tag + wa(p) + (cls ? ' class="' + cls + '"' : '') + (dataStyle ? ' data-style="' + esc(dataStyle) + '"' : '') + (styleId && !/^h\d$/.test(tag) ? ' data-ps="' + esc(styleId) + '"' : '') + (num ? ' data-num="' + num + '"' : '') + (dataTocLvl ? ' data-toc-level="' + dataTocLvl + '"' : '') + (style ? ' style="' + style + '"' : '') + '>', end = '</' + tag + '>';
  if (inner.indexOf(PB) < 0) return open + inner + end;
  // ngắt trang: khối riêng, không để lại đoạn rỗng hai bên
  return inner.split(PB).map(x => /^(?:<\/?(?:b|i|u|s|sup|sub|span)\b[^>]*>)*$/.test(x) ? '' : open + x + end).join('<div class="wd-pagebreak"' + wa(p) + '></div>');
}
const PB = '\u0001';
// các khối trong thân bài, ô bảng, hộp văn bản, khối nội dung (sdt)
function blocksHtml(e, styleMap, rels, imgCache, numbering, cs, self) {
  const o = []; const one = c => {
    if (c.nodeType !== 1) return; const L = c.localName;
    if (L === 'p') { const sp = kid(kid(c, 'pPr'), 'sectPr'); o.push({ h: renderP(c, styleMap, rels, imgCache, numbering, cs), p: c, sect: sp }); }
    else if (L === 'tbl') o.push({ h: renderTbl(c, styleMap, rels, imgCache, cs) });
    else if (L === 'sdt') { const tag = at(kid(kid(c, 'sdtPr'), 'tag'), 'val') || ''; if (/^yomi-(bib|addrblock)/.test(tag)) o.push({ h: renderSdt(c, styleMap, rels, imgCache, numbering, cs) }); else [].forEach.call((kid(c, 'sdtContent') || c).childNodes, one); }
    else if (/^(customXml|ins|moveTo|smartTag)$/.test(L)) [].forEach.call(c.childNodes, one);
    else if (L === 'oMathPara' || L === 'oMath') { const lx = ommlToLatex(c); if (lx) { o.push({ h: '<p><!--oos-eq-' + _eqs.length + '--></p>' }); _eqs.push({ latex: lx, block: true, wi: wa(c, 'wi') }); } }
  }; if (self) one(e); else [].forEach.call(e.childNodes, one); return o;
}
function joinLi(list) { let o = '', cur = ''; list.forEach(x => { const h = x.h != null ? x.h : x, m = /^<li\b[^>]*? data-num="(\d+)\/(\d+)"/.exec(h); let k = ''; if (m) { const n = _dx.num[m[1]], l = n && n.L[+m[2]]; k = l && l.f === 'bullet' ? 'ul' : 'ol'; } if (k !== cur) { if (cur) o += '</' + cur + '>'; if (k) o += '<' + k + ' class="wd-wl">'; cur = k; } o += h; }); return cur ? o + '</' + cur + '>' : o; }
function renderSdt(sdt, styleMap, rels, imgCache, numbering, commentState) {
  const sdtPr = kid(sdt, 'sdtPr');
  const tagEl = sdtPr && kid(sdtPr, 'tag');
  const tagVal = tagEl ? (at(tagEl, 'val') || '') : '';
  const sc = kid(sdt, 'sdtContent');
  if (!sc) return '';
  if (tagVal.indexOf('yomi-bib') === 0) {
    const stMatch = /^yomi-bib:?(.*)$/.exec(tagVal);
    const st = (stMatch && stMatch[1]) || 'APA';
    let inner = '';
    const ps = kids(sc, 'p');
    ps.forEach((p, idx) => {
      const txt = all(p, 't').map(x => x.textContent).join('');
      if (idx === 0) inner += '<div class="wd-bib-title">' + esc(txt) + '</div>';
      else inner += '<div class="wd-bib-item">' + esc(txt) + '</div>';
    });
    return '<div class="wd-bib" contenteditable="false" data-style="' + esc(st) + '">' + inner + '</div>';
  }
  if (tagVal.indexOf('yomi-addrblock') === 0) {
    const ps = kids(sc, 'p');
    const lines = ps.map(p => renderP(p, styleMap, rels, imgCache, numbering, commentState).replace(/^<p[^>]*>|<\/p>$/g, ''));
    return '<div class="wd-addrblock" contenteditable="false">' + lines.join('<br>') + '</div>';
  }
  let out = '';
  for (let c = sc.firstChild; c; c = c.nextSibling) {
    if (c.nodeType === 1 && c.localName === 'p') out += renderP(c, styleMap, rels, imgCache, numbering, commentState);
    else if (c.nodeType === 1 && c.localName === 'tbl') out += renderTbl(c, styleMap, rels, imgCache, commentState);
  }
  return out;
}
// v0.2.1: ảnh, biểu đồ, hình/hộp văn bản (wps) và hộp văn bản VML cũ
function objRun(n, imgCache) { const h = drawingRun(n, imgCache); if (!h) return ''; const t = document.createElement('div'); t.innerHTML = h.replace(/(<img\b[^>]*?) src=/g, '$1 data-x='); return t.childNodes.length === 1 && t.firstChild.nodeType === 1 ? h.replace(/^<(\w+)/, '<$1' + wa(n, 'wi')) : '<span class="wd-obj"' + wa(n, 'wi') + '>' + h + '</span>'; }
function drawingRun(n, imgCache) {
  const ik = inkObj(n); if (ik) return ik;
  const ex = all(n, 'extent')[0], ch = all(n, 'chart')[0]; if (ch) { const o = _dx.charts[at(ch, 'id')]; if (o) return chartHtml(Object.assign({}, o, ex ? { w: Math.round(+at(ex, 'cx') / EMU), h: Math.round(+at(ex, 'cy') / EMU) } : {})); }
  let out = ''; if (all(n, 'wsp').length) out = drawingHtml(n, _dx.theme, _dx.body); else if (n.localName === 'pict') { const tb = all(n, 'txbxContent')[0]; if (tb) return '<div class="wd-textbox" style="display:inline-block;min-width:200px;border:1px solid #bbb;padding:4px 8px">' + _dx.body(tb) + '</div>'; }
  all(n, 'blip').concat(all(n, 'imagedata')).forEach(blip => { for (let p = blip.parentNode; p && p !== n; p = p.parentNode) if (p.localName === 'txbxContent') return; const rid = at(blip, 'embed') || at(blip, 'id'); if (!rid || !imgCache[rid]) return; let w = ex ? +at(ex, 'cx') / EMU : 200; const pe = blip.parentNode && blip.parentNode.parentNode, x = pe && pe.localName === 'pic' && all(n, 'pic').length > 1 ? all(pe, 'ext').filter(e => at(e, 'cx'))[0] : null; if (x && ex && all(n, 'chExt')[0]) w *= +at(x, 'cx') / (+at(all(n, 'chExt')[0], 'cx') || 1); const dp = all(n, 'docPr')[0]; out += '<img src="' + imgCache[rid] + '" style="width:' + Math.round(w) + 'px;max-width:100%" alt="' + esc((dp && at(dp, 'descr')) || '') + '">'; });
  return out;
}
function wrapRun(rpr) {
  let pre = '', post = '';
  if (rpr) {
    const off = k => /^(0|false)$/.test(at(kid(rpr, k), 'val') || ''), nob = kid(rpr, 'b') && off('b'), noi = kid(rpr, 'i') && off('i'); if (kid(rpr, 'b') && !nob) { pre = '<b>' + pre; post += '</b>'; }
    if (kid(rpr, 'i') && !noi) { pre = '<i>' + pre; post += '</i>'; }
    if (kid(rpr, 'u') && at(kid(rpr, 'u'), 'val') !== 'none') { pre = '<u>' + pre; post += '</u>'; }
    if (kid(rpr, 'strike') && !/^(0|false)$/.test(at(kid(rpr, 'strike'), 'val') || '')) { pre = '<s>' + pre; post += '</s>'; }
    if (kid(rpr, 'vertAlign')) { const v = at(kid(rpr, 'vertAlign'), 'val'); if (v === 'superscript') { pre = '<sup>' + pre; post += '</sup>'; } else if (v === 'subscript') { pre = '<sub>' + pre; post += '</sub>'; } }
    const inl = []; if (nob) inl.push('font-weight:normal'); if (noi) inl.push('font-style:normal');
    const rf = kid(rpr, 'rFonts'); fo = fontOf(rf, _dx.tf); if (fo) inl.push('font-family:\'' + esc(fo.replace(/['\\]/g, '')) + '\'');
    const sz = kid(rpr, 'sz'); if (sz) inl.push('font-size:' + (+at(sz, 'val') / 2) + 'pt');
    const col = kid(rpr, 'color'); if (col && at(col, 'val') && at(col, 'val') !== 'auto') inl.push('color:#' + at(col, 'val'));
    const hl = kid(rpr, 'highlight'); if (hl) inl.push('background:' + hlColor(at(hl, 'val')));
    const sh = kid(rpr, 'shd'); if (sh && at(sh, 'fill') && at(sh, 'fill') !== 'auto') inl.push('background:#' + at(sh, 'fill'));
    let fx = '';
    if (kid(rpr, 'textOutline')) fx = 'outline';
    else if (kid(rpr, 'shadow')) fx = 'shadow';
    else if (kid(rpr, 'glow')) fx = 'glow';
    else if (kid(rpr, 'reflection')) fx = 'reflection';
    if (fx) { pre = '<span class="wd-fx-' + fx + '" data-text-effect="' + fx + '">' + pre; post += '</span>'; }
    const rs = kid(rpr, 'rStyle'), rsv = rs && at(rs, 'val'); if (inl.length || rsv) { pre = '<span' + (rsv ? ' data-rs="' + esc(rsv) + '"' : '') + (inl.length ? ' style="' + inl.join(';') + '"' : '') + '>' + pre; post += '</span>'; }
  }
  return [pre, post];
}
function renderRun(r, rels, imgCache) {
  const [pre, post] = wrapRun(kid(r, 'rPr'));
  let content = '';
  for (let n = r.firstChild; n; n = n.nextSibling) {
    if (n.nodeType !== 1) continue;
    if (n.localName === 't') content += esc(n.textContent);
    else if (n.localName === 'footnoteReference') { const fid = at(n, 'id') || '1'; content += '<sup class="wd-fnref" data-note-id="' + esc(fid) + '">[' + esc(fid) + ']</sup>'; }
    else if (n.localName === 'endnoteReference') { const eid = at(n, 'id') || '1'; content += '<sup class="wd-enref" data-note-id="' + esc(eid) + '">[' + esc(eid) + ']</sup>'; }
    else if (n.localName === 'br' || n.localName === 'cr') content += at(n, 'type') === 'page' ? post + PB + pre : '<br>';
    else if (n.localName === 'tab') content += '&#9;'; else if (n.localName === 'noBreakHyphen') content += '\u2011'; else if (n.localName === 'softHyphen') content += '\u00ad';
    else if (n.localName === 'sym') { const cc = parseInt(at(n, 'char'), 16); if (cc) content += '<span class="wd-sym" contenteditable="false"' + wa(n, 'wi') + '>' + esc(symChar(String.fromCharCode(cc < 0x100 ? cc + 0xf000 : cc))) + '</span>'; }
    else if (n.localName === 'AlternateContent') { const ch = kid(n, 'Choice') || kid(n, 'Fallback'); for (let c = ch && ch.firstChild; c; c = c.nextSibling) if (c.localName === 'drawing' || c.localName === 'pict') content += objRun(c, imgCache); }
    else if (n.localName === 'drawing' || n.localName === 'pict' || n.localName === 'object') content += objRun(n, imgCache);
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
  // v0.2.1: viền thật (kể cả bảng không viền), bề rộng cột, canh bảng, nhiều đoạn/bảng lồng trong ô
  const cols = kids(kid(tbl, 'tblGrid'), 'gridCol').map(g => Math.round((+at(g, 'w') || 0) / TW)), sumW = cols.reduce((a, b) => a + b, 0);
  if (tblW && at(tblW, 'type') === 'pct' && parseFloat(at(tblW, 'w')) >= (/%/.test(at(tblW, 'w')) ? 98 : 4900)) tblCss += 'width:100%;'; else if (sumW > 40) tblCss += 'width:' + sumW + 'px;max-width:100%;';
  { const j = tblPr && kid(tblPr, 'jc') && at(kid(tblPr, 'jc'), 'val'); if (j === 'center') tblCss += 'margin-left:auto;margin-right:auto;'; else if (j === 'right' || j === 'end') tblCss += 'margin-left:auto;'; }
  const SD = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'], rdB = (e, base) => { const o = Object.assign({}, base); if (e) SD.forEach(k => { const b = kid(e, k) || (k === 'left' && kid(e, 'start')) || (k === 'right' && kid(e, 'end')); if (b) o[k] = /^(nil|none)$/.test(at(b, 'val') || '') ? '' : Math.max(1, Math.round((+at(b, 'sz') || 4) / 6)) + 'px ' + ({ double: 'double', dashed: 'dashed', dashSmallGap: 'dashed', dotted: 'dotted' }[at(b, 'val')] || 'solid') + ' ' + (at(b, 'color') && at(b, 'color') !== 'auto' ? '#' + at(b, 'color') : '#000'); }); return o; };
  const tb = rdB(tblPr && kid(tblPr, 'tblBorders'), rdB(_dx.tblB && _dx.tblB(tblStyle), {})), look = tblPr && kid(tblPr, 'tblLook'), firstRow = look ? (at(look, 'firstRow') != null ? at(look, 'firstRow') === '1' : !!(parseInt(at(look, 'val'), 16) & 0x20)) : true;
  const colored = styleCls && styleCls !== 'wd-tbl-grid', DEF = '1px solid #000', nRows = kids(tbl, 'tr').length;
  if (tblLayout && at(tblLayout, 'type') === 'fixed') tblCss += 'table-layout:fixed;';

  const trList = kids(tbl, 'tr');
  const vMergeActive = {}; // col -> cell object
  const parsedRows = [];

  trList.forEach((tr, ri) => {
    const trPr = kid(tr, 'trPr');
    const thNode = trPr && kid(trPr, 'tblHeader');
    const isTblHeader = !!(thNode && at(thNode, 'val') !== '0' && at(thNode, 'val') !== 'false');
    const rowCells = []; const trw = wa(tr);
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

      const tcB = tcpr && kid(tcpr, 'tcBorders'); if (!colored || tcB) {
        const lastC = !tc.nextSibling || !kids(tr, 'tc').some((x, i, a) => x === tc && i < a.length - 1), eb = { top: ri === 0 ? tb.top : tb.insideH, bottom: ri === nRows - 1 ? tb.bottom : tb.insideH, left: col === 0 ? tb.left : tb.insideV, right: lastC ? tb.right : tb.insideV }, e = rdB(tcB, colored ? { top: DEF, bottom: DEF, left: DEF, right: DEF } : eb), q = ['top', 'right', 'bottom', 'left'].map(k => e[k] || 'none');
        if (q.every(x => x === q[0])) { if (q[0] !== DEF) cstyle += 'border:' + q[0] + ';'; } else ['top', 'right', 'bottom', 'left'].forEach((k, i) => { cstyle += 'border-' + k + ':' + q[i] + ';'; });
      }
      let inner = _dx.body(tc, commentState); { const m = /^<p(?: data-w="\d+")?(?: style="(?:text-align:(\w+);)?")?>((?:(?!<\/?(?:p|div|table)[ >])[\s\S])*)<\/p>$/.exec(inner); if (m) { inner = m[2]; if (m[1]) cstyle += 'text-align:' + m[1] + ';'; } } inner = inner || '<br>';

      const cellObj = {
        w: wa(tc), tag: colored && ri === 0 && firstRow ? 'th' : 'td',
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

    const hEl = trPr && kid(trPr, 'trHeight'); parsedRows.push({ w: trw, isTblHeader, cells: rowCells, h: hEl && +at(hEl, 'val') ? Math.round(+at(hEl, 'val') / TW) : 0 });
  });

  let html = '<table' + wa(tbl) + ' class="wd-table' + (styleCls ? ' ' + styleCls : '') + '"' + (tblStyle ? ' data-tbl-style="' + esc(tblStyle) + '"' : '') + (tblCss ? ' style="' + tblCss + '"' : '') + '>' + (cols.length && sumW > 40 ? '<colgroup>' + cols.map(w => '<col style="width:' + (Math.round(w / sumW * 10000) / 100) + '%">').join('') + '</colgroup>' : '') + '<tbody>';
  parsedRows.forEach(row => {
    html += '<tr' + row.w + (row.isTblHeader ? ' data-tbl-header="1" class="wd-tbl-header"' : '') + (row.h ? ' style="height:' + row.h + 'px"' : '') + '>';
    row.cells.forEach(c => {
      html += '<' + c.tag + c.w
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

function pageTw(doc) { let [w, h] = twOf(doc.pageSize); if (doc.orientation === 'landscape') { const t = w; w = h; h = t; } const hf = doc.hf || {}; return { w, h, m: (doc.marg || [96, 96, 96, 96]).map(x => Math.round(x * 15)), hd: Math.max(0, Math.round((hf.headerDist != null ? hf.headerDist : 1.25) * CM_TW)), fd: Math.max(0, Math.round((hf.footerDist != null ? hf.footerDist : 1.25) * CM_TW)) }; }
export async function writeDocx(doc, opts) {
  const macro = !!(opts && opts.macro);
  // v0.2.1: tài liệu mở từ .docx → ghi vào chính gói gốc; chỉ khi không được mới dựng lại từ đầu
  if (doc._dpkg && !(opts && opts.full)) { try { return await writeInto(doc, macro, { blocks, runsFrom, runParts, stOfRun, pprParts, textXml, tcParts, cell: cellXml, buildHfXml, stylesXml, sourcesXml, metaXml, vba: vbaParts, pageTw: () => pageTw(doc) }); } catch (e) { console.error('Lưu vào gói gốc không được, ghi lại toàn bộ:', e); } }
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
  let [w, hh] = twOf(doc.pageSize); if (doc.orientation === 'landscape') { const t = w; w = hh; hh = t; }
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
    const lnMode = doc.lineNumbers || 'none';
    const lnXml = lnMode !== 'none'
      ? '<w:lnNumType w:countBy="1" w:restart="' + (lnMode === 'restartPage' ? 'newPage' : (lnMode === 'restartSection' ? 'newSection' : 'continuous')) + '"/>'
      : '';
    const no = doc.noteOptions;
    let notePrXml = '';
    if (no && no.footnote) {
      notePrXml += '<w:footnotePr><w:numFmt w:val="' + xmlEsc(no.footnote.numFmt || 'decimal') + '"/><w:numStart w:val="' + (parseInt(no.footnote.start, 10) || 1) + '"/><w:numRestart w:val="' + xmlEsc(no.footnote.restart || 'continuous') + '"/></w:footnotePr>';
    }
    if (no && no.endnote) {
      notePrXml += '<w:endnotePr><w:numFmt w:val="' + xmlEsc(no.endnote.numFmt || 'lowerRoman') + '"/><w:numStart w:val="' + (parseInt(no.endnote.start, 10) || 1) + '"/><w:numRestart w:val="' + xmlEsc(no.endnote.restart || 'continuous') + '"/></w:endnotePr>';
    }
    return '<w:sectPr>' + hRefsXml + fRefsXml + notePrXml
      + '<w:pgSz w:w="' + w + '" w:h="' + hh + '"' + (doc.orientation === 'landscape' ? ' w:orient="landscape"' : '') + '/>'
      + '<w:pgMar w:top="' + tw(mp[0]) + '" w:right="' + tw(mp[1]) + '" w:bottom="' + tw(mp[2]) + '" w:left="' + tw(mp[3]) + '" w:header="' + hDistTw + '" w:footer="' + fDistTw + '" w:gutter="0"/>'
      + lnXml + (+doc.body.style.columnCount > 1 ? '<w:cols w:num="' + (+doc.body.style.columnCount) + '" w:space="540"/>' : '')
      + (hf.differentFirst ? '<w:titlePg/>' : '')
      + '</w:sectPr>';
  };

  let curSecIdx = 0; const sty = styleBook(stylesXml(doc), doc, { runParts }), nums = numBook('');
  const ctx = {
    sty, nums, pre: '',
    rels, images, nextRel, doc, comments,
    commentMap: {},
    footnotes: [], charts: [], drawId: (() => { let n = 1000; return () => ++n; })(), imgs: await prepImages(doc.body), omml: doc.body.querySelector('.wd-eq') ? await ommlWriter() : null,
    endnotes: [],
    onSectionBreak: () => buildSectXml(curSecIdx++)
  };
  (doc.comments || []).forEach((c, i) => { ctx.commentMap[String(c.id)] = i; });

  ctx.ink = inkPlan(doc, ctx); const bodyXml = convertHtml(doc.body, ctx);
  const finalSect = buildSectXml(curSecIdx);
  const docXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body>' + bodyXml + finalSect + '</w:body></w:document>';
  zip.file('word/document.xml', docXml);
  const chartTypes = []; for (let i = 0; i < ctx.charts.length; i++) await addChartPart(zip, chartTypes, 'word', i + 1, ctx.charts[i]);
  images.forEach(im => zip.file('word/media/' + im.name, im.bytes));
  hfParts.forEach(p => zip.file('word/' + p.fname, p.xml));

  const extraRels = [];
  if (ctx.footnotes.length) {
    zip.file('word/footnotes.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' + ctx.footnotes.map(f => '<w:footnote w:id="' + xmlEsc(f.id) + '"><w:p><w:r><w:t xml:space="preserve">' + xmlEsc(f.text) + '</w:t></w:r></w:p></w:footnote>').join('') + '</w:footnotes>');
    extraRels.push('<Relationship Id="rIdFN" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>');
  }
  if (ctx.endnotes.length) {
    zip.file('word/endnotes.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>' + ctx.endnotes.map(f => '<w:endnote w:id="' + xmlEsc(f.id) + '"><w:p><w:r><w:t xml:space="preserve">' + xmlEsc(f.text) + '</w:t></w:r></w:p></w:endnote>').join('') + '</w:endnotes>');
    extraRels.push('<Relationship Id="rIdEN" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes" Target="endnotes.xml"/>');
  }
  const hasSources = (doc.sources && doc.sources.length) || doc.citationStyle;
  if (hasSources) {
    const srcXml = sourcesXml(doc);
    zip.file('customXml/yomiSources.xml', srcXml);
    extraRels.push('<Relationship Id="rIdYomiSrc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/yomiSources.xml"/>');
  }
  const hasMeta = doc.hyphenation === 'manual' || (doc._fieldMap && Object.keys(doc._fieldMap).length);
  if (hasMeta) {
    zip.file('customXml/yomiDocMeta.xml', metaXml(doc));
    extraRels.push('<Relationship Id="rIdYomiMeta" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/yomiDocMeta.xml"/>');
  }

  const relsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>' + rels.join('') + extraRels.join('') + '</Relationships>';
  if (macro) {
    const V = await vbaParts(doc); zip.file('word/vbaProject.bin', V.bin); zip.file('oos/vba-source.json', V.side);
  }
  zip.file('word/_rels/document.xml.rels', macro ? relsXml.replace('</Relationships>', '<Relationship Id="rIdVBA" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>') : relsXml);
  zip.file('word/styles.xml', sty.out(stylesXml(doc)));
  zip.file('word/numbering.xml', nums.out());
  zip.file('word/comments.xml', commentsXml(doc));
  zip.file('word/settings.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:defaultTabStop w:val="720"/>' + (hf.differentOddEven ? '<w:evenAndOddHeaders/>' : '') + (doc.hyphenation === 'auto' ? '<w:autoHyphenation/>' : '') + '</w:settings>');
  const types = ['<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>', '<Default Extension="xml" ContentType="application/xml"/>', '<Default Extension="png" ContentType="image/png"/>', '<Default Extension="jpeg" ContentType="image/jpeg"/>', '<Default Extension="jpg" ContentType="image/jpeg"/>', '<Default Extension="gif" ContentType="image/gif"/>', '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>', '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>', '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>', '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>', '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>', '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'];
  chartTypes.forEach(t => types.push(t));
  if (ctx.footnotes.length) types.push('<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>');
  if (ctx.endnotes.length) types.push('<Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/>');
  hfParts.forEach(p => {
    const ct = p.kind === 'header' ? 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml' : 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml';
    types.push('<Override PartName="/word/' + p.fname + '" ContentType="' + ct + '"/>');
  });
  if (macro) { types.push('<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'); types.push('<Default Extension="json" ContentType="application/json"/>'); for (let i = 0; i < types.length; i++) types[i] = types[i].replace('application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml', 'application/vnd.ms-word.document.macroEnabled.main+xml'); }
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' + types.join('') + '</Types>');
  zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>');
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  zip.file('docProps/core.xml', coreXml(doc.info, doc.name));
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
function cssColor(c) { if (!c) return null; c = c.trim(); if (/^#/.test(c)) return c.slice(1).replace(/^(.)(.)(.)$/, '$1$1$2$2$3$3').toUpperCase(); const m = /rgba?\((\d+),\s*(\d+),\s*(\d+)/.exec(c); if (m) return [m[1], m[2], m[3]].map(x => ('0' + (+x).toString(16)).slice(-2)).join('').toUpperCase(); const named = { black: '000000', red: 'FF0000', blue: '0000FF', green: '008000', white: 'FFFFFF', yellow: 'FFFF00' }; return named[c.toLowerCase()] || null; }
function sourcesXml(doc) { return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<yomiSources style="' + xmlEsc(doc.citationStyle || 'APA') + '">' + (doc.sources || []).map(s => '<source id="' + xmlEsc(s.id || '') + '" type="' + xmlEsc(s.type || 'book') + '" author="' + xmlEsc(s.author || '') + '" title="' + xmlEsc(s.title || '') + '" year="' + xmlEsc(s.year || '') + '" publisher="' + xmlEsc(s.publisher || '') + '" journal="' + xmlEsc(s.journal || '') + '" city="' + xmlEsc(s.city || '') + '" url="' + xmlEsc(s.url || '') + '"/>').join('') + '</yomiSources>'; }
function metaXml(doc) { const fmXml = doc._fieldMap ? '<fieldMap>' + xmlEsc(JSON.stringify(doc._fieldMap)) + '</fieldMap>' : ''; return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<yomiMeta hyphenation="' + xmlEsc(doc.hyphenation || 'none') + '">' + fmXml + '</yomiMeta>'; }
async function vbaParts(doc) {
    const { writeVbaProject } = await import('../excel/vba/ovba.js'); const { jsaToVba } = await import('../excel/vba/jsa.js');
    const user = ((doc.vba && doc.vba.modules) || []).filter(m => m.name !== '__Immediate');
    const mods = [{ name: 'ThisDocument', type: 'document', code: (user.find(m => m.type === 'document') || {}).code || '' }]
      .concat(user.filter(m => m.type !== 'document').map(m => ({ name: m.name, type: m.type === 'class' ? 'class' : 'module', code: m.type === 'jsa' ? jsaToVba(m.code) : m.code })));
    const bin = writeVbaProject(mods, { name: 'Project' });
    const { vbaSidecar } = await import('../excel/vba/ovba.js'); return { bin, side: vbaSidecar([{ name: 'ThisDocument', type: 'document', code: mods[0].code }].concat(user.filter(m => m.type !== 'document').map(m => ({ name: m.name, type: m.type || 'module', code: m.code, wcode: m.type === 'jsa' ? jsaToVba(m.code) : m.code })))) };
}
function runParts(st) {
  const o = {}; if (st.rs) o.rStyle = '<w:rStyle w:val="' + xmlEsc(st.rs) + '"/>'; if (st.font) { const f = xmlEsc(st.font); o.rFonts = '<w:rFonts w:ascii="' + f + '" w:hAnsi="' + f + '" w:eastAsia="' + f + '" w:cs="' + f + '"/>'; }
  if (st.bold != null) o.b = st.bold ? '<w:b/>' : '<w:b w:val="0"/>'; if (st.italic != null) o.i = st.italic ? '<w:i/>' : '<w:i w:val="0"/>'; if (st.strike) o.strike = '<w:strike/>'; if (st.underline) o.u = '<w:u w:val="single"/>';
  if (st.color) { const c = cssColor(st.color); if (c) o.color = '<w:color w:val="' + c + '"/>'; } if (st.size) { const z = Math.round(st.size * 2); o.sz = '<w:sz w:val="' + z + '"/>'; o.szCs = '<w:szCs w:val="' + z + '"/>'; }
  if (st.bg) { const c = cssColor(st.bg); if (c) { o.highlight = '<w:highlight w:val="' + nearestHighlight(c) + '"/>'; o.shd = '<w:shd w:val="clear" w:color="auto" w:fill="' + c + '"/>'; } } if (st.sup || st.sub) o.vertAlign = '<w:vertAlign w:val="' + (st.sup ? 'superscript' : 'subscript') + '"/>';
  if (st.fx === 'outline') o.textOutline = '<w14:textOutline w14:w="9525"><w14:solidFill><w14:srgbClr w14:val="1F3864"/></w14:solidFill></w14:textOutline>'; else if (st.fx === 'shadow') o['w14:shadow'] = '<w14:shadow w14:blurRad="50800" w14:dist="38100" w14:dir="2700000" w14:sx="100000" w14:sy="100000" w14:kx="0" w14:ky="0" w14:algn="tl"><w14:srgbClr w14:val="000000"/></w14:shadow>';
  else if (st.fx === 'glow') o.glow = '<w14:glow w14:rad="101600"><w14:srgbClr w14:val="2F75B5"/></w14:glow>'; else if (st.fx === 'reflection') o.reflection = '<w14:reflection w14:blurRad="6350" w14:stA="50000" w14:stPos="0" w14:endA="300" w14:endPos="55000" w14:dist="0" w14:dir="5400000" w14:fadeDir="5400000" w14:sx="100000" w14:sy="-100000" w14:kx="0" w14:ky="0" w14:algn="bl"/>';
  return o;
}
function runProps(st) { const p = joinR(runParts(st)); return p ? '<w:rPr>' + p + '</w:rPr>' : ''; }
// trạng thái chữ của một phần tử HTML, cộng dồn từ phần tử cha
function stStep(n, inherit) {
  const t = n.tagName, st = Object.assign({}, inherit); if (n.getAttribute && n.getAttribute('data-text-effect')) st.fx = n.getAttribute('data-text-effect');
    if (t === 'B' || t === 'STRONG') st.bold = true; if (t === 'I' || t === 'EM') st.italic = true; if (t === 'U') st.underline = true; if (t === 'S' || t === 'STRIKE' || t === 'DEL') st.strike = true;
    if (t === 'SUP') st.sup = true; if (t === 'SUB') st.sub = true;
    const sv = n.style || {}; if (sv.fontWeight === 'bold' || +sv.fontWeight >= 600) st.bold = true; if (sv.fontStyle === 'italic') st.italic = true; if (sv.fontFamily) st.font = sv.fontFamily.replace(/['"]/g, '').split(',')[0]; if (sv.fontSize) st.size = parseFloat(sv.fontSize) * (/pt/.test(sv.fontSize) ? 1 : 0.75); if (sv.color) st.color = sv.color; if (sv.backgroundColor || sv.background) st.bg = sv.backgroundColor || sv.background;
  if (sv.fontWeight === 'normal' || (+sv.fontWeight > 0 && +sv.fontWeight < 600)) st.bold = false; if (sv.fontStyle === 'normal') st.italic = false; const rs = n.getAttribute && n.getAttribute('data-rs'); if (rs) st.rs = rs; return st;
}
function stOfRun(rp, link, inh) { const w = rp ? wrapRun(rp) : ['', ''], d = document.createElement('div'); d.innerHTML = w[0] + 'x' + w[1]; let st = Object.assign({}, inh); if (link) st = Object.assign({ color: '#0563C1', underline: true }, st); for (let n = d.firstChild; n && n.nodeType === 1; n = n.firstChild) st = stStep(n, st); return st; }
function nearestHighlight(hex) { const hl = { yellow: 'FFFF00', green: '00FF00', cyan: '00FFFF', magenta: 'FF00FF', red: 'FF0000', blue: '0000FF', darkYellow: '808000', lightGray: 'D3D3D3' }; let best = 'yellow', bd = 1e9; for (const k in hl) { const a = hl[k]; const d = Math.abs(parseInt(a.slice(0, 2), 16) - parseInt(hex.slice(0, 2), 16)) + Math.abs(parseInt(a.slice(2, 4), 16) - parseInt(hex.slice(2, 4), 16)) + Math.abs(parseInt(a.slice(4, 6), 16) - parseInt(hex.slice(4, 6), 16)); if (d < bd) { bd = d; best = k; } } return best; }
// convert contenteditable HTML -> wml
function convertHtml(root, ctx) {
  return blocks(root.childNodes, ctx, null, true).map(c => c.x).join('') || '<w:p/>';
}
const isPara = n => /^(P|H[1-6]|LI|BLOCKQUOTE|PRE|DIV)$/.test(n.tagName) && !/(^| )wd-(toc|lof|cover|textbox|shape|chart|eq|pagebreak|sectionbreak|footnote|endnote|bib|addrblock|frames)( |$)/.test(n.getAttribute('class') || '');
// các khối của thân bài / ô / hộp văn bản. Khối chưa sửa lấy nguyên XML gốc; base = đoạn gốc của ô khi khối mới không có mã
function blocks(nodes, ctx, base, top) {
  const o = [], K = ctx.K, L = [].slice.call(nodes), po = ctx.po; ctx.po = null; const put = (x, id, one) => { if (x) o.push({ x: x, one, g: (top && K && id && K.grp[id]) || null, l: top && K && id && K.lead[id] }); if (top && K && id) delete K.lead[id]; };
  const marks = [];
  for (let i = 0; i < L.length; i++) {
    const n = L[i], t = n.tagName; if (top) marks.push([n, o.length]); if (n.nodeType !== 1) { put(convertBlock(n, ctx)); continue; } const id = K && n.getAttribute('data-w');
    if (n.classList.contains('wd-sectionbreak')) { const sx = K ? ctx.sect(K.sectOf(n.getAttribute('data-ws'))) : ctx.onSectionBreak ? ctx.onSectionBreak() : '<w:sectPr/>', last = o[o.length - 1], m = last && last.one && putSect(last.x, sx); if (m) last.x = m; else put('<w:p><w:pPr>' + sx + '</w:pPr></w:p>', null, true); continue; }
    if (t === 'UL' || t === 'OL') { listBlocks(n, ctx, 0, {}, put); continue; }
    if (id && K.map[id]) {
      const run = [n]; while (L[i + 1] && L[i + 1].nodeType === 1 && L[i + 1].getAttribute('data-w') === id && run.length < 60) run.push(L[++i]);
      if (K.same(run)) { put(K.raw(id), id, t !== 'TABLE'); continue; }
      // đoạn có ngắt trang bên trong: các mảnh cùng mã nối qua dấu ngắt là một đoạn
      const pb = e => e.classList.contains('wd-pagebreak'); if (run.some(pb)) { const seg = []; run.forEach((e, k) => { const c = seg[seg.length - 1]; if (c && (pb(e) || pb(run[k - 1]))) c.push(e); else seg.push([e]); }); seg.forEach(g => put(K.para(g.find(e => !pb(e)) || g[0], id, ctx, { parts: g }) || g.map(e => convertBlock(e, ctx)).join(''), id, true)); continue; }
      run.forEach(e => { put((e.tagName === 'TABLE' ? K.tbl(e, id, ctx) : isPara(e) ? K.para(e, id, ctx) : '') || convertBlock(e, ctx), id, isPara(e)); }); continue;
    }
    if (base && K && isPara(n)) { put(K.para(n, base, ctx, { bare: true }) || convertBlock(n, ctx), null, true); continue; }
    put(convertBlock(n, ctx), null, isPara(n));
  }
  if (top) putInk(o, marks, ctx.ink); o.forEach(c => { if (c.l) c.x = c.l + c.x; }); ctx.po = po; return o;
}
function listBlocks(ul, ctx, lvl, S, put) {
  const K = ctx.K, ord = ul.tagName === 'OL', key = ord ? 'o' : 'u'; [].forEach.call(ul.children, li => {
    if (li.tagName === 'UL' || li.tagName === 'OL') { listBlocks(li, ctx, lvl + 1, S, put); return; } if (li.tagName !== 'LI') { put(convertBlock(li, ctx)); return; }
    const id = K && li.getAttribute('data-w'), dn = /^(\d+)\/(\d+)$/.exec(li.getAttribute('data-num') || ''), sub = [].filter.call(li.children, c => c.tagName === 'UL' || c.tagName === 'OL');
    if (id && !sub.length && K.map[id] && K.same([li])) { put(K.raw(id), id, true); return; } const list = dn && K ? { num: dn[1], lvl: dn[2] } : { num: S[key] || (S[key] = ctx.nums.get(ord)), lvl: dn ? +dn[2] : Math.min(8, lvl) };
    put((id && K.map[id] && K.para(li, id, ctx, { list })) || paraXml(li, ctx, { list }), id, true); sub.forEach(u => listBlocks(u, ctx, lvl + 1, S, put));
  });
}
const joinB = l => l.map(c => c.x).join('');
function boxBody(n, ctx, base) { const blk = /^(P|H[1-6]|DIV|UL|OL|TABLE|BLOCKQUOTE|PRE)$/; if (![].some.call(n.children, c => blk.test(c.tagName) && !c.classList.contains('wd-textbox'))) { const po = ctx.po; ctx.po = null; const x = '<w:p>' + runsFrom(n, {}, ctx) + '</w:p>'; ctx.po = po; return x; } const o = joinB(blocks(n.childNodes, ctx, base)); return /<\/w:tbl>$/.test(o) ? o + '<w:p/>' : o; }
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
  if (/^(IMG|svg|SVG)$/.test(tag) || (node.classList && /(^| )wd-(textbox|shape|chart|eq)( |$)/.test(node.getAttribute('class') || ''))) return '<w:p>' + runsFrom({ childNodes: [node] }, {}, ctx) + '</w:p>';
  if (node.classList && node.classList.contains('wd-footnote')) {
    const fid = node.getAttribute('data-note-id') || String((ctx.footnotes ? ctx.footnotes.length : 0) + 1);
    if (ctx.footnotes) ctx.footnotes.push({ id: fid, text: node.textContent || '' });
    return '';
  }
  if (node.classList && node.classList.contains('wd-endnote')) {
    const eid = node.getAttribute('data-note-id') || String((ctx.endnotes ? ctx.endnotes.length : 0) + 1);
    if (ctx.endnotes) ctx.endnotes.push({ id: eid, text: node.textContent || '' });
    return '';
  }
  if (node.classList && node.classList.contains('wd-bib')) {
    const st = node.getAttribute('data-style') || 'APA';
    const items = Array.prototype.slice.call(node.querySelectorAll('.wd-bib-title,.wd-bib-item'));
    const ps = items.map(it => '<w:p><w:r><w:t xml:space="preserve">' + xmlEsc(it.textContent || '') + '</w:t></w:r></w:p>').join('');
    return '<w:sdt><w:sdtPr><w:tag w:val="yomi-bib:' + xmlEsc(st) + '"/></w:sdtPr><w:sdtContent>' + (ps || '<w:p/>') + '</w:sdtContent></w:sdt>';
  }
  if (node.classList && node.classList.contains('wd-addrblock')) {
    const rawLines = (node.innerHTML || '').split(/<br\s*\/?>/i);
    const ps = rawLines.map(ln => {
      const tmp = document.createElement('p'); tmp.innerHTML = ln;
      return paraXml(tmp, ctx);
    }).join('');
    return '<w:sdt><w:sdtPr><w:tag w:val="yomi-addrblock"/></w:sdtPr><w:sdtContent>' + (ps || '<w:p/>') + '</w:sdtContent></w:sdt>';
  }
  if (tag === 'TABLE') return convertTable(node, ctx);
  if (tag === 'UL' || tag === 'OL') return joinB(blocks([node], ctx));
  if (tag === 'DIV' && (node.classList.contains('wd-toc') || node.classList.contains('wd-lof') || node.classList.contains('wd-cover'))) return joinB(blocks(node.childNodes, ctx));
  if (/^(P|H[1-6]|LI|BLOCKQUOTE|PRE|DIV)$/.test(tag)) return paraXml(node, ctx);
  // inline-only wrapper -> paragraph
  return '<w:p>' + runsFrom(node, {}, ctx) + '</w:p>';
}
function pprParts(el, opts, ctx) {
  const o = {}, tag = el.tagName, cs = el.style || {}, ga = k => (el.getAttribute && el.getAttribute(k)) || ''; opts = opts || {}; const S = ctx.sty; if (cs.textAlign) o.jc = '<w:jc w:val="' + (cs.textAlign === 'justify' ? 'both' : cs.textAlign === 'start' ? 'left' : cs.textAlign === 'end' ? 'right' : cs.textAlign) + '"/>'; if (opts.cell) return o;
  const hm = /^H([1-6])$/.exec(tag), dn = /^(\d+)\/(\d+)$/.exec(ga('data-num')); let sid = '', nm = ''; if (hm) sid = S.id('heading ' + hm[1]); else if (ga('data-ps') && S.has(ga('data-ps'))) sid = ga('data-ps'); else { nm = ga('data-style') || (tag === 'BLOCKQUOTE' ? 'Quote' : tag === 'PRE' ? 'Code' : ''); if (nm && nm !== 'Normal') sid = S.id(nm); } if (sid) o.pStyle = '<w:pStyle w:val="' + xmlEsc(sid) + '"/>';
  const lv = parseInt(ga('data-toc-level'), 10); if (lv >= 1 && lv <= 3) o.outlineLvl = '<w:outlineLvl w:val="' + (lv - 1) + '"/>'; const li = dn && ctx.K ? { num: dn[1], lvl: dn[2] } : opts.list; if (li) o.numPr = '<w:numPr><w:ilvl w:val="' + li.lvl + '"/><w:numId w:val="' + li.num + '"/></w:numPr>';
  const sp = o.sp = {}, n = o.in = {}; if (cs.marginTop) sp.before = String(cssLenToPt20(cs.marginTop)); if (cs.marginBottom) sp.after = String(cssLenToPt20(cs.marginBottom)); if (cs.lineHeight && !/px|normal/.test(cs.lineHeight)) { if (/pt$/.test(cs.lineHeight)) { sp.line = String(Math.round(parseFloat(cs.lineHeight) * 20)); sp.lineRule = 'exact'; } else { sp.line = String(Math.round(parseFloat(cs.lineHeight) * 240 / (/%/.test(cs.lineHeight) ? 100 : 1))); sp.lineRule = 'auto'; } }
  const fi = cs.textIndent ? cssLenToTw(cs.textIndent) : 0; if (cs.marginLeft) n.left = String(cssLenToTw(cs.marginLeft)); if (cs.marginRight) n.right = String(cssLenToTw(cs.marginRight)); if (fi > 0) n.firstLine = String(fi); else if (fi < 0) n.hanging = String(-fi); return o;
}
function paraXml(el, ctx, opts) {
  const g = pprParts(el, opts, ctx), L = [], A = (t, o) => { const k = Object.keys(o); if (k.length) L.push('<w:' + t + k.map(x => ' w:' + x + '="' + o[x] + '"').join('') + '/>'); }; Object.keys(g).forEach(k => { if (k === 'sp') A('spacing', g.sp); else if (k === 'in') A('ind', g.in); else L.push(g[k]); });
  const fx = el.getAttribute && el.getAttribute('data-text-effect'), po = ctx.po; ctx.po = null; const runs = runsFrom(el, fx ? { fx } : {}, ctx); ctx.po = po; const ppr = joinP(L); return '<w:p>' + (ppr ? '<w:pPr>' + ppr + '</w:pPr>' : '') + runs + '</w:p>';
}
function tailBr(n) { for (let e = n; e; e = e.parentNode) { if (/^(P|H[1-6]|LI|TD|TH|DIV|BLOCKQUOTE|PRE)$/.test(e.tagName)) return true; for (let x = e.nextSibling; x; x = x.nextSibling) if (x.nodeType === 1 ? !/^(UL|OL)$/.test(x.tagName) : x.data) return false; } return false; }
function runsFrom(el, inherit, ctx) {
  let out = '';
  Array.prototype.forEach.call(el.childNodes, n => {
    if (n.nodeType === 3) { out += runXml(n.data, inherit, ctx); return; }
    if (n.nodeType !== 1) return;
    const t = n.tagName;
    if (t === 'BR' && tailBr(n)) return;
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
    if (t === 'SUP' && n.classList && n.classList.contains('wd-fnref')) {
      const fid = n.getAttribute('data-note-id') || (n.textContent || '').replace(/[^\w]/g, '') || '1';
      out += '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="' + xmlEsc(fid) + '"/></w:r>';
      return;
    }
    if (t === 'SUP' && n.classList && n.classList.contains('wd-enref')) {
      const eid = n.getAttribute('data-note-id') || (n.textContent || '').replace(/[^\w]/g, '') || '1';
      out += '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:endnoteReference w:id="' + xmlEsc(eid) + '"/></w:r>';
      return;
    }
    if (t === 'SPAN' && n.classList && n.classList.contains('wd-citation')) {
      const sid = n.getAttribute('data-src-id') || '';
      out += '<w:fldSimple w:instr="CITATION ' + xmlEsc(sid) + '"><w:r><w:t xml:space="preserve">' + xmlEsc(n.textContent || '') + '</w:t></w:r></w:fldSimple>';
      return;
    }
    if (t === 'SPAN' && n.classList && n.classList.contains('wd-mergefield')) {
      const mf = n.getAttribute('data-mf') || (n.textContent || '').replace(/[«»]/g, '').trim();
      out += '<w:fldSimple w:instr="MERGEFIELD ' + xmlEsc(mf) + '"><w:r><w:t xml:space="preserve">' + xmlEsc(n.textContent || '') + '</w:t></w:r></w:fldSimple>';
      return;
    }
    if (t === 'SPAN' && n.classList && n.classList.contains('wd-mergerule')) {
      const ruleObj = {
        field: n.getAttribute('data-rule-field') || '',
        op: n.getAttribute('data-rule-op') || 'eq',
        value: n.getAttribute('data-rule-val') || '',
        thenText: n.getAttribute('data-rule-then') || '',
        elseText: n.getAttribute('data-rule-else') || ''
      };
      out += '<w:sdt><w:sdtPr><w:tag w:val="yomi-mergerule:' + xmlEsc(JSON.stringify(ruleObj)) + '"/></w:sdtPr><w:sdtContent><w:r><w:t xml:space="preserve">' + xmlEsc(n.textContent || '') + '</w:t></w:r></w:sdtContent></w:sdt>';
      return;
    }
    if (t === 'DIV' && n.classList && n.classList.contains('wd-addrblock')) {
      out += convertBlock(n, ctx);
      return;
    }
    if ((t === 'UL' || t === 'OL') && el.tagName === 'LI') return;   // danh sách lồng: ghi thành đoạn riêng
    const wiX = ctx.K && n.getAttribute('data-wi') && ctx.K.inline(n); if (wiX) { out += wiX; return; }
    const st = stStep(n, inherit);
    if (t === 'A') {
      const href = n.getAttribute('href') || n.href || '#';
      if (href.charAt(0) === '#') {
        out += '<w:hyperlink w:anchor="' + xmlEsc(href.slice(1)) + '">' + runsFrom(n, Object.assign({ color: '#0563C1', underline: true }, st), ctx) + '</w:hyperlink>';
      } else {
        const rid = ctx.nextRel(); ctx.rels.push('<Relationship Id="' + rid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="' + xmlEsc(href) + '" TargetMode="External"/>');
        out += '<w:hyperlink r:id="' + rid + '">' + runsFrom(n, Object.assign({ color: '#0563C1', underline: true }, st), ctx) + '</w:hyperlink>';
      }
      return;
    }
    if (t === 'IMG') { out += imgXml(n, ctx); return; }
    if (t === 'svg' || t === 'SVG') { const im = ctx.imgs && ctx.imgs.get(n); if (im) out += imgXml({ getAttribute: a => a === 'src' ? im.src : '', style: { width: im.w + 'px' }, naturalWidth: im.w, naturalHeight: im.h, alt: '' }, ctx); return; }
    if (n.classList.contains('wd-shape') && n.getAttribute('data-shape')) { out += shapeRun(n, ctx); return; }
    if (n.classList.contains('wd-chart') && n.getAttribute('data-chart')) { out += chartRun(n, ctx); return; }
    if (n.classList.contains('wd-textbox')) { out += textboxRun(n, ctx, boxBody(n, ctx)); return; }
    if (n.classList.contains('wd-eq')) { const om = ctx.omml(n.getAttribute('data-latex') || '', 'w'); out += n.classList.contains('wd-eq-block') ? '<m:oMathPara>' + om + '</m:oMathPara>' : om; return; }   // v0.1.9: ghi thành đối tượng phương trình (dạng tuyến tính LaTeX) thay vì chữ thường
    out += runsFrom(n, st, ctx);
  });
  return out;
}
let _revSeq = 0;
function textXml(t) { let o = ''; t.split(/([\t\u2011\u00ad])/).forEach(p => { if (p === '\t') o += '<w:tab/>'; else if (p === '\u2011') o += '<w:noBreakHyphen/>'; else if (p === '\u00ad') o += '<w:softHyphen/>'; else if (p) o += '<w:t xml:space="preserve">' + xmlEsc(p) + '</w:t>'; }); return o; }
function runXml(text, st, ctx) {
  text = text.replace(/\u200b/g, ''); if (text === '') return ''; if (ctx.po) { ctx.po.items.push({ t: text, st }); return '\u0002' + (ctx.po.items.length - 1) + '\u0003'; }
  const o = textXml(text); return o ? '<w:r>' + runProps(st) + o + '</w:r>' : '';
}
function imgXml(img, ctx) {
  const src = (ctx.imgs && ctx.imgs.get(img)) || img.getAttribute('src') || ''; const m = /^data:image\/(png|jpe?g|gif)/.exec(src); if (!m) return '';
  const ext = m[1] === 'jpg' ? 'jpeg' : m[1]; const name = (ctx.pre || '') + 'image' + (ctx.images.length + 1) + '.' + ext;
  ctx.images.push({ name, bytes: dataUrlToBytes(src) });
  const rid = ctx.nextRel(); ctx.rels.push('<Relationship Id="' + rid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/' + name + '"/>');
  const w = (parseInt(img.style.width) || img.width || 200), hh = Math.round(w * (img.naturalHeight && img.naturalWidth ? img.naturalHeight / img.naturalWidth : 0.6));
  const cx = Math.round(w * EMU), cy = Math.round(hh * EMU); const id = ctx.images.length;
  return '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="' + cx + '" cy="' + cy + '"/><wp:docPr id="' + id + '" name="Picture ' + id + '" descr="' + xmlEsc(img.alt || '') + '"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="' + id + '" name="' + name + '"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
}
function bdrXml(tag, css) { // "1px solid #000" → <w:top …/>
  const m = /^([\d.]+)px (\w+) (.+)$/.exec(css || ''); if (!m || m[2] === 'none' || m[2] === 'hidden' || +m[1] === 0) return '<w:' + tag + ' w:val="nil"/>'; return '<w:' + tag + ' w:val="' + ({ double: 'double', dashed: 'dashed', dotted: 'dotted' }[m[2]] || 'single') + '" w:sz="' + Math.max(4, Math.round(+m[1] * 6 / 2) * 2 - 2) + '" w:space="0" w:color="' + (cssColor(m[3]) || 'auto') + '"/>';
}
function sideCss(cs, k) { return (parseFloat(cs['border' + k + 'Width']) || 0) + 'px ' + (cs['border' + k + 'Style'] || 'none') + ' ' + (cs['border' + k + 'Color'] || '#000'); }
function convertTable(tbl, ctx) {
  const rows = []; [].forEach.call(tbl.rows || [], r => rows.push(r)); const live = tbl.ownerDocument && tbl.ownerDocument.documentElement.contains(tbl) && tbl.offsetWidth > 0;
  let ncol = 1; { const oc = {}; rows.forEach((tr, ri) => { let c = 0; [].forEach.call(tr.children, td => { while (oc[ri + ',' + c]) c++; for (let a = 0; a < (td.rowSpan || 1); a++) for (let b = 0; b < (td.colSpan || 1); b++) oc[(ri + a) + ',' + (c + b)] = 1; c += td.colSpan || 1; }); if (c > ncol) ncol = c; }); }
  const tblStyle = tbl.getAttribute('data-tbl-style') || (tbl.classList.contains('grid-plain') ? 'GridTableLight' : 'TableGrid');
  // bề rộng cột: đo thật khi bảng đang hiển thị, nếu không thì theo <colgroup>
  const W = []; const colEls = tbl.querySelectorAll('col'); const tw = live ? tbl.offsetWidth : parseFloat(tbl.style.width) > 100 ? parseFloat(tbl.style.width) : 624;
  if (live) { for (const tr of rows) { let c = 0, ok = tr.children.length > 0; const w = []; [].forEach.call(tr.children, td => { if (td.colSpan > 1) ok = false; w[c++] = td.offsetWidth; }); if (ok && c === ncol) { w.forEach((x, i) => { W[i] = x; }); break; } } }
  if (W.length !== ncol && colEls.length === ncol) { W.length = 0; let s = 0; [].forEach.call(colEls, c => { s += parseFloat(c.style.width) || 0; }); if (s > 0) [].forEach.call(colEls, c => { W.push((parseFloat(c.style.width) || 0) / s * tw); }); } if (W.length !== ncol) { W.length = 0; for (let i = 0; i < ncol; i++) W.push(tw / ncol); }
  const tcw = (c, n) => Math.round(W.slice(c, c + n).reduce((a, b) => a + b, 0) * 15), full = tbl.style.width === '100%', jc = tbl.style.marginLeft === 'auto' ? '<w:jc w:val="' + (tbl.style.marginRight === 'auto' ? 'center' : 'right') + '"/>' : '';
  const plain = [].slice.call(tbl.querySelectorAll('td')).find(td => !/border/.test(td.getAttribute('style') || '')), bs = plain && live ? sideCss(getComputedStyle(plain), 'Top') : plain && !/border:\s*(none|0)/.test(tbl.getAttribute('style') || '') ? '1px solid #000' : '0px none #000';
  let x = '<w:tbl><w:tblPr><w:tblStyle w:val="' + xmlEsc(ctx.sty.tbl(tblStyle)) + '"/>' + (full ? '<w:tblW w:w="5000" w:type="pct"/>' : '<w:tblW w:w="' + tcw(0, ncol) + '" w:type="dxa"/>') + jc + '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(k => bdrXml(k, bs)).join('') + '</w:tblBorders>' + (tbl.style.tableLayout === 'fixed' ? '<w:tblLayout w:type="fixed"/>' : '') + '<w:tblCellMar><w:left w:w="105" w:type="dxa"/><w:right w:w="105" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="04A0"/></w:tblPr><w:tblGrid>' + W.map(w => '<w:gridCol w:w="' + Math.round(w * 15) + '"/>').join('') + '</w:tblGrid>';
  const occ = {};
  rows.forEach((tr, ri) => {
    const isHdr = tr.getAttribute('data-tbl-header') === '1' || tr.classList.contains('wd-tbl-header'), rh = parseFloat(tr.style.height) || 0;
    x += '<w:tr>' + (isHdr || rh ? '<w:trPr>' + (rh ? '<w:trHeight w:val="' + Math.round(rh * 15) + '" w:hRule="atLeast"/>' : '') + (isHdr ? '<w:tblHeader/>' : '') + '</w:trPr>' : '');
    let c = 0, domIdx = 0;
    while (c < ncol) {
      const o = occ[ri + ',' + c]; if (o) { x += '<w:tc><w:tcPr><w:tcW w:w="' + tcw(c, o.span) + '" w:type="dxa"/>' + (o.span > 1 ? '<w:gridSpan w:val="' + o.span + '"/>' : '') + '<w:vMerge/>' + o.b + '</w:tcPr><w:p/></w:tc>'; c += o.span; continue; }
      const td = tr.children[domIdx++]; if (!td) { x += '<w:tc><w:tcPr><w:tcW w:w="' + tcw(c, 1) + '" w:type="dxa"/></w:tcPr><w:p/></w:tc>'; c++; continue; }
      const cs = td.colSpan || 1, rs = td.rowSpan || 1, th = td.tagName === 'TH', gc = th && live ? getComputedStyle(td) : null, S = td.style;
      const b = /border/.test(td.getAttribute('style') || '') ? '<w:tcBorders>' + ['Top', 'Left', 'Bottom', 'Right'].map(k => bdrXml(k.toLowerCase(), live ? sideCss(getComputedStyle(td), k) : sideCss(S, k))).join('') + '</w:tcBorders>' : '';
      if (rs > 1) for (let k = 1; k < rs; k++) occ[(ri + k) + ',' + c] = { span: cs, b };
      const va = S.verticalAlign, tdir = td.getAttribute('data-text-dir'), bg = S.background || S.backgroundColor || (gc && !/rgba\(0, 0, 0, 0\)|transparent/.test(gc.backgroundColor) ? gc.backgroundColor : ''), fill = bg && cssColor(bg);
      x += '<w:tc><w:tcPr><w:tcW w:w="' + tcw(c, cs) + '" w:type="dxa"/>' + (cs > 1 ? '<w:gridSpan w:val="' + cs + '"/>' : '') + (rs > 1 ? '<w:vMerge w:val="restart"/>' : '') + b + (fill ? '<w:shd w:val="clear" w:color="auto" w:fill="' + fill + '"/>' : '') + (tdir ? '<w:textDirection w:val="' + xmlEsc(tdir) + '"/>' : '') + (va ? '<w:vAlign w:val="' + (va === 'middle' ? 'center' : va === 'bottom' ? 'bottom' : 'top') + '"/>' : '') + '</w:tcPr>' + (cellXml(td, ctx, null, null, th, live) || '<w:p/>') + '</w:tc>';
      c += cs;
    }
    x += '</w:tr>';
  });
  const nx = tbl.nextElementSibling; return x + '</w:tbl>' + (!nx || nx.tagName === 'TABLE' ? '<w:p/>' : '');   // không chèn đoạn trống sau mỗi lần lưu
}
function cellXml(td, ctx, pid, tcid, th, live) {
  const K = ctx.K; if (pid == null && K) { const tc = K.map[td.getAttribute('data-w')], p = tc && kid(tc, 'p'); if (p) { pid = p._w; tcid = tc._w; } } if (live == null) live = document.documentElement.contains(td);
  const inh = th ? { bold: true } : {}, gc = th && live ? getComputedStyle(td) : null; if (gc && cssColor(gc.color)) inh.color = '#' + cssColor(gc.color);
  if ([].some.call(td.children, k => /^(P|H[1-6]|DIV|UL|OL|TABLE|BLOCKQUOTE|PRE)$/.test(k.tagName) && !k.classList.contains('wd-textbox'))) return boxBody(td, ctx, pid); if (!td.innerHTML.trim()) return '';
  if (pid != null && K) { const x = K.para(td, pid, ctx, { cell: tcid, inh }); if (x) return x; } const ta = td.style.textAlign, po = ctx.po; ctx.po = null; const x = '<w:p>' + (ta ? '<w:pPr><w:jc w:val="' + (ta === 'justify' ? 'both' : ta) + '"/></w:pPr>' : '') + runsFrom(td, inh, ctx) + '</w:p>'; ctx.po = po; return x;
}
function tcParts(el) {
  const S = el.style, o = {}, bg = S.background || S.backgroundColor, f = bg && cssColor(bg), td = el.getAttribute('data-text-dir'), va = S.verticalAlign; if (f) o.shd = '<w:shd w:val="clear" w:color="auto" w:fill="' + f + '"/>'; if (td) o.textDirection = '<w:textDirection w:val="' + xmlEsc(td) + '"/>'; if (va) o.vAlign = '<w:vAlign w:val="' + (va === 'middle' ? 'center' : va === 'bottom' ? 'bottom' : 'top') + '"/>';
  if (/border/.test(el.getAttribute('style') || '')) o.tcBorders = '<w:tcBorders>' + ['Top', 'Left', 'Bottom', 'Right'].map(k => bdrXml(k.toLowerCase(), sideCss(S, k))).join('') + '</w:tcBorders>'; return o;
}
function stylesXml(doc) {
  const def = doc.docDefaults || {};
  const dFont = xmlEsc(def.font || 'Calibri');
  const dSize = Math.round((parseFloat(def.size) || 11) * 2);
  const dColor = def.color ? cssColor(def.color) : null;
  const dAfter = def.spaceAfter != null ? Math.round(Number(def.spaceAfter) * 20) : null;
  const dLine = def.lineHeight != null && isFinite(parseFloat(def.lineHeight)) ? Math.round(parseFloat(def.lineHeight) * 240) : null;
  const rPrDef = '<w:rFonts w:ascii="' + dFont + '" w:hAnsi="' + dFont + '" w:cs="' + dFont + '"/><w:sz w:val="' + dSize + '"/><w:szCs w:val="' + dSize + '"/>' + (dColor ? '<w:color w:val="' + dColor + '"/>' : '');
  const pSpcAttrs = (dAfter != null ? ' w:after="' + dAfter + '"' : '') + (dLine != null ? ' w:line="' + dLine + '" w:lineRule="auto"' : '');
  const pPrDef = pSpcAttrs ? '<w:pPrDefault><w:pPr><w:spacing' + pSpcAttrs + '/></w:pPr></w:pPrDefault>' : '';
  const head = (n, sz, color) => '<w:style w:type="paragraph" w:styleId="Heading' + n + '"><w:name w:val="heading ' + n + '"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="' + (n == 1 ? 240 : 160) + '" w:after="80"/><w:outlineLvl w:val="' + (n - 1) + '"/></w:pPr><w:rPr><w:rFonts w:asciiTheme="majorHAnsi"/><w:b/><w:color w:val="' + color + '"/><w:sz w:val="' + sz + '"/></w:rPr></w:style>';
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr>' + rPrDef + '</w:rPr></w:rPrDefault>' + pPrDef + '</w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' + head(1, 32, '2F5496') + head(2, 26, '2F5496') + head(3, 24, '1F3864') + head(4, 22, '2F5496') + '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:after="80"/></w:pPr><w:rPr><w:sz w:val="56"/><w:color w:val="44546A"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:rPr><w:color w:val="595959"/><w:sz w:val="28"/><w:i/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="720"/></w:pPr><w:rPr><w:i/><w:color w:val="404040"/></w:rPr></w:style><w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:color="auto"/><w:left w:val="single" w:sz="4" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:color="auto"/><w:right w:val="single" w:sz="4" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:color="auto"/><w:insideV w:val="single" w:sz="4" w:color="auto"/></w:tblBorders></w:tblPr></w:style></w:styles>';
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
