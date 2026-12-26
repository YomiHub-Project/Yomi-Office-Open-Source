// Word v0.2.0 features: P0 (#11, #23, #30, #31) + P1 (#2, #4, #6, #12, Captions/LOF, Track Changes, Compare, Mail Merge)
import { mergeEmail, mergeLabels } from './mail021.js';
import { h, ic, esc, $, $$, uid, clamp, utf8Decode, extOf } from '../core/util.js';
import { toast, showMenu, dialog, promptDlg, confirmDlg, formDlg, colorPicker } from '../core/ui.js';
import { settings } from '../core/store.js';
import Host from '../core/host.js';
import { readDocx, mdToHtml } from './docx.js';
import { ensureWord2Styles, evalMergeRule } from './features2.js';

const PX_PER_CM = 96 / 2.54;
const ec = (cmd, val) => { try { document.execCommand(cmd, false, val); } catch (e) {} };
function focusDoc(doc) {
  const sel = window.getSelection();
  const saved = (sel && sel.rangeCount && doc.body.contains(sel.anchorNode)) ? sel.getRangeAt(0).cloneRange() : null;
  doc.body.focus();
  if (saved) {
    try { sel.removeAllRanges(); sel.addRange(saved); } catch (e) {}
  } else if (!sel.rangeCount || !doc.body.contains(sel.anchorNode)) {
    doc.restoreCaret();
  }
}
function runCmd(doc, fn) { focusDoc(doc); fn(); doc.markDirty(); doc.scheduleHistory(); doc.refreshUi(); doc.debouncedPages && doc.debouncedPages(); }
function undoCmd(doc, label, fn) { focusDoc(doc); doc.pushHistory(); fn(); doc.pushHistory(); doc.markDirty(); doc.updatePages(); doc.refreshUi(); }
function curBlk(doc) {
  let n = window.getSelection().anchorNode;
  if (!n) return doc.body.firstElementChild;
  if (n.nodeType === 3) n = n.parentElement;
  while (n && n !== doc.body && !/^(P|H[1-6]|LI|BLOCKQUOTE|PRE|TD|TH|DIV)$/.test(n.tagName)) n = n.parentElement;
  return n && n !== doc.body ? n : doc.body.firstElementChild;
}
function selBlks(doc) {
  const sel = window.getSelection();
  if (!sel.rangeCount) { const b = curBlk(doc); return b ? [b] : []; }
  const r = sel.getRangeAt(0); const out = [];
  $$('p,h1,h2,h3,h4,h5,h6,li,blockquote,pre', doc.body).forEach(b => {
    if (r.intersectsNode ? r.intersectsNode(b) : true) {
      const br = document.createRange(); br.selectNode(b);
      if (r.compareBoundaryPoints(Range.END_TO_START, br) < 0 && r.compareBoundaryPoints(Range.START_TO_END, br) > 0) out.push(b);
    }
  });
  if (!out.length) { const b = curBlk(doc); if (b) out.push(b); }
  return out;
}

// ================================================================ CSS INJECTION (Android 6 Chrome 44 safe)
export function ensureWordStyles() {
  ensureWord2Styles();
  if (typeof document === 'undefined' || document.getElementById('wd-v020-style')) return;
  const css = [
    '.wd-rb-spin-wrap{display:-webkit-box;display:flex;-webkit-box-align:center;align-items:center;height:24px;margin:0 4px 1px 0}',
    '.wd-rb-spin-lbl{font-size:11.5px;color:#444;min-width:44px;margin-right:4px;white-space:nowrap}',
    '.wd-rb-spin{width:54px;height:22px;border:1px solid #d1d1d1;border-radius:3px;padding:0 4px;font-size:12px;background:#fff;color:#222}',
    '.wd-rb-spin-unit{font-size:11px;color:#666;margin-left:3px;min-width:20px}',
    '.wd-comment-cur{background:#ffcf40 !important;outline:2px solid #d97706;border-radius:2px}',
    '.wd-sectionbreak{height:0;border-top:2px dotted #4472c4;margin:18px -9999px;padding:8px 9999px;background:#eef3fb;position:relative}',
    '.wd-sectionbreak:before{content:"⎯⎯⎯ Ngắt phần (Section Break) ⎯⎯⎯";position:absolute;left:50%;top:50%;-webkit-transform:translate(-50%,-50%);transform:translate(-50%,-50%);color:#2f5496;font-size:10px;background:#eef3fb;padding:0 8px}',
    '.wd-page-frame{overflow:hidden}',
    '.wd-hf-head,.wd-hf-foot{position:absolute;left:0;right:0;padding:0 48px;font-size:9.5pt;color:#555;pointer-events:auto;cursor:pointer;white-space:pre-wrap;overflow:hidden;line-height:1.25}',
    '.wd-hf-head:hover,.wd-hf-foot:hover{background:rgba(47,84,150,.06)}',
    '.wd-hf-editor{display:-webkit-box;display:flex;-webkit-box-align:center;align-items:center;gap:6px;background:#eef3fb;border-bottom:1px solid #c5d6f0;padding:6px 12px;font-size:12px;z-index:15;-webkit-flex-wrap:wrap;flex-wrap:wrap}',
    '.wd-hf-editor input,.wd-hf-editor select{height:26px;border:1px solid #b5c6e0;border-radius:4px;padding:0 6px;font-size:12px;background:#fff}',
    '.wd-hf-editor .wd-hf-inp{-webkit-box-flex:1;flex:1;min-width:160px}',
    '.wd-table.wd-tbl-blue th{background:#4472c4;color:#fff;border-color:#2f5496}',
    '.wd-table.wd-tbl-blue td{border-color:#8ea9db}',
    '.wd-table.wd-tbl-green th{background:#548235;color:#fff;border-color:#375623}',
    '.wd-table.wd-tbl-green td{border-color:#a9d08e}',
    '.wd-table.wd-tbl-orange th{background:#ed7d31;color:#fff;border-color:#c65911}',
    '.wd-table.wd-tbl-orange td{border-color:#f4b084}',
    '.wd-table.wd-tbl-dark th{background:#262626;color:#fff;border-color:#000}',
    '.wd-table.wd-tbl-dark td{border-color:#7f7f7f}',
    '.wd-table.wd-tbl-zebra tr:nth-child(even) td{background:#f2f5fa}',
    '.wd-table.wd-tbl-banded tr:nth-child(even) td{background:#f5f7fb}',
    '.wd-table.wd-tbl-total tr:last-child td{border-top:2px double #000;font-weight:700}',
    '.wd-table.wd-tbl-firstcol tr td:first-child{font-weight:700;background:#f7f9fc}',
    '.wd-table tr.wd-tbl-header{background:#eef3fb}',
    '.wd-tbl-formula{background:#f0f4fa;padding:0 3px;border-radius:2px}',
    '.wd-cell-sel{outline:2px solid #2f5496 !important;background:rgba(47,84,150,.08) !important}',
    '.wd-selobj{outline:2px solid #185abd !important;outline-offset:2px}',
    '.wd-obj-group{display:inline-block;border:1px dashed #8ea9db;padding:4px;position:relative}',
    '.wd-mk-simple ins.wd-ins{color:inherit;text-decoration:none;border-left:2px solid #c00000;padding-left:2px}',
    '.wd-mk-simple del.wd-del{display:none}',
    '.wd-mk-none ins.wd-ins{color:inherit;text-decoration:none}',
    '.wd-mk-none del.wd-del{display:none}',
    '.wd-mk-orig ins.wd-ins{display:none}',
    '.wd-mk-orig del.wd-del{color:inherit;text-decoration:none}',
    '.wd-rev-cur{outline:2px solid #c00000;background:#fff0f0}',
    '.wd-merge-hl .wd-mergefield{background:#ffe699 !important;border:1px solid #d97706;border-radius:2px;font-weight:600}',
    '.wd-xref{color:#0563c1;text-decoration:underline;cursor:pointer}',
    '.wd-lof{border:1px solid #e0e0e0;padding:12px 16px;margin:8pt 0;background:#fafafa}',
    '.wd-lof-item{display:-webkit-box;display:flex;-webkit-box-align:baseline;align-items:baseline;margin:3px 0}',
    '.wd-sty-row{display:-webkit-box;display:flex;-webkit-box-align:center;align-items:center;padding:6px 8px;border:1px solid #e5e5e5;border-radius:4px;margin-bottom:4px;cursor:pointer;background:#fff}',
    '.wd-sty-row:hover{background:#f3f7fd;border-color:#9bc0ea}',
    '.wd-sty-row.on{background:#e6f0fa;border-color:#185abd;font-weight:600}',
    '.wd-sty-act{margin-left:auto;display:-webkit-box;display:flex;gap:4px}',
    '.wd-rev-card{padding:8px;border:1px solid #e5e5e5;border-radius:5px;margin-bottom:6px;background:#fff;font-size:12.5px}',
    '.wd-mm-tbl{width:100%;border-collapse:collapse;font-size:12.5px}',
    '.wd-mm-tbl th,.wd-mm-tbl td{border:1px solid #ddd;padding:4px 6px}',
    '.wd-mm-tbl th{background:#f3f4f6;text-align:left}'
  ].join('\n');
  const st = document.createElement('style');
  st.id = 'wd-v020-style';
  st.textContent = css;
  document.head.appendChild(st);
}

// ================================================================ #11 INDENTS (cm) & SPACING (pt)
function cssToPx(v) {
  if (v == null || v === '') return 0;
  const s = String(v).trim(); const n = parseFloat(s);
  if (!isFinite(n)) return 0;
  if (/cm$/i.test(s)) return n * PX_PER_CM;
  if (/mm$/i.test(s)) return n * PX_PER_CM / 10;
  if (/in$/i.test(s)) return n * 96;
  if (/pt$/i.test(s)) return n * 96 / 72;
  return n;
}
function cssToPt(v) {
  if (v == null || v === '') return 0;
  const s = String(v).trim(); const n = parseFloat(s);
  if (!isFinite(n)) return 0;
  if (/pt$/i.test(s)) return n;
  if (/cm$/i.test(s)) return n * 72 / 2.54;
  if (/in$/i.test(s)) return n * 72;
  return n * 72 / 96;
}
export function getIndentCm(doc, side) {
  const b = curBlk(doc); if (!b) return 0;
  const inlineVal = side === 'right' ? b.style.marginRight : b.style.marginLeft;
  const px = inlineVal ? cssToPx(inlineVal) : parseFloat(getComputedStyle(b)[side === 'right' ? 'marginRight' : 'marginLeft']) || 0;
  return Math.round((px / PX_PER_CM) * 100) / 100;
}
export function setIndentCm(doc, side, cm) {
  const v = clamp(parseFloat(String(cm).replace(',', '.')) || 0, -5, 20);
  const px = Math.round(v * PX_PER_CM * 100) / 100;
  runCmd(doc, () => {
    selBlks(doc).forEach(b => {
      if (side === 'right') b.style.marginRight = px + 'px';
      else b.style.marginLeft = px + 'px';
    });
  });
  doc.updateRuler && doc.updateRuler();
}
export function getSpacingPt(doc, side) {
  const b = curBlk(doc); if (!b) return side === 'after' ? 8 : 0;
  const inlineVal = side === 'before' ? b.style.marginTop : b.style.marginBottom;
  const pt = inlineVal ? cssToPt(inlineVal) : cssToPt(getComputedStyle(b)[side === 'before' ? 'marginTop' : 'marginBottom']);
  return Math.round(pt * 10) / 10;
}
export function setSpacingPt(doc, side, pt) {
  const v = clamp(parseFloat(String(pt).replace(',', '.')) || 0, 0, 500);
  runCmd(doc, () => {
    selBlks(doc).forEach(b => {
      if (side === 'before') b.style.marginTop = v + 'pt';
      else b.style.marginBottom = v + 'pt';
    });
  });
}
export function renderSpinboxItem(doc, rb, opts) {
  ensureWordStyles();
  const inp = h('input.wd-rb-spin', { type: 'number', step: String(opts.step || 0.1), min: String(opts.min != null ? opts.min : 0), max: String(opts.max != null ? opts.max : 100), title: opts.title });
  const wrap = h('div.wd-rb-spin-wrap', h('span.wd-rb-spin-lbl', opts.label), inp, opts.unit ? h('span.wd-rb-spin-unit', opts.unit) : null);
  const commit = () => {
    const val = parseFloat(String(inp.value).replace(',', '.'));
    if (!isFinite(val)) return;
    opts.set(doc, val);
    doc.afterCommand && doc.afterCommand();
  };
  inp.addEventListener('change', commit);
  inp.addEventListener('keydown', e => { if (e.keyCode === 13 || e.key === 'Enter') { e.preventDefault(); commit(); doc.focus && doc.focus(); } });
  if (rb && rb.updaters) {
    rb.updaters.push(() => { if (document.activeElement !== inp) inp.value = String(opts.get(doc)); });
  }
  inp.value = String(opts.get(doc));
  return wrap;
}

// ================================================================ #23 COMMENTS PREV / NEXT
export function navComment(doc, dir) {
  ensureWordStyles();
  const spans = $$('.wd-comment', doc.body);
  const list = spans.length ? spans : (doc.comments || []).map(c => ({ dataset: { cid: c.id }, isVirtual: true }));
  if (!list.length) { toast('Tài liệu chưa có bình luận', 'err'); return null; }
  const cur = typeof doc._curCommentIdx === 'number' ? doc._curCommentIdx : -1;
  const idx = dir < 0 ? (cur <= 0 ? list.length - 1 : cur - 1) : (cur + 1) % list.length;
  doc._curCommentIdx = idx;
  spans.forEach(s => s.classList.remove('wd-comment-cur'));
  const target = list[idx];
  const cid = target.getAttribute ? target.getAttribute('data-cid') : target.dataset.cid;
  if (!target.isVirtual) {
    target.classList.add('wd-comment-cur');
    try { target.scrollIntoView({ block: 'center' }); } catch (e) {}
    try {
      const r = document.createRange(); r.selectNodeContents(target); r.collapse(true);
      const sel = window.getSelection(); sel.removeAllRanges(); sel.addRange(r);
    } catch (e) {}
  }
  const cm = (doc.comments || []).find(c => String(c.id) === String(cid)) || null;
  if (cm) toast('Bình luận ' + (idx + 1) + '/' + list.length + ': ' + (cm.text || '').slice(0, 40));
  return { index: idx, cid, comment: cm };
}

// ================================================================ #30 HEADER & FOOTER
export function ensureHf(doc) {
  if (!doc.hf) {
    doc.hf = {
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
  }
  if (!doc.hf.sections || !doc.hf.sections.length) {
    doc.hf.sections = [{ linkToPrev: false, header: { default: '', first: '', even: '' }, footer: { default: '', first: '', even: '' } }];
  }
  return doc.hf;
}
export function sectionIndexAtCursor(doc) {
  const breaks = $$('.wd-sectionbreak', doc.body);
  if (!breaks.length) return 0;
  const blk = curBlk(doc);
  if (!blk) return 0;
  let idx = 0;
  for (let i = 0; i < breaks.length; i++) {
    if (breaks[i].compareDocumentPosition(blk) & 4) idx++;
  }
  return idx;
}
function ensureSectionCount(doc, n) {
  const hf = ensureHf(doc);
  while (hf.sections.length <= n) {
    hf.sections.push({ linkToPrev: true, header: { default: '', first: '', even: '' }, footer: { default: '', first: '', even: '' } });
  }
  return hf.sections[n];
}
export function resolveHfText(doc, secIdx, kind, slot) {
  const hf = ensureHf(doc);
  let i = clamp(secIdx, 0, hf.sections.length - 1);
  while (i > 0 && hf.sections[i].linkToPrev) i--;
  const sec = hf.sections[i];
  const map = (sec && sec[kind]) || {};
  return map[slot] != null && map[slot] !== '' ? map[slot] : (slot !== 'default' ? (map.default || '') : '');
}
export function hfSlotForPage(doc, pageIdx, secLocalPageIdx) {
  const hf = ensureHf(doc);
  const pNum = pageIdx + 1;
  if (hf.differentFirst && (secLocalPageIdx === 0 || pageIdx === 0)) return 'first';
  if (hf.differentOddEven && (pNum % 2 === 0)) return 'even';
  return 'default';
}
export function formatHfPreview(text, pageNum, totalPages) {
  if (!text) return '';
  const d = new Date();
  const dt = (d.getDate() < 10 ? '0' : '') + d.getDate() + '/' + (d.getMonth() + 1 < 10 ? '0' : '') + (d.getMonth() + 1) + '/' + d.getFullYear();
  return String(text).split('{PAGE}').join(String(pageNum)).split('{NUMPAGES}').join(String(totalPages)).split('{DATE}').join(dt);
}
export function renderPageHfFrames(doc, frames, pageH, gap) {
  ensureWordStyles();
  const hf = ensureHf(doc);
  const total = frames.length;
  const secBreaks = $$('.wd-sectionbreak', doc.body);
  const relTop = el => { let y = 0, e = el; while (e && e !== doc.body) { y += e.offsetTop; e = e.offsetParent; } return y; };
  const secPages = secBreaks.map(sb => Math.floor(relTop(sb) / (pageH + gap)));

  const hPx = Math.max(4, Math.round((hf.headerDist != null ? hf.headerDist : 1.25) * PX_PER_CM));
  const fPx = Math.max(4, Math.round((hf.footerDist != null ? hf.footerDist : 1.25) * PX_PER_CM));
  const padX = Math.round((doc.marg && doc.marg[3]) || 96);
  const padR = Math.round((doc.marg && doc.marg[1]) || 96);

  for (let i = 0; i < total; i++) {
    const f = frames[i];
    let secIdx = 0;
    let secStartPg = 0;
    for (let s = 0; s < secPages.length; s++) {
      if (i > secPages[s]) { secIdx++; secStartPg = secPages[s] + 1; }
    }
    ensureSectionCount(doc, secIdx);
    const slot = hfSlotForPage(doc, i, i - secStartPg);
    const hText = formatHfPreview(resolveHfText(doc, secIdx, 'header', slot), i + 1, total);
    const fText = formatHfPreview(resolveHfText(doc, secIdx, 'footer', slot), i + 1, total);

    let hd = f.querySelector('.wd-hf-head');
    if (!hd) { hd = h('div.wd-hf-head', { title: 'Bấm để sửa Đầu trang' }); hd.addEventListener('click', () => enterHfEdit(doc, 'header', secIdx, slot)); f.appendChild(hd); }
    hd.style.top = hPx + 'px'; hd.style.paddingLeft = padX + 'px'; hd.style.paddingRight = padR + 'px';
    hd.textContent = hText;

    let ft = f.querySelector('.wd-hf-foot');
    if (!ft) { ft = h('div.wd-hf-foot', { title: 'Bấm để sửa Chân trang' }); ft.addEventListener('click', () => enterHfEdit(doc, 'footer', secIdx, slot)); f.appendChild(ft); }
    ft.style.bottom = fPx + 'px'; ft.style.paddingLeft = padX + 'px'; ft.style.paddingRight = padR + 'px';
    ft.textContent = fText;
  }
}
export function setHfOption(doc, key, val, secIdx) {
  const hf = ensureHf(doc);
  if (key === 'differentFirst') hf.differentFirst = !!val;
  else if (key === 'differentOddEven') hf.differentOddEven = !!val;
  else if (key === 'headerDist') hf.headerDist = clamp(parseFloat(val) || 0, 0, 10);
  else if (key === 'footerDist') hf.footerDist = clamp(parseFloat(val) || 0, 0, 10);
  else if (key === 'linkToPrev') {
    const si = secIdx != null ? secIdx : sectionIndexAtCursor(doc);
    if (si === 0) { toast('Phần đầu tiên không có phần trước để liên kết'); return; }
    const sec = ensureSectionCount(doc, si);
    sec.linkToPrev = !!val;
  }
  doc.markDirty(); doc.updatePages(); doc.refreshUi();
}
export function setHfText(doc, kind, slot, text, secIdx) {
  const hf = ensureHf(doc);
  const si = secIdx != null ? secIdx : (doc._hfSecIdx != null ? doc._hfSecIdx : sectionIndexAtCursor(doc));
  const sec = ensureSectionCount(doc, si);
  if (si > 0 && sec.linkToPrev) sec.linkToPrev = false;
  sec[kind][slot || 'default'] = text;
  if (si === 0 && (slot || 'default') === 'default') doc['_' + kind] = text;
  doc.markDirty(); doc.updatePages(); doc.refreshUi();
}
export function insertSectionBreak(doc) {
  undoCmd(doc, 'Ngắt phần', () => {
    const sb = h('div.wd-sectionbreak', { contenteditable: 'false' });
    const blk = curBlk(doc);
    if (blk && blk.parentNode === doc.body) {
      doc.body.insertBefore(sb, blk.nextSibling);
      if (!sb.nextSibling) doc.body.appendChild(doc.para(''));
    } else {
      doc.body.appendChild(sb); doc.body.appendChild(doc.para(''));
    }
    const cnt = $$('.wd-sectionbreak', doc.body).length;
    ensureSectionCount(doc, cnt);
  });
  toast('Đã chèn Ngắt phần (Section Break)');
}
export function enterHfEdit(doc, which, secIdx, slot) {
  ensureWordStyles();
  ensureHf(doc);
  doc._hfEdit = which || 'header';
  doc._hfSecIdx = secIdx != null ? secIdx : sectionIndexAtCursor(doc);
  doc._hfSlot = slot || (doc.hf.differentFirst && doc._hfSecIdx === 0 ? 'default' : 'default');
  const existing = $('.wd-hf-editor', doc.el);
  if (existing) existing.remove();

  const kindSel = h('select', [['header', 'Đầu trang'], ['footer', 'Chân trang']].map(x => h('option', { value: x[0] }, x[1])));
  kindSel.value = doc._hfEdit;
  const slotSel = h('select', [['default', 'Mặc định / Trang lẻ'], ['first', 'Trang đầu (First)'], ['even', 'Trang chẵn (Even)']].map(x => h('option', { value: x[0] }, x[1])));
  slotSel.value = doc._hfSlot;
  const inp = h('input.wd-hf-inp', { placeholder: 'Nhập nội dung (hỗ trợ {PAGE}, {NUMPAGES}, {DATE})...' });

  const syncInp = () => {
    doc._hfEdit = kindSel.value;
    doc._hfSlot = slotSel.value;
    const sec = ensureSectionCount(doc, doc._hfSecIdx);
    inp.value = sec[doc._hfEdit][doc._hfSlot] || '';
  };
  syncInp();
  kindSel.addEventListener('change', syncInp);
  slotSel.addEventListener('change', syncInp);
  inp.addEventListener('input', () => setHfText(doc, doc._hfEdit, doc._hfSlot, inp.value, doc._hfSecIdx));

  const insTok = tok => { inp.value += tok; setHfText(doc, doc._hfEdit, doc._hfSlot, inp.value, doc._hfSecIdx); inp.focus(); };
  const bar = h('div.wd-hf-editor',
    h('b', 'Phần ' + (doc._hfSecIdx + 1) + ':'),
    kindSel, slotSel, inp,
    h('button.btn', { onclick: () => insTok('{PAGE}') }, '+ Số trang'),
    h('button.btn', { onclick: () => insTok('{NUMPAGES}') }, '+ Tổng trang'),
    h('button.btn', { onclick: () => insTok('{DATE}') }, '+ Ngày'),
    h('button.btn.primary', { onclick: () => exitHfEdit(doc) }, 'Đóng')
  );
  doc.el.insertBefore(bar, doc.mainEl);
  if (doc.updateContextualTabs) { doc.updateContextualTabs(true, 'hfdesign'); }
}
export function exitHfEdit(doc) {
  doc._hfEdit = null;
  const bar = $('.wd-hf-editor', doc.el);
  if (bar) bar.remove();
  if (doc.updateContextualTabs) doc.updateContextualTabs(true);
  doc.updatePages();
  doc.focus && doc.focus();
}

// ================================================================ #31 TABLE ADVANCED OPERATIONS
function curCell() {
  let n = window.getSelection().anchorNode;
  if (n && n.nodeType === 3) n = n.parentElement;
  return n && n.closest ? n.closest('td,th') : null;
}
export function buildTableGrid(table) {
  const rows = Array.prototype.slice.call(table.rows || []);
  const grid = [];
  const occ = {};
  let maxC = 0;
  for (let r = 0; r < rows.length; r++) {
    grid[r] = [];
    const cells = Array.prototype.slice.call(rows[r].children);
    let c = 0;
    for (let i = 0; i < cells.length; i++) {
      while (occ[r + ',' + c]) { grid[r][c] = occ[r + ',' + c]; c++; }
      const td = cells[i];
      const cs = td.colSpan || 1, rs = td.rowSpan || 1;
      const entry = { cell: td, r, c, cs, rs };
      for (let dr = 0; dr < rs; dr++) {
        for (let dc = 0; dc < cs; dc++) {
          if (dr === 0 && dc === 0) grid[r][c] = entry;
          else occ[(r + dr) + ',' + (c + dc)] = entry;
        }
      }
      c += cs;
      if (c > maxC) maxC = c;
    }
    while (occ[r + ',' + c]) { grid[r][c] = occ[r + ',' + c]; c++; if (c > maxC) maxC = c; }
  }
  return { grid, rows, maxC };
}
function selectedCellsInTable(doc, table) {
  if (doc._selTableCells && doc._selTableCells.length) {
    const valid = doc._selTableCells.filter(c => table.contains(c));
    if (valid.length) return valid;
  }
  const sel = window.getSelection();
  if (sel.rangeCount) {
    const r = sel.getRangeAt(0);
    const hits = [];
    Array.prototype.forEach.call(table.querySelectorAll('td,th'), td => {
      try {
        if (r.intersectsNode ? r.intersectsNode(td) : false) hits.push(td);
      } catch (e) {}
    });
    if (hits.length > 1) return hits;
  }
  const c = curCell();
  return c && table.contains(c) ? [c] : [];
}
export function tableMergeCells(doc, explicitCells) {
  const cell = (explicitCells && explicitCells[0]) || curCell();
  if (!cell) return toast('Đặt con trỏ vào trong bảng trước', 'err');
  const table = cell.closest('table');
  let targets = explicitCells && explicitCells.length ? explicitCells : selectedCellsInTable(doc, table);
  if (targets.length < 2) {
    const nx = cell.nextElementSibling;
    if (nx) targets = [cell, nx];
    else {
      const tr = cell.closest('tr');
      const nextTr = tr && tr.nextElementSibling;
      const { grid } = buildTableGrid(table);
      let pos = null;
      for (let r = 0; r < grid.length; r++) for (let c = 0; c < grid[r].length; c++) if (grid[r][c] && grid[r][c].cell === cell) { pos = grid[r][c]; break; }
      if (pos && nextTr && grid[pos.r + pos.rs] && grid[pos.r + pos.rs][pos.c]) targets = [cell, grid[pos.r + pos.rs][pos.c].cell];
    }
  }
  if (targets.length < 2) return toast('Chọn ít nhất 2 ô để gộp (hoặc có ô kế bên)', 'err');
  undoCmd(doc, 'Gộp ô', () => {
    const { grid } = buildTableGrid(table);
    let minR = 1e9, maxR = -1, minC = 1e9, maxC = -1;
    const set = [];
    for (let r = 0; r < grid.length; r++) {
      for (let c = 0; c < grid[r].length; c++) {
        const e = grid[r][c];
        if (e && targets.indexOf(e.cell) >= 0) {
          if (set.indexOf(e.cell) < 0) set.push(e.cell);
          if (r < minR) minR = r; if (r > maxR) maxR = r;
          if (c < minC) minC = c; if (c > maxC) maxC = c;
        }
      }
    }
    const master = grid[minR][minC].cell;
    const contents = [];
    set.forEach(td => {
      const txt = td.innerHTML.replace(/^<br\s*\/?>$/i, '').trim();
      if (txt) contents.push(txt);
      if (td !== master) td.remove();
    });
    master.colSpan = maxC - minC + 1;
    master.rowSpan = maxR - minR + 1;
    master.innerHTML = contents.length ? contents.join(' ') : '<br>';
    doc._selTableCells = null;
  });
}
export async function tableSplitCells(doc, numCols, numRows) {
  const cell = curCell();
  if (!cell) return toast('Đặt con trỏ vào ô cần tách', 'err');
  let cols = numCols, rows = numRows;
  if (cols == null || rows == null) {
    const v = await formDlg('Tách ô', [
      { key: 'cols', type: 'number', label: 'Số cột', value: cell.colSpan > 1 ? cell.colSpan : 2, min: 1, max: 12 },
      { key: 'rows', type: 'number', label: 'Số hàng', value: cell.rowSpan > 1 ? cell.rowSpan : 1, min: 1, max: 12 }
    ]);
    if (!v) return;
    cols = Math.max(1, parseInt(v.cols, 10) || 1);
    rows = Math.max(1, parseInt(v.rows, 10) || 1);
  }
  const table = cell.closest('table');
  const tr = cell.closest('tr');
  undoCmd(doc, 'Tách ô', () => {
    const oldCs = cell.colSpan || 1;
    const oldRs = cell.rowSpan || 1;
    const tag = cell.tagName.toLowerCase();
    // 1) Horizontal split
    if (cols > 1) {
      if (oldCs >= cols && oldCs % cols === 0) {
        const each = oldCs / cols;
        cell.colSpan = each;
        let after = cell;
        for (let k = 1; k < cols; k++) {
          const nc = h(tag, { html: '<br>' });
          if (each > 1) nc.colSpan = each;
          tr.insertBefore(nc, after.nextSibling);
          after = nc;
        }
      } else {
        // Expand other rows at same logical column so table remains aligned
        const { grid } = buildTableGrid(table);
        let myCol = 0;
        for (let c = 0; c < grid[tr.rowIndex].length; c++) { if (grid[tr.rowIndex][c].cell === cell) { myCol = c; break; } }
        const extra = cols - oldCs;
        if (extra > 0) {
          const seen = [];
          for (let r = 0; r < grid.length; r++) {
            const e = grid[r][myCol];
            if (e && e.cell !== cell && seen.indexOf(e.cell) < 0) {
              seen.push(e.cell);
              e.cell.colSpan = (e.cell.colSpan || 1) + extra;
            }
          }
        }
        cell.colSpan = 1;
        let after = cell;
        for (let k = 1; k < cols; k++) {
          const nc = h(tag, { html: '<br>' });
          tr.insertBefore(nc, after.nextSibling);
          after = nc;
        }
      }
    }
    // 2) Vertical split
    if (rows > 1) {
      if (oldRs >= rows) {
        const eachRs = Math.floor(oldRs / rows);
        cell.rowSpan = eachRs;
        for (let k = 1; k < rows; k++) {
          const targetRow = table.rows[tr.rowIndex + k * eachRs];
          if (targetRow) {
            const nc = h(tag, { html: '<br>' });
            if (eachRs > 1 && k === rows - 1) nc.rowSpan = oldRs - eachRs * (rows - 1);
            targetRow.appendChild(nc);
          }
        }
      } else {
        const extraR = rows - oldRs;
        Array.prototype.forEach.call(tr.children, sib => {
          if (sib !== cell) sib.rowSpan = (sib.rowSpan || 1) + extraR;
        });
        cell.rowSpan = 1;
        let afterTr = tr;
        for (let k = 1; k < rows; k++) {
          const nr = h('tr');
          for (let j = 0; j < cols; j++) nr.appendChild(h(tag, { html: '<br>' }));
          afterTr.parentNode.insertBefore(nr, afterTr.nextSibling);
          afterTr = nr;
        }
      }
    }
  });
}
export function tableSplitTable(doc) {
  const cell = curCell();
  if (!cell) return toast('Đặt con trỏ vào hàng muốn tách bảng', 'err');
  const tr = cell.closest('tr'), table = cell.closest('table');
  const rows = Array.prototype.slice.call(table.rows);
  const ri = rows.indexOf(tr);
  undoCmd(doc, 'Chia bảng', () => {
    const sep = h('p', { html: '<br>' });
    if (ri <= 0) {
      table.parentNode.insertBefore(sep, table);
      return;
    }
    const newTbl = h('table', { className: table.className });
    const st = table.getAttribute('data-tbl-style');
    if (st) newTbl.setAttribute('data-tbl-style', st);
    const tb = h('tbody');
    for (let i = ri; i < rows.length; i++) tb.appendChild(rows[i]);
    newTbl.appendChild(tb);
    table.parentNode.insertBefore(sep, table.nextSibling);
    table.parentNode.insertBefore(newTbl, sep.nextSibling);
  });
}
export function tableAutoFit(doc, mode) {
  const cell = curCell();
  if (!cell) return toast('Đặt con trỏ vào trong bảng', 'err');
  const table = cell.closest('table');
  undoCmd(doc, 'AutoFit bảng', () => {
    if (mode === 'content') {
      table.style.width = 'auto';
      table.style.tableLayout = 'auto';
      Array.prototype.forEach.call(table.querySelectorAll('td,th'), c => { c.style.width = ''; });
    } else if (mode === 'window') {
      table.style.width = '100%';
      table.style.tableLayout = 'auto';
    } else if (mode === 'fixed') {
      const ncol = table.rows[0] ? table.rows[0].children.length : 1;
      const pct = Math.floor(100 / Math.max(1, ncol)) + '%';
      table.style.width = '100%';
      table.style.tableLayout = 'fixed';
      Array.prototype.forEach.call(table.querySelectorAll('td,th'), c => { if (!c.style.width) c.style.width = pct; });
    }
  });
}
export function tableRepeatHeader(doc) {
  const cell = curCell();
  if (!cell) return toast('Đặt con trỏ vào hàng tiêu đề của bảng', 'err');
  const tr = cell.closest('tr');
  const on = tr.getAttribute('data-tbl-header') !== '1';
  undoCmd(doc, 'Lặp hàng tiêu đề', () => {
    if (on) {
      tr.setAttribute('data-tbl-header', '1');
      tr.classList.add('wd-tbl-header');
      const curIdx = Array.prototype.indexOf.call(tr.children, cell);
      Array.prototype.forEach.call(Array.prototype.slice.call(tr.children), c => {
        if (c.tagName !== 'TH') {
          const th = h('th', { html: c.innerHTML });
          if (c.colSpan > 1) th.colSpan = c.colSpan;
          if (c.rowSpan > 1) th.rowSpan = c.rowSpan;
          if (c.getAttribute('style')) th.setAttribute('style', c.getAttribute('style'));
          c.parentNode.replaceChild(th, c);
        }
      });
      const nc = tr.children[curIdx];
      if (nc) { try { const r = document.createRange(); r.selectNodeContents(nc); r.collapse(true); const s = window.getSelection(); s.removeAllRanges(); s.addRange(r); } catch (e) {} }
    } else {
      tr.removeAttribute('data-tbl-header');
      tr.classList.remove('wd-tbl-header');
    }
  });
  toast(on ? 'Đã bật lặp hàng tiêu đề khi sang trang' : 'Đã tắt lặp hàng tiêu đề');
}
export function tableAlign9(doc, hAlign, vAlign) {
  const cell = curCell();
  if (!cell) return toast('Đặt con trỏ vào trong bảng', 'err');
  const table = cell.closest('table');
  const cells = selectedCellsInTable(doc, table);
  runCmd(doc, () => {
    cells.forEach(c => {
      if (hAlign) c.style.textAlign = hAlign;
      if (vAlign) c.style.verticalAlign = vAlign;
    });
  });
}
export function tableTextDir(doc, dir) {
  const cell = curCell();
  if (!cell) return toast('Đặt con trỏ vào trong bảng', 'err');
  const order = ['', 'tbRl', 'btLr'];
  const cur = cell.getAttribute('data-text-dir') || '';
  const next = dir != null ? dir : order[(order.indexOf(cur) + 1) % order.length];
  runCmd(doc, () => {
    if (!next) {
      cell.removeAttribute('data-text-dir');
      cell.style.webkitWritingMode = ''; cell.style.writingMode = '';
      cell.style.webkitTransform = ''; cell.style.transform = '';
    } else {
      cell.setAttribute('data-text-dir', next);
      cell.style.webkitWritingMode = 'vertical-rl'; cell.style.writingMode = 'vertical-rl';
      if (next === 'btLr') { cell.style.webkitTransform = 'rotate(180deg)'; cell.style.transform = 'rotate(180deg)'; }
      else { cell.style.webkitTransform = ''; cell.style.transform = ''; }
    }
  });
}
function numValOfCell(td) {
  if (!td) return NaN;
  const s = (td.textContent || '').trim().replace(/,/g, '');
  if (!s) return NaN;
  const n = Number(s);
  return isFinite(n) ? n : NaN;
}
function parseA1(ref) {
  const m = /^([A-Z]+)(\d+)$/i.exec(ref.trim());
  if (!m) return null;
  let col = 0; const letters = m[1].toUpperCase();
  for (let i = 0; i < letters.length; i++) col = col * 26 + (letters.charCodeAt(i) - 64);
  return { r: parseInt(m[2], 10) - 1, c: col - 1 };
}
export function evalTableFormula(table, cell, formulaStr) {
  const { grid } = buildTableGrid(table);
  let pos = { r: 0, c: 0 };
  for (let r = 0; r < grid.length; r++) {
    for (let c = 0; c < grid[r].length; c++) {
      if (grid[r][c] && grid[r][c].cell === cell) { pos = { r, c }; break; }
    }
  }
  const collectDir = dir => {
    const vals = [];
    if (dir === 'ABOVE') { for (let r = pos.r - 1; r >= 0; r--) { const v = numValOfCell(grid[r] && grid[r][pos.c] && grid[r][pos.c].cell); if (isFinite(v)) vals.push(v); } }
    else if (dir === 'BELOW') { for (let r = pos.r + 1; r < grid.length; r++) { const v = numValOfCell(grid[r] && grid[r][pos.c] && grid[r][pos.c].cell); if (isFinite(v)) vals.push(v); } }
    else if (dir === 'LEFT') { for (let c = pos.c - 1; c >= 0; c--) { const v = numValOfCell(grid[pos.r] && grid[pos.r][c] && grid[pos.r][c].cell); if (isFinite(v)) vals.push(v); } }
    else if (dir === 'RIGHT') { const row = grid[pos.r] || []; for (let c = pos.c + 1; c < row.length; c++) { const v = numValOfCell(row[c] && row[c].cell); if (isFinite(v)) vals.push(v); } }
    return vals;
  };
  const collectArg = argStr => {
    const vals = [];
    argStr.split(',').forEach(part => {
      const p = part.trim().toUpperCase();
      if (p === 'ABOVE' || p === 'BELOW' || p === 'LEFT' || p === 'RIGHT') { collectDir(p).forEach(x => vals.push(x)); return; }
      const rng = /^([A-Z]+\d+):([A-Z]+\d+)$/i.exec(p);
      if (rng) {
        const a = parseA1(rng[1]), b = parseA1(rng[2]);
        if (a && b) for (let r = Math.min(a.r, b.r); r <= Math.max(a.r, b.r); r++) for (let c = Math.min(a.c, b.c); c <= Math.max(a.c, b.c); c++) {
          const v = numValOfCell(grid[r] && grid[r][c] && grid[r][c].cell); if (isFinite(v)) vals.push(v);
        }
        return;
      }
      const single = parseA1(p);
      if (single) { const v = numValOfCell(grid[single.r] && grid[single.r][single.c] && grid[single.r][single.c].cell); if (isFinite(v)) vals.push(v); return; }
      const num = Number(p);
      if (isFinite(num)) vals.push(num);
    });
    return vals;
  };
  let expr = String(formulaStr || '').trim().replace(/^=/, '');
  expr = expr.replace(/\b(SUM|AVERAGE|AVG|COUNT|MIN|MAX|PRODUCT)\s*\(([^)]*)\)/gi, (_, fn, arg) => {
    const vals = collectArg(arg);
    const f = fn.toUpperCase();
    if (!vals.length) return '0';
    if (f === 'SUM') return String(vals.reduce((a, b) => a + b, 0));
    if (f === 'AVERAGE' || f === 'AVG') return String(vals.reduce((a, b) => a + b, 0) / vals.length);
    if (f === 'COUNT') return String(vals.length);
    if (f === 'MIN') return String(Math.min.apply(null, vals));
    if (f === 'MAX') return String(Math.max.apply(null, vals));
    if (f === 'PRODUCT') return String(vals.reduce((a, b) => a * b, 1));
    return '0';
  });
  expr = expr.replace(/\b([A-Z]+\d+)\b/gi, m => {
    const p = parseA1(m);
    const v = p ? numValOfCell(grid[p.r] && grid[p.r][p.c] && grid[p.r][p.c].cell) : NaN;
    return isFinite(v) ? String(v) : '0';
  });
  if (!/^[\d+\-*/().\s]+$/.test(expr)) return 0;
  try {
    const res = Function('return (' + expr + ')')();
    return typeof res === 'number' && isFinite(res) ? Math.round(res * 10000) / 10000 : 0;
  } catch (e) { return 0; }
}
export function applyTableFormula(doc, cell, formulaStr, fmt) {
  const table = cell.closest('table');
  const val = evalTableFormula(table, cell, formulaStr);
  let disp = String(val);
  if (fmt === '#,##0') disp = Math.round(val).toLocaleString('en-US');
  else if (fmt === '#,##0.00') disp = val.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  else if (fmt === '0%') disp = Math.round(val * 100) + '%';
  undoCmd(doc, 'Công thức bảng', () => {
    cell.innerHTML = '<span class="wd-tbl-formula" data-formula="' + esc(formulaStr) + '" data-fmt="' + esc(fmt || '') + '">' + esc(disp) + '</span>';
  });
  return val;
}
export async function tableFormulaDialog(doc) {
  const cell = curCell();
  if (!cell) return toast('Đặt con trỏ vào ô bảng cần tính công thức', 'err');
  const table = cell.closest('table');
  const { grid } = buildTableGrid(table);
  let hasAbove = false;
  for (let r = 0; r < grid.length; r++) {
    for (let c = 0; c < grid[r].length; c++) {
      if (grid[r][c] && grid[r][c].cell === cell && r > 0 && isFinite(numValOfCell(grid[r - 1][c] && grid[r - 1][c].cell))) hasAbove = true;
    }
  }
  const existing = cell.querySelector('.wd-tbl-formula');
  const defF = existing ? existing.getAttribute('data-formula') : (hasAbove ? '=SUM(ABOVE)' : '=SUM(LEFT)');
  const v = await formDlg('Công thức Bảng', [
    { key: 'formula', label: 'Công thức (vd: =SUM(ABOVE), =AVERAGE(LEFT), =A1+B1)', value: defF },
    { key: 'fmt', type: 'select', label: 'Định dạng số', value: '', options: [['', 'Mặc định'], ['#,##0', '#,##0'], ['#,##0.00', '#,##0.00'], ['0%', '0%']] }
  ]);
  if (!v || !v.formula) return;
  applyTableFormula(doc, cell, v.formula, v.fmt);
}
export const TABLE_STYLES = [
  { id: 'TableGrid', name: 'Lưới bảng (Table Grid)', cls: 'wd-tbl-grid', head: '#4472c4' },
  { id: 'GridTableLight', name: 'Lưới nhạt (Light Grid)', cls: 'grid-plain', head: '#d9e1f2' },
  { id: 'GridTable4Accent1', name: 'Xanh dương (Accent 1)', cls: 'wd-tbl-blue', head: '#4472c4' },
  { id: 'GridTable4Accent6', name: 'Xanh lá (Accent 6)', cls: 'wd-tbl-green', head: '#548235' },
  { id: 'GridTable4Accent2', name: 'Cam (Accent 2)', cls: 'wd-tbl-orange', head: '#ed7d31' },
  { id: 'GridTable5Dark', name: 'Tối (Dark)', cls: 'wd-tbl-dark', head: '#262626' },
  { id: 'ListTable4', name: 'Sọc ngựa vằn (Zebra)', cls: 'wd-tbl-zebra', head: '#4472c4' }
];
export function applyTableStyle(doc, styleId) {
  ensureWordStyles();
  const cell = curCell();
  if (!cell) return toast('Đặt con trỏ vào trong bảng', 'err');
  const table = cell.closest('table');
  const def = TABLE_STYLES.find(s => s.id === styleId || s.cls === styleId) || TABLE_STYLES[0];
  undoCmd(doc, 'Kiểu bảng', () => {
    TABLE_STYLES.forEach(s => table.classList.remove(s.cls));
    table.classList.add(def.cls);
    table.setAttribute('data-tbl-style', def.id);
  });
}
export function toggleTableOption(doc, opt) {
  ensureWordStyles();
  const cell = curCell();
  if (!cell) return;
  const table = cell.closest('table');
  const clsMap = { total: 'wd-tbl-total', banded: 'wd-tbl-banded', firstCol: 'wd-tbl-firstcol' };
  undoCmd(doc, 'Tùy chọn bảng', () => {
    if (opt === 'header' && table.rows[0]) {
      const hasTh = !!table.rows[0].querySelector('th');
      const curIdx = Array.prototype.indexOf.call(table.rows[0].children, cell);
      Array.prototype.forEach.call(Array.prototype.slice.call(table.rows[0].children), c => {
        const nc = h(hasTh ? 'td' : 'th', { html: c.innerHTML });
        if (c.colSpan > 1) nc.colSpan = c.colSpan;
        if (c.rowSpan > 1) nc.rowSpan = c.rowSpan;
        if (c.getAttribute('style')) nc.setAttribute('style', c.getAttribute('style'));
        c.parentNode.replaceChild(nc, c);
      });
      const rep = curIdx >= 0 && table.rows[0].children[curIdx];
      if (rep) { try { const r = document.createRange(); r.selectNodeContents(rep); r.collapse(true); const s = window.getSelection(); s.removeAllRanges(); s.addRange(r); } catch (e) {} }
    } else if (clsMap[opt]) {
      table.classList.toggle(clsMap[opt]);
    }
  });
}

// ================================================================ P1 #2 STYLES PANE
export function syncCustomStylesCss(doc) {
  if (!doc || !doc.el) return;
  doc.el.id = doc.el.id || ('wd' + Math.random().toString(36).slice(2, 9));
  let st = doc.el.querySelector('.wd-custom-styles');
  if (!st) { st = document.createElement('style'); st.className = 'wd-custom-styles'; doc.el.appendChild(st); }
  const rules = (doc.customStyles || []).map(cs => {
    const sel = '#' + doc.el.id + ' .wd-body [data-style="' + cs.name.replace(/"/g, '\\"') + '"]';
    const props = [];
    if (cs.font) props.push('font-family:"' + cs.font + '"');
    if (cs.size) props.push('font-size:' + cs.size + 'pt');
    if (cs.color) props.push('color:' + cs.color);
    if (cs.bold) props.push('font-weight:bold');
    if (cs.italic) props.push('font-style:italic');
    if (cs.underline) props.push('text-decoration:underline');
    if (cs.align) props.push('text-align:' + cs.align);
    if (cs.before != null && cs.before !== '') props.push('margin-top:' + cs.before + 'pt');
    if (cs.after != null && cs.after !== '') props.push('margin-bottom:' + cs.after + 'pt');
    return sel + '{' + props.join(';') + '}';
  });
  st.textContent = rules.join('\n');
}
export function applyCustomOrBuiltInStyle(doc, name, builtInStyles, applyBuiltIn) {
  const cs = (doc.customStyles || []).find(s => s.name === name);
  if (!cs) return applyBuiltIn(doc, name);
  undoCmd(doc, 'Áp dụng kiểu ' + name, () => {
    selBlks(doc).forEach(b => {
      b.className = ''; b.removeAttribute('data-ps');
      b.setAttribute('data-style', cs.name);
    });
    syncCustomStylesCss(doc);
  });
}
export function upsertCustomStyle(doc, def) {
  doc.customStyles = doc.customStyles || [];
  const idx = doc.customStyles.findIndex(s => s.name === def.name);
  if (idx >= 0) doc.customStyles[idx] = Object.assign({}, doc.customStyles[idx], def);
  else doc.customStyles.push(Object.assign({}, def));
  syncCustomStylesCss(doc);
  doc.markDirty();
  doc.updatePages && doc.updatePages();
}
export function deleteCustomStyle(doc, name) {
  doc.customStyles = (doc.customStyles || []).filter(s => s.name !== name);
  $$('[data-style="' + name + '"]', doc.body).forEach(el => el.removeAttribute('data-style'));
  syncCustomStylesCss(doc);
  doc.markDirty();
}
export function stylesPane(doc, builtInStyles, applyBuiltIn, clearFmt) {
  ensureWordStyles();
  const old = $('.wd-pane.styles', doc.el);
  if (old) { old.remove(); return; }
  const pane = h('div.wd-pane.styles', h('div.pane-head', h('span.t', 'Quản lý Kiểu (Styles)'), h('button.pane-x', { onclick: () => pane.remove() }, ic('x', 16))));
  const body = h('div.pane-body');
  pane.appendChild(body);
  const openEditDlg = async existing => {
    const v = await formDlg(existing ? 'Sửa kiểu "' + existing.name + '"' : 'Tạo kiểu mới', [
      { key: 'name', label: 'Tên kiểu', value: existing ? existing.name : 'Kiểu mới 1' },
      { key: 'font', label: 'Phông chữ', value: (existing && existing.font) || 'Calibri' },
      { key: 'size', type: 'number', label: 'Cỡ chữ (pt)', value: (existing && existing.size) || 12 },
      { key: 'color', type: 'color', label: 'Màu chữ', value: (existing && existing.color) || '#2f5496' },
      { key: 'bold', type: 'checkbox', label: 'Đậm', value: existing ? !!existing.bold : true },
      { key: 'italic', type: 'checkbox', label: 'Nghiêng', value: existing ? !!existing.italic : false },
      { key: 'align', type: 'select', label: 'Căn lề', value: (existing && existing.align) || 'left', options: [['left', 'Trái'], ['center', 'Giữa'], ['right', 'Phải'], ['justify', 'Đều']] },
      { key: 'after', type: 'number', label: 'Cách sau (pt)', value: existing && existing.after != null ? existing.after : 6 }
    ]);
    if (!v || !v.name) return;
    upsertCustomStyle(doc, v);
    applyCustomOrBuiltInStyle(doc, v.name, builtInStyles, applyBuiltIn);
    draw();
  };
  const draw = () => {
    body.innerHTML = '';
    const actBar = h('div', { style: { display: 'flex', gap: '6px', marginBottom: '8px' } },
      h('button.btn.primary', { onclick: () => openEditDlg(null) }, '+ Tạo kiểu'),
      h('button.btn', { onclick: () => { clearFmt(doc); draw(); } }, 'Xóa định dạng')
    );
    body.appendChild(actBar);
    const curSt = doc.queryState ? doc.queryState().style : 'Normal';
    builtInStyles.forEach(s => {
      const row = h('div.wd-sty-row' + (curSt === s[0] ? '.on' : ''), h('span', s[1] + ' (' + s[0] + ')'));
      row.addEventListener('click', () => { applyBuiltIn(doc, s[0]); draw(); });
      body.appendChild(row);
    });
    if ((doc.customStyles || []).length) {
      body.appendChild(h('div.muted', { style: { margin: '8px 0 4px', fontWeight: '600' } }, 'Kiểu tùy chỉnh'));
      doc.customStyles.forEach(cs => {
        const row = h('div.wd-sty-row' + (curSt === cs.name ? '.on' : ''),
          h('span', { style: { fontWeight: cs.bold ? '700' : '400', fontStyle: cs.italic ? 'italic' : 'normal', color: cs.color || '#000' } }, cs.name),
          h('div.wd-sty-act',
            h('button.btn', { title: 'Sửa', onclick: e => { e.stopPropagation(); openEditDlg(cs); } }, 'Sửa'),
            h('button.btn', { title: 'Xóa', onclick: e => { e.stopPropagation(); deleteCustomStyle(doc, cs.name); draw(); } }, 'Xóa')
          )
        );
        row.addEventListener('click', () => { applyCustomOrBuiltInStyle(doc, cs.name, builtInStyles, applyBuiltIn); draw(); });
        body.appendChild(row);
      });
    }
  };
  draw();
  doc.el.appendChild(pane);
}

// ================================================================ P1 #4 CROSS-REFERENCE
export function collectCrossRefTargets(doc, type) {
  const list = [];
  if (type === 'heading') {
    $$('h1,h2,h3,h4,h5,h6', doc.body).forEach((el, i) => {
      if (!el.id) el.id = 'xref_h_' + (i + 1) + '_' + Math.random().toString(36).slice(2, 6);
      list.push({ id: el.id, label: el.textContent.trim() || ('Đầu đề ' + (i + 1)), el });
    });
  } else if (type === 'bookmark') {
    $$('.wd-bookmark, a[id]', doc.body).forEach((el, i) => {
      if (!el.id) el.id = 'xref_bm_' + (i + 1);
      list.push({ id: el.id, label: el.id + (el.textContent ? ' — ' + el.textContent.trim() : ''), el });
    });
  } else if (type === 'figure' || type === 'table') {
    const caps = $$('.wd-caption', doc.body).filter(c => {
      const lb = (c.getAttribute('data-label') || '').toLowerCase();
      return type === 'table' ? /bảng|table/.test(lb || c.textContent.toLowerCase()) : !/bảng|table/.test(lb || c.textContent.toLowerCase());
    });
    caps.forEach((el, i) => {
      if (!el.id) el.id = 'xref_' + type + '_' + (i + 1) + '_' + Math.random().toString(36).slice(2, 6);
      list.push({ id: el.id, label: el.textContent.trim(), el });
    });
    if (!caps.length && type === 'table') {
      $$('table', doc.body).forEach((el, i) => {
        if (!el.id) el.id = 'xref_tbl_' + (i + 1) + '_' + Math.random().toString(36).slice(2, 6);
        list.push({ id: el.id, label: 'Bảng ' + (i + 1), el });
      });
    }
  }
  return list;
}
function pageNumberOfEl(doc, el) {
  if (!el || !doc.pageH) return 1;
  let y = 0, e = el;
  while (e && e !== doc.body) { y += e.offsetTop || 0; e = e.offsetParent; }
  return Math.max(1, Math.floor(y / (doc.pageH + 24)) + 1);
}
export function insertCrossRef(doc, opts) {
  ensureWordStyles();
  const targets = collectCrossRefTargets(doc, opts.type);
  const t = targets.find(x => x.id === opts.targetId) || targets[0];
  if (!t) return toast('Không có mục đích nào phù hợp', 'err');
  let text = t.label;
  if (opts.insertAs === 'page') text = 'trang ' + pageNumberOfEl(doc, t.el);
  else if (opts.insertAs === 'aboveBelow') {
    const cur = curBlk(doc);
    const rel = cur && t.el ? (t.el.compareDocumentPosition(cur) & 4 ? 'trên' : 'dưới') : 'trên';
    text = rel;
  }
  const tag = opts.hyperlink !== false ? 'a' : 'span';
  const attrs = {
    'data-xref-type': opts.type || 'heading',
    'data-xref-target': t.id,
    'data-xref-as': opts.insertAs || 'text'
  };
  if (tag === 'a') attrs.href = '#' + t.id;
  const xref = h((tag === 'a' ? 'a' : 'span') + '.wd-xref', attrs, text);
  const sp = document.createTextNode('\u00a0');
  undoCmd(doc, 'Tham chiếu chéo', () => {
    const sel = window.getSelection();
    const r = (sel && sel.rangeCount && doc.body.contains(sel.getRangeAt(0).startContainer)) ? sel.getRangeAt(0) : null;
    if (r) {
      r.deleteContents();
      r.insertNode(sp);
      r.insertNode(xref);
      const nr = document.createRange();
      nr.setStartAfter(sp);
      nr.collapse(true);
      sel.removeAllRanges();
      sel.addRange(nr);
    } else {
      const p = curBlk(doc) || doc.para('');
      if (!p.parentNode) doc.body.appendChild(p);
      p.appendChild(xref);
      p.appendChild(sp);
    }
  });
}
function findTargetById(doc, tid) {
  if (!tid) return null;
  let el = null;
  try {
    const sel = (typeof CSS !== 'undefined' && CSS.escape) ? '#' + CSS.escape(tid) : '[id="' + String(tid).replace(/["\\]/g, '\\$&') + '"]';
    el = doc.body.querySelector(sel);
  } catch (e) {}
  if (el && doc.body.contains(el)) return el;
  const byAttr = Array.prototype.find.call(doc.body.querySelectorAll('[id]'), n => n.id === tid);
  if (byAttr) return byAttr;
  const target = document.getElementById(tid);
  return target && doc.body.contains(target) ? target : null;
}
export function updateCrossRefs(doc) {
  let cnt = 0;
  $$('.wd-xref', doc.body).forEach(x => {
    const href = x.getAttribute('href') || '';
    const tid = x.getAttribute('data-xref-target') || (href.indexOf('#') === 0 ? href.slice(1) : '');
    const asMode = x.getAttribute('data-xref-as') || 'text';
    const node = findTargetById(doc, tid);
    if (!node) return;
    if (asMode === 'page') x.textContent = 'trang ' + pageNumberOfEl(doc, node);
    else if (asMode === 'aboveBelow') x.textContent = (node.compareDocumentPosition(x) & 4) ? 'trên' : 'dưới';
    else if (asMode === 'text') x.textContent = node.textContent.trim() || x.textContent;
    cnt++;
  });
  return cnt;
}
export async function crossRefDialog(doc) {
  const typeSel = h('select.inp', [['heading', 'Đầu đề (Heading)'], ['bookmark', 'Dấu trang (Bookmark)'], ['figure', 'Hình ảnh'], ['table', 'Bảng biểu']].map(o => h('option', { value: o[0] }, o[1])));
  const asSel = h('select.inp', [['text', 'Văn bản / Tiêu đề'], ['page', 'Số trang'], ['aboveBelow', 'Trên / Dưới']].map(o => h('option', { value: o[0] }, o[1])));
  const tgtSel = h('select.inp');
  const hlChk = h('input', { type: 'checkbox' }); hlChk.checked = true;
  const fillTargets = () => {
    tgtSel.innerHTML = '';
    const list = collectCrossRefTargets(doc, typeSel.value);
    if (!list.length) tgtSel.appendChild(h('option', { value: '' }, '(Không có mục nào)'));
    else list.forEach(t => tgtSel.appendChild(h('option', { value: t.id }, t.label)));
  };
  typeSel.addEventListener('change', fillTargets);
  fillTargets();
  const res = await dialog({
    title: 'Tham chiếu chéo (Cross-reference)', width: 440,
    body: h('div.form',
      h('div.form-row', h('label.lbl', 'Loại tham chiếu'), typeSel),
      h('div.form-row', h('label.lbl', 'Chèn nội dung'), asSel),
      h('div.form-row', h('label.lbl', 'Mục đích'), tgtSel),
      h('label.chk', hlChk, h('span', 'Chèn dạng siêu liên kết'))
    ),
    buttons: [{ label: 'Chèn', primary: true, run: () => ({ type: typeSel.value, insertAs: asSel.value, targetId: tgtSel.value, hyperlink: hlChk.checked }) }, { label: 'Hủy', value: null }]
  });
  if (res && res.targetId) insertCrossRef(doc, res);
}

// ================================================================ P1 #6 DOCUMENT STYLE SETS
export const STYLE_SETS = [
  { id: 'office', name: 'Mặc định (Office)', font: 'Calibri', hFont: 'Calibri', accent: '#2f5496', line: '1.08', pAfter: '8pt', h1Size: '16pt' },
  { id: 'formal', name: 'Trang trọng', font: 'Times New Roman', hFont: 'Times New Roman', accent: '#1f3864', line: '1.15', pAfter: '6pt', h1Size: '15pt', upper: true },
  { id: 'modern', name: 'Hiện đại', font: 'Segoe UI', hFont: 'Segoe UI', accent: '#0f6cbd', line: '1.2', pAfter: '10pt', h1Size: '18pt' },
  { id: 'minimal', name: 'Tối giản', font: 'Arial', hFont: 'Arial', accent: '#333333', line: '1.25', pAfter: '8pt', h1Size: '14pt' },
  { id: 'classic', name: 'Cổ điển', font: 'Georgia', hFont: 'Georgia', accent: '#7f2f2f', line: '1.2', pAfter: '8pt', h1Size: '16pt' },
  { id: 'technical', name: 'Kỹ thuật', font: 'Tahoma', hFont: 'Consolas, Tahoma', accent: '#2e75b5', line: '1.15', pAfter: '6pt', h1Size: '15pt' },
  { id: 'sharp', name: 'Sắc nét', font: 'Calibri', hFont: 'Cambria', accent: '#7030a0', line: '1.15', pAfter: '10pt', h1Size: '17pt' },
  { id: 'distinctive', name: 'Ấn tượng', font: 'Verdana', hFont: 'Verdana', accent: '#c43e1c', line: '1.2', pAfter: '10pt', h1Size: '18pt' }
];
export function applyStyleSet(doc, setId) {
  const s = STYLE_SETS.find(x => x.id === setId) || STYLE_SETS[0];
  doc._styleSet = s.id;
  doc.el.id = doc.el.id || ('wd' + Math.random().toString(36).slice(2, 9));
  let st = doc.el.querySelector('.wd-styleset-style');
  if (!st) { st = document.createElement('style'); st.className = 'wd-styleset-style'; doc.el.appendChild(st); }
  const sc = '#' + doc.el.id + ' .wd-body';
  st.textContent = [
    sc + '{font-family:"' + s.font + '",sans-serif;line-height:' + s.line + '}',
    sc + ' p{margin-bottom:' + s.pAfter + '}',
    sc + ' h1{font-family:' + s.hFont + ';font-size:' + s.h1Size + ';color:' + s.accent + ';' + (s.upper ? 'text-transform:uppercase;' : '') + '}',
    sc + ' h2,' + sc + ' h3{font-family:' + s.hFont + ';color:' + s.accent + '}',
    sc + ' .wd-title{color:' + s.accent + ';font-family:' + s.hFont + '}'
  ].join('\n');
  doc.el.style.setProperty('--wd-accent', s.accent);
  doc.markDirty();
  doc.updatePages && doc.updatePages();
  doc.refreshUi && doc.refreshUi();
  toast('Đã áp dụng bộ kiểu: ' + s.name);
}

// ================================================================ P1 #12 OBJECT ALIGN / GROUP / ROTATE
export function selectWordObject(doc, el, multi) {
  ensureWordStyles();
  if (!el) {
    $$('.wd-selobj,.wd-selimg', doc.body).forEach(x => { x.classList.remove('wd-selobj'); x.classList.remove('wd-selimg'); });
    doc._selObj = null; doc._selImg = null; doc._selObjs = [];
    return;
  }
  if (!multi) {
    $$('.wd-selobj,.wd-selimg', doc.body).forEach(x => { x.classList.remove('wd-selobj'); x.classList.remove('wd-selimg'); });
    doc._selObjs = [el];
  } else {
    doc._selObjs = doc._selObjs || [];
    if (doc._selObjs.indexOf(el) < 0) doc._selObjs.push(el);
  }
  el.classList.add('wd-selobj');
  if (el.tagName === 'IMG') { el.classList.add('wd-selimg'); doc._selImg = el; }
  doc._selObj = el;
  doc.updateContextualTabs && doc.updateContextualTabs();
}
function targetObjs(doc) {
  if (doc._selObjs && doc._selObjs.length) return doc._selObjs.filter(x => doc.body.contains(x));
  if (doc._selObj && doc.body.contains(doc._selObj)) return [doc._selObj];
  if (doc._selImg && doc.body.contains(doc._selImg)) return [doc._selImg];
  return [];
}
export function alignObject(doc, dir) {
  const objs = targetObjs(doc);
  if (!objs.length) return toast('Chọn một ảnh, hình hoặc hộp văn bản trước', 'err');
  undoCmd(doc, 'Căn chỉnh đối tượng', () => {
    objs.forEach(o => {
      if (dir === 'left') { o.style.float = 'left'; o.style.display = ''; o.style.margin = '4px 12px 4px 0'; }
      else if (dir === 'right') { o.style.float = 'right'; o.style.display = ''; o.style.margin = '4px 0 4px 12px'; }
      else if (dir === 'center') { o.style.float = ''; o.style.display = 'block'; o.style.margin = '8px auto'; }
      else if (dir === 'top') { o.style.verticalAlign = 'top'; }
      else if (dir === 'middle') { o.style.verticalAlign = 'middle'; }
      else if (dir === 'bottom') { o.style.verticalAlign = 'bottom'; }
    });
  });
}
export function rotateObject(doc, mode) {
  const objs = targetObjs(doc);
  if (!objs.length) return toast('Chọn đối tượng cần xoay trước', 'err');
  undoCmd(doc, 'Xoay đối tượng', () => {
    objs.forEach(o => {
      let deg = parseFloat(o.getAttribute('data-rot')) || 0;
      let fx = o.getAttribute('data-flipx') === '1';
      let fy = o.getAttribute('data-flipy') === '1';
      if (mode === 'cw90') deg = (deg + 90) % 360;
      else if (mode === 'ccw90') deg = (deg + 270) % 360;
      else if (mode === 'flipH') fx = !fx;
      else if (mode === 'flipV') fy = !fy;
      else if (mode === 'reset') { deg = 0; fx = false; fy = false; }
      o.setAttribute('data-rot', String(deg));
      o.setAttribute('data-flipx', fx ? '1' : '0');
      o.setAttribute('data-flipy', fy ? '1' : '0');
      const tf = (deg ? 'rotate(' + deg + 'deg) ' : '') + (fx ? 'scaleX(-1) ' : '') + (fy ? 'scaleY(-1)' : '');
      o.style.webkitTransform = o.style.transform = tf.trim();
    });
  });
}
export function groupObjects(doc) {
  ensureWordStyles();
  const objs = targetObjs(doc);
  if (objs.length < 2) return toast('Giữ Ctrl và chọn ít nhất 2 đối tượng để nhóm', 'err');
  undoCmd(doc, 'Nhóm đối tượng', () => {
    const first = objs[0];
    const grp = h('div.wd-obj-group', { contenteditable: 'false' });
    first.parentNode.insertBefore(grp, first);
    objs.forEach(o => { o.classList.remove('wd-selobj'); o.classList.remove('wd-selimg'); grp.appendChild(o); });
    selectWordObject(doc, grp, false);
  });
}
export function ungroupObjects(doc) {
  const objs = targetObjs(doc);
  const grp = objs.find(o => o.classList && o.classList.contains('wd-obj-group'));
  if (!grp) return toast('Chọn một nhóm đối tượng để rã nhóm', 'err');
  undoCmd(doc, 'Rã nhóm đối tượng', () => {
    const par = grp.parentNode;
    const kidsList = Array.prototype.slice.call(grp.children);
    kidsList.forEach(k => par.insertBefore(k, grp));
    grp.remove();
    doc._selObjs = kidsList;
    doc._selObj = kidsList[0] || null;
    kidsList.forEach(k => k.classList.add('wd-selobj'));
  });
}
export function orderObject(doc, dir) {
  const objs = targetObjs(doc);
  if (!objs.length) return toast('Chọn đối tượng trước', 'err');
  undoCmd(doc, 'Thứ tự lớp', () => {
    objs.forEach(o => {
      const z = parseInt(o.style.zIndex, 10) || 1;
      o.style.position = o.style.position || 'relative';
      o.style.zIndex = String(Math.max(0, z + dir));
    });
  });
}

// ================================================================ P1 CAPTIONS & LIST OF FIGURES / TABLES
function insertBlockAfterCaret(doc, el, focusSelf) {
  const blk = curBlk(doc);
  if (blk && (blk.tagName === 'TD' || blk.tagName === 'TH')) {
    blk.appendChild(el);
  } else if (blk && blk.parentNode && doc.body.contains(blk)) {
    blk.parentNode.insertBefore(el, blk.nextSibling);
  } else {
    doc.body.appendChild(el);
  }
  let caretHost = focusSelf ? el : el.nextElementSibling;
  if (!focusSelf && (!caretHost || caretHost.getAttribute('contenteditable') === 'false')) {
    caretHost = doc.para('');
    el.parentNode.insertBefore(caretHost, el.nextSibling);
  }
  if (caretHost) {
    try {
      const r = document.createRange();
      r.selectNodeContents(caretHost);
      r.collapse(false);
      const s = window.getSelection();
      s.removeAllRanges();
      s.addRange(r);
    } catch (e) {}
  }
}
function matchCaptionLabel(cap, lbl) {
  const dl = cap.getAttribute('data-label') || '';
  return dl === lbl || (dl && dl.indexOf(lbl) >= 0) || cap.textContent.trim().indexOf(lbl) === 0;
}
export function insertCaption(doc, label, text) {
  ensureWordStyles();
  const lbl = label || 'Hình';
  const existing = $$('.wd-caption', doc.body).filter(c => matchCaptionLabel(c, lbl));
  const num = existing.length + 1;
  const id = 'cap_' + uid('c');
  const full = lbl + ' ' + num + (text ? ': ' + text : '');
  const cap = h('p.wd-caption', {
    id,
    'data-label': lbl,
    style: { textAlign: 'center', fontSize: '10pt', color: '#555' }
  }, h('i', full));
  undoCmd(doc, 'Chèn chú thích', () => insertBlockAfterCaret(doc, cap, true));
  return id;
}
export async function insertCaptionDialog(doc) {
  const v = await formDlg('Chèn chú thích (Caption)', [
    { key: 'label', type: 'select', label: 'Nhãn', value: 'Hình', options: [['Hình', 'Hình'], ['Bảng', 'Bảng'], ['Phương trình', 'Phương trình']] },
    { key: 'text', label: 'Mô tả', value: '' }
  ]);
  if (!v) return;
  insertCaption(doc, v.label, v.text);
}
export function insertListOfFigures(doc, label) {
  ensureWordStyles();
  const lbl = label || 'Hình';
  const caps = $$('.wd-caption', doc.body).filter(c => matchCaptionLabel(c, lbl));
  if (!caps.length) { toast('Chưa có chú thích "' + lbl + '" nào trong tài liệu', 'err'); return false; }
  const title = lbl === 'Bảng' ? 'Danh mục Bảng biểu' : 'Danh mục Hình ảnh';
  const lof = h('div.wd-lof', { 'data-label': lbl, contenteditable: 'false' }, h('div.wd-toc-title', title));
  caps.forEach((c, i) => {
    if (!c.id) c.id = 'cap_' + lbl + '_' + (i + 1);
    const pg = pageNumberOfEl(doc, c);
    lof.appendChild(h('div.wd-lof-item', h('span', c.textContent.trim()), h('span.wd-toc-dots'), h('span', String(pg))));
  });
  undoCmd(doc, title, () => insertBlockAfterCaret(doc, lof, false));
  return true;
}
export function updateAllTables(doc) {
  let updated = 0;
  $$('.wd-lof', doc.body).forEach(lof => {
    const lbl = lof.getAttribute('data-label') || 'Hình';
    const caps = $$('.wd-caption', doc.body).filter(c => matchCaptionLabel(c, lbl));
    const title = lbl === 'Bảng' ? 'Danh mục Bảng biểu' : 'Danh mục Hình ảnh';
    let inner = '<div class="wd-toc-title">' + esc(title) + '</div>';
    caps.forEach((c, i) => {
      inner += '<div class="wd-lof-item"><span>' + esc(c.textContent.trim()) + '</span><span class="wd-toc-dots"></span><span>' + pageNumberOfEl(doc, c) + '</span></div>';
    });
    lof.innerHTML = inner;
    updated++;
  });
  updated += updateCrossRefs(doc);
  $$('.wd-tbl-formula', doc.body).forEach(sp => {
    const cell = sp.closest('td,th'), tbl = sp.closest('table');
    if (cell && tbl) { sp.textContent = String(evalTableFormula(tbl, cell, sp.getAttribute('data-formula'))); updated++; }
  });
  doc.markDirty();
  toast('Đã cập nhật ' + updated + ' mục/trường');
  return updated;
}

// ================================================================ P1 TRACK CHANGES ENHANCED
export function setMarkupMode(doc, mode) {
  ensureWordStyles();
  doc.markupMode = mode || 'all';
  doc.body.classList.remove('wd-mk-all', 'wd-mk-simple', 'wd-mk-none', 'wd-mk-orig');
  doc.body.classList.add('wd-mk-' + doc.markupMode);
  doc.refreshUi && doc.refreshUi();
}
export function installTrackEnhanced(doc) {
  if (doc._trackHook2) return;
  doc._trackHook2 = true;
  doc.body.addEventListener('beforeinput', e => {
    if (!doc.trackChanges) return;
    const auth = esc(settings().userName || 'User');
    if (e.inputType === 'deleteContentBackward' || e.inputType === 'deleteContentForward') {
      const sel = window.getSelection();
      if (!sel.rangeCount) return;
      const r = sel.getRangeAt(0);
      let txt = r.toString();
      if (!txt && r.collapsed && r.startContainer.nodeType === 3) {
        const tn = r.startContainer, off = r.startOffset;
        if (e.inputType === 'deleteContentBackward' && off > 0) {
          r.setStart(tn, off - 1); txt = r.toString();
        } else if (e.inputType === 'deleteContentForward' && off < tn.length) {
          r.setEnd(tn, off + 1); txt = r.toString();
        }
      }
      if (txt) {
        e.preventDefault();
        r.deleteContents();
        const delEl = h('del.wd-del', { dataset: { author: settings().userName || 'User' } }, txt);
        r.insertNode(delEl);
        r.setStartAfter(delEl); r.collapse(true);
        sel.removeAllRanges(); sel.addRange(r);
        doc.markDirty();
      }
    }
  });
}
function changeNodes(doc) {
  return $$('ins.wd-ins, del.wd-del', doc.body);
}
export function navChange(doc, dir) {
  ensureWordStyles();
  const list = changeNodes(doc);
  if (!list.length) { toast('Không có thay đổi được theo dõi', 'err'); return null; }
  const cur = typeof doc._curRevIdx === 'number' ? doc._curRevIdx : -1;
  const idx = dir < 0 ? (cur <= 0 ? list.length - 1 : cur - 1) : (cur + 1) % list.length;
  doc._curRevIdx = idx;
  list.forEach(x => x.classList.remove('wd-rev-cur'));
  const el = list[idx];
  el.classList.add('wd-rev-cur');
  try { el.scrollIntoView({ block: 'center' }); } catch (e) {}
  return el;
}
function applySingleChange(el, accept) {
  if (!el || !el.parentNode) return;
  const isIns = el.tagName === 'INS';
  if ((accept && isIns) || (!accept && !isIns)) {
    const p = el.parentNode;
    while (el.firstChild) p.insertBefore(el.firstChild, el);
    p.removeChild(el);
    p.normalize();
  } else {
    el.parentNode.removeChild(el);
  }
}
export function acceptAndNext(doc) {
  const list = changeNodes(doc);
  if (!list.length) return toast('Không còn thay đổi nào', 'err');
  const idx = clamp(typeof doc._curRevIdx === 'number' && doc._curRevIdx >= 0 ? doc._curRevIdx : 0, 0, list.length - 1);
  undoCmd(doc, 'Chấp nhận thay đổi', () => applySingleChange(list[idx], true));
  const rem = changeNodes(doc);
  if (rem.length) { doc._curRevIdx = idx % rem.length; rem[doc._curRevIdx].classList.add('wd-rev-cur'); }
  else doc._curRevIdx = -1;
  return rem.length;
}
export function rejectAndNext(doc) {
  const list = changeNodes(doc);
  if (!list.length) return toast('Không còn thay đổi nào', 'err');
  const idx = clamp(typeof doc._curRevIdx === 'number' && doc._curRevIdx >= 0 ? doc._curRevIdx : 0, 0, list.length - 1);
  undoCmd(doc, 'Từ chối thay đổi', () => applySingleChange(list[idx], false));
  const rem = changeNodes(doc);
  if (rem.length) { doc._curRevIdx = idx % rem.length; rem[doc._curRevIdx].classList.add('wd-rev-cur'); }
  else doc._curRevIdx = -1;
  return rem.length;
}
export function revisionsPane(doc) {
  ensureWordStyles();
  const old = $('.wd-pane.rev', doc.el);
  if (old) { old.remove(); return; }
  const pane = h('div.wd-pane.rev', h('div.pane-head', h('span.t', 'Ngăn Xem lại (Revisions)'), h('button.pane-x', { onclick: () => pane.remove() }, ic('x', 16))));
  const body = h('div.pane-body');
  pane.appendChild(body);
  const draw = () => {
    body.innerHTML = '';
    const list = changeNodes(doc);
    if (!list.length) { body.appendChild(h('div.muted', 'Không có thay đổi được theo dõi.')); return; }
    list.forEach((el, i) => {
      const isIns = el.tagName === 'INS';
      const card = h('div.wd-rev-card',
        h('div', h('b', isIns ? 'Đã chèn' : 'Đã xóa'), h('span.muted', ' · ' + (el.getAttribute('data-author') || 'Tác giả'))),
        h('div', { style: { margin: '4px 0', color: isIns ? '#c00000' : '#666' } }, el.textContent.slice(0, 80)),
        h('div', { style: { display: 'flex', gap: '4px' } },
          h('button.btn', { onclick: () => { doc._curRevIdx = i; el.scrollIntoView({ block: 'center' }); } }, 'Đi tới'),
          h('button.btn', { onclick: () => { undoCmd(doc, 'Chấp nhận', () => applySingleChange(el, true)); draw(); } }, 'Chấp nhận'),
          h('button.btn', { onclick: () => { undoCmd(doc, 'Từ chối', () => applySingleChange(el, false)); draw(); } }, 'Từ chối')
        )
      );
      body.appendChild(card);
    });
  };
  draw();
  doc.el.appendChild(pane);
}

// ================================================================ P1 COMPARE DOCUMENTS (async chunked)
function diffSeq(a, b) {
  const m = a.length, n = b.length;
  if (m * n > 20000) {
    // linear fallback for very large slices to stay fast on Android 6
    const out = [];
    let i = 0, j = 0;
    while (i < m || j < n) {
      if (i < m && j < n && a[i] === b[j]) { out.push([0, a[i]]); i++; j++; }
      else if (j < n && (i >= m || b.indexOf(a[i], j) >= 0)) { out.push([1, b[j]]); j++; }
      else if (i < m) { out.push([-1, a[i]]); i++; }
    }
    return out;
  }
  const dp = [];
  for (let i = 0; i <= m; i++) { dp[i] = new Int32Array(n + 1); }
  for (let i = m - 1; i >= 0; i--) {
    for (let j = n - 1; j >= 0; j--) {
      dp[i][j] = a[i] === b[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
    }
  }
  const res = [];
  let i = 0, j = 0;
  while (i < m && j < n) {
    if (a[i] === b[j]) { res.push([0, a[i]]); i++; j++; }
    else if (dp[i + 1][j] >= dp[i][j + 1]) { res.push([-1, a[i]]); i++; }
    else { res.push([1, b[j]]); j++; }
  }
  while (i < m) { res.push([-1, a[i++]]); }
  while (j < n) { res.push([1, b[j++]]); }
  return res;
}
function parasFromHtml(html) {
  const d = document.createElement('div'); d.innerHTML = html || '';
  const blks = $$('p,h1,h2,h3,h4,h5,h6,li,blockquote,pre', d);
  if (blks.length) return blks.map(b => b.textContent.trim()).filter(Boolean);
  return (d.textContent || '').split(/\r?\n/).map(s => s.trim()).filter(Boolean);
}
export async function compareDocumentsAsync(doc, otherHtmlOrText, opts) {
  ensureWordStyles();
  opts = opts || {};
  const curParas = parasFromHtml(doc.body.innerHTML);
  const otherParas = /<[a-z][\s\S]*>/i.test(otherHtmlOrText) ? parasFromHtml(otherHtmlOrText) : String(otherHtmlOrText || '').split(/\r?\n/).map(s => s.trim()).filter(Boolean);
  const pOps = diffSeq(curParas, otherParas);
  let insCount = 0, delCount = 0;
  const outHtml = [];
  for (let idx = 0; idx < pOps.length; idx++) {
    if (idx > 0 && idx % 30 === 0) await new Promise(r => setTimeout(r, 0)); // keep UI responsive on Android 6
    const op = pOps[idx];
    if (op[0] === 0) {
      outHtml.push('<p>' + esc(op[1]) + '</p>');
    } else if (op[0] === -1) {
      // check if next op is +1 -> word-level diff inside paragraph
      if (idx + 1 < pOps.length && pOps[idx + 1][0] === 1) {
        const w1 = op[1].split(/(\s+)/), w2 = pOps[idx + 1][1].split(/(\s+)/);
        const wOps = diffSeq(w1, w2);
        let pIn = '';
        wOps.forEach(w => {
          if (w[0] === 0) pIn += esc(w[1]);
          else if (w[0] === -1) { if (w[1].trim()) delCount++; pIn += '<del class="wd-del" data-author="So sánh">' + esc(w[1]) + '</del>'; }
          else { if (w[1].trim()) insCount++; pIn += '<ins class="wd-ins" data-author="So sánh">' + esc(w[1]) + '</ins>'; }
        });
        outHtml.push('<p>' + pIn + '</p>');
        idx++;
      } else {
        delCount++;
        outHtml.push('<p><del class="wd-del" data-author="So sánh">' + esc(op[1]) + '</del></p>');
      }
    } else {
      insCount++;
      outHtml.push('<p><ins class="wd-ins" data-author="So sánh">' + esc(op[1]) + '</ins></p>');
    }
  }
  const html = outHtml.join('') || '<p><br></p>';
  if (opts.apply !== false) {
    undoCmd(doc, 'So sánh tài liệu', () => {
      doc.body.innerHTML = html;
      setMarkupMode(doc, 'all');
    });
  }
  return { html, insCount, delCount };
}
export async function compareDocumentsDialog(doc) {
  const openWordDocs = (doc.shell && doc.shell.docs ? doc.shell.docs : []).filter(d => d.kind === 'word' && d !== doc);
  const srcOpts = [['file', 'Chọn tệp từ máy (.docx, .txt, .md, .html)…']].concat(openWordDocs.map((d, i) => ['doc:' + i, 'Tài liệu đang mở: ' + d.name]));
  const v = await formDlg('So sánh Tài liệu', [
    { key: 'src', type: 'select', label: 'Tài liệu đối chiếu (Bản sửa đổi)', value: srcOpts[0][0], options: srcOpts }
  ]);
  if (!v) return;
  let otherContent = '';
  if (v.src === 'file') {
    const files = await Host.openFiles('.docx,.txt,.md,.html,.htm', false);
    if (!files.length) return;
    const f = files[0]; const ext = extOf(f.name);
    if (ext === 'docx') otherContent = (await readDocx(f.bytes)).html;
    else if (ext === 'md') otherContent = mdToHtml(utf8Decode(f.bytes));
    else otherContent = utf8Decode(f.bytes);
  } else {
    const idx = parseInt(v.src.slice(4), 10);
    if (openWordDocs[idx]) otherContent = openWordDocs[idx].body.innerHTML;
  }
  const r = await compareDocumentsAsync(doc, otherContent, { apply: true });
  toast('So sánh xong: +' + r.insCount + ' thêm, -' + r.delCount + ' xóa', 'ok');
}

// ================================================================ P1 MAIL MERGE (edit, highlight, preview/nav)
export function ensureMergeData(doc) {
  if (!doc._mergeFields) doc._mergeFields = ['Tên', 'Địa chỉ', 'Điện thoại', 'Email'];
  if (!doc._mergeData) doc._mergeData = [];
  return doc._mergeData;
}
export function activeMergeRecords(doc) {
  return ensureMergeData(doc).filter(r => r._selected !== false);
}
export function toggleMergeHighlight(doc, force) {
  ensureWordStyles();
  doc._mergeHighlight = force != null ? !!force : !doc._mergeHighlight;
  doc.body.classList.toggle('wd-merge-hl', doc._mergeHighlight);
  doc.refreshUi && doc.refreshUi();
  return doc._mergeHighlight;
}
function applyMergeRecordToDom(doc, rec) {
  const spans = $$('.wd-mergefield', doc.body);
  spans.forEach(sp => {
    let f = sp.getAttribute('data-mf');
    if (!f) {
      const m = /^«(.+)»$/.exec(sp.textContent.trim());
      f = m ? m[1] : sp.textContent.replace(/[«»]/g, '').trim();
      sp.setAttribute('data-mf', f);
    }
    const mapped = (doc._fieldMap && doc._fieldMap[f]) ? doc._fieldMap[f] : f;
    if (rec) sp.textContent = rec[mapped] != null ? String(rec[mapped]) : (rec[f] != null ? String(rec[f]) : '');
    else sp.textContent = '«' + f + '»';
  });
  const rules = $$('.wd-mergerule', doc.body);
  rules.forEach(sp => {
    if (rec) {
      if (!sp.getAttribute('data-orig-disp')) sp.setAttribute('data-orig-disp', sp.textContent || '');
      const rule = {
        field: sp.getAttribute('data-rule-field') || '',
        op: sp.getAttribute('data-rule-op') || 'eq',
        value: sp.getAttribute('data-rule-val') || '',
        thenText: sp.getAttribute('data-rule-then') || '',
        elseText: sp.getAttribute('data-rule-else') || ''
      };
      sp.textContent = evalMergeRule(rule, rec, doc._fieldMap);
    } else if (sp.getAttribute('data-orig-disp')) {
      sp.textContent = sp.getAttribute('data-orig-disp');
    }
  });
}
export function toggleMergePreview(doc, force) {
  const recs = activeMergeRecords(doc);
  const next = force != null ? !!force : !doc._mergePreview;
  if (next && !recs.length) { toast('Chưa có người nhận được chọn để xem trước', 'err'); return false; }
  doc._mergePreview = next;
  if (next) {
    if (doc._mergeCurIdx == null || doc._mergeCurIdx >= recs.length) doc._mergeCurIdx = 0;
    applyMergeRecordToDom(doc, recs[doc._mergeCurIdx]);
  } else {
    applyMergeRecordToDom(doc, null);
  }
  doc.refreshUi && doc.refreshUi();
  return doc._mergePreview;
}
export function mergeRecordNav(doc, action) {
  const recs = activeMergeRecords(doc);
  if (!recs.length) { toast('Chưa có người nhận', 'err'); return -1; }
  let idx = doc._mergeCurIdx || 0;
  if (action === 'first') idx = 0;
  else if (action === 'prev') idx = Math.max(0, idx - 1);
  else if (action === 'next') idx = Math.min(recs.length - 1, idx + 1);
  else if (action === 'last') idx = recs.length - 1;
  else if (typeof action === 'number') idx = clamp(action, 0, recs.length - 1);
  doc._mergeCurIdx = idx;
  if (!doc._mergePreview) doc._mergePreview = true;
  applyMergeRecordToDom(doc, recs[idx]);
  doc.refreshUi && doc.refreshUi();
  return idx;
}
export async function findRecipientDialog(doc) {
  const recs = activeMergeRecords(doc);
  if (!recs.length) return toast('Chưa có danh sách người nhận', 'err');
  const q = await promptDlg('Tìm người nhận (nhập tên hoặc từ khóa):', '', 'Tìm người nhận');
  if (!q) return;
  const ql = q.toLowerCase();
  const idx = recs.findIndex(r => Object.keys(r).some(k => k !== '_selected' && String(r[k] || '').toLowerCase().indexOf(ql) >= 0));
  if (idx < 0) return toast('Không tìm thấy "' + q + '"', 'err');
  mergeRecordNav(doc, idx);
  toast('Bản ghi ' + (idx + 1) + '/' + recs.length);
}
export function editRecipientsDialog(doc) {
  ensureWordStyles();
  ensureMergeData(doc);
  const fields = doc._mergeFields;
  const rows = doc._mergeData;
  const filterInp = h('input.inp', { placeholder: 'Lọc theo từ khóa...' });
  const tblWrap = h('div', { style: { maxHeight: '280px', overflow: 'auto', margin: '8px 0' } });
  let sortDir = 1, sortField = null;

  const renderTbl = () => {
    tblWrap.innerHTML = '';
    const q = filterInp.value.trim().toLowerCase();
    let view = rows.map((r, i) => ({ r, i })).filter(x => !q || fields.some(f => String(x.r[f] || '').toLowerCase().indexOf(q) >= 0));
    if (sortField) {
      view = view.slice().sort((a, b) => String(a.r[sortField] || '').localeCompare(String(b.r[sortField] || ''), 'vi') * sortDir);
    }
    const tbl = h('table.wd-mm-tbl');
    const thr = h('tr', h('th', 'Chọn'));
    fields.forEach(f => {
      const th = h('th', { style: { cursor: 'pointer' }, title: 'Bấm để sắp xếp', onclick: () => { if (sortField === f) sortDir = -sortDir; else { sortField = f; sortDir = 1; } renderTbl(); } }, f + (sortField === f ? (sortDir > 0 ? ' ▲' : ' ▼') : ''));
      thr.appendChild(th);
    });
    thr.appendChild(h('th', ''));
    tbl.appendChild(thr);
    view.forEach(({ r, i }) => {
      const chk = h('input', { type: 'checkbox' });
      chk.checked = r._selected !== false;
      chk.addEventListener('change', () => { r._selected = chk.checked; });
      const tr = h('tr', h('td', chk));
      fields.forEach(f => {
        const inp = h('input', { value: r[f] || '', style: { width: '100%', border: '0', background: 'transparent', fontSize: '12px' } });
        inp.addEventListener('input', () => { r[f] = inp.value; });
        tr.appendChild(h('td', inp));
      });
      tr.appendChild(h('td', h('button.btn', { onclick: () => { rows.splice(i, 1); renderTbl(); } }, '×')));
      tbl.appendChild(tr);
    });
    tblWrap.appendChild(tbl);
  };
  filterInp.addEventListener('input', renderTbl);
  renderTbl();

  const addRow = () => { const o = { _selected: true }; fields.forEach(f => { o[f] = ''; }); rows.push(o); renderTbl(); };
  dialog({
    title: 'Chỉnh sửa Danh sách Người nhận (' + rows.length + ')',
    width: 680,
    body: h('div',
      h('div', { style: { display: 'flex', gap: '8px', alignItems: 'center' } }, filterInp, h('button.btn', { onclick: addRow }, '+ Thêm dòng')),
      tblWrap
    ),
    buttons: [{ label: 'Xong', primary: true, run: () => { if (doc._mergePreview) mergeRecordNav(doc, 0); doc.refreshUi && doc.refreshUi(); } }]
  });
}
export function mergeFinishFiltered(doc) {
  const recs = activeMergeRecords(doc);
  if (!recs.length) return toast('Chọn người nhận và tích chọn ít nhất 1 dòng trước', 'err');
  if (doc._mergePreview) toggleMergePreview(doc, false);
  const tmpl = doc.body.innerHTML;
  const fill = (tmpl, row) => {
    const tmp = document.createElement('div');
    tmp.innerHTML = tmpl;
    $$('.wd-mergerule', tmp).forEach(sp => {
      const rule = {
        field: sp.getAttribute('data-rule-field') || '',
        op: sp.getAttribute('data-rule-op') || 'eq',
        value: sp.getAttribute('data-rule-val') || '',
        thenText: sp.getAttribute('data-rule-then') || '',
        elseText: sp.getAttribute('data-rule-else') || ''
      };
      sp.parentNode.replaceChild(document.createTextNode(evalMergeRule(rule, row, doc._fieldMap)), sp);
    });
    $$('.wd-mergefield', tmp).forEach(sp => {
      const f = sp.getAttribute('data-mf') || (sp.textContent || '').replace(/[«»]/g, '').trim();
      const mapped = (doc._fieldMap && doc._fieldMap[f]) ? doc._fieldMap[f] : f;
      const val = row[mapped] != null ? String(row[mapped]) : (row[f] != null ? String(row[f]) : '');
      sp.parentNode.replaceChild(document.createTextNode(val), sp);
    });
    let html = tmp.innerHTML;
    (doc._mergeFields || []).forEach(f => { html = html.split('«' + f + '»').join(esc(row[f] || '')); });
    return html;
  };
  if (doc._mergeType === 'email') return mergeEmail(doc, recs, fill);
  let out = (doc._mergeType === 'labels' && mergeLabels(doc, recs, fill)) || '';
  if (!out) recs.forEach((row, i) => { out += fill(tmpl, row) + (i < recs.length - 1 ? '<div class="wd-pagebreak"></div>' : ''); });
  undoCmd(doc, 'Trộn thư', () => { doc.body.innerHTML = out; });
  toast('Đã trộn ' + recs.length + ' thư', 'ok');
}
