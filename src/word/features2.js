// Word v0.2.1 features (A2): View (#29/#28), Line Numbers (#9), Hyphenation (#10),
// TOC Add Text (#13), Footnote/Endnote nav & dialog (#14), Citations & Bibliography (#15),
// Insert Text from File (#5), Text Effects (#1), Set as Default (#8), Mailings Advanced (#21)
import { h, ic, esc, $, $$, uid, clamp, utf8Decode, extOf } from '../core/util.js';
import { toast, dialog, promptDlg, formDlg } from '../core/ui.js';
import { settings, saveSettings } from '../core/store.js';
import Host from '../core/host.js';
import { readDocx } from './docx.js';
import { rtfToHtml } from '../formats/rtf.js';

function focusDoc(doc) {
  if (!doc || !doc.body) return;
  var sel = window.getSelection();
  var saved = (sel && sel.rangeCount && doc.body.contains(sel.anchorNode)) ? sel.getRangeAt(0).cloneRange() : null;
  if (typeof doc.body.focus === 'function') doc.body.focus();
  if (saved) {
    try { sel.removeAllRanges(); sel.addRange(saved); } catch (e) {}
  } else if (doc.restoreCaret && (!sel || !sel.rangeCount || !doc.body.contains(sel.anchorNode))) {
    doc.restoreCaret();
  }
}
function undoCmd(doc, label, fn) {
  focusDoc(doc);
  if (doc.pushHistory) doc.pushHistory();
  fn();
  if (doc.pushHistory) doc.pushHistory();
  if (doc.markDirty) doc.markDirty();
  if (doc.updatePages) doc.updatePages();
  if (doc.refreshUi) doc.refreshUi();
}
function curBlk(doc) {
  var sel = window.getSelection();
  var n = sel && sel.anchorNode;
  if (!n) return doc.body.firstElementChild || firstElChild(doc.body);
  if (n.nodeType === 3) n = n.parentNode;
  while (n && n !== doc.body && !/^(P|H[1-6]|LI|BLOCKQUOTE|PRE|TD|TH|DIV)$/.test(n.tagName)) n = n.parentNode;
  return n && n !== doc.body ? n : (doc.body.firstElementChild || firstElChild(doc.body));
}
function firstElChild(el) {
  if (!el) return null;
  for (var c = el.firstChild; c; c = c.nextSibling) {
    if (c.nodeType === 1) return c;
  }
  return null;
}
function selBlks(doc) {
  var sel = window.getSelection();
  if (!sel || !sel.rangeCount) { var b0 = curBlk(doc); return b0 ? [b0] : []; }
  var r = sel.getRangeAt(0);
  var out = [];
  $$('p,h1,h2,h3,h4,h5,h6,li,blockquote,pre', doc.body).forEach(function (b) {
    var hit = false;
    try {
      if (typeof r.intersectsNode === 'function') hit = r.intersectsNode(b);
      else hit = b.contains ? b.contains(r.startContainer) : false;
    } catch (e) { hit = false; }
    if (hit) out.push(b);
  });
  if (!out.length) { var b1 = curBlk(doc); if (b1) out.push(b1); }
  return out;
}
function getCaretRange(doc) {
  var sel = window.getSelection();
  if (sel && sel.rangeCount) {
    var r = sel.getRangeAt(0);
    if (doc.body.contains(r.startContainer)) return r;
  }
  if (typeof document.createRange === 'function') {
    var nr = document.createRange();
    var target = curBlk(doc) || doc.body;
    nr.selectNodeContents(target);
    nr.collapse(false);
    return nr;
  }
  return null;
}
function insertNodeAtCaret(doc, node) {
  var r = getCaretRange(doc);
  if (r && typeof r.insertNode === 'function') {
    var lastInserted = node.nodeType === 11 ? node.lastChild : node;
    try { r.deleteContents(); } catch (e) {}
    r.insertNode(node);
    var sel = window.getSelection();
    if (sel && lastInserted && lastInserted.parentNode && typeof r.setStartAfter === 'function') {
      try {
        var nr = document.createRange();
        nr.setStartAfter(lastInserted);
        nr.collapse(true);
        sel.removeAllRanges();
        sel.addRange(nr);
      } catch (e) {}
    }
    return true;
  }
  doc.body.appendChild(node);
  return true;
}
function sanitizeHtmlFragment(html) {
  var tmp = document.createElement('div');
  tmp.innerHTML = html || '';
  var bad = $$('script,style,meta,link,title,xml', tmp);
  bad.forEach(function (el) { if (el.parentNode) el.parentNode.removeChild(el); });
  $$('*', tmp).forEach(function (el) {
    var attrs = Array.prototype.slice.call(el.attributes || []);
    attrs.forEach(function (a) {
      if (/^on/i.test(a.name) || (a.name === 'href' && /^\s*javascript:/i.test(a.value))) {
        el.removeAttribute(a.name);
      }
    });
  });
  var frag = document.createDocumentFragment();
  while (tmp.firstChild) frag.appendChild(tmp.firstChild);
  return frag;
}
function syncScrollRatio(src, dst, state) {
  if (!src || !dst || !state || !state._syncScroll || state._syncLock) return;
  state._syncLock = true;
  try {
    var maxSrc = Math.max(1, (src.scrollHeight || 0) - (src.clientHeight || 0));
    var maxDst = Math.max(0, (dst.scrollHeight || 0) - (dst.clientHeight || 0));
    var ratio = (src.scrollTop || 0) / maxSrc;
    dst.scrollTop = Math.round(ratio * maxDst);
  } finally {
    state._syncLock = false;
  }
}

// ================================================================ CSS (Android 6 Chrome 44 safe)
export function ensureWord2Styles() {
  if (typeof document === 'undefined' || !document.head || document.getElementById('wd-v021-style')) return;
  var css = [
    '.wd-gridlines{background-image:linear-gradient(to right,rgba(68,114,196,0.16) 1px,transparent 1px),linear-gradient(to bottom,rgba(68,114,196,0.16) 1px,transparent 1px) !important;background-size:24px 24px !important}',
    '.wd-split-bar{height:6px;background:#d0d7e5;border-top:1px solid #aeb8ca;border-bottom:1px solid #aeb8ca;cursor:row-resize;-webkit-flex-shrink:0;flex-shrink:0}',
    '.wd-split-pane{-webkit-box-flex:1;flex:1;min-height:120px;max-height:48%;overflow:auto;background:#e6eaf0;border-top:1px solid #c0c8d8;padding:12px}',
    '.wd-split-pane .wd-sheet-clone{background:#fff;box-shadow:0 1px 4px rgba(0,0,0,.15);margin:0 auto;padding:24px 36px;max-width:794px;font-size:inherit;line-height:inherit}',
    '.wd-sbs-wrap{display:-webkit-box;display:flex;-webkit-box-flex:1;flex:1;min-width:0;min-height:0;overflow:hidden;border-left:2px solid #4472c4;background:#eef2f7}',
    '.wd-sbs-pane{-webkit-box-flex:1;flex:1;min-width:0;overflow:auto;padding:16px}',
    '.wd-sbs-head{font-size:11.5px;font-weight:600;color:#2f5496;padding:4px 8px;background:#e3ebf8;border-bottom:1px solid #c5d6f0;margin-bottom:8px}',
    '.wd-sbs-body{background:#fff;box-shadow:0 1px 4px rgba(0,0,0,.12);padding:24px 32px;min-height:400px}',
    '.wd-ln-nums{counter-reset:wdline}',
    '.wd-ln-nums p,.wd-ln-nums h1,.wd-ln-nums h2,.wd-ln-nums h3,.wd-ln-nums h4,.wd-ln-nums li,.wd-ln-nums blockquote{position:relative;counter-increment:wdline}',
    '.wd-ln-nums p:before,.wd-ln-nums h1:before,.wd-ln-nums h2:before,.wd-ln-nums h3:before,.wd-ln-nums h4:before,.wd-ln-nums li:before,.wd-ln-nums blockquote:before{content:counter(wdline);position:absolute;left:-38px;top:0;width:28px;text-align:right;font-size:8.5pt;color:#8892a4;font-family:Consolas,monospace;user-select:none}',
    '.wd-hyphen-auto{-webkit-hyphens:auto;-moz-hyphens:auto;-ms-hyphens:auto;hyphens:auto}',
    '.wd-hyphen-manual{-webkit-hyphens:manual;-moz-hyphens:manual;-ms-hyphens:manual;hyphens:manual}',
    '.wd-hyphen-none{-webkit-hyphens:none;-moz-hyphens:none;-ms-hyphens:none;hyphens:none}',
    '.wd-note-cur{background:#ffcf40 !important;outline:2px solid #d97706;border-radius:2px;padding:0 2px}',
    '.wd-fnref,.wd-enref{color:#185abd;font-size:0.75em;vertical-align:super;cursor:pointer;padding:0 1px}',
    '.wd-footnote,.wd-endnote{font-size:9pt;color:#333;border-top:1px solid #ccc;padding:4px 0;margin-top:8px}',
    '.wd-endnote{border-top-style:dashed;color:#2f5496}',
    '.wd-citation{color:#1f3864;background:#f0f4fa;border-radius:2px;padding:0 2px}',
    '.wd-bib{border:1px solid #e0e0e0;padding:12px 16px;margin:10pt 0;background:#fafafa}',
    '.wd-bib-title{font-size:13pt;font-weight:700;color:#1f3864;margin-bottom:6pt}',
    '.wd-bib-item{font-size:10.5pt;line-height:1.4;margin:4pt 0;padding-left:20px;text-indent:-20px}',
    '.wd-fx-outline{color:#fff !important;-webkit-text-stroke:1px #1f3864;text-shadow:-1px -1px 0 #1f3864,1px -1px 0 #1f3864,-1px 1px 0 #1f3864,1px 1px 0 #1f3864}',
    '.wd-fx-shadow{text-shadow:2px 2px 4px rgba(0,0,0,0.45)}',
    '.wd-fx-glow{text-shadow:0 0 8px rgba(47,117,181,0.85),0 0 14px rgba(68,114,196,0.55)}',
    '.wd-fx-reflection{-webkit-box-reflect:below 0 -webkit-linear-gradient(transparent 45%,rgba(255,255,255,0.45));text-shadow:0 6px 8px rgba(68,114,196,0.32)}',
    '.wd-addrblock{border:1px dashed #8ea9db;background:#f7faff;padding:8px 12px;margin:6pt 0;border-radius:3px;line-height:1.45}',
    '.wd-mergerule{background:#fff4d6;border:1px solid #e0a800;border-radius:2px;padding:0 3px;font-family:Consolas,monospace;font-size:0.9em}',
    '.wd-doc.view-outline .wd-sheet{box-shadow:none;background:#fff}',
    '.wd-doc.view-outline .wd-frames{display:none}',
    '.wd-doc.view-outline .wd-body p{font-size:9.5pt;color:#666;margin-left:36px;border-left:1px dotted #ccc;padding-left:8px}',
    '.wd-doc.view-outline .wd-body h1{margin-left:0;border-left:4px solid #1f3864;padding-left:8px}',
    '.wd-doc.view-outline .wd-body h2{margin-left:16px;border-left:3px solid #2f5496;padding-left:8px}',
    '.wd-doc.view-outline .wd-body h3{margin-left:32px;border-left:2px solid #4472c4;padding-left:8px}',
    '.wd-doc.view-outline .wd-body h4{margin-left:48px;border-left:2px solid #8ea9db;padding-left:8px}',
    '.wd-doc.view-draft .wd-frames,.wd-doc.view-draft .wd-page-frame{display:none}',
    '.wd-doc.view-draft .wd-sheet{width:100% !important;max-width:none;box-shadow:none;background:#fff}',
    '.wd-doc.view-draft .wd-body{padding:18px 32px !important;min-height:100%}',
    '.wd-doc.view-draft .wd-pagebreak{border-top:1px dashed #666;height:0;margin:12px 0}',
    '.wd-doc.view-focus{position:fixed;left:0;top:0;right:0;bottom:0;z-index:900;background:#1e2430}',
    '.wd-doc.view-focus .wd-ruler,.wd-doc.view-focus .wd-v-ruler{display:none !important}',
    '.wd-doc.view-focus .wd-scroll{background:#1e2430;padding:24px 0}',
    '.wd-doc.view-focus .wd-sheet{margin:0 auto;box-shadow:0 8px 32px rgba(0,0,0,0.45)}',
    '.wd-focus-exit{position:fixed;top:12px;right:16px;z-index:920;background:rgba(255,255,255,0.92);color:#1f2937;border:1px solid #cbd5e1;border-radius:16px;padding:6px 14px;font-size:12.5px;cursor:pointer;box-shadow:0 2px 8px rgba(0,0,0,0.25)}',
    '.wd-src-tbl{width:100%;border-collapse:collapse;font-size:12px;margin:8px 0}',
    '.wd-src-tbl th,.wd-src-tbl td{border:1px solid #ddd;padding:4px 6px;text-align:left}',
    '.wd-src-tbl th{background:#f3f4f6}',
    '[data-toc-level="1"]{border-left:2px solid #2f5496;padding-left:6px}',
    '[data-toc-level="2"]{border-left:2px solid #4472c4;padding-left:6px}',
    '[data-toc-level="3"]{border-left:2px solid #8ea9db;padding-left:6px}'
  ].join('\n');
  var st = document.createElement('style');
  st.id = 'wd-v021-style';
  st.textContent = css;
  document.head.appendChild(st);
}

// ================================================================ #29 VIEW: GRIDLINES, SPLIT, SIDE-BY-SIDE, SYNC SCROLL
export function toggleGridlines(doc, force) {
  ensureWord2Styles();
  doc.showGridlines = force != null ? !!force : !doc.showGridlines;
  doc.body.classList.toggle('wd-gridlines', doc.showGridlines);
  if (doc.refreshUi) doc.refreshUi();
  return doc.showGridlines;
}

export function toggleSplitView(doc, force) {
  ensureWord2Styles();
  var next = force != null ? !!force : !doc._splitView;
  doc._splitView = next;
  var existingPane = doc.el.querySelector('.wd-split-pane');
  var existingBar = doc.el.querySelector('.wd-split-bar');
  if (!next) {
    if (existingPane && existingPane.parentNode) existingPane.parentNode.removeChild(existingPane);
    if (existingBar && existingBar.parentNode) existingBar.parentNode.removeChild(existingBar);
    doc._splitPaneEl = null;
    if (doc._splitScrollHandler && doc.scroller) {
      doc.scroller.removeEventListener('scroll', doc._splitScrollHandler);
      doc._splitScrollHandler = null;
    }
    if (doc.refreshUi) doc.refreshUi();
    return false;
  }
  if (!existingPane) {
    var bar = h('div.wd-split-bar');
    var pane = h('div.wd-split-pane');
    var clone = h('div.wd-sheet-clone');
    clone.innerHTML = doc.body.innerHTML;
    pane.appendChild(clone);
    var host = doc.mainEl || doc.el;
    host.appendChild(bar);
    host.appendChild(pane);
    doc._splitPaneEl = pane;
    var onSrcScroll = function () {
      if (doc._syncScroll !== false) syncScrollRatio(doc.scroller, pane, doc);
    };
    var onDstScroll = function () {
      if (doc._syncScroll !== false) syncScrollRatio(pane, doc.scroller, doc);
    };
    doc._splitScrollHandler = onSrcScroll;
    if (doc.scroller) doc.scroller.addEventListener('scroll', onSrcScroll);
    pane.addEventListener('scroll', onDstScroll);
    var syncBody = function () { if (doc._splitPaneEl) clone.innerHTML = doc.body.innerHTML; };
    if (!doc._splitInputBound) {
      doc._splitInputBound = true;
      doc.body.addEventListener('input', syncBody);
    }
    if (doc._syncScroll === undefined) doc._syncScroll = true;
  }
  if (doc.refreshUi) doc.refreshUi();
  return true;
}

export function viewSideBySide(doc, otherDoc) {
  ensureWord2Styles();
  var old = doc.el.querySelector('.wd-sbs-wrap');
  if (doc._sideBySide && !otherDoc) {
    if (old && old.parentNode) old.parentNode.removeChild(old);
    doc._sideBySide = false;
    doc._sbsPartner = null;
    doc._sbsPaneEl = null;
    if (doc._sbsScrollHandler && doc.scroller) {
      doc.scroller.removeEventListener('scroll', doc._sbsScrollHandler);
      doc._sbsScrollHandler = null;
    }
    if (doc.refreshUi) doc.refreshUi();
    return false;
  }
  if (old && old.parentNode) old.parentNode.removeChild(old);
  var partner = otherDoc || null;
  if (!partner && doc.shell && doc.shell.docs) {
    var others = doc.shell.docs.filter(function (x) { return x && x.kind === 'word' && x !== doc; });
    if (others.length) partner = others[0];
  }
  var title = partner ? ('Xem song song: ' + (partner.name || 'Tài liệu 2')) : ('Xem song song: ' + (doc.name || 'Bản sao'));
  var sbsBody = h('div.wd-sbs-body');
  sbsBody.innerHTML = partner && partner.body ? partner.body.innerHTML : doc.body.innerHTML;
  var pane = h('div.wd-sbs-pane', h('div.wd-sbs-head', title), sbsBody);
  var wrap = h('div.wd-sbs-wrap', pane);
  var host = doc.mainEl || doc.el;
  host.appendChild(wrap);
  doc._sideBySide = true;
  doc._sbsPartner = partner;
  doc._sbsPaneEl = pane;
  if (doc._syncScroll === undefined) doc._syncScroll = true;
  if (doc._sbsScrollHandler && doc.scroller) {
    doc.scroller.removeEventListener('scroll', doc._sbsScrollHandler);
  }
  var onMainScroll = function () {
    if (doc._syncScroll) syncScrollRatio(doc.scroller, pane, doc);
  };
  var onPaneScroll = function () {
    if (doc._syncScroll) syncScrollRatio(pane, doc.scroller, doc);
  };
  doc._sbsScrollHandler = onMainScroll;
  if (doc.scroller) doc.scroller.addEventListener('scroll', onMainScroll);
  pane.addEventListener('scroll', onPaneScroll);
  if (doc.refreshUi) doc.refreshUi();
  return true;
}

export function toggleSyncScroll(doc, force) {
  doc._syncScroll = force != null ? !!force : !doc._syncScroll;
  if (doc.refreshUi) doc.refreshUi();
  toast(doc._syncScroll ? 'Đã bật cuộn đồng bộ' : 'Đã tắt cuộn đồng bộ');
  return doc._syncScroll;
}

// ================================================================ #9 LINE NUMBERS & #10 HYPHENATION
export function setLineNumbers(doc, mode) {
  ensureWord2Styles();
  var valid = { none: 1, continuous: 1, restartPage: 1, restartSection: 1 };
  var m = valid[mode] ? mode : 'none';
  doc.lineNumbers = m;
  doc.body.classList.toggle('wd-ln-nums', m !== 'none');
  doc.body.setAttribute('data-ln-mode', m);
  if (doc.markDirty) doc.markDirty();
  if (doc.updatePages) doc.updatePages();
  if (doc.refreshUi) doc.refreshUi();
  return m;
}

export function toggleHyphenation(doc, mode) {
  ensureWord2Styles();
  var next = mode;
  if (next == null) {
    next = doc.hyphenation === 'auto' ? 'none' : 'auto';
  }
  if (next !== 'auto' && next !== 'manual') next = 'none';
  doc.hyphenation = next;
  doc.body.classList.remove('wd-hyphen-auto', 'wd-hyphen-manual', 'wd-hyphen-none');
  doc.body.classList.add('wd-hyphen-' + next);
  doc.body.style.hyphens = next === 'auto' ? 'auto' : (next === 'manual' ? 'manual' : 'none');
  doc.body.style.webkitHyphens = doc.body.style.hyphens;
  if (doc.markDirty) doc.markDirty();
  if (doc.refreshUi) doc.refreshUi();
  return next;
}

// ================================================================ #13 ADD TEXT TO TOC & #14 FOOTNOTE/ENDNOTE
export function addTextToToc(doc, level) {
  ensureWord2Styles();
  var lvl = parseInt(level, 10) || 0;
  if (lvl < 0 || lvl > 3) lvl = 0;
  undoCmd(doc, 'Thêm vào mục lục', function () {
    selBlks(doc).forEach(function (b) {
      if (lvl === 0) b.removeAttribute('data-toc-level');
      else b.setAttribute('data-toc-level', String(lvl));
    });
  });
  return lvl;
}

export function formatNoteNum(n, numFmt) {
  var num = Math.max(1, parseInt(n, 10) || 1);
  if (numFmt === 'lowerRoman' || numFmt === 'upperRoman') {
    var pairs = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
    var r = ''; var x = num;
    for (var i = 0; i < pairs.length; i++) {
      while (x >= pairs[i][0]) { r += pairs[i][1]; x -= pairs[i][0]; }
    }
    return numFmt === 'upperRoman' ? r.toUpperCase() : r;
  }
  if (numFmt === 'lowerLetter' || numFmt === 'upperLetter') {
    var code = 97 + ((num - 1) % 26);
    var ch = String.fromCharCode(code);
    var rep = Math.floor((num - 1) / 26) + 1;
    var out = '';
    for (var j = 0; j < rep; j++) out += ch;
    return numFmt === 'upperLetter' ? out.toUpperCase() : out;
  }
  return String(num);
}

export function ensureNoteOptions(doc) {
  if (!doc.noteOptions) {
    doc.noteOptions = {
      footnote: { numFmt: 'decimal', start: 1, restart: 'continuous' },
      endnote: { numFmt: 'lowerRoman', start: 1, restart: 'continuous' }
    };
  }
  if (!doc.noteOptions.footnote) doc.noteOptions.footnote = { numFmt: 'decimal', start: 1, restart: 'continuous' };
  if (!doc.noteOptions.endnote) doc.noteOptions.endnote = { numFmt: 'lowerRoman', start: 1, restart: 'continuous' };
  return doc.noteOptions;
}

export function setNoteOptions(doc, opts) {
  var no = ensureNoteOptions(doc);
  var kind = opts && opts.kind === 'endnote' ? 'endnote' : 'footnote';
  var target = no[kind];
  if (opts && opts.numFmt) target.numFmt = opts.numFmt;
  if (opts && opts.start != null) target.start = Math.max(1, parseInt(opts.start, 10) || 1);
  if (opts && opts.restart) target.restart = opts.restart;
  // Re-label existing references of this kind to reflect formatting
  var refs = $$(kind === 'endnote' ? '.wd-enref' : '.wd-fnref', doc.body);
  refs.forEach(function (el, i) {
    var label = formatNoteNum(target.start + i, target.numFmt);
    el.textContent = '[' + label + ']';
  });
  if (doc.markDirty) doc.markDirty();
  if (doc.refreshUi) doc.refreshUi();
  return no;
}

export function navNote(doc, dir, kind) {
  ensureWord2Styles();
  var sel = kind === 'endnote' ? '.wd-enref' : (kind === 'footnote' ? '.wd-fnref' : '.wd-fnref,.wd-enref');
  var refs = $$(sel, doc.body);
  if (!refs.length) { toast('Tài liệu chưa có chú thích chân/cuối trang', 'err'); return null; }
  var cur = typeof doc._curNoteIdx === 'number' ? doc._curNoteIdx : -1;
  var d = dir < 0 ? -1 : 1;
  var idx = d < 0 ? (cur <= 0 ? refs.length - 1 : cur - 1) : (cur + 1) % refs.length;
  doc._curNoteIdx = idx;
  $$('.wd-note-cur', doc.body).forEach(function (el) { el.classList.remove('wd-note-cur'); });
  var target = refs[idx];
  target.classList.add('wd-note-cur');
  if (typeof target.scrollIntoView === 'function') {
    try { target.scrollIntoView({ block: 'center' }); } catch (e) {}
  }
  return {
    index: idx,
    id: target.getAttribute('data-note-id') || target.textContent,
    kind: target.classList.contains('wd-enref') ? 'endnote' : 'footnote',
    el: target
  };
}

export function showNotes(doc, kind) {
  ensureWord2Styles();
  var old = doc.el.querySelector('.wd-pane.notes');
  if (old && !kind) { old.parentNode.removeChild(old); return false; }
  if (old) old.parentNode.removeChild(old);
  var sel = kind === 'endnote' ? '.wd-endnote' : (kind === 'footnote' ? '.wd-footnote' : '.wd-footnote,.wd-endnote');
  var notes = $$(sel, doc.body);
  var pane = h('div.wd-pane.notes',
    h('div.pane-head',
      h('span.t', 'Ghi chú (Footnotes / Endnotes)'),
      h('button.pane-x', { onclick: function () { if (pane.parentNode) pane.parentNode.removeChild(pane); } }, ic('x', 16))
    )
  );
  var body = h('div.pane-body');
  if (!notes.length) {
    body.appendChild(h('div.muted', 'Chưa có chú thích chân trang hoặc cuối tài liệu.'));
  } else {
    notes.forEach(function (n, idx) {
      var isEnd = n.classList.contains('wd-endnote');
      var card = h('div.cm-card',
        h('div.cm-head', h('b', isEnd ? 'Chú thích cuối #' + (idx + 1) : 'Chú thích chân #' + (idx + 1))),
        h('div', n.textContent || ''),
        h('div.cm-act', h('button.btn', { onclick: function () { if (n.scrollIntoView) n.scrollIntoView({ block: 'center' }); } }, 'Đi tới'))
      );
      body.appendChild(card);
    });
  }
  pane.appendChild(body);
  doc.el.appendChild(pane);
  return notes.length;
}

export async function footnoteDialog(doc) {
  var no = ensureNoteOptions(doc);
  var v = await formDlg('Chú thích chân & cuối trang', [
    { key: 'kind', type: 'select', label: 'Vị trí', value: 'footnote', options: [['footnote', 'Chú thích chân trang (Footnote)'], ['endnote', 'Chú thích cuối tài liệu (Endnote)']] },
    { key: 'numFmt', type: 'select', label: 'Định dạng số', value: no.footnote.numFmt, options: [['decimal', '1, 2, 3, ...'], ['lowerRoman', 'i, ii, iii, ...'], ['upperRoman', 'I, II, III, ...'], ['lowerLetter', 'a, b, c, ...'], ['upperLetter', 'A, B, C, ...']] },
    { key: 'start', type: 'number', label: 'Bắt đầu từ số', value: no.footnote.start },
    { key: 'restart', type: 'select', label: 'Đánh số lại', value: no.footnote.restart, options: [['continuous', 'Liên tục'], ['eachSect', 'Mỗi phần (Section)'], ['eachPage', 'Mỗi trang']] }
  ], { width: 420 });
  if (!v) return null;
  return setNoteOptions(doc, v);
}

// ================================================================ #15 CITATIONS & BIBLIOGRAPHY
export var CITATION_STYLES = ['APA', 'IEEE', 'MLA', 'Chicago'];

export function ensureSources(doc) {
  if (!Array.isArray(doc.sources)) doc.sources = [];
  if (CITATION_STYLES.indexOf(doc.citationStyle) < 0) doc.citationStyle = 'APA';
  return doc.sources;
}

export function upsertSource(doc, src) {
  var list = ensureSources(doc);
  var item = Object.assign({
    id: (src && src.id) || uid('src'),
    type: 'book',
    author: '',
    title: '',
    year: '',
    publisher: '',
    journal: '',
    city: '',
    url: ''
  }, src || {});
  var idx = -1;
  for (var i = 0; i < list.length; i++) {
    if (String(list[i].id) === String(item.id)) { idx = i; break; }
  }
  if (idx >= 0) list[idx] = item;
  else list.push(item);
  refreshCitationsDom(doc);
  if (doc.markDirty) doc.markDirty();
  return item;
}

export function deleteSource(doc, id) {
  var list = ensureSources(doc);
  doc.sources = list.filter(function (s) { return String(s.id) !== String(id); });
  refreshCitationsDom(doc);
  if (doc.markDirty) doc.markDirty();
  return doc.sources.length;
}

export function formatCitation(src, style, idx) {
  if (!src) return '';
  var st = CITATION_STYLES.indexOf(style) >= 0 ? style : 'APA';
  var author = src.author || 'Anon.';
  var shortAuthor = author.split(',')[0].trim();
  var year = src.year || 'n.d.';
  if (st === 'IEEE') return '[' + ((idx || 0) + 1) + ']';
  if (st === 'MLA') return '(' + shortAuthor + ')';
  if (st === 'Chicago') return '(' + shortAuthor + ' ' + year + ')';
  return '(' + shortAuthor + ', ' + year + ')';
}

export function formatBibliographyEntry(src, style, idx) {
  if (!src) return '';
  var st = CITATION_STYLES.indexOf(style) >= 0 ? style : 'APA';
  var author = src.author || 'Unknown';
  var title = src.title || 'Untitled';
  var year = src.year || 'n.d.';
  var pub = src.publisher || src.journal || '';
  if (st === 'IEEE') {
    return '[' + ((idx || 0) + 1) + '] ' + author + ', "' + title + '"' + (pub ? ', ' + pub : '') + ', ' + year + '.';
  }
  if (st === 'MLA') {
    return author + '. ' + title + '.' + (pub ? ' ' + pub + ',' : '') + ' ' + year + '.';
  }
  if (st === 'Chicago') {
    return author + '. ' + year + '. ' + title + '.' + (pub ? ' ' + pub + '.' : '');
  }
  return author + ' (' + year + '). ' + title + '.' + (pub ? ' ' + pub + '.' : '');
}

function refreshCitationsDom(doc) {
  var list = ensureSources(doc);
  var style = doc.citationStyle;
  $$('.wd-citation', doc.body).forEach(function (el) {
    var sid = el.getAttribute('data-src-id');
    var idx = -1;
    for (var i = 0; i < list.length; i++) if (String(list[i].id) === String(sid)) { idx = i; break; }
    if (idx >= 0) el.textContent = formatCitation(list[idx], style, idx);
  });
  var bib = doc.body.querySelector('.wd-bib');
  if (bib) {
    bib.setAttribute('data-style', style);
    bib.innerHTML = buildBibInnerHtml(doc);
  }
}

function buildBibInnerHtml(doc) {
  var list = ensureSources(doc);
  var style = doc.citationStyle;
  var out = '<div class="wd-bib-title">Tài liệu tham khảo (' + esc(style) + ')</div>';
  if (!list.length) {
    out += '<div class="wd-bib-item">Chưa có nguồn tài liệu tham khảo.</div>';
  } else {
    list.forEach(function (s, i) {
      out += '<div class="wd-bib-item" data-src-id="' + esc(s.id) + '">' + esc(formatBibliographyEntry(s, style, i)) + '</div>';
    });
  }
  return out;
}

export function setCitationStyle(doc, style) {
  ensureSources(doc);
  var next = CITATION_STYLES.indexOf(style) >= 0 ? style : 'APA';
  doc.citationStyle = next;
  refreshCitationsDom(doc);
  if (doc.markDirty) doc.markDirty();
  if (doc.refreshUi) doc.refreshUi();
  return next;
}

export function insertCitation(doc, sourceId) {
  ensureWord2Styles();
  var list = ensureSources(doc);
  var idx = -1;
  for (var i = 0; i < list.length; i++) {
    if (String(list[i].id) === String(sourceId)) { idx = i; break; }
  }
  if (idx < 0) {
    toast('Không tìm thấy nguồn trích dẫn', 'err');
    return null;
  }
  var src = list[idx];
  var txt = formatCitation(src, doc.citationStyle, idx);
  var span = h('span.wd-citation', { contenteditable: 'false', 'data-src-id': src.id }, txt);
  undoCmd(doc, 'Chèn trích dẫn', function () {
    insertNodeAtCaret(doc, span);
  });
  return span;
}

export function insertBibliography(doc) {
  ensureWord2Styles();
  ensureSources(doc);
  var bib = doc.body.querySelector('.wd-bib');
  undoCmd(doc, 'Chèn thư mục', function () {
    if (bib) {
      bib.setAttribute('data-style', doc.citationStyle);
      bib.innerHTML = buildBibInnerHtml(doc);
    } else {
      bib = h('div.wd-bib', { contenteditable: 'false', 'data-style': doc.citationStyle, html: buildBibInnerHtml(doc) });
      doc.body.appendChild(bib);
    }
  });
  return bib;
}

export async function manageSourcesDialog(doc) {
  ensureWord2Styles();
  ensureSources(doc);
  var wrap = h('div');
  var styleSel = h('select.inp', CITATION_STYLES.map(function (st) {
    var o = h('option', { value: st }, st);
    if (doc.citationStyle === st) o.selected = true;
    return o;
  }));
  var tblWrap = h('div');
  var draw = function () {
    tblWrap.innerHTML = '';
    var list = ensureSources(doc);
    if (!list.length) {
      tblWrap.appendChild(h('div.muted', 'Chưa có nguồn nào. Bấm "+ Thêm nguồn".'));
      return;
    }
    var tbl = h('table.wd-src-tbl',
      h('tr', h('th', 'Tác giả'), h('th', 'Tiêu đề'), h('th', 'Năm'), h('th', 'Trích dẫn'), h('th', ''))
    );
    list.forEach(function (s, i) {
      tbl.appendChild(h('tr',
        h('td', s.author || ''),
        h('td', s.title || ''),
        h('td', s.year || ''),
        h('td', formatCitation(s, styleSel.value, i)),
        h('td',
          h('button.btn', { onclick: function () { insertCitation(doc, s.id); } }, 'Chèn'),
          h('button.btn', { onclick: function () { deleteSource(doc, s.id); draw(); } }, 'Xóa')
        )
      ));
    });
    tblWrap.appendChild(tbl);
  };
  styleSel.addEventListener('change', function () { setCitationStyle(doc, styleSel.value); draw(); });
  var addBtn = h('button.btn.primary', {
    onclick: function () {
      formDlg('Thêm nguồn tài liệu', [
        { key: 'author', label: 'Tác giả' },
        { key: 'title', label: 'Tiêu đề' },
        { key: 'year', label: 'Năm' },
        { key: 'publisher', label: 'Nhà xuất bản / Tạp chí' }
      ]).then(function (v) {
        if (v && (v.author || v.title)) { upsertSource(doc, v); draw(); }
      });
    }
  }, '+ Thêm nguồn');
  var bibBtn = h('button.btn', { onclick: function () { insertBibliography(doc); } }, 'Chèn Thư mục');
  wrap.appendChild(h('div', { style: { display: 'flex', gap: '8px', alignItems: 'center', marginBottom: '8px' } }, h('label.lbl', 'Kiểu:'), styleSel, addBtn, bibBtn));
  wrap.appendChild(tblWrap);
  draw();
  await dialog({ title: 'Quản lý Nguồn & Trích dẫn', width: 620, body: wrap, buttons: [{ label: 'Đóng', primary: true }] });
}

// ================================================================ #5 INSERT TEXT FROM FILE
export async function insertTextFromFile(doc, fileObj) {
  var f = fileObj;
  if (!f) {
    var files = await Host.openFiles('.docx,.txt,.rtf', false);
    if (!files || !files.length) return false;
    f = files[0];
  }
  var name = f.name || 'file.txt';
  var bytes = f.bytes;
  var ext = extOf(name);
  var html = '';
  if (ext === 'docx' || ext === 'dotx' || ext === 'docm') {
    var r = await readDocx(bytes);
    html = r && r.html ? r.html : '';
  } else if (ext === 'rtf') {
    var rawRtf = typeof bytes === 'string' ? bytes : utf8Decode(bytes);
    html = rtfToHtml(rawRtf);
  } else {
    var txt = typeof bytes === 'string' ? bytes : utf8Decode(bytes);
    html = txt.split(/\r?\n\r?\n/).map(function (p) {
      return '<p>' + esc(p).replace(/\r?\n/g, '<br>') + '</p>';
    }).join('');
  }
  if (!html) return false;
  var frag = sanitizeHtmlFragment(html);
  undoCmd(doc, 'Chèn văn bản từ tệp', function () {
    insertNodeAtCaret(doc, frag);
  });
  return true;
}

// ================================================================ #1 TEXT EFFECTS & TYPOGRAPHY
var FX_CLASSES = ['wd-fx-outline', 'wd-fx-shadow', 'wd-fx-glow', 'wd-fx-reflection'];
export function applyTextEffect(doc, effect) {
  ensureWord2Styles();
  var fx = String(effect || 'none').toLowerCase();
  if (fx !== 'outline' && fx !== 'shadow' && fx !== 'glow' && fx !== 'reflection') fx = 'none';
  undoCmd(doc, 'Hiệu ứng chữ', function () {
    var sel = window.getSelection();
    if (sel && sel.rangeCount && !sel.getRangeAt(0).collapsed && doc.body.contains(sel.anchorNode)) {
      var r = sel.getRangeAt(0);
      var sp = h('span');
      if (fx !== 'none') {
        sp.classList.add('wd-fx-' + fx);
        sp.setAttribute('data-text-effect', fx);
      }
      try {
        r.surroundContents(sp);
      } catch (e) {
        var frag = r.extractContents();
        sp.appendChild(frag);
        r.insertNode(sp);
      }
      try {
        var nr = document.createRange();
        nr.selectNodeContents(sp);
        sel.removeAllRanges();
        sel.addRange(nr);
      } catch (e) {}
    } else {
      selBlks(doc).forEach(function (b) {
        FX_CLASSES.forEach(function (c) { b.classList.remove(c); });
        if (fx === 'none') {
          b.removeAttribute('data-text-effect');
        } else {
          b.classList.add('wd-fx-' + fx);
          b.setAttribute('data-text-effect', fx);
        }
      });
    }
  });
  return fx;
}

// ================================================================ #8 SET AS DEFAULT STYLE
export function applyDocDefaults(doc, defaults) {
  if (!doc || !doc.body || !defaults) return;
  if (defaults.font) doc.body.style.fontFamily = defaults.font;
  if (defaults.size) doc.body.style.fontSize = defaults.size + 'pt';
  if (defaults.lineHeight) doc.body.style.lineHeight = String(defaults.lineHeight);
  if (defaults.color) doc.body.style.color = defaults.color;
  if (defaults.spaceAfter != null && !doc.docCss) {
    $$('p', doc.body).forEach(function (p) {
      if (!p.style.marginBottom) p.style.marginBottom = defaults.spaceAfter + 'pt';
    });
  }
}

export function setAsDefaultStyle(doc, opts) {
  var cs = {};
  try { cs = (typeof getComputedStyle === 'function' ? getComputedStyle(doc.body) : doc.body.style) || {}; } catch (e) { cs = doc.body.style || {}; }
  var rawFont = (opts && opts.font) || doc.body.style.fontFamily || cs.fontFamily || settings().wordFont || 'Calibri';
  var font = String(rawFont).replace(/^['"]|['"]$/g, '').split(',')[0].trim() || 'Calibri';
  var rawSize = (opts && opts.size) || parseFloat(doc.body.style.fontSize) || (cs.fontSize ? Math.round(parseFloat(cs.fontSize) * 72 / 96 * 2) / 2 : 11);
  var size = isFinite(rawSize) && rawSize > 0 ? rawSize : 11;
  var lineHeight = (opts && opts.lineHeight) || doc.body.style.lineHeight || cs.lineHeight || 1.15;
  if (typeof lineHeight === 'string' && /px$/.test(lineHeight) && cs.fontSize) {
    lineHeight = Math.round((parseFloat(lineHeight) / Math.max(1, parseFloat(cs.fontSize))) * 100) / 100;
  }
  var spaceAfter = opts && opts.spaceAfter != null ? Number(opts.spaceAfter) : 8;
  var color = (opts && opts.color) || doc.body.style.color || '#000000';
  var def = { font: font, size: size, lineHeight: lineHeight, spaceAfter: spaceAfter, color: color };
  doc.docDefaults = def;
  applyDocDefaults(doc, def);
  saveSettings({
    wordFont: def.font,
    wordSize: def.size,
    wordLineHeight: def.lineHeight,
    wordSpaceAfter: def.spaceAfter,
    wordColor: def.color
  });
  if (doc.markDirty) doc.markDirty();
  toast('Đã đặt định dạng mặc định: ' + def.font + ' ' + def.size + 'pt', 'ok');
  return def;
}

// ================================================================ #21 MAILINGS: ADDRESS BLOCK, MERGE RULE, MATCH FIELDS, UPDATE LABELS
var DEFAULT_FIELD_ROLES = [
  ['name', 'Họ và tên', 'Tên'],
  ['company', 'Công ty / Tổ chức', 'Công ty'],
  ['address', 'Địa chỉ', 'Địa chỉ'],
  ['city', 'Thành phố / Tỉnh', 'TP'],
  ['phone', 'Điện thoại', 'Điện thoại'],
  ['email', 'Email', 'Email']
];

export function setFieldMap(doc, map) {
  doc._fieldMap = Object.assign({}, doc._fieldMap || {}, map || {});
  if (doc.markDirty) doc.markDirty();
  return doc._fieldMap;
}

export async function matchFieldsDialog(doc) {
  var fields = (doc._mergeFields || ['Tên', 'Địa chỉ', 'Điện thoại', 'Email']).slice();
  var map = doc._fieldMap || {};
  var opts = [['', '(Không khớp)']].concat(fields.map(function (f) { return [f, f]; }));
  var spec = DEFAULT_FIELD_ROLES.map(function (role) {
    return { key: role[0], type: 'select', label: role[1], value: map[role[0]] || '', options: opts };
  });
  var v = await formDlg('Khớp trường dữ liệu (Match Fields)', spec, { width: 440 });
  if (!v) return null;
  return setFieldMap(doc, v);
}

export function resolveFieldName(role, fieldMap, fallback) {
  if (fieldMap && fieldMap[role]) return fieldMap[role];
  return fallback || role;
}

export function insertAddressBlock(doc, template) {
  ensureWord2Styles();
  var fm = doc._fieldMap || {};
  var fName = resolveFieldName('name', fm, 'Tên');
  var fComp = resolveFieldName('company', fm, 'Công ty');
  var fAddr = resolveFieldName('address', fm, 'Địa chỉ');
  var fCity = resolveFieldName('city', fm, 'TP');
  var lines = template
    ? String(template).split('\n')
    : [
        '<span class="wd-mergefield" data-mf="' + esc(fName) + '">«' + esc(fName) + '»</span>',
        '<span class="wd-mergefield" data-mf="' + esc(fComp) + '">«' + esc(fComp) + '»</span>',
        '<span class="wd-mergefield" data-mf="' + esc(fAddr) + '">«' + esc(fAddr) + '»</span>',
        '<span class="wd-mergefield" data-mf="' + esc(fCity) + '">«' + esc(fCity) + '»</span>'
      ];
  var block = h('div.wd-addrblock', {
    contenteditable: 'false',
    'data-addr-tmpl': template || lines.join('\n'),
    html: lines.join('<br>')
  });
  undoCmd(doc, 'Chèn khối địa chỉ', function () {
    var blk = curBlk(doc);
    if (blk && blk.parentNode === doc.body) {
      if (!blk.textContent.trim() && !blk.querySelector('img,table,span')) {
        doc.body.insertBefore(block, blk);
        doc.body.removeChild(blk);
      } else {
        doc.body.insertBefore(block, blk.nextSibling);
      }
    } else {
      insertNodeAtCaret(doc, block);
    }
  });
  return block;
}

export function evalMergeRule(rule, rec, fieldMap) {
  if (!rule) return '';
  var key = rule.field || '';
  if (fieldMap && fieldMap[key]) key = fieldMap[key];
  var raw = rec && rec[key] != null ? String(rec[key]) : '';
  var cmp = rule.value != null ? String(rule.value) : '';
  var op = rule.op || 'eq';
  var pass = false;
  if (op === 'eq') pass = raw.toLowerCase() === cmp.toLowerCase();
  else if (op === 'neq') pass = raw.toLowerCase() !== cmp.toLowerCase();
  else if (op === 'contains') pass = raw.toLowerCase().indexOf(cmp.toLowerCase()) >= 0;
  else if (op === 'gt') pass = parseFloat(raw) > parseFloat(cmp);
  else if (op === 'lt') pass = parseFloat(raw) < parseFloat(cmp);
  else if (op === 'empty') pass = raw.trim() === '';
  else if (op === 'notempty') pass = raw.trim() !== '';
  return pass ? (rule.thenText || '') : (rule.elseText || '');
}

export function insertMergeRule(doc, rule) {
  ensureWord2Styles();
  var r = Object.assign({ field: '', op: 'eq', value: '', thenText: '', elseText: '' }, rule || {});
  var disp = '«IF ' + r.field + ' ' + r.op + ' "' + r.value + '" THEN "' + r.thenText + '" ELSE "' + r.elseText + '"»';
  var sp = h('span.wd-mergerule', {
    contenteditable: 'false',
    'data-rule-field': r.field,
    'data-rule-op': r.op,
    'data-rule-val': r.value,
    'data-rule-then': r.thenText,
    'data-rule-else': r.elseText
  }, disp);
  undoCmd(doc, 'Chèn quy tắc If...Then...Else', function () {
    insertNodeAtCaret(doc, sp);
  });
  return sp;
}

export async function insertMergeRuleDialog(doc) {
  var fields = doc._mergeFields || ['Tên', 'Địa chỉ', 'TP', 'Email'];
  var v = await formDlg('Quy tắc If...Then...Else', [
    { key: 'field', type: 'select', label: 'Trường dữ liệu', value: fields[0], options: fields.map(function (f) { return [f, f]; }) },
    { key: 'op', type: 'select', label: 'Điều kiện', value: 'eq', options: [['eq', 'Bằng (=)'], ['neq', 'Khác (≠)'], ['contains', 'Chứa'], ['gt', 'Lớn hơn (>)'], ['lt', 'Nhỏ hơn (<)'], ['empty', 'Rỗng'], ['notempty', 'Không rỗng']] },
    { key: 'value', label: 'So sánh với', value: '' },
    { key: 'thenText', label: 'Nếu đúng thì chèn', value: '' },
    { key: 'elseText', label: 'Nếu sai thì chèn', value: '' }
  ], { width: 440 });
  if (!v) return null;
  return insertMergeRule(doc, v);
}

export function updateLabels(doc) {
  var tbl = doc.body.querySelector('table.wd-labels') || doc.body.querySelector('table');
  if (!tbl) { toast('Không tìm thấy bảng nhãn nào', 'err'); return 0; }
  var cells = $$('td,th', tbl);
  if (cells.length < 2) return 0;
  var masterHtml = cells[0].innerHTML;
  var count = 0;
  undoCmd(doc, 'Cập nhật nhãn', function () {
    for (var i = 1; i < cells.length; i++) {
      cells[i].innerHTML = masterHtml;
      cells[i].setAttribute('data-label-idx', String(i));
      count++;
    }
  });
  toast('Đã cập nhật ' + count + ' nhãn từ ô đầu tiên', 'ok');
  return count;
}

// ================================================================ #28 VIEW MODES (print/outline/draft/focus/web/read)
export function setWordViewMode(doc, mode) {
  ensureWord2Styles();
  var m = String(mode || 'print').toLowerCase();
  if (m !== 'print' && m !== 'outline' && m !== 'draft' && m !== 'focus' && m !== 'web' && m !== 'read') m = 'print';
  doc.viewMode = m;
  var classes = ['view-web', 'view-read', 'view-outline', 'view-draft', 'view-focus'];
  classes.forEach(function (c) { doc.el.classList.remove(c); });
  if (m !== 'print') doc.el.classList.add('view-' + m);
  var exitBtn = doc.el.querySelector('.wd-focus-exit');
  if (m === 'focus') {
    if (!exitBtn) {
      exitBtn = h('button.wd-focus-exit', { onclick: function () { setWordViewMode(doc, 'print'); } }, 'Thoát Tập trung (Esc)');
      doc.el.appendChild(exitBtn);
    }
  } else if (exitBtn && exitBtn.parentNode) {
    exitBtn.parentNode.removeChild(exitBtn);
  }
  if (doc.updatePages) doc.updatePages();
  if (doc.refreshUi) doc.refreshUi();
  return m;
}
