// PowerPoint v0.2.1 P1/P2 features (A5)
// Android 6 (Chrome 44) compatible: no object spread, no optional chaining, no nullish coalescing, no lookbehind.
import { h, ic, esc, uid, deepClone, clamp, bytesToDataUrl } from '../core/util.js';
import { toast, showMenu, dialog, promptDlg, formDlg, colorPicker } from '../core/ui.js';
import Host from '../core/host.js';
import { FONT_LIST } from '../core/fonts.js';
import { SW, SH } from './ppt.js';
import { blankSlide } from './templates.js';
import * as AN from './anim.js';
import { readPptx } from './pptx.js';

// ---------------------------------------------------------------- dynamic CSS (never edit styles/)
var _cssDone = false;
export function ensurePpt021Styles() {
  if (_cssDone || typeof document === 'undefined' || !document.head) return;
  _cssDone = true;
  var css = [
    '.pp-guides{position:absolute;left:0;top:0;width:100%;height:100%;pointer-events:none;z-index:9;}',
    '.pp-guide-h,.pp-guide-v{position:absolute;pointer-events:none;}',
    '.pp-guide-h{left:0;right:0;top:50%;height:0;border-top:1px dashed rgba(220,53,69,0.78);}',
    '.pp-guide-v{top:0;bottom:0;left:50%;width:0;border-left:1px dashed rgba(220,53,69,0.78);}',
    '.pp-grid-overlay{position:absolute;left:0;top:0;width:100%;height:100%;pointer-events:none;z-index:1;opacity:0.45;}',
    '.pp-outline{width:236px;min-width:190px;max-width:300px;background:var(--bg2,#f7f7f7);border-right:1px solid var(--border,#ddd);overflow-y:auto;padding:8px;display:flex;flex-direction:column;gap:8px;box-sizing:border-box;z-index:5;}',
    '.pp-outline-head{display:flex;align-items:center;justify-content:space-between;font-weight:600;font-size:12px;padding:2px 4px;border-bottom:1px solid var(--border,#ddd);}',
    '.pp-outline-item{background:var(--bg,#fff);border:1px solid var(--border,#ddd);border-radius:4px;padding:6px;cursor:pointer;}',
    '.pp-outline-item.on{border-color:#c43e1c;box-shadow:0 0 0 1px #c43e1c;}',
    '.pp-outline-no{font-size:11px;font-weight:700;color:#c43e1c;margin-bottom:3px;display:flex;justify-content:space-between;align-items:center;}',
    '.pp-outline-title{width:100%;box-sizing:border-box;border:1px solid transparent;font-weight:600;font-size:12px;padding:2px 4px;border-radius:3px;background:transparent;color:inherit;}',
    '.pp-outline-title:focus{border-color:#4472c4;background:#fff;outline:none;}',
    '.pp-outline-body{width:100%;box-sizing:border-box;border:1px solid transparent;font-size:11px;padding:2px 4px;border-radius:3px;resize:vertical;min-height:42px;background:transparent;color:inherit;font-family:inherit;}',
    '.pp-outline-body:focus{border-color:#4472c4;background:#fff;outline:none;}',
    '.pp-fmt-pane{width:264px;min-width:236px;max-width:300px;background:var(--bg2,#f7f7f7);border-left:1px solid var(--border,#ddd);overflow-y:auto;padding:10px;box-sizing:border-box;font-size:12px;display:flex;flex-direction:column;gap:8px;z-index:6;}',
    '.pp-fmt-head{display:flex;align-items:center;justify-content:space-between;font-weight:600;border-bottom:1px solid var(--border,#ddd);padding-bottom:6px;}',
    '.pp-fmt-sec{background:var(--bg,#fff);border:1px solid var(--border,#e0e0e0);border-radius:4px;padding:8px;display:flex;flex-direction:column;gap:6px;}',
    '.pp-fmt-sec-t{font-size:11px;font-weight:700;color:#555;text-transform:uppercase;letter-spacing:0.4px;}',
    '.pp-fmt-row{display:flex;align-items:center;gap:6px;}',
    '.pp-fmt-row label{width:76px;font-size:11px;color:#444;flex-shrink:0;}',
    '.pp-fmt-row input,.pp-fmt-row select{flex:1;min-width:0;padding:3px 5px;border:1px solid #ccc;border-radius:3px;font-size:12px;box-sizing:border-box;}',
    '.pp-fmt-grid2{display:flex;gap:6px;}',
    '.pp-fmt-grid2>div{flex:1;display:flex;flex-direction:column;gap:2px;}',
    '.pp-fmt-grid2 span{font-size:10px;color:#666;}',
    '.pp-fmt-grid2 input{width:100%;padding:3px 4px;border:1px solid #ccc;border-radius:3px;font-size:12px;box-sizing:border-box;}',
    '.pp-anim-row{display:flex;align-items:center;gap:6px;padding:6px;border:1px solid #e2e2e2;border-radius:4px;margin-bottom:6px;background:#fff;font-size:12px;}',
    '.pp-anim-row.sel{border-color:#c43e1c;background:#fff8f6;}',
    '.pp-anim-row .pp-anim-meta{flex:1;min-width:0;}',
    '.pp-anim-btns{display:flex;gap:3px;flex-shrink:0;}',
    '.pp-anim-btns button{padding:2px 6px;font-size:11px;border:1px solid #ccc;border-radius:3px;background:#f8f8f8;cursor:pointer;}',
    '.pp-anim-btns button:hover{background:#eaeaea;}',
    '.pp-zoom-badge{position:absolute;top:6px;right:6px;background:rgba(0,0,0,0.6);color:#fff;font-size:11px;padding:2px 6px;border-radius:10px;pointer-events:none;font-weight:600;}',
    '.pp-presenter{position:fixed;inset:0;background:#1b1b1e;color:#fff;z-index:10002;display:flex;flex-direction:column;font-family:Segoe UI,Arial,sans-serif;}',
    '.pp-pres-top{display:flex;align-items:center;justify-content:space-between;padding:8px 16px;background:#111;font-size:13px;border-bottom:1px solid #333;}',
    '.pp-pres-main{flex:1;display:flex;gap:14px;padding:14px;min-height:0;}',
    '.pp-pres-cur{flex:2;display:flex;align-items:center;justify-content:center;background:#000;border-radius:6px;overflow:hidden;position:relative;}',
    '.pp-pres-side{flex:1;display:flex;flex-direction:column;gap:10px;min-width:260px;}',
    '.pp-pres-next{background:#000;border:1px solid #444;border-radius:6px;overflow:hidden;position:relative;aspect-ratio:16/9;}',
    '.pp-pres-notes{flex:1;background:#26262b;border:1px solid #444;border-radius:6px;padding:10px;overflow-y:auto;font-size:15px;line-height:1.45;white-space:pre-wrap;}',
    '.pp-pres-bar{display:flex;align-items:center;justify-content:center;gap:10px;padding:10px;background:#111;border-top:1px solid #333;}',
    '.pp-pres-bar button{background:#333;color:#fff;border:1px solid #555;border-radius:4px;padding:6px 14px;cursor:pointer;font-size:13px;}',
    '.pp-pres-bar button:hover{background:#4a4a4a;}',
    '.pp-pres-bar button,.pp-pres-top button{margin:0 4px}.pp-pres-top button{background:#333;color:#fff;border:1px solid #555;border-radius:4px;padding:4px 10px;font-size:12px}.pp-pres-bar button.on{background:#c50f1f}.pp-pres-ext{color:#ffb900;padding:0 10px}.pp-pres-ext.on{color:#6ccb5f}.pp-pres-top{flex-wrap:wrap}.pp-pres-bar{flex-wrap:wrap}.pp-pres-bar button{min-height:40px}',
    '.pp-pres-dot{display:none;position:absolute;width:14px;height:14px;margin:-7px 0 0 -7px;border-radius:50%;background:#ff2020;box-shadow:0 0 10px 4px rgba(255,40,40,.6);z-index:9;pointer-events:none}.pp-presenter.black .pp-pres-cur{opacity:.35}',
    '@media (max-width:760px){.pp-pres-main{flex-direction:column;padding:8px}.pp-pres-cur{flex:none;height:56vw}.pp-pres-side{min-width:0;min-height:0;margin-top:8px}.pp-pres-next{width:46vw;flex:none}}',
    '.pp-cmp-row{display:flex;align-items:center;gap:8px;padding:6px 8px;border:1px solid #e0e0e0;border-radius:4px;margin-bottom:6px;font-size:12px;}',
    '.pp-cmp-tag{font-size:10px;font-weight:700;padding:2px 6px;border-radius:3px;text-transform:uppercase;color:#fff;flex-shrink:0;}',
    '.pp-cmp-added .pp-cmp-tag{background:#107c10;}',
    '.pp-cmp-removed .pp-cmp-tag{background:#c50f1f;}',
    '.pp-cmp-modified .pp-cmp-tag{background:#ca5010;}',
    '.pp-cmp-unchanged .pp-cmp-tag{background:#777;}'
  ].join('\n');
  var st = document.createElement('style');
  st.id = 'oos-ppt021-css';
  st.textContent = css;
  document.head.appendChild(st);
}

// ---------------------------------------------------------------- shared helpers
function plainText(html) {
  if (typeof document !== 'undefined') {
    var d = document.createElement('div');
    d.innerHTML = html || '';
    return (d.textContent || '').trim();
  }
  return String(html || '').replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
}
function hexClean(c) {
  if (!c) return null;
  var s = String(c).replace('#', '').trim();
  if (s.length === 3) s = s[0] + s[0] + s[1] + s[1] + s[2] + s[2];
  return /^[0-9a-f]{6}$/i.test(s) ? '#' + s.toUpperCase() : null;
}
function hexToRgba(hexCol, alpha) {
  var h6 = hexClean(hexCol);
  if (!h6) return 'rgba(0,0,0,' + alpha + ')';
  var r = parseInt(h6.slice(1, 3), 16);
  var g = parseInt(h6.slice(3, 5), 16);
  var b = parseInt(h6.slice(5, 7), 16);
  return 'rgba(' + r + ',' + g + ',' + b + ',' + alpha + ')';
}
function normValign(v) {
  if (v === 't' || v === 'top') return 'top';
  if (v === 'ctr' || v === 'middle' || v === 'center') return 'middle';
  if (v === 'b' || v === 'bottom') return 'bottom';
  return 'top';
}
export function valignToOoxml(v) {
  if (v === 'middle' || v === 'ctr' || v === 'center') return 'ctr';
  if (v === 'bottom' || v === 'b') return 'b';
  if (v === 'top' || v === 't') return 't';
  return '';
}

// ---------------------------------------------------------------- #10 Animation Painter
var ANIM_FIELDS = ['anim', 'animEmph', 'animExit', 'animPath', 'animPathD', 'animStart', 'animDur', 'animDelay'];
export function copyAnimFromObj(doc, srcObj) {
  var o = srcObj || doc.selectedObj;
  if (!o) { toast('Chọn đối tượng có hoạt ảnh để sao chép', 'err'); return null; }
  var props = {};
  var hasAny = false;
  ANIM_FIELDS.forEach(function (k) {
    if (o[k] !== undefined && o[k] !== null && o[k] !== '') {
      props[k] = o[k];
      if (k === 'anim' || k === 'animEmph' || k === 'animExit' || k === 'animPath') hasAny = true;
    }
  });
  var seqEntries = AN.sequence(doc.slide).filter(function (a) { return a.o === o || a.o.id === o.id; }).map(function (a) {
    return { cls: a.cls, type: a.type, start: a.start || o.animStart || 'click', dur: a.dur != null ? a.dur : (o.animDur != null ? o.animDur : null), delay: a.delay != null ? a.delay : (o.animDelay || 0) };
  });
  if (!hasAny && !seqEntries.length) {
    toast('Đối tượng chưa có hoạt ảnh', 'err');
    return null;
  }
  doc._animPainter = { props: deepClone(props), entries: deepClone(seqEntries), active: true };
  toast('Đã sao chép hoạt ảnh — bấm vào đối tượng khác để áp dụng');
  return doc._animPainter;
}

export function applyAnimPainter(doc, targetObj, keep) {
  var p = doc._animPainter;
  if (!p) { toast('Chưa sao chép hoạt ảnh nào', 'err'); return false; }
  var o = targetObj || doc.selectedObj;
  if (!o) { toast('Chọn đối tượng đích để dán hoạt ảnh', 'err'); return false; }
  doc.change('Dán hoạt ảnh', function () {
    if (!o.id) o.id = uid('o');
    ANIM_FIELDS.forEach(function (k) { delete o[k]; });
    Object.keys(p.props).forEach(function (k) { o[k] = p.props[k]; });
    var s = doc.slide;
    s.animOrder = (s.animOrder || []).filter(function (a) { return a[0] !== o.id; });
    if (p.entries && p.entries.length) {
      p.entries.forEach(function (en) {
        s.animOrder.push([o.id, en.cls, en.start || 'click', en.dur != null ? en.dur : null, en.delay || 0]);
      });
    } else {
      ['entr', 'emph', 'exit', 'path'].forEach(function (cls) {
        var f = AN.fieldOf(cls);
        if (o[f]) s.animOrder.push([o.id, cls, o.animStart || 'click', o.animDur != null ? o.animDur : null, o.animDelay || 0]);
      });
    }
    if (!s.animOrder.length) delete s.animOrder;
  });
  if (!keep) doc._animPainter.active = false;
  toast('Đã áp dụng hoạt ảnh');
  return true;
}

export function toggleAnimPainter(doc) {
  if (doc._animPainter && doc._animPainter.active) {
    doc._animPainter.active = false;
    toast('Đã tắt Sao chép hoạt ảnh');
    return false;
  }
  return !!copyAnimFromObj(doc, doc.selectedObj);
}

// ---------------------------------------------------------------- #11 Move Earlier/Later + Delay + Enhanced Anim Pane
export function moveAnimOrder(doc, idx, delta) {
  var s = doc.slide;
  if (!s) return false;
  var moved = false;
  doc.change('Thứ tự hoạt ảnh', function () {
    moved = AN.moveOrder(s, idx, delta);
  });
  return moved;
}

export function setAnimDelay(doc, obj, delaySec, cls) {
  var o = (typeof obj === 'number' || typeof obj === 'string') ? doc.selectedObj : (obj || doc.selectedObj);
  var val = (typeof obj === 'number' || typeof obj === 'string') ? obj : delaySec;
  if (!o) { toast('Chọn đối tượng có hoạt ảnh', 'err'); return false; }
  var d = Math.max(0, Math.round((parseFloat(val) || 0) * 100) / 100);
  doc.change('Độ trễ hoạt ảnh', function () {
    if (!o.id) o.id = uid('o');
    o.animDelay = d;
    var s = doc.slide;
    var seq = AN.sequence(s);
    if (!s.animOrder || !s.animOrder.length) {
      s.animOrder = seq.map(function (a) { return [a.o.id, a.cls, a.start || 'click', a.dur != null ? a.dur : null, a.delay || 0]; });
    }
    s.animOrder.forEach(function (a) {
      if (a[0] === o.id && (!cls || a[1] === cls)) {
        while (a.length < 5) a.push(a.length === 2 ? (o.animStart || 'click') : a.length === 3 ? (o.animDur != null ? o.animDur : null) : 0);
        a[4] = d;
      }
    });
  });
  return d;
}

export function setAnimStart(doc, obj, start, cls) {
  var o = obj || doc.selectedObj;
  if (!o) return false;
  doc.change('Bắt đầu hoạt ảnh', function () {
    o.animStart = start;
    var s = doc.slide;
    var seq = AN.sequence(s);
    if (!s.animOrder || !s.animOrder.length) {
      s.animOrder = seq.map(function (a) { return [a.o.id, a.cls, a.start || 'click', a.dur != null ? a.dur : null, a.delay || 0]; });
    }
    s.animOrder.forEach(function (a) {
      if (a[0] === o.id && (!cls || a[1] === cls)) {
        while (a.length < 5) a.push(a.length === 2 ? 'click' : a.length === 3 ? null : 0);
        a[2] = start;
      }
    });
  });
  return true;
}

export function setAnimDuration(doc, obj, durSec, cls) {
  var o = obj || doc.selectedObj;
  if (!o) return false;
  var dur = Math.max(0.1, Math.round((parseFloat(durSec) || 0.5) * 100) / 100);
  doc.change('Thời lượng hoạt ảnh', function () {
    o.animDur = dur;
    var s = doc.slide;
    var seq = AN.sequence(s);
    if (!s.animOrder || !s.animOrder.length) {
      s.animOrder = seq.map(function (a) { return [a.o.id, a.cls, a.start || 'click', a.dur != null ? a.dur : null, a.delay || 0]; });
    }
    s.animOrder.forEach(function (a) {
      if (a[0] === o.id && (!cls || a[1] === cls)) {
        while (a.length < 5) a.push(a.length === 2 ? 'click' : a.length === 3 ? null : 0);
        a[3] = dur;
      }
    });
  });
  return dur;
}

export function animPane021(doc) {
  ensurePpt021Styles();
  var box = h('div');
  var stLabel = { click: 'Khi bấm', with: 'Cùng lúc', after: 'Sau mục trước' };
  var render = function () {
    box.innerHTML = '';
    var seq = AN.sequence(doc.slide);
    if (!seq.length) {
      box.appendChild(h('p.muted', 'Chưa có hoạt ảnh trên trang này. Chọn đối tượng rồi thêm hoạt ảnh.'));
      return;
    }
    seq.forEach(function (a, i) {
      var row = h('div.pp-anim-row' + (doc.selectedObj === a.o ? '.sel' : ''));
      var name = (a.o.ph || a.o.type) + ' — ' + AN.labelOf(a.cls, a.type);
      var meta = h('div.pp-anim-meta',
        h('div', { style: { fontWeight: '600' } }, (i + 1) + '. [' + AN.CLASS_NAME[a.cls] + '] ' + name),
        h('div', { style: { color: '#666', fontSize: '11px' } },
          (stLabel[a.start || 'click'] || a.start) + ' · ' + (a.dur || 0.5) + 's' + (a.delay ? (' · trễ ' + a.delay + 's') : '')
        )
      );
      var up = h('button', { title: 'Di chuyển sớm hơn', onclick: function () { moveAnimOrder(doc, i, -1); render(); } }, '▲');
      var dn = h('button', { title: 'Di chuyển muộn hơn', onclick: function () { moveAnimOrder(doc, i, 1); render(); } }, '▼');
      var dl = h('button', { title: 'Độ trễ (s)', onclick: function () {
        promptDlg('Độ trễ (giây):', String(a.delay || 0), 'Độ trễ hoạt ảnh').then(function (v) {
          if (v != null) { setAnimDelay(doc, a.o, v, a.cls); render(); }
        });
      } }, '⏱');
      var cp = h('button', { title: 'Sao chép hoạt ảnh', onclick: function () { copyAnimFromObj(doc, a.o); } }, '📋');
      var rm = h('button', { title: 'Xóa hoạt ảnh', onclick: function () {
        doc.change('Xóa hoạt ảnh', function () { AN.setEffect(doc.slide, a.o, a.cls, null); });
        render();
      } }, '✕');
      row.appendChild(meta);
      row.appendChild(h('div.pp-anim-btns', up, dn, dl, cp, rm));
      row.addEventListener('click', function (e) {
        if (e.target.tagName === 'BUTTON') return;
        doc.selectedObj = a.o; doc.renderSlide(); doc.onSelection(); render();
      });
      box.appendChild(row);
    });
  };
  render();
  return dialog({ title: 'Ngăn Hoạt ảnh', width: 520, body: box, buttons: [{ label: 'Đóng', primary: true }] });
}

// ---------------------------------------------------------------- #4 Replace Fonts
export function collectUsedFonts(doc) {
  var map = {};
  var add = function (f) {
    if (!f) return;
    var clean = String(f).replace(/['"]/g, '').split(',')[0].trim();
    if (clean) map[clean] = 1;
  };
  if (doc.theme && doc.theme.font) add(doc.theme.font);
  if (doc.master && doc.master.font) add(doc.master.font);
  var scanHtml = function (html) {
    if (!html) return;
    var s = String(html);
    var re1 = /font-family\s*:\s*([^;"']+)/gi, m;
    while ((m = re1.exec(s))) add(m[1]);
    var re2 = /face\s*=\s*["']([^"']+)["']/gi;
    while ((m = re2.exec(s))) add(m[1]);
  };
  (doc.slides || []).forEach(function (sl) {
    (sl.objects || []).forEach(function (o) {
      if (o.font) add(o.font);
      scanHtml(o.html);
      scanHtml(o.text);
      if (o.type === 'table' && o.rows) o.rows.forEach(function (r) { r.forEach(scanHtml); });
    });
  });
  return Object.keys(map).sort();
}

function replaceFontInHtml(html, oldLower, newFont) {
  if (!html) return { html: html, changed: 0 };
  var changed = 0;
  var escOld = oldLower.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  var out = String(html).replace(/(font-family\s*:\s*)(['"]?)([^;"']+)\2/gi, function (all, pfx, q, val) {
    var first = String(val).split(',')[0].replace(/['"]/g, '').trim().toLowerCase();
    if (first === oldLower) { changed++; return pfx + q + newFont + q; }
    return all;
  });
  out = out.replace(/(face\s*=\s*)(['"])([^"']+)\2/gi, function (all, pfx, q, val) {
    if (String(val).trim().toLowerCase() === oldLower) { changed++; return pfx + q + newFont + q; }
    return all;
  });
  return { html: out, changed: changed };
}

export function replaceFonts(doc, oldFont, newFont) {
  var oldF = String(oldFont || '').trim();
  var newF = String(newFont || '').trim();
  if (!oldF || !newF) return { objects: 0, html: 0, theme: 0, master: 0, total: 0 };
  var oldLower = oldF.toLowerCase();
  var counts = { objects: 0, html: 0, theme: 0, master: 0, total: 0 };
  doc.change('Thay thế phông chữ', function () {
    if (doc.theme && doc.theme.font && doc.theme.font.trim().toLowerCase() === oldLower) {
      doc.theme = Object.assign({}, doc.theme, { font: newF });
      counts.theme = 1;
    }
    if (doc.master && doc.master.font && doc.master.font.trim().toLowerCase() === oldLower) {
      doc.master = Object.assign({}, doc.master, { font: newF });
      counts.master = 1;
    }
    (doc.slides || []).forEach(function (sl) {
      (sl.objects || []).forEach(function (o) {
        if (o.font && o.font.trim().toLowerCase() === oldLower) {
          o.font = newF;
          counts.objects++;
        }
        if (o.html) {
          var r1 = replaceFontInHtml(o.html, oldLower, newF);
          if (r1.changed) { o.html = r1.html; counts.html += r1.changed; }
        }
        if (o.text) {
          var r2 = replaceFontInHtml(o.text, oldLower, newF);
          if (r2.changed) { o.text = r2.html; counts.html += r2.changed; }
        }
        if (o.type === 'table' && o.rows) {
          o.rows.forEach(function (row) {
            for (var c = 0; c < row.length; c++) {
              var rc = replaceFontInHtml(row[c], oldLower, newF);
              if (rc.changed) { row[c] = rc.html; counts.html += rc.changed; }
            }
          });
        }
      });
    });
  });
  counts.total = counts.objects + counts.html + counts.theme + counts.master;
  return counts;
}

export function replaceFontsDialog(doc) {
  var used = collectUsedFonts(doc);
  var oldOpts = (used.length ? used : FONT_LIST.slice(0, 10)).map(function (f) { return [f, f]; });
  var newOpts = FONT_LIST.map(function (f) { return [f, f]; });
  return formDlg('Thay thế phông chữ toàn bài', [
    { key: 'oldFont', type: 'select', label: 'Phông cần thay', value: oldOpts[0] ? oldOpts[0][0] : 'Calibri', options: oldOpts },
    { key: 'newFont', type: 'select', label: 'Thay bằng phông', value: 'Arial', options: newOpts }
  ]).then(function (v) {
    if (!v) return null;
    var r = replaceFonts(doc, v.oldFont, v.newFont);
    toast('Đã thay "' + v.oldFont + '" → "' + v.newFont + '" (' + r.total + ' vị trí)');
    return r;
  });
}

// ---------------------------------------------------------------- #2 Text Columns / Direction / Vertical Align
export function setTextColumns(doc, n) {
  var o = doc.selectedObj;
  if (!o) { toast('Chọn một hộp văn bản hoặc hình', 'err'); return false; }
  var cols = clamp(parseInt(n, 10) || 1, 1, 3);
  doc.change('Cột văn bản', function () {
    if (cols === 1) delete o.cols;
    else o.cols = cols;
  });
  return cols;
}

export function setTextDir(doc, dir) {
  var o = doc.selectedObj;
  if (!o) { toast('Chọn một hộp văn bản hoặc hình', 'err'); return false; }
  var valid = ['horz', 'vert', 'vert270', 'wordArtVert'];
  var d = valid.indexOf(dir) >= 0 ? dir : 'horz';
  doc.change('Hướng chữ', function () {
    if (d === 'horz') delete o.textDir;
    else o.textDir = d;
  });
  return d;
}

export function setTextValign(doc, valign) {
  var o = doc.selectedObj;
  if (!o) { toast('Chọn một hộp văn bản hoặc hình', 'err'); return false; }
  var nv = normValign(valign);
  doc.change('Căn dọc văn bản', function () {
    o.valign = nv;
  });
  return nv;
}

// ---------------------------------------------------------------- P2 #1 Character Spacing
export var CHAR_SPACING_PRESETS = [
  [-300, 'Rất chặt (-3 pt)'],
  [-150, 'Chặt (-1.5 pt)'],
  [0, 'Bình thường (0 pt)'],
  [300, 'Thưa (+3 pt)'],
  [600, 'Rất thưa (+6 pt)']
];

export function setCharSpacing(doc, spc) {
  var o = doc.selectedObj;
  if (!o) { toast('Chọn một hộp văn bản hoặc hình', 'err'); return false; }
  var val = Math.round(Number(spc) || 0);
  doc.change('Giãn cách ký tự', function () {
    if (!val) delete o.charSpacing;
    else o.charSpacing = val;
  });
  return val;
}

export function charSpacingMenu(doc) {
  var cur = doc.selectedObj ? (doc.selectedObj.charSpacing || 0) : 0;
  var items = CHAR_SPACING_PRESETS.map(function (p) {
    return { label: p[1], checked: cur === p[0] || undefined, run: function () { setCharSpacing(doc, p[0]); } };
  });
  items.push({ sep: true });
  items.push({ label: 'Tùy chỉnh…', run: function () {
    promptDlg('Giãn cách ký tự (pt, VD: -1.5, 0, 3, 6):', String(cur / 100), 'Giãn cách ký tự').then(function (v) {
      if (v != null && v !== '') setCharSpacing(doc, Math.round((parseFloat(v) || 0) * 100));
    });
  } });
  return items;
}

// ---------------------------------------------------------------- #3 Shape Quick Styles + Effects + Format Object Pane
export var SHAPE_QUICK_STYLES = [
  { id: 'accent1', name: 'Xanh nhấn', fill: '#4472C4', stroke: '#2F5597', strokeW: 1.5, color: '#FFFFFF', effect: null },
  { id: 'accent2', name: 'Cam nhấn', fill: '#ED7D31', stroke: '#AE5A21', strokeW: 1.5, color: '#FFFFFF', effect: null },
  { id: 'accent3', name: 'Xám nhấn', fill: '#A5A5A5', stroke: '#787878', strokeW: 1.5, color: '#FFFFFF', effect: null },
  { id: 'accent4', name: 'Vàng nhấn', fill: '#FFC000', stroke: '#BF9000', strokeW: 1.5, color: '#1F1F1F', effect: null },
  { id: 'accent5', name: 'Xanh trời', fill: '#5B9BD5', stroke: '#41719C', strokeW: 1.5, color: '#FFFFFF', effect: null },
  { id: 'accent6', name: 'Xanh lá', fill: '#70AD47', stroke: '#507E32', strokeW: 1.5, color: '#FFFFFF', effect: null },
  { id: 'outline_blue', name: 'Viền xanh', fill: 'none', stroke: '#4472C4', strokeW: 2.5, color: '#2F5597', effect: null },
  { id: 'soft_blue', name: 'Tô nhẹ xanh', fill: '#D9E2F3', stroke: '#4472C4', strokeW: 1.5, color: '#1F3864', effect: null },
  { id: 'soft_green', name: 'Tô nhẹ lá', fill: '#E2EFDA', stroke: '#70AD47', strokeW: 1.5, color: '#375623', effect: null },
  { id: 'dark_shadow', name: 'Tối đổ bóng', fill: '#262626', stroke: '#000000', strokeW: 1, color: '#FFFFFF', effect: 'shadow', effectCfg: { shadowColor: '#000000', shadowBlur: 10, shadowDist: 6, shadowDir: 45 } },
  { id: 'card_shadow', name: 'Thẻ nổi', fill: '#FFFFFF', stroke: '#D0D7DE', strokeW: 1, color: '#1F2328', effect: 'shadow', effectCfg: { shadowColor: '#000000', shadowBlur: 12, shadowDist: 4, shadowDir: 90 } },
  { id: 'glow_cyan', name: 'Phát sáng xanh', fill: '#0F6CBD', stroke: '#50E6FF', strokeW: 2, color: '#FFFFFF', effect: 'glow', effectCfg: { glowColor: '#50E6FF', glowRad: 12 } }
];

export function applyShapeQuickStyle(doc, styleIdOrObj) {
  var o = doc.selectedObj;
  if (!o) { toast('Chọn một hình hoặc hộp văn bản', 'err'); return false; }
  var st = typeof styleIdOrObj === 'string'
    ? SHAPE_QUICK_STYLES.find(function (x) { return x.id === styleIdOrObj; })
    : styleIdOrObj;
  if (!st) return false;
  doc.change('Kiểu nhanh hình', function () {
    o.fill = st.fill;
    o.stroke = st.stroke;
    o.strokeW = st.strokeW != null ? st.strokeW : 0;
    if (st.color) o.color = st.color;
    if (st.effect) {
      o.effect = st.effect;
      if (st.effectCfg) o.effectCfg = deepClone(st.effectCfg);
    } else {
      delete o.effect;
      delete o.effectCfg;
    }
  });
  return true;
}

export function setShapeEffect(doc, effect, opts) {
  var o = doc.selectedObj;
  if (!o) { toast('Chọn một đối tượng', 'err'); return false; }
  opts = opts || {};
  doc.change('Hiệu ứng hình', function () {
    if (!effect || effect === 'none') {
      delete o.effect;
      delete o.effectCfg;
      return;
    }
    var cfg = Object.assign({}, o.effectCfg || {});
    if (effect === 'shadow' || effect === 'both') {
      cfg.shadowColor = opts.shadowColor || opts.color || cfg.shadowColor || '#000000';
      cfg.shadowBlur = opts.shadowBlur != null ? opts.shadowBlur : (opts.blur != null ? opts.blur : (cfg.shadowBlur != null ? cfg.shadowBlur : 8));
      cfg.shadowDist = opts.shadowDist != null ? opts.shadowDist : (opts.dist != null ? opts.dist : (cfg.shadowDist != null ? cfg.shadowDist : 5));
      cfg.shadowDir = opts.shadowDir != null ? opts.shadowDir : (opts.dir != null ? opts.dir : (cfg.shadowDir != null ? cfg.shadowDir : 45));
    }
    if (effect === 'glow' || effect === 'both') {
      cfg.glowColor = opts.glowColor || opts.color || cfg.glowColor || '#FFC000';
      cfg.glowRad = opts.glowRad != null ? opts.glowRad : (opts.rad != null ? opts.rad : (cfg.glowRad != null ? cfg.glowRad : 10));
    }
    o.effect = effect;
    o.effectCfg = cfg;
  });
  return true;
}

export function effectCss(o, scale) {
  if (!o || !o.effect || o.effect === 'none') return '';
  var sc = scale || 1;
  var cfg = o.effectCfg || {};
  var parts = [];
  if (o.effect === 'shadow' || o.effect === 'both') {
    var dist = (cfg.shadowDist != null ? cfg.shadowDist : 5) * sc;
    var blur = (cfg.shadowBlur != null ? cfg.shadowBlur : 8) * sc;
    var dir = ((cfg.shadowDir != null ? cfg.shadowDir : 45) * Math.PI) / 180;
    var dx = Math.round(Math.cos(dir) * dist * 10) / 10;
    var dy = Math.round(Math.sin(dir) * dist * 10) / 10;
    var scCol = hexToRgba(cfg.shadowColor || '#000000', 0.45);
    parts.push('drop-shadow(' + dx + 'px ' + dy + 'px ' + Math.round(blur * 10) / 10 + 'px ' + scCol + ')');
  }
  if (o.effect === 'glow' || o.effect === 'both') {
    var rad = (cfg.glowRad != null ? cfg.glowRad : 10) * sc;
    var gCol = hexToRgba(cfg.glowColor || '#FFC000', 0.72);
    parts.push('drop-shadow(0 0 ' + Math.round(rad * 10) / 10 + 'px ' + gCol + ')');
  }
  return parts.join(' ');
}

export function refreshFormatPane(doc) {
  if (doc && doc._fmtPane && doc._fmtPane._refresh) doc._fmtPane._refresh();
}

export function formatObjectPane(doc, forceShow) {
  ensurePpt021Styles();
  if (doc._fmtPane && doc._fmtPane.parentNode && forceShow !== true) {
    doc._fmtPane.parentNode.removeChild(doc._fmtPane);
    doc._fmtPane = null;
    doc.fit && doc.fit();
    return null;
  }
  if (doc._fmtPane && doc._fmtPane.parentNode && forceShow === true) {
    refreshFormatPane(doc);
    return doc._fmtPane;
  }
  var pane = h('div.pp-fmt-pane');
  var body = h('div', { style: { display: 'flex', flexDirection: 'column', gap: '8px' } });
  var closeBtn = h('button', { title: 'Đóng', style: { border: 'none', background: 'transparent', cursor: 'pointer', fontSize: '14px' }, onclick: function () { formatObjectPane(doc); } }, '✕');
  pane.appendChild(h('div.pp-fmt-head', h('span', 'Định dạng đối tượng'), closeBtn));
  pane.appendChild(body);

  var commit = function (label, fn) {
    doc.change(label, fn);
    if (doc.selectedObj && doc.canvas) {
      var ne = doc.canvas.querySelector('[data-id="' + doc.selectedObj.id + '"]');
      if (ne) ne.classList.add('sel');
    }
  };

  var build = function () {
    body.innerHTML = '';
    var o = doc.selectedObj;
    if (!o) {
      body.appendChild(h('div.muted', { style: { padding: '8px 0' } }, 'Chọn một đối tượng trên trang chiếu để chỉnh thông số.'));
      return;
    }
    var num = function (label, val, onChg, min, max, step) {
      var inp = h('input', { type: 'number', value: Math.round((val || 0) * 10) / 10, step: step || 1 });
      if (min != null) inp.min = min;
      if (max != null) inp.max = max;
      inp.addEventListener('change', function () { onChg(parseFloat(inp.value) || 0); });
      return h('div', h('span', label), inp);
    };
    body.appendChild(h('div.pp-fmt-sec',
      h('div.pp-fmt-sec-t', 'Vị trí & Kích thước'),
      h('div.pp-fmt-grid2',
        num('X (px)', o.x, function (v) { commit('Di chuyển X', function () { o.x = v; }); }),
        num('Y (px)', o.y, function (v) { commit('Di chuyển Y', function () { o.y = v; }); })
      ),
      h('div.pp-fmt-grid2',
        num('Rộng (px)', o.w, function (v) { commit('Chiều rộng', function () { o.w = Math.max(10, v); }); }, 10),
        num('Cao (px)', o.h, function (v) { commit('Chiều cao', function () { o.h = Math.max(10, v); }); }, 10)
      ),
      h('div.pp-fmt-grid2',
        num('Xoay (°)', o.rot || 0, function (v) { commit('Xoay', function () { o.rot = v; }); }),
        num('Độ mờ (%)', Math.round((o.opacity != null ? o.opacity : 1) * 100), function (v) { commit('Độ mờ', function () { o.opacity = clamp(v, 0, 100) / 100; }); }, 0, 100)
      )
    ));

    var fillInp = h('input', { type: 'color', value: hexClean(o.fill) || '#4472C4' });
    fillInp.addEventListener('change', function () { commit('Màu tô', function () { o.fill = fillInp.value; }); });
    var noFillBtn = h('button', { style: { fontSize: '11px', padding: '2px 6px', border: '1px solid #ccc', borderRadius: '3px', background: '#fff', cursor: 'pointer' }, onclick: function () { commit('Bỏ màu tô', function () { o.fill = 'none'; }); } }, 'Không');
    var stInp = h('input', { type: 'color', value: hexClean(o.stroke) || '#2F5597' });
    stInp.addEventListener('change', function () { commit('Màu viền', function () { o.stroke = stInp.value; o.strokeW = o.strokeW || 1.5; }); });
    var stW = h('input', { type: 'number', value: o.strokeW || 0, min: 0, max: 20, step: 0.5 });
    stW.addEventListener('change', function () { commit('Độ dày viền', function () { o.strokeW = Math.max(0, parseFloat(stW.value) || 0); }); });
    body.appendChild(h('div.pp-fmt-sec',
      h('div.pp-fmt-sec-t', 'Màu tô & Đường viền'),
      h('div.pp-fmt-row', h('label', 'Màu tô'), fillInp, noFillBtn),
      h('div.pp-fmt-row', h('label', 'Màu viền'), stInp),
      h('div.pp-fmt-row', h('label', 'Độ dày (px)'), stW)
    ));

    var effSel = h('select');
    [['none', 'Không'], ['shadow', 'Đổ bóng'], ['glow', 'Phát sáng'], ['both', 'Bóng + Phát sáng']].forEach(function (pair) {
      var op = h('option', { value: pair[0] }, pair[1]);
      if ((o.effect || 'none') === pair[0]) op.selected = true;
      effSel.appendChild(op);
    });
    var effCol = h('input', { type: 'color', value: hexClean((o.effectCfg && (o.effectCfg.glowColor || o.effectCfg.shadowColor)) || '#000000') });
    effSel.addEventListener('change', function () { setShapeEffect(doc, effSel.value, { color: effCol.value }); });
    effCol.addEventListener('change', function () { if (o.effect && o.effect !== 'none') setShapeEffect(doc, o.effect, { shadowColor: effCol.value, glowColor: effCol.value }); });
    body.appendChild(h('div.pp-fmt-sec',
      h('div.pp-fmt-sec-t', 'Hiệu ứng'),
      h('div.pp-fmt-row', h('label', 'Kiểu'), effSel),
      h('div.pp-fmt-row', h('label', 'Màu'), effCol)
    ));

    if (o.type === 'text' || o.type === 'shape') {
      var colSel = h('select');
      [1, 2, 3].forEach(function (n) {
        var op = h('option', { value: String(n) }, n + ' cột');
        if ((o.cols || 1) === n) op.selected = true;
        colSel.appendChild(op);
      });
      colSel.addEventListener('change', function () { setTextColumns(doc, parseInt(colSel.value, 10)); });

      var dirSel = h('select');
      [['horz', 'Ngang'], ['vert', 'Dọc (xoay 90°)'], ['vert270', 'Dọc (xoay 270°)'], ['wordArtVert', 'Xếp dọc từng chữ']].forEach(function (p) {
        var op = h('option', { value: p[0] }, p[1]);
        if ((o.textDir || 'horz') === p[0]) op.selected = true;
        dirSel.appendChild(op);
      });
      dirSel.addEventListener('change', function () { setTextDir(doc, dirSel.value); });

      var valSel = h('select');
      [['t', 'Trên'], ['ctr', 'Giữa'], ['b', 'Dưới']].forEach(function (p) {
        var op = h('option', { value: p[0] }, p[1]);
        if (valignToOoxml(o.valign || 'top') === p[0]) op.selected = true;
        valSel.appendChild(op);
      });
      valSel.addEventListener('change', function () { setTextValign(doc, valSel.value); });

      var spcInp = h('input', { type: 'number', value: o.charSpacing || 0, step: 50, min: -1000, max: 3000 });
      spcInp.addEventListener('change', function () { setCharSpacing(doc, parseInt(spcInp.value, 10) || 0); });

      body.appendChild(h('div.pp-fmt-sec',
        h('div.pp-fmt-sec-t', 'Văn bản'),
        h('div.pp-fmt-row', h('label', 'Số cột'), colSel),
        h('div.pp-fmt-row', h('label', 'Hướng chữ'), dirSel),
        h('div.pp-fmt-row', h('label', 'Căn dọc'), valSel),
        h('div.pp-fmt-row', h('label', 'Giãn ký tự'), spcInp)
      ));
    }
  };
  pane._refresh = build;
  build();
  doc._fmtPane = pane;
  doc.el.appendChild(pane);
  doc.fit && doc.fit();
  return pane;
}

// ---------------------------------------------------------------- #19 Guides + Grid Settings
export function getGrid(doc) {
  if (!doc._grid) return { show: false, guides: false, snap: false, spacing: 40 };
  if (doc._grid === true) return { show: true, guides: false, snap: false, spacing: 40 };
  return {
    show: !!doc._grid.show,
    guides: !!doc._grid.guides,
    snap: !!doc._grid.snap,
    spacing: clamp(parseInt(doc._grid.spacing, 10) || 40, 10, 200)
  };
}

export function applyGridOverlay(doc) {
  ensurePpt021Styles();
  if (!doc || !doc.canvas) return;
  var g = getGrid(doc);
  var oldGrid = doc.canvas.querySelector('.pp-grid-overlay');
  if (oldGrid) oldGrid.parentNode.removeChild(oldGrid);
  doc.canvas.classList.toggle('pp-grid-on', false);
  if (g.show) {
    var step = g.spacing;
    var ov = h('div.pp-grid-overlay');
    ov.style.backgroundImage = 'linear-gradient(to right, rgba(80,120,180,0.35) 1px, transparent 1px), linear-gradient(to bottom, rgba(80,120,180,0.35) 1px, transparent 1px)';
    ov.style.backgroundSize = step + 'px ' + step + 'px';
    doc.canvas.appendChild(ov);
  }
  var oldGuides = doc.canvas.querySelector('.pp-guides');
  if (oldGuides) oldGuides.parentNode.removeChild(oldGuides);
  if (g.guides) {
    doc.canvas.appendChild(h('div.pp-guides', h('div.pp-guide-h'), h('div.pp-guide-v')));
  }
}

export function toggleGrid(doc, val) {
  var g = getGrid(doc);
  g.show = val !== undefined ? !!val : !g.show;
  doc._grid = g;
  applyGridOverlay(doc);
  return g.show;
}

export function toggleGuides(doc, val) {
  var g = getGrid(doc);
  g.guides = val !== undefined ? !!val : !g.guides;
  doc._grid = g;
  applyGridOverlay(doc);
  toast(g.guides ? 'Đã bật đường hướng dẫn' : 'Đã tắt đường hướng dẫn');
  return g.guides;
}

export function snapToGridVal(doc, v) {
  var g = getGrid(doc);
  if (!g.snap || g.spacing <= 0) return v;
  return Math.round(v / g.spacing) * g.spacing;
}

export function gridSettingsDialog(doc) {
  var g = getGrid(doc);
  return formDlg('Cài đặt lưới & đường hướng dẫn', [
    { key: 'show', type: 'checkbox', label: 'Hiển thị lưới trên trang chiếu', value: g.show },
    { key: 'guides', type: 'checkbox', label: 'Hiển thị đường hướng dẫn giữa trang', value: g.guides },
    { key: 'snap', type: 'checkbox', label: 'Bắt dính vào lưới khi kéo đối tượng', value: g.snap },
    { key: 'spacing', type: 'number', label: 'Khoảng cách lưới (px, 10–200)', value: g.spacing }
  ]).then(function (v) {
    if (!v) return null;
    doc._grid = {
      show: !!v.show,
      guides: !!v.guides,
      snap: !!v.snap,
      spacing: clamp(parseInt(v.spacing, 10) || 40, 10, 200)
    };
    applyGridOverlay(doc);
    toast('Đã cập nhật lưới (' + doc._grid.spacing + ' px)');
    return doc._grid;
  });
}

// ---------------------------------------------------------------- #17 Outline View
export function refreshOutlineView(doc) {
  if (doc && doc._outlineEl && doc._outlineEl._refresh) doc._outlineEl._refresh();
}

export function toggleOutlineView(doc, val) {
  ensurePpt021Styles();
  var on = val !== undefined ? !!val : !doc._outlineOn;
  doc._outlineOn = on;
  if (!on) {
    if (doc._outlineEl && doc._outlineEl.parentNode) doc._outlineEl.parentNode.removeChild(doc._outlineEl);
    doc._outlineEl = null;
    if (doc.thumbs) doc.thumbs.style.display = '';
    doc.fit && doc.fit();
    return false;
  }
  if (doc.thumbs) doc.thumbs.style.display = 'none';
  if (!doc._outlineEl) {
    var wrap = h('div.pp-outline');
    var list = h('div', { style: { display: 'flex', flexDirection: 'column', gap: '8px' } });
    var closeBtn = h('button', { title: 'Đóng Dàn bài', style: { border: 'none', background: 'transparent', cursor: 'pointer', fontSize: '13px' }, onclick: function () { toggleOutlineView(doc, false); } }, '✕');
    wrap.appendChild(h('div.pp-outline-head', h('span', 'Dàn bài'), closeBtn));
    wrap.appendChild(list);
    var rebuild = function () {
      list.innerHTML = '';
      (doc.slides || []).forEach(function (s, i) {
        var titleObj = s.objects.find(function (o) { return o.type === 'text' && o.ph === 'title'; });
        var bodyObj = s.objects.find(function (o) { return o.type === 'text' && o.ph !== 'title' && o.ph !== 'slideno' && o.ph !== 'footer'; });
        var card = h('div.pp-outline-item' + (i === doc.cur ? '.on' : ''));
        var tInp = h('input.pp-outline-title', { placeholder: 'Tiêu đề slide ' + (i + 1), value: titleObj ? plainText(titleObj.html) : '' });
        var bInp = h('textarea.pp-outline-body', { placeholder: 'Nội dung (mỗi dòng 1 ý)...', value: bodyObj ? plainText(bodyObj.html.replace(/<br\s*\/?>/gi, '\n').replace(/<\/div>/gi, '\n')) : '' });
        tInp.addEventListener('input', function () {
          if (!titleObj) {
            titleObj = { id: uid('o'), type: 'text', ph: 'title', x: 60, y: 40, w: SW - 120, h: 90, fontSize: 36, b: true, html: '' };
            s.objects.unshift(titleObj);
          }
          titleObj.html = esc(tInp.value);
          doc.markDirty();
          if (i === doc.cur) doc.renderSlide();
        });
        bInp.addEventListener('input', function () {
          if (!bodyObj) {
            bodyObj = { id: uid('o'), type: 'text', ph: 'body', x: 60, y: 150, w: SW - 120, h: SH - 200, fontSize: 22, html: '' };
            s.objects.push(bodyObj);
          }
          var lines = bInp.value.split('\n');
          bodyObj.html = lines.map(function (l) { return '<div>' + esc(l) + '</div>'; }).join('');
          doc.markDirty();
          if (i === doc.cur) doc.renderSlide();
        });
        card.appendChild(h('div.pp-outline-no', h('span', 'Slide ' + (i + 1))));
        card.appendChild(tInp);
        card.appendChild(bInp);
        card.addEventListener('click', function (e) {
          if (e.target === tInp || e.target === bInp) return;
          doc.goto(i);
          rebuild();
        });
        list.appendChild(card);
      });
    };
    wrap._refresh = rebuild;
    doc._outlineEl = wrap;
    doc.el.insertBefore(wrap, doc.el.firstChild);
  }
  doc._outlineEl._refresh();
  doc.fit && doc.fit();
  return true;
}

// ---------------------------------------------------------------- #14 + P2 #13 Slide Show Options & Presenter View
export function defaultShowOpts() {
  return {
    loop: false,
    noanim: false,
    pen: '#e81123',
    playNarrations: true,
    useTimings: true,
    showMediaControls: true,
    keepSlidesUpdated: false,
    presenterView: false
  };
}

export function getShowOpts(doc) {
  var base = defaultShowOpts();
  if (doc && doc._showOpts) Object.assign(base, doc._showOpts);
  if (doc && doc.showOpts) Object.assign(base, doc.showOpts);
  return base;
}

export function setShowOpts(doc, opts) {
  var merged = Object.assign(getShowOpts(doc), opts || {});
  doc.showOpts = merged;
  doc._showOpts = merged;
  doc.useTimings = merged.useTimings;
  doc.markDirty && doc.markDirty();
  return merged;
}

export function togglePresenterView(doc, val) {
  var cur = getShowOpts(doc);
  var next = val !== undefined ? !!val : !cur.presenterView;
  setShowOpts(doc, { presenterView: next });
  toast(next ? 'Đã bật Chế độ Diễn giả' : 'Đã tắt Chế độ Diễn giả');
  return next;
}

export function showSetupDialog(doc) {
  var cur = getShowOpts(doc);
  return formDlg('Tùy chọn Trình chiếu', [
    { key: 'loop', type: 'checkbox', label: 'Lặp lại liên tục đến khi nhấn Esc', value: !!cur.loop },
    { key: 'noanim', type: 'checkbox', label: 'Trình chiếu không có hoạt ảnh', value: !!cur.noanim },
    { key: 'playNarrations', type: 'checkbox', label: 'Phát lời thuyết minh (Play Narrations)', value: cur.playNarrations !== false },
    { key: 'useTimings', type: 'checkbox', label: 'Dùng thời gian đã ghi (Use Timings)', value: cur.useTimings !== false },
    { key: 'showMediaControls', type: 'checkbox', label: 'Hiện thanh điều khiển video/âm thanh', value: cur.showMediaControls !== false },
    { key: 'keepSlidesUpdated', type: 'checkbox', label: 'Luôn cập nhật trang chiếu (Keep Slides Updated)', value: !!cur.keepSlidesUpdated },
    { key: 'presenterView', type: 'checkbox', label: 'Dùng Chế độ Diễn giả (Presenter View)', value: !!cur.presenterView },
    { key: 'pen', type: 'color', label: 'Màu bút trình chiếu', value: cur.pen || '#e81123' }
  ]).then(function (v) {
    if (!v) return null;
    var res = setShowOpts(doc, v);
    toast('Đã lưu tùy chọn trình chiếu');
    return res;
  });
}

// ---------------------------------------------------------------- P2 #5 Photo Album
export function createPhotoAlbum(doc, images, opts) {
  opts = opts || {};
  var perSlide = (opts.perSlide === 2 || opts.perSlide === 4) ? opts.perSlide : 1;
  var titleSlide = opts.titleSlide !== false;
  var captions = opts.captions !== false;
  var list = (images || []).filter(function (im) { return im && im.src; });
  if (!list.length) return [];
  var added = [];
  doc.change('Tạo Album ảnh', function () {
    if (titleSlide) {
      var ts = blankSlide('title', doc.theme);
      var tObj = ts.objects.find(function (o) { return o.ph === 'title'; });
      var sObj = ts.objects.find(function (o) { return o.ph === 'subtitle'; });
      if (tObj) tObj.html = esc(opts.title || 'Album ảnh');
      if (sObj) sObj.html = esc(opts.subtitle || (list.length + ' ảnh'));
      doc.slides.push(ts);
      added.push(ts);
    }
    for (var i = 0; i < list.length; i += perSlide) {
      var chunk = list.slice(i, i + perSlide);
      var sl = blankSlide('blank', doc.theme);
      var pad = 40;
      var gap = 24;
      var capH = captions ? 42 : 0;
      var slots = [];
      if (perSlide === 1) {
        slots.push([pad, pad, SW - pad * 2, SH - pad * 2 - capH]);
      } else if (perSlide === 2) {
        var w2 = (SW - pad * 2 - gap) / 2;
        slots.push([pad, pad + 30, w2, SH - pad * 2 - 60 - capH]);
        slots.push([pad + w2 + gap, pad + 30, w2, SH - pad * 2 - 60 - capH]);
      } else {
        var w4 = (SW - pad * 2 - gap) / 2;
        var h4 = (SH - pad * 2 - gap - capH * 2) / 2;
        slots.push([pad, pad, w4, h4]);
        slots.push([pad + w4 + gap, pad, w4, h4]);
        slots.push([pad, pad + h4 + gap + capH, w4, h4]);
        slots.push([pad + w4 + gap, pad + h4 + gap + capH, w4, h4]);
      }
      chunk.forEach(function (im, k) {
        var r = slots[k];
        sl.objects.push({ id: uid('o'), type: 'image', src: im.src, alt: im.caption || im.name || '', x: r[0], y: r[1], w: r[2], h: r[3], fit: 'contain' });
        if (captions) {
          sl.objects.push({ id: uid('o'), type: 'text', x: r[0], y: r[1] + r[3] + 4, w: r[2], h: 34, html: esc(im.caption || im.name || ''), fontSize: 16, align: 'center' });
        }
      });
      doc.slides.push(sl);
      added.push(sl);
    }
    doc.cur = doc.slides.length - added.length;
  });
  return added;
}

export async function photoAlbumDialog(doc) {
  var files = await Host.openFiles('image/*', true);
  if (!files || !files.length) return null;
  var images = files.map(function (f) {
    var mime = /\.png$/i.test(f.name) ? 'image/png' : /\.gif$/i.test(f.name) ? 'image/gif' : 'image/jpeg';
    return { name: f.name.replace(/\.[^.]+$/, ''), caption: f.name.replace(/\.[^.]+$/, ''), src: bytesToDataUrl(f.bytes, mime) };
  });
  var v = await formDlg('Tạo Album ảnh (' + images.length + ' ảnh)', [
    { key: 'title', label: 'Tiêu đề album', value: 'Album ảnh' },
    { key: 'perSlide', type: 'select', label: 'Số ảnh mỗi trang', value: '2', options: [['1', '1 ảnh / trang'], ['2', '2 ảnh / trang'], ['4', '4 ảnh / trang']] },
    { key: 'titleSlide', type: 'checkbox', label: 'Thêm trang bìa album', value: true },
    { key: 'captions', type: 'checkbox', label: 'Hiển thị chú thích dưới ảnh', value: true }
  ]);
  if (!v) return null;
  var added = createPhotoAlbum(doc, images, {
    perSlide: parseInt(v.perSlide, 10) || 1,
    titleSlide: !!v.titleSlide,
    captions: !!v.captions,
    title: v.title || 'Album ảnh'
  });
  toast('Đã tạo album với ' + added.length + ' trang chiếu');
  return added;
}

// ---------------------------------------------------------------- P2 #6 Slide Zoom / Summary Zoom
function slideTitleOf(s, idx) {
  if (!s) return 'Slide ' + (idx + 1);
  var t = (s.objects || []).find(function (o) { return o.type === 'text' && o.ph === 'title'; });
  var txt = t ? plainText(t.html) : '';
  return txt || ('Slide ' + (idx + 1));
}

export function insertSlideZoom(doc, targetIdx, opts) {
  opts = opts || {};
  var idx = clamp(parseInt(targetIdx, 10) || 0, 0, Math.max(0, doc.slides.length - 1));
  var target = doc.slides[idx];
  var label = opts.label || slideTitleOf(target, idx);
  var kind = opts.kind || 'slide';
  var obj = {
    id: uid('o'),
    type: 'shape',
    shape: 'roundRect',
    x: opts.x != null ? opts.x : 120,
    y: opts.y != null ? opts.y : 180,
    w: opts.w != null ? opts.w : 280,
    h: opts.h != null ? opts.h : 160,
    fill: opts.fill || (doc.theme && doc.theme.colors ? doc.theme.colors[idx % doc.theme.colors.length] : '#4472C4'),
    stroke: opts.stroke || '#FFFFFF',
    strokeW: 2,
    text: '<b>' + esc(label) + '</b><div><small>→ Slide ' + (idx + 1) + '</small></div>',
    color: '#FFFFFF',
    fontSize: opts.fontSize || 18,
    align: 'center',
    zoomTarget: idx,
    zoomKind: kind,
    link: 'slide:' + (idx + 1),
    effect: 'shadow'
  };
  doc.change('Chèn Thu phóng slide', function () {
    doc.slide.objects.push(obj);
    doc.selectedObj = obj;
  });
  return obj;
}

export function insertSummaryZoom(doc, slideIndices, opts) {
  opts = opts || {};
  var idxs = Array.isArray(slideIndices) && slideIndices.length
    ? slideIndices.map(function (n) { return clamp(parseInt(n, 10) || 0, 0, doc.slides.length - 1); })
    : doc.slides.map(function (_, i) { return i; });
  var sumSlide = null;
  doc.change('Chèn Thu phóng tóm tắt', function () {
    sumSlide = blankSlide('blank', doc.theme);
    sumSlide.objects.push({
      id: uid('o'), type: 'text', ph: 'title', x: 60, y: 36, w: SW - 120, h: 72,
      html: esc(opts.title || 'Tóm tắt bản trình bày'), fontSize: 34, b: true, align: 'center'
    });
    var cols = Math.min(3, Math.max(1, Math.ceil(Math.sqrt(idxs.length))));
    var rows = Math.ceil(idxs.length / cols);
    var padX = 72, padY = 130, gap = 28;
    var cw = (SW - padX * 2 - gap * (cols - 1)) / cols;
    var ch = Math.min(200, (SH - padY - 50 - gap * (rows - 1)) / rows);
    var insertAt = opts.atStart !== false ? 0 : (doc.cur + 1);
    var shift = insertAt;
    idxs.forEach(function (origIdx, k) {
      var targetIdx = origIdx >= shift ? origIdx + 1 : origIdx;
      var col = k % cols, row = Math.floor(k / cols);
      var lbl = slideTitleOf(doc.slides[origIdx], origIdx);
      sumSlide.objects.push({
        id: uid('o'), type: 'shape', shape: 'roundRect',
        x: padX + col * (cw + gap), y: padY + row * (ch + gap), w: cw, h: ch,
        fill: doc.theme && doc.theme.colors ? doc.theme.colors[k % doc.theme.colors.length] : '#4472C4',
        stroke: '#FFFFFF', strokeW: 2,
        text: '<b>' + esc(lbl) + '</b><div><small>→ Slide ' + (targetIdx + 1) + '</small></div>',
        color: '#FFFFFF', fontSize: 18, align: 'center',
        zoomTarget: targetIdx, zoomKind: 'summary', link: 'slide:' + (targetIdx + 1), effect: 'shadow'
      });
    });
    doc.slides.splice(insertAt, 0, sumSlide);
    doc.cur = insertAt;
  });
  return sumSlide;
}

export function slideZoomDialog(doc) {
  var opts = doc.slides.map(function (s, i) { return [String(i), (i + 1) + '. ' + slideTitleOf(s, i)]; });
  return formDlg('Chèn Thu phóng slide', [
    { key: 'target', type: 'select', label: 'Trang đích', value: String(Math.min(doc.cur + 1, doc.slides.length - 1)), options: opts },
    { key: 'summary', type: 'checkbox', label: 'Tạo trang Thu phóng Tóm tắt (tất cả slide)', value: false }
  ]).then(function (v) {
    if (!v) return null;
    if (v.summary) {
      var s = insertSummaryZoom(doc);
      toast('Đã tạo trang Thu phóng Tóm tắt');
      return s;
    }
    var o = insertSlideZoom(doc, parseInt(v.target, 10) || 0);
    toast('Đã chèn Thu phóng tới Slide ' + (o.zoomTarget + 1));
    return o;
  });
}

// ---------------------------------------------------------------- P2 #16 Compare Presentations
function slideFingerprint(s) {
  if (!s) return { title: '', body: '', objCount: 0, transition: '', notes: '' };
  var title = '';
  var bodyParts = [];
  (s.objects || []).forEach(function (o) {
    var t = plainText(o.html || o.text || '');
    if (o.ph === 'title' && !title) title = t;
    else if (t) bodyParts.push(t);
    else if (o.type === 'image') bodyParts.push('[IMG:' + (o.alt || '') + ']');
    else if (o.type === 'table') bodyParts.push('[TBL:' + (o.rows ? o.rows.length : 0) + ']');
    else if (o.type === 'shape') bodyParts.push('[SHP:' + (o.shape || '') + ']');
  });
  return {
    title: title,
    body: bodyParts.join(' | '),
    objCount: (s.objects || []).length,
    transition: s.transition || '',
    notes: plainText(s.notes || '')
  };
}

export async function comparePresentations(doc, otherBytesOrDeck) {
  var other = otherBytesOrDeck && Array.isArray(otherBytesOrDeck.slides)
    ? otherBytesOrDeck
    : await readPptx(otherBytesOrDeck);
  var aSlides = doc.slides || [];
  var bSlides = other.slides || [];
  var maxLen = Math.max(aSlides.length, bSlides.length);
  var diffs = [];
  var stats = { added: 0, removed: 0, modified: 0, unchanged: 0 };
  for (var i = 0; i < maxLen; i++) {
    var a = aSlides[i];
    var b = bSlides[i];
    if (!a && b) {
      stats.added++;
      diffs.push({ index: i, status: 'added', title: slideTitleOf(b, i), changes: ['Slide mới'], otherSlide: deepClone(b) });
    } else if (a && !b) {
      stats.removed++;
      diffs.push({ index: i, status: 'removed', title: slideTitleOf(a, i), changes: ['Không có trong bản so sánh'], otherSlide: null });
    } else {
      var fa = slideFingerprint(a);
      var fb = slideFingerprint(b);
      var ch = [];
      if (fa.title !== fb.title) ch.push('Tiêu đề: "' + fa.title + '" → "' + fb.title + '"');
      if (fa.body !== fb.body) ch.push('Nội dung thay đổi');
      if (fa.objCount !== fb.objCount) ch.push('Số đối tượng: ' + fa.objCount + ' → ' + fb.objCount);
      if (fa.transition !== fb.transition) ch.push('Chuyển tiếp: ' + (fa.transition || 'Không') + ' → ' + (fb.transition || 'Không'));
      if (fa.notes !== fb.notes) ch.push('Ghi chú thay đổi');
      if (ch.length) {
        stats.modified++;
        diffs.push({ index: i, status: 'modified', title: fb.title || fa.title, changes: ch, otherSlide: deepClone(b) });
      } else {
        stats.unchanged++;
        diffs.push({ index: i, status: 'unchanged', title: fa.title, changes: [], otherSlide: null });
      }
    }
  }
  return { diffs: diffs, stats: stats, otherCount: bSlides.length };
}

export function acceptComparedSlide(doc, diffItem) {
  if (!diffItem || diffItem.status === 'unchanged') return false;
  var applied = false;
  doc.change('Chấp nhận thay đổi so sánh', function () {
    if (diffItem.status === 'added' && diffItem.otherSlide) {
      var sAdd = deepClone(diffItem.otherSlide);
      doc.slides.splice(clamp(diffItem.index, 0, doc.slides.length), 0, sAdd);
      applied = true;
    } else if (diffItem.status === 'modified' && diffItem.otherSlide) {
      if (diffItem.index >= 0 && diffItem.index < doc.slides.length) {
        doc.slides[diffItem.index] = deepClone(diffItem.otherSlide);
        applied = true;
      }
    } else if (diffItem.status === 'removed') {
      if (doc.slides.length > 1 && diffItem.index >= 0 && diffItem.index < doc.slides.length) {
        doc.slides.splice(diffItem.index, 1);
        doc.cur = clamp(doc.cur, 0, doc.slides.length - 1);
        applied = true;
      }
    }
  });
  return applied;
}

export async function comparePresentationsDialog(doc) {
  ensurePpt021Styles();
  var files = await Host.openFiles('.pptx,.ppsx,.potx', false);
  if (!files || !files.length) return null;
  var res = await comparePresentations(doc, files[0].bytes);
  var body = h('div');
  var statusLabel = { added: 'Thêm', removed: 'Xóa', modified: 'Sửa', unchanged: 'Giống' };
  body.appendChild(h('div', { style: { marginBottom: '8px', fontSize: '12px' } },
    'Kết quả: +' + res.stats.added + ' thêm · -' + res.stats.removed + ' xóa · ~' + res.stats.modified + ' sửa · =' + res.stats.unchanged + ' giữ nguyên'
  ));
  res.diffs.forEach(function (df) {
    var row = h('div.pp-cmp-row.pp-cmp-' + df.status,
      h('span.pp-cmp-tag', statusLabel[df.status]),
      h('div', { style: { flex: '1', minWidth: '0' } },
        h('div', { style: { fontWeight: '600' } }, 'Slide ' + (df.index + 1) + ': ' + df.title),
        df.changes.length ? h('div', { style: { fontSize: '11px', color: '#555' } }, df.changes.join(' · ')) : null
      )
    );
    if (df.status !== 'unchanged') {
      var btn = h('button', { style: { fontSize: '11px', padding: '3px 8px', border: '1px solid #ccc', borderRadius: '3px', cursor: 'pointer', background: '#fff' }, onclick: function () {
        if (acceptComparedSlide(doc, df)) { btn.disabled = true; btn.textContent = 'Đã nhận'; toast('Đã chấp nhận Slide ' + (df.index + 1)); }
      } }, 'Chấp nhận');
      row.appendChild(btn);
    }
    body.appendChild(row);
  });
  await dialog({ title: 'So sánh bản trình bày: ' + files[0].name, width: 580, body: body, buttons: [{ label: 'Đóng', primary: true }] });
  return res;
}
