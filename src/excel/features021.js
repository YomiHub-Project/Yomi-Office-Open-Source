// Excel v0.2.1 features (A6):
// P1: #1 In-Cell Checkbox, #3 Slicer & Timeline, #4 Scale %, #6 Selection Pane / Align / Group,
//     #8 From Web & Recent Sources, #9 Workbook Links, #10 Advanced Filter
// P2: #12 Scenario Manager & Data Table, #13 Outline Settings, #15 Custom Views, #16 Focus Cell
// All code strictly compatible with Android 6 (Chrome 44): no object spread, no ?., no ??, no regex lookbehind,
// no firstElementChild on XML nodes, no single-line // comments inside template literals.
import { h, ic, esc, $, $$, clamp, deepClone, uid } from '../core/util.js';
import { toast, dialog, promptDlg, formDlg, alertDlg, confirmDlg } from '../core/ui.js';
import { Err, key, colName, colIndex, addr, rangeAddr, parseRangeAddr, parseAddr, norm, inRange, internStyle, mergeStyle, MAX_ROWS, MAX_COLS, serialToParts } from './model.js';
import { cmp } from './formula.js';
import { format, parseInput } from './numfmt.js';
import Host from '../core/host.js';

// ---------------------------------------------------------------- helpers
function cloneObj(o) {
  return o == null ? o : JSON.parse(JSON.stringify(o));
}
function escapeRegex(s) {
  return String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}
function resolveSheetAndRange(doc, refStr, fallbackSheet) {
  if (!refStr) return null;
  if (typeof refStr === 'object' && refStr.r1 != null) {
    return { sheet: fallbackSheet || doc.wb.cur, range: norm(refStr) };
  }
  var s = String(refStr).trim();
  if (!s) return null;
  var sh = fallbackSheet || doc.wb.cur;
  var m = /^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(s);
  if (m) {
    var name = (m[1] || m[2]).replace(/''/g, "'");
    var found = doc.wb.sheet(name);
    if (found) sh = found;
    s = m[3];
  }
  var rg = parseRangeAddr(s);
  if (!rg) return null;
  return { sheet: sh, range: norm(rg) };
}
function clipToUsed(s, rg) {
  var u = s.used();
  return {
    r1: rg.r1,
    c1: rg.c1,
    r2: rg.r2 >= MAX_ROWS - 1 ? Math.max(u.r2, rg.r1) : rg.r2,
    c2: rg.c2 >= MAX_COLS - 1 ? Math.max(u.c2, rg.r1) : rg.c2
  };
}
function currentRegionSafe(doc) {
  var s = doc.wb.cur;
  var selRg = doc.grid && doc.grid.selRange ? doc.grid.selRange() : s.sel.ranges[s.sel.ranges.length - 1];
  if (selRg && (selRg.r2 > selRg.r1 || selRg.c2 > selRg.c1)) return clipToUsed(s, selRg);
  var u = s.used();
  if (u.empty) return { r1: s.sel.r, c1: s.sel.c, r2: s.sel.r, c2: s.sel.c };
  return u;
}
function cellKeyVal(v) {
  if (v == null || v === '') return '';
  if (v instanceof Err) return v.code;
  if (typeof v === 'string') return 's:' + v.toLowerCase();
  if (typeof v === 'boolean') return 'b:' + (v ? '1' : '0');
  return 'n:' + String(v);
}
function rowDisplayText(s, r, c) {
  var v = s.value(r, c);
  if (v == null) return '';
  if (v instanceof Err) return v.code;
  var st = s.styleAt(r, c);
  return format(v, st && st.nf).t;
}
function xmlAttr(el, name) {
  if (!el || !el.getAttribute) return null;
  var v = el.getAttribute(name);
  return v == null ? null : v;
}
function xmlKids(el, tag) {
  var out = [];
  if (!el) return out;
  for (var n = el.firstChild; n; n = n.nextSibling) {
    if (n.nodeType === 1 && (n.localName === tag || n.nodeName === tag)) out.push(n);
  }
  return out;
}
function xmlAll(el, tag) {
  if (!el) return [];
  var list = el.getElementsByTagNameNS ? el.getElementsByTagNameNS('*', tag) : el.getElementsByTagName(tag);
  return Array.prototype.slice.call(list);
}
function notifyChange(doc, label, s, scope, fn) {
  if (doc && typeof doc.change === 'function') {
    return doc.change(label, s, scope, fn);
  }
  var res = fn();
  if (doc && doc.recalc) doc.recalc();
  if (doc && doc.grid && doc.grid.redraw) doc.grid.redraw();
  if (doc && doc.markDirty) doc.markDirty();
  return res;
}

// ================================================================
// P1 #4: Scale % (pageSetup.scale 10-400)
// ================================================================
export function setPageScale(doc, pct) {
  var s = doc.wb.cur;
  var n = Math.max(10, Math.min(400, Math.round(parseFloat(pct) || 100)));
  notifyChange(doc, 'Tỷ lệ co giãn ' + n + '%', s, 'props', function () {
    if (!s.pageSetup) s.pageSetup = {};
    s.pageSetup.scale = n;
    s.pageSetup.fit = 'none';
  });
  s.showPageBreaks = true;
  if (doc.grid && doc.grid.redraw) doc.grid.redraw();
  if (doc.refreshUi) doc.refreshUi();
  return n;
}

// ================================================================
// P1 #10: Advanced Filter (AND within row, OR across rows, operators, wildcards, copyTo, uniqueOnly)
// ================================================================
function wildcardToRegex(pat) {
  var out = '';
  for (var i = 0; i < pat.length; i++) {
    var ch = pat.charAt(i);
    if (ch === '~' && i + 1 < pat.length) {
      var nx = pat.charAt(i + 1);
      if (nx === '*' || nx === '?' || nx === '~') {
        out += escapeRegex(nx);
        i++;
        continue;
      }
    }
    if (ch === '*') out += '.*';
    else if (ch === '?') out += '.';
    else out += escapeRegex(ch);
  }
  return new RegExp('^' + out + '$', 'i');
}

export function matchCriteriaValue(cellVal, critRaw) {
  if (critRaw == null || critRaw === '') return true;
  var cs = String(critRaw);
  if (cs === '=') return cellVal == null || cellVal === '';
  var m = /^(<>|>=|<=|>|<|=)(.*)$/.exec(cs);
  var op = null;
  var rhs = cs;
  if (m) {
    op = m[1];
    rhs = m[2];
  }
  if (op === '=') {
    if (rhs === '') return cellVal == null || cellVal === '';
    if (/[*?]/.test(rhs)) {
      if (cellVal == null) return false;
      return wildcardToRegex(rhs).test(String(cellVal));
    }
    var pvEq = parseInput(rhs).v;
    if (cellVal == null || cellVal === '') return false;
    return cmp(cellVal, pvEq) === 0;
  }
  if (op === '<>') {
    if (rhs === '') return cellVal != null && cellVal !== '';
    if (/[*?]/.test(rhs)) {
      if (cellVal == null) return true;
      return !wildcardToRegex(rhs).test(String(cellVal));
    }
    var pvNe = parseInput(rhs).v;
    if (cellVal == null || cellVal === '') return true;
    return cmp(cellVal, pvNe) !== 0;
  }
  if (op === '>' || op === '>=' || op === '<' || op === '<=') {
    if (cellVal == null || cellVal === '') return false;
    var pv = parseInput(rhs).v;
    if (typeof cellVal === 'number' && typeof pv === 'number') {
      if (op === '>') return cellVal > pv;
      if (op === '>=') return cellVal >= pv;
      if (op === '<') return cellVal < pv;
      return cellVal <= pv;
    }
    var c = cmp(cellVal, pv);
    if (op === '>') return c > 0;
    if (op === '>=') return c >= 0;
    if (op === '<') return c < 0;
    return c <= 0;
  }
  // No explicit operator: wildcard or case-insensitive prefix/exact (Excel-style)
  if (/[*?]/.test(cs)) {
    if (cellVal == null) return false;
    return wildcardToRegex(cs).test(String(cellVal));
  }
  var parsed = parseInput(cs).v;
  if (typeof parsed === 'number' && typeof cellVal === 'number') return cellVal === parsed;
  if (typeof parsed === 'boolean' && typeof cellVal === 'boolean') return cellVal === parsed;
  if (cellVal == null || cellVal === '') return false;
  return String(cellVal).toLowerCase() === cs.toLowerCase();
}

export function runAdvancedFilter(doc, opts) {
  opts = opts || {};
  var listRef = resolveSheetAndRange(doc, opts.listRange, doc.wb.cur);
  if (!listRef) throw new Error('Vùng dữ liệu (List range) không hợp lệ');
  var s = listRef.sheet;
  var lr = listRef.range;
  var uniqueOnly = !!opts.uniqueOnly;

  // Header map from listRange row 0 (lowercase trimmed -> col index)
  var headerMap = {};
  var listHeaders = [];
  for (var c = lr.c1; c <= lr.c2; c++) {
    var hv = s.value(lr.r1, c);
    var hn = hv == null ? '' : String(hv).trim();
    listHeaders.push(hn);
    if (hn) headerMap[hn.toLowerCase()] = c;
  }

  // Parse criteria rows (multi-row = OR, same row = AND)
  var critRows = [];
  if (opts.criteriaRange && String(opts.criteriaRange).trim() !== '' || (opts.criteriaRange && typeof opts.criteriaRange === 'object')) {
    var critRef = resolveSheetAndRange(doc, opts.criteriaRange, s);
    if (!critRef) throw new Error('Vùng điều kiện (Criteria range) không hợp lệ');
    var cs = critRef.sheet;
    var cr = critRef.range;
    var critCols = [];
    for (var cc = cr.c1; cc <= cr.c2; cc++) {
      var chv = cs.value(cr.r1, cc);
      var chn = chv == null ? '' : String(chv).trim().toLowerCase();
      var mapped = headerMap[chn];
      if (mapped !== undefined) critCols.push({ cc: cc, listC: mapped });
    }
    for (var rr = cr.r1 + 1; rr <= cr.r2; rr++) {
      var conds = [];
      for (var ci = 0; ci < critCols.length; ci++) {
        var pair = critCols[ci];
        var cv = cs.value(rr, pair.cc);
        if (cv != null && String(cv) !== '') {
          conds.push({ listC: pair.listC, raw: cv });
        }
      }
      if (conds.length) critRows.push(conds);
    }
  }

  var matchRow = function (r) {
    if (!critRows.length) return true;
    for (var i = 0; i < critRows.length; i++) {
      var rowConds = critRows[i];
      var allOk = true;
      for (var j = 0; j < rowConds.length; j++) {
        var cond = rowConds[j];
        var val = s.value(r, cond.listC);
        if (!matchCriteriaValue(val, cond.raw)) {
          allOk = false;
          break;
        }
      }
      if (allOk) return true;
    }
    return false;
  };

  var totalDataRows = Math.max(0, lr.r2 - lr.r1);
  var matchedRows = [];
  var seen = {};
  for (var r = lr.r1 + 1; r <= lr.r2; r++) {
    if (!matchRow(r)) continue;
    if (uniqueOnly) {
      var sigParts = [];
      for (var uc = lr.c1; uc <= lr.c2; uc++) sigParts.push(cellKeyVal(s.value(r, uc)));
      var sig = sigParts.join('\u0001');
      if (seen[sig]) continue;
      seen[sig] = 1;
    }
    matchedRows.push(r);
  }

  var copyToRef = opts.copyTo ? resolveSheetAndRange(doc, opts.copyTo, s) : null;
  var result = { matched: matchedRows.length, total: totalDataRows, hidden: 0, copied: 0 };

  if (copyToRef) {
    var ds = copyToRef.sheet;
    var dr = copyToRef.range;
    var dstR0 = dr.r1;
    var dstC0 = dr.c1;
    var width = lr.c2 - lr.c1 + 1;
    notifyChange(doc, 'Lọc nâng cao (sao chép)', ds, 'sheet', function () {
      // Write header row
      for (var j = 0; j < width; j++) {
        var srcH = s.get(lr.r1, lr.c1 + j);
        ds.setCell(dstR0, dstC0 + j, {
          v: srcH ? srcH.v : null,
          f: null,
          s: srcH && srcH.s ? srcH.s : null
        });
      }
      // Write matched rows
      for (var i = 0; i < matchedRows.length; i++) {
        var srcR = matchedRows[i];
        for (var j2 = 0; j2 < width; j2++) {
          var srcCell = s.get(srcR, lr.c1 + j2);
          var val = s.value(srcR, lr.c1 + j2);
          ds.setCell(dstR0 + 1 + i, dstC0 + j2, {
            v: val,
            f: null,
            s: srcCell && srcCell.s ? srcCell.s : null,
            cb: srcCell && srcCell.cb ? true : undefined
          });
        }
      }
    });
    result.copied = matchedRows.length;
  } else {
    var matchSet = {};
    for (var mi = 0; mi < matchedRows.length; mi++) matchSet[matchedRows[mi]] = 1;
    notifyChange(doc, 'Lọc nâng cao', s, 'props', function () {
      if (s.filterHidden) {
        for (var hr in s.filterHidden) delete s.hiddenR[hr];
      }
      s.filterHidden = {};
      for (var rr2 = lr.r1 + 1; rr2 <= lr.r2; rr2++) {
        if (!matchSet[rr2]) {
          s.hiddenR[rr2] = true;
          s.filterHidden[rr2] = true;
          result.hidden++;
        }
      }
      if (s._ax) s._ax.r.dirty = true;
    });
  }
  return result;
}

export async function advancedFilterDialog(doc) {
  var s = doc.wb.cur;
  var defList = rangeAddr(currentRegionSafe(doc));
  var v = await formDlg('Lọc nâng cao (Advanced Filter)', [
    { key: 'mode', type: 'radio', label: 'Hành động', value: 'inPlace', options: [['inPlace', 'Lọc tại chỗ'], ['copyTo', 'Sao chép sang vị trí khác']] },
    { key: 'listRange', label: 'Vùng dữ liệu (List range):', value: defList },
    { key: 'criteriaRange', label: 'Vùng điều kiện (Criteria range, cùng dòng=AND, khác dòng=OR):', value: '' },
    { key: 'copyTo', label: 'Sao chép tới (Copy to, chỉ dùng khi chọn sao chép):', value: '' },
    { key: 'uniqueOnly', type: 'checkbox', label: 'Chỉ bản ghi duy nhất (Unique records only)', value: false }
  ], { width: 520 });
  if (!v) return;
  try {
    var res = runAdvancedFilter(doc, {
      listRange: v.listRange,
      criteriaRange: v.criteriaRange,
      copyTo: v.mode === 'copyTo' ? v.copyTo : null,
      uniqueOnly: !!v.uniqueOnly
    });
    toast('Lọc nâng cao: ' + res.matched + '/' + res.total + ' dòng khớp', 'ok');
  } catch (e) {
    toast(e.message || String(e), 'err');
  }
}

// ================================================================
// P1 #1: In-Cell Checkbox (TRUE/FALSE + cb flag, click or Space to toggle)
// ================================================================
export function isCheckboxCell(s, r, c) {
  var cell = s.get(r, c);
  return !!(cell && cell.cb);
}
export function insertCheckbox(doc, rg) {
  var s = doc.wb.cur;
  var ranges = rg ? [norm(rg)] : s.sel.ranges;
  notifyChange(doc, 'Chèn hộp kiểm', s, 'sheet', function () {
    for (var i = 0; i < ranges.length; i++) {
      var R = clipToUsed(s, ranges[i]);
      for (var r = R.r1; r <= R.r2; r++) {
        for (var c = R.c1; c <= R.c2; c++) {
          var existing = s.get(r, c);
          var curBool = existing && typeof existing.v === 'boolean' ? existing.v : false;
          var patch = { v: curBool, f: null, cb: true };
          patch.s = mergeStyle(existing && existing.s, { ha: 'center', va: 'middle' });
          s.setCell(r, c, patch);
        }
      }
    }
  });
}
export function toggleCheckbox(doc) {
  var s = doc.wb.cur;
  var rg = doc.grid && doc.grid.selRange ? doc.grid.selRange() : s.sel.ranges[0];
  var first = s.get(rg.r1, rg.c1);
  if (first && first.cb) {
    // Remove checkbox marker from selected cells
    notifyChange(doc, 'Bỏ hộp kiểm', s, 'sheet', function () {
      var R = clipToUsed(s, rg);
      for (var r = R.r1; r <= R.r2; r++) {
        for (var c = R.c1; c <= R.c2; c++) {
          var x = s.get(r, c);
          if (x && x.cb) s.setCell(r, c, { cb: null });
        }
      }
    });
    return false;
  }
  insertCheckbox(doc, rg);
  return true;
}
export function toggleCheckboxAt(doc, r, c) {
  var s = doc.wb.cur;
  var cell = s.get(r, c);
  if (!cell || !cell.cb) return false;
  var nextVal = !(cell.v === true);
  notifyChange(doc, nextVal ? 'Đánh dấu hộp kiểm' : 'Bỏ chọn hộp kiểm', s, { r1: r, c1: c, r2: r, c2: c }, function () {
    s.setCell(r, c, { v: nextVal, f: null, cb: true });
  });
  return nextVal;
}
export function drawCheckboxCell(ctx, x, y, w, h, checked, z) {
  var sz = Math.round(clamp(13 * (z || 1), 10, Math.min(w, h) - 4));
  var bx = Math.round(x + (w - sz) / 2) + 0.5;
  var by = Math.round(y + (h - sz) / 2) + 0.5;
  ctx.save();
  ctx.fillStyle = checked ? '#107c41' : '#ffffff';
  ctx.strokeStyle = checked ? '#107c41' : '#666666';
  ctx.lineWidth = 1.25;
  ctx.beginPath();
  var rad = Math.max(2, Math.round(sz * 0.18));
  ctx.moveTo(bx + rad, by);
  ctx.lineTo(bx + sz - rad, by);
  ctx.quadraticCurveTo(bx + sz, by, bx + sz, by + rad);
  ctx.lineTo(bx + sz, by + sz - rad);
  ctx.quadraticCurveTo(bx + sz, by + sz, bx + sz - rad, by + sz);
  ctx.lineTo(bx + rad, by + sz);
  ctx.quadraticCurveTo(bx, by + sz, bx, by + sz - rad);
  ctx.lineTo(bx, by + rad);
  ctx.quadraticCurveTo(bx, by, bx + rad, by);
  ctx.closePath();
  ctx.fill();
  ctx.stroke();
  if (checked) {
    ctx.strokeStyle = '#ffffff';
    ctx.lineWidth = Math.max(1.5, sz * 0.16);
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    ctx.beginPath();
    ctx.moveTo(bx + sz * 0.22, by + sz * 0.52);
    ctx.lineTo(bx + sz * 0.42, by + sz * 0.72);
    ctx.lineTo(bx + sz * 0.78, by + sz * 0.30);
    ctx.stroke();
  }
  ctx.restore();
}

// ================================================================
// P1 #3: Slicer + Timeline (Year/Quarter/Month/Day)
// ================================================================
function timelineBucket(val, level) {
  if (val == null || val === '') return '';
  var p = null;
  if (typeof val === 'number' && val > 0 && val < 2958466) {
    p = serialToParts(val);
  } else if (typeof val === 'string') {
    var d = new Date(val);
    if (!isNaN(d.getTime())) {
      p = { y: d.getFullYear(), m: d.getMonth() + 1, d: d.getDate() };
    }
  }
  if (!p) return String(val);
  var mm = p.m < 10 ? '0' + p.m : String(p.m);
  var dd = p.d < 10 ? '0' + p.d : String(p.d);
  if (level === 'year') return String(p.y);
  if (level === 'quarter') return p.y + '-Q' + (Math.floor((p.m - 1) / 3) + 1);
  if (level === 'day') return p.y + '-' + mm + '-' + dd;
  return p.y + '-' + mm;
}

export function slicerValues(doc, o) {
  var s = doc.wb.sheet(o.srcSheet) || doc.wb.cur;
  var rg = parseRangeAddr(o.srcRange);
  if (!rg) return [];
  var col = o.col;
  var seen = {};
  var out = [];
  for (var r = rg.r1 + 1; r <= rg.r2; r++) {
    var v = s.value(r, col);
    var label = o.type === 'timeline' ? timelineBucket(v, o.level || 'month') : (v == null ? '' : format(v, (s.styleAt(r, col) || {}).nf).t);
    if (!seen[label]) {
      seen[label] = 1;
      out.push(label);
    }
  }
  out.sort();
  return out;
}

function ensureFilterForSlicer(doc, o) {
  var s = doc.wb.sheet(o.srcSheet) || doc.wb.cur;
  var rg = parseRangeAddr(o.srcRange);
  if (!rg) return null;
  if (!s.filter) {
    s.filter = { r1: rg.r1, c1: rg.c1, r2: rg.r2, c2: rg.c2, crit: {} };
  }
  if (!s.filter.crit) s.filter.crit = {};
  return s;
}

export function applySlicerFilter(doc, o, val, multi) {
  var s = ensureFilterForSlicer(doc, o);
  if (!s) return;
  if (o.type === 'timeline') {
    o.selected = (o.selected && o.selected.length === 1 && o.selected[0] === val) ? null : [val];
    if (!o.selected) {
      delete s.filter.crit[o.col];
    } else {
      // Expand timeline bucket to matching display strings in source column
      var rg = parseRangeAddr(o.srcRange);
      var matchVals = {};
      var lvl = o.level || 'month';
      for (var r = rg.r1 + 1; r <= rg.r2; r++) {
        var v = s.value(r, o.col);
        if (timelineBucket(v, lvl) === val) {
          var disp = v == null ? '' : format(v, (s.styleAt(r, o.col) || {}).nf).t;
          matchVals[disp] = 1;
        }
      }
      var list = Object.keys(matchVals);
      s.filter.crit[o.col] = { values: list, _slicerId: o.id, _tlVal: val, _tlLevel: lvl };
    }
  } else {
    var cur = Array.isArray(o.selected) ? o.selected.slice() : [];
    if (multi) {
      var idx = cur.indexOf(val);
      if (idx >= 0) cur.splice(idx, 1);
      else cur.push(val);
    } else {
      cur = (cur.length === 1 && cur[0] === val) ? [] : [val];
    }
    o.selected = cur.length ? cur : null;
    if (!o.selected) delete s.filter.crit[o.col];
    else s.filter.crit[o.col] = { values: o.selected.slice(), _slicerId: o.id };
  }
  // Apply filter using existing applyFilter from cmds.js
  var prevActive = doc.wb.active;
  var si = doc.wb.sheets.indexOf(s);
  if (si >= 0 && si !== prevActive) doc.wb.active = si;
  import('./cmds.js').then(function (cm) {
    cm.applyFilter(doc);
    if (si >= 0 && si !== prevActive) doc.wb.active = prevActive;
    if (doc.grid && doc.grid.invalidateAxes) doc.grid.invalidateAxes();
    if (doc.grid && doc.grid.redraw) doc.grid.redraw();
    if (doc.objects && doc.objects.render) doc.objects.render();
    if (doc.markDirty) doc.markDirty();
  });
}

export function clearSlicerFilter(doc, o) {
  o.selected = null;
  var s = doc.wb.sheet(o.srcSheet) || doc.wb.cur;
  if (s && s.filter && s.filter.crit) delete s.filter.crit[o.col];
  import('./cmds.js').then(function (cm) {
    var prevActive = doc.wb.active;
    var si = doc.wb.sheets.indexOf(s);
    if (si >= 0 && si !== prevActive) doc.wb.active = si;
    if (s && s.filter) cm.applyFilter(doc);
    if (si >= 0 && si !== prevActive) doc.wb.active = prevActive;
    if (doc.grid && doc.grid.invalidateAxes) doc.grid.invalidateAxes();
    if (doc.grid && doc.grid.redraw) doc.grid.redraw();
    if (doc.objects && doc.objects.render) doc.objects.render();
    if (doc.markDirty) doc.markDirty();
  });
}

function defaultFilterSource(doc) {
  var s = doc.wb.cur;
  if (s.filter) return { sheet: s, range: { r1: s.filter.r1, c1: s.filter.c1, r2: s.filter.r2, c2: s.filter.c2 } };
  var tb = s.tables && s.tables.find(function (t) { return inRange(t, s.sel.r, s.sel.c); });
  if (tb) return { sheet: s, range: { r1: tb.r1, c1: tb.c1, r2: tb.r2, c2: tb.c2 } };
  if (s.pivots && s.pivots.length) {
    var p = s.pivots[0].src;
    var ps = doc.wb.sheet(p.sheet) || s;
    return { sheet: ps, range: { r1: p.r1, c1: p.c1, r2: p.r2, c2: p.c2 } };
  }
  return { sheet: s, range: currentRegionSafe(doc) };
}

export function insertSlicer(doc, opts) {
  opts = opts || {};
  var srcInfo = opts.srcRange ? resolveSheetAndRange(doc, opts.srcRange, doc.wb.cur) : defaultFilterSource(doc);
  if (!srcInfo) throw new Error('Không tìm thấy vùng dữ liệu nguồn cho Slicer');
  var s = srcInfo.sheet;
  var rg = srcInfo.range;
  var col = opts.col != null ? +opts.col : Math.max(rg.c1, Math.min(rg.c2, doc.wb.cur.sel.c));
  var header = opts.header || String(s.value(rg.r1, col) == null ? colName(col) : s.value(rg.r1, col));
  if (!s.filter) s.filter = { r1: rg.r1, c1: rg.c1, r2: rg.r2, c2: rg.c2, crit: {} };
  var pos = doc.objects && doc.objects.defaultPos ? doc.objects.defaultPos(200, 210) : { x: 300, y: 40, w: 200, h: 210 };
  var obj = {
    id: uid('sl'),
    type: 'slicer',
    name: opts.name || ('Slicer: ' + header),
    title: header,
    srcSheet: s.name,
    srcRange: rangeAddr(rg),
    col: col,
    selected: null,
    x: opts.x != null ? opts.x : pos.x,
    y: opts.y != null ? opts.y : pos.y,
    w: opts.w || pos.w,
    h: opts.h || pos.h
  };
  if (doc.objects && doc.objects.add) doc.objects.add(obj);
  else doc.wb.cur.objects.push(obj);
  return obj;
}

export function insertTimeline(doc, opts) {
  opts = opts || {};
  var srcInfo = opts.srcRange ? resolveSheetAndRange(doc, opts.srcRange, doc.wb.cur) : defaultFilterSource(doc);
  if (!srcInfo) throw new Error('Không tìm thấy vùng dữ liệu nguồn cho Timeline');
  var s = srcInfo.sheet;
  var rg = srcInfo.range;
  var col = opts.col != null ? +opts.col : Math.max(rg.c1, Math.min(rg.c2, doc.wb.cur.sel.c));
  var header = opts.header || String(s.value(rg.r1, col) == null ? colName(col) : s.value(rg.r1, col));
  if (!s.filter) s.filter = { r1: rg.r1, c1: rg.c1, r2: rg.r2, c2: rg.c2, crit: {} };
  var pos = doc.objects && doc.objects.defaultPos ? doc.objects.defaultPos(360, 120) : { x: 300, y: 40, w: 360, h: 120 };
  var obj = {
    id: uid('tl'),
    type: 'timeline',
    name: opts.name || ('Timeline: ' + header),
    title: header,
    srcSheet: s.name,
    srcRange: rangeAddr(rg),
    col: col,
    level: opts.level || 'month',
    selected: null,
    x: opts.x != null ? opts.x : pos.x,
    y: opts.y != null ? opts.y : pos.y,
    w: opts.w || pos.w,
    h: opts.h || pos.h
  };
  if (doc.objects && doc.objects.add) doc.objects.add(obj);
  else doc.wb.cur.objects.push(obj);
  return obj;
}

export async function slicerDialog(doc, isTimeline) {
  var srcInfo = defaultFilterSource(doc);
  var s = srcInfo.sheet;
  var rg = srcInfo.range;
  var cols = [];
  for (var c = rg.c1; c <= rg.c2; c++) {
    var hv = s.value(rg.r1, c);
    cols.push([String(c), colName(c) + ' — ' + String(hv == null ? '' : hv)]);
  }
  var fields = [
    { key: 'col', type: 'select', label: 'Chọn cột lọc (' + s.name + '!' + rangeAddr(rg) + '):', options: cols, value: cols[0] ? cols[0][0] : '0' }
  ];
  if (isTimeline) {
    fields.push({ key: 'level', type: 'select', label: 'Cấp thời gian:', options: [['year', 'Năm'], ['quarter', 'Quý'], ['month', 'Tháng'], ['day', 'Ngày']], value: 'month' });
  }
  var v = await formDlg(isTimeline ? 'Chèn Dòng thời gian (Timeline)' : 'Chèn Bộ cắt lát (Slicer)', fields, { width: 420 });
  if (!v) return;
  if (isTimeline) insertTimeline(doc, { srcRange: "'" + s.name + "'!" + rangeAddr(rg), col: +v.col, level: v.level });
  else insertSlicer(doc, { srcRange: "'" + s.name + "'!" + rangeAddr(rg), col: +v.col });
}

export function renderSlicerEl(doc, o, z) {
  z = z || 1;
  var isTl = o.type === 'timeline';
  var card = h('div.xl-slicer' + (isTl ? '.xl-timeline' : ''), {
    style: {
      width: '100%', height: '100%', background: '#ffffff', border: '1px solid #8ea9db',
      borderRadius: '4px', display: 'flex', flexDirection: 'column', overflow: 'hidden',
      boxSizing: 'border-box', fontFamily: 'Segoe UI, Calibri, Arial, sans-serif',
      fontSize: Math.max(9, Math.round(11 * z)) + 'px'
    }
  });
  var head = h('div.xl-slicer-head', {
    style: {
      display: 'flex', alignItems: 'center', justifyContent: 'space-between',
      background: isTl ? '#eef4fb' : '#f2f5fa', borderBottom: '1px solid #c9d8ee',
      padding: Math.round(3 * z) + 'px ' + Math.round(6 * z) + 'px', fontWeight: 'bold', color: '#1f3864', gap: '4px'
    }
  }, h('span', { style: { overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' } }, o.title || (isTl ? 'Timeline' : 'Slicer')));
  if (isTl) {
    var lvSel = h('select', {
      style: { fontSize: Math.max(9, Math.round(10 * z)) + 'px', border: '1px solid #b4c6e7', borderRadius: '2px' }
    }, [
      h('option', { value: 'year' }, 'Năm'),
      h('option', { value: 'quarter' }, 'Quý'),
      h('option', { value: 'month' }, 'Tháng'),
      h('option', { value: 'day' }, 'Ngày')
    ]);
    lvSel.value = o.level || 'month';
    lvSel.addEventListener('mousedown', function (e) { e.stopPropagation(); });
    lvSel.addEventListener('change', function (e) {
      e.stopPropagation();
      o.level = lvSel.value;
      o.selected = null;
      clearSlicerFilter(doc, o);
    });
    head.appendChild(lvSel);
  }
  var clr = h('button', {
    title: 'Xóa bộ lọc',
    style: { border: '0', background: 'transparent', cursor: 'pointer', color: o.selected ? '#c00000' : '#999', padding: '0 3px', fontWeight: 'bold' }
  }, '×');
  clr.addEventListener('mousedown', function (e) { e.stopPropagation(); });
  clr.addEventListener('click', function (e) { e.stopPropagation(); clearSlicerFilter(doc, o); });
  head.appendChild(clr);
  card.appendChild(head);

  var vals = slicerValues(doc, o);
  var body = h('div.xl-slicer-body', {
    style: {
      flex: '1', overflow: 'auto', padding: Math.round(4 * z) + 'px',
      display: 'flex', flexDirection: isTl ? 'row' : 'column', flexWrap: isTl ? 'nowrap' : 'nowrap', gap: '3px',
      alignItems: isTl ? 'center' : 'stretch'
    }
  });
  var selArr = Array.isArray(o.selected) ? o.selected : [];
  vals.forEach(function (val) {
    var active = !selArr.length || selArr.indexOf(val) >= 0;
    var isPicked = selArr.indexOf(val) >= 0;
    var pill = h('button.xl-slicer-pill' + (isPicked ? '.on' : ''), {
      style: {
        border: '1px solid ' + (isPicked ? '#2f5597' : '#b4c6e7'),
        background: isPicked ? '#4472c4' : (active ? '#e9eff9' : '#f7f7f7'),
        color: isPicked ? '#ffffff' : (active ? '#1f3864' : '#888888'),
        borderRadius: '3px', padding: Math.round(3 * z) + 'px ' + Math.round(7 * z) + 'px',
        cursor: 'pointer', textAlign: isTl ? 'center' : 'left', whiteSpace: 'nowrap', flexShrink: '0',
        fontSize: Math.max(9, Math.round(11 * z)) + 'px'
      }
    }, val === '' ? '(Trống)' : val);
    pill.addEventListener('mousedown', function (e) { e.stopPropagation(); });
    pill.addEventListener('click', function (e) {
      e.stopPropagation();
      applySlicerFilter(doc, o, val, e.ctrlKey || e.shiftKey);
    });
    body.appendChild(pill);
  });
  card.appendChild(body);
  return card;
}

// ================================================================
// P1 #6: Selection Pane + Align + Group / Ungroup Objects
// ================================================================
export function alignObjects(doc, mode, targets) {
  var objs = doc.objects;
  var s = doc.wb.cur;
  var list = targets;
  if (!list || !list.length) {
    if (objs && objs.selectedIds && objs.selectedIds.length) {
      list = s.objects.filter(function (o) { return objs.selectedIds.indexOf(o.id) >= 0; });
    } else if (objs && objs.selected) {
      list = [objs.selected];
    } else {
      list = [];
    }
  }
  if (!list.length) return false;
  var doAlign = function () {
    var minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
    for (var i = 0; i < list.length; i++) {
      var o = list[i];
      if (o.x < minX) minX = o.x;
      if (o.y < minY) minY = o.y;
      if (o.x + o.w > maxX) maxX = o.x + o.w;
      if (o.y + o.h > maxY) maxY = o.y + o.h;
    }
    var midX = (minX + maxX) / 2;
    var midY = (minY + maxY) / 2;
    if (mode === 'left') list.forEach(function (o) { o.x = list.length === 1 ? 0 : minX; });
    else if (mode === 'right') list.forEach(function (o) { o.x = list.length === 1 ? Math.max(0, 800 - o.w) : maxX - o.w; });
    else if (mode === 'center') list.forEach(function (o) { o.x = list.length === 1 ? Math.max(0, (800 - o.w) / 2) : midX - o.w / 2; });
    else if (mode === 'top') list.forEach(function (o) { o.y = list.length === 1 ? 0 : minY; });
    else if (mode === 'bottom') list.forEach(function (o) { o.y = list.length === 1 ? Math.max(0, 500 - o.h) : maxY - o.h; });
    else if (mode === 'middle') list.forEach(function (o) { o.y = list.length === 1 ? Math.max(0, (500 - o.h) / 2) : midY - o.h / 2; });
    else if (mode === 'distH' && list.length >= 3) {
      var sortedH = list.slice().sort(function (a, b) { return a.x - b.x; });
      var sumW = 0; sortedH.forEach(function (o) { sumW += o.w; });
      var gapH = (maxX - minX - sumW) / (sortedH.length - 1);
      var cx = minX;
      sortedH.forEach(function (o) { o.x = cx; cx += o.w + gapH; });
    } else if (mode === 'distV' && list.length >= 3) {
      var sortedV = list.slice().sort(function (a, b) { return a.y - b.y; });
      var sumH = 0; sortedV.forEach(function (o) { sumH += o.h; });
      var gapV = (maxY - minY - sumH) / (sortedV.length - 1);
      var cy = minY;
      sortedV.forEach(function (o) { o.y = cy; cy += o.h + gapV; });
    }
  };
  if (objs && objs.mutate) objs.mutate('Căn chỉnh đối tượng', doAlign);
  else { doAlign(); if (doc.markDirty) doc.markDirty(); }
  return true;
}

export function groupObjects(doc, targets) {
  var s = doc.wb.cur;
  var objs = doc.objects;
  var list = targets;
  if (!list || list.length < 2) {
    if (objs && objs.selectedIds && objs.selectedIds.length >= 2) {
      list = s.objects.filter(function (o) { return objs.selectedIds.indexOf(o.id) >= 0; });
    }
  }
  if (!list || list.length < 2) {
    toast('Chọn ít nhất 2 đối tượng để nhóm (trong Ngăn Chọn)', 'err');
    return null;
  }
  var grp = null;
  var doGroup = function () {
    var minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
    list.forEach(function (o) {
      if (o.x < minX) minX = o.x;
      if (o.y < minY) minY = o.y;
      if (o.x + o.w > maxX) maxX = o.x + o.w;
      if (o.y + o.h > maxY) maxY = o.y + o.h;
    });
    var children = list.map(function (o) {
      var c = cloneObj(o);
      c.x = o.x - minX;
      c.y = o.y - minY;
      return c;
    });
    grp = {
      id: uid('grp'),
      type: 'group',
      name: 'Nhóm ' + (s.objects.filter(function (x) { return x.type === 'group'; }).length + 1),
      x: minX, y: minY, w: Math.max(16, maxX - minX), h: Math.max(16, maxY - minY),
      children: children
    };
    var idSet = {};
    list.forEach(function (o) { idSet[o.id] = 1; });
    s.objects = s.objects.filter(function (o) { return !idSet[o.id]; });
    s.objects.push(grp);
    if (objs) {
      objs.selected = grp;
      objs.selectedIds = [grp.id];
    }
  };
  if (objs && objs.mutate) objs.mutate('Nhóm đối tượng', doGroup);
  else { doGroup(); if (doc.markDirty) doc.markDirty(); }
  return grp;
}

export function ungroupObjects(doc, groupObj) {
  var s = doc.wb.cur;
  var objs = doc.objects;
  var g = groupObj || (objs && objs.selected);
  if (!g || g.type !== 'group' || !Array.isArray(g.children)) {
    toast('Chọn một nhóm đối tượng để rã nhóm', 'err');
    return [];
  }
  var restored = [];
  var doUngroup = function () {
    var idx = s.objects.indexOf(g);
    if (idx < 0) return;
    restored = g.children.map(function (ch) {
      var c = cloneObj(ch);
      c.x = g.x + (ch.x || 0);
      c.y = g.y + (ch.y || 0);
      return c;
    });
    var args = [idx, 1].concat(restored);
    Array.prototype.splice.apply(s.objects, args);
    if (objs) {
      objs.selected = restored[0] || null;
      objs.selectedIds = restored.map(function (x) { return x.id; });
    }
  };
  if (objs && objs.mutate) objs.mutate('Rã nhóm đối tượng', doUngroup);
  else { doUngroup(); if (doc.markDirty) doc.markDirty(); }
  return restored;
}

export function selectionPane(doc, forceOpen) {
  var old = doc.el && $('.xl-selpane', doc.el);
  if (old && !forceOpen) { old.parentNode.removeChild(old); return null; }
  if (old) old.parentNode.removeChild(old);
  var objs = doc.objects;
  if (!objs.selectedIds) objs.selectedIds = objs.selected ? [objs.selected.id] : [];
  var pane = h('div.pane.xl-selpane',
    h('div.pane-head',
      h('span.t', 'Ngăn Chọn (Selection Pane)'),
      h('button.pane-x', { onclick: function () { if (pane.parentNode) pane.parentNode.removeChild(pane); } }, ic('x', 16))));
  var body = h('div.pane-body');
  pane.appendChild(body);
  var typeLabels = { chart: 'Biểu đồ', image: 'Ảnh', shape: 'Hình dạng', textbox: 'Hộp chữ', equation: 'Phương trình', slicer: 'Slicer', timeline: 'Timeline', group: 'Nhóm' };
  var draw = function () {
    body.innerHTML = '';
    var s = doc.wb.cur;
    var bar = h('div', { style: { display: 'flex', flexWrap: 'wrap', gap: '4px', marginBottom: '8px' } },
      h('button.btn', { onclick: function () { groupObjects(doc); draw(); } }, 'Nhóm'),
      h('button.btn', { onclick: function () { ungroupObjects(doc); draw(); } }, 'Rã nhóm'),
      h('button.btn', { onclick: function () { alignObjects(doc, 'left'); } }, 'Trái'),
      h('button.btn', { onclick: function () { alignObjects(doc, 'center'); } }, 'Giữa'),
      h('button.btn', { onclick: function () { alignObjects(doc, 'right'); } }, 'Phải'),
      h('button.btn', { onclick: function () { alignObjects(doc, 'top'); } }, 'Trên'),
      h('button.btn', { onclick: function () { alignObjects(doc, 'middle'); } }, 'Giữa dọc'),
      h('button.btn', { onclick: function () { alignObjects(doc, 'bottom'); } }, 'Dưới'),
      h('button.btn', { onclick: function () { alignObjects(doc, 'distH'); } }, 'Đều ngang'),
      h('button.btn', { onclick: function () { alignObjects(doc, 'distV'); } }, 'Đều dọc')
    );
    body.appendChild(bar);
    if (!s.objects.length) {
      body.appendChild(h('div.muted', 'Trang tính chưa có đối tượng nào.'));
      return;
    }
    for (var i = s.objects.length - 1; i >= 0; i--) {
      (function (o, idx) {
        var checked = objs.selectedIds.indexOf(o.id) >= 0;
        var cb = h('input', { type: 'checkbox' });
        cb.checked = checked;
        cb.addEventListener('change', function () {
          var pos = objs.selectedIds.indexOf(o.id);
          if (cb.checked && pos < 0) objs.selectedIds.push(o.id);
          else if (!cb.checked && pos >= 0) objs.selectedIds.splice(pos, 1);
          objs.selected = o;
          objs.render();
        });
        var label = o.name || o.title || (typeLabels[o.type] || o.type) + ' ' + (idx + 1);
        var row = h('div.cm-card', { style: { display: 'flex', alignItems: 'center', gap: '6px', padding: '5px 6px', background: objs.selected === o ? '#e9eff9' : '' } },
          cb,
          h('span', { style: { flex: '1', cursor: 'pointer', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }, onclick: function () { objs.select(o); objs.selectedIds = [o.id]; draw(); } }, label),
          h('button.btn', { title: o.hidden ? 'Hiện' : 'Ẩn', onclick: function () { o.hidden = !o.hidden; objs.render(); doc.markDirty(); draw(); } }, ic(o.hidden ? 'eye-off' : 'eye', 13)),
          h('button.btn', { title: o.locked ? 'Mở khóa' : 'Khóa', onclick: function () { o.locked = !o.locked; doc.markDirty(); draw(); } }, ic(o.locked ? 'lock' : 'lock-open', 13)),
          h('button.btn', { title: 'Lên trên', onclick: function () { if (idx < s.objects.length - 1) objs.mutate('Thứ tự', function () { var t = s.objects[idx]; s.objects[idx] = s.objects[idx + 1]; s.objects[idx + 1] = t; }); draw(); } }, ic('arrow-up', 12)),
          h('button.btn', { title: 'Xuống dưới', onclick: function () { if (idx > 0) objs.mutate('Thứ tự', function () { var t = s.objects[idx]; s.objects[idx] = s.objects[idx - 1]; s.objects[idx - 1] = t; }); draw(); } }, ic('arrow-down', 12))
        );
        body.appendChild(row);
      })(s.objects[i], i);
    }
  };
  draw();
  if (doc.el) doc.el.appendChild(pane);
  return pane;
}

// ================================================================
// P1 #8: From Web + Recent Sources
// ================================================================
var RECENT_URLS_KEY = 'oos_xl_recent_urls';
export function getRecentUrls() {
  try {
    var raw = typeof localStorage !== 'undefined' ? localStorage.getItem(RECENT_URLS_KEY) : null;
    var arr = raw ? JSON.parse(raw) : [];
    return Array.isArray(arr) ? arr : [];
  } catch (e) {
    return [];
  }
}
function saveRecentUrl(url, title) {
  try {
    if (typeof localStorage === 'undefined') return;
    var arr = getRecentUrls().filter(function (x) { return x && x.url !== url; });
    arr.unshift({ url: url, title: title || url, ts: new Date().toISOString() });
    localStorage.setItem(RECENT_URLS_KEY, JSON.stringify(arr.slice(0, 20)));
  } catch (e) {}
}

function splitCsvLine(line, sep) {
  var out = [];
  var cur = '';
  var q = false;
  for (var i = 0; i < line.length; i++) {
    var ch = line.charAt(i);
    if (q) {
      if (ch === '"' && line.charAt(i + 1) === '"') { cur += '"'; i++; }
      else if (ch === '"') q = false;
      else cur += ch;
    } else if (ch === '"' && cur === '') {
      q = true;
    } else if (ch === sep) {
      out.push(cur);
      cur = '';
    } else {
      cur += ch;
    }
  }
  out.push(cur);
  return out;
}

export function parseWebData(text, opts) {
  opts = opts || {};
  var raw = String(text || '').trim();
  if (!raw) throw new Error('Dữ liệu từ URL rỗng');
  // 1) JSON
  if (raw.charAt(0) === '[' || raw.charAt(0) === '{') {
    try {
      var data = JSON.parse(raw);
      var arr = Array.isArray(data) ? data : (Array.isArray(data.data) ? data.data : (Array.isArray(data.items) ? data.items : [data]));
      if (arr.length && typeof arr[0] === 'object' && !Array.isArray(arr[0]) && arr[0] !== null) {
        var keys = Object.keys(arr[0]);
        var rows = arr.map(function (item) {
          return keys.map(function (k) {
            var v = item[k];
            return v == null ? null : (typeof v === 'object' ? JSON.stringify(v) : v);
          });
        });
        return { format: 'json', tableCount: 1, headers: keys, rows: rows };
      }
      var rows2 = arr.map(function (r) { return Array.isArray(r) ? r : [r]; });
      return { format: 'json', tableCount: 1, headers: null, rows: rows2 };
    } catch (e) { /* fall through */ }
  }
  // 2) HTML <table>
  if (/<table[\s>]/i.test(raw)) {
    var tables = [];
    if (typeof DOMParser !== 'undefined') {
      try {
        var dp = new DOMParser();
        var hdoc = dp.parseFromString(raw, 'text/html');
        var tEls = hdoc.getElementsByTagName ? Array.prototype.slice.call(hdoc.getElementsByTagName('table')) : [];
        tEls.forEach(function (tb) {
          var trs = Array.prototype.slice.call(tb.getElementsByTagName('tr'));
          var rows = trs.map(function (tr) {
            var cells = Array.prototype.slice.call(tr.querySelectorAll ? tr.querySelectorAll('th,td') : tr.getElementsByTagName('td'));
            return cells.map(function (td) { return String(td.textContent || '').replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim(); });
          }).filter(function (r) { return r.length > 0; });
          if (rows.length) tables.push(rows);
        });
      } catch (e) {}
    }
    if (!tables.length) {
      // Regex fallback for minimal XML/DOM shims
      var tRe = /<table[\s\S]*?<\/table>/gi;
      var tm;
      while ((tm = tRe.exec(raw))) {
        var rowsRx = [];
        var trRe = /<tr[\s\S]*?<\/tr>/gi;
        var trm;
        while ((trm = trRe.exec(tm[0]))) {
          var cellsRx = [];
          var cRe = /<(?:td|th)[^>]*>([\s\S]*?)<\/(?:td|th)>/gi;
          var cm;
          while ((cm = cRe.exec(trm[0]))) {
            cellsRx.push(cm[1].replace(/<[^>]+>/g, '').replace(/&nbsp;/gi, ' ').replace(/&amp;/gi, '&').replace(/&lt;/gi, '<').replace(/&gt;/gi, '>').trim());
          }
          if (cellsRx.length) rowsRx.push(cellsRx);
        }
        if (rowsRx.length) tables.push(rowsRx);
      }
    }
    if (tables.length) {
      var ti = clamp(+(opts.tableIndex || 0), 0, tables.length - 1);
      var picked = tables[ti];
      return { format: 'html', tableCount: tables.length, headers: picked[0] || null, rows: picked.slice(1) };
    }
  }
  // 3) CSV / TSV
  var lines = raw.split(/\r?\n/).filter(function (l) { return l.length > 0; });
  var first = lines[0] || '';
  var cnt = function (ch) { return first.split(ch).length - 1; };
  var sep = cnt('\t') > cnt(',') && cnt('\t') > cnt(';') ? '\t' : (cnt(';') > cnt(',') ? ';' : ',');
  var grid = lines.map(function (l) { return splitCsvLine(l, sep); });
  return { format: 'csv', tableCount: 1, headers: grid[0] || null, rows: grid.slice(1) };
}

export async function importFromWeb(doc, url, opts) {
  opts = opts || {};
  url = String(url || '').trim();
  if (!url) throw new Error('Vui lòng nhập URL');
  var body;
  if (opts.rawText != null) {
    body = opts.rawText;
  } else if (Host && typeof Host.httpGet === 'function') {
    body = await Host.httpGet(url);
  } else if (typeof fetch === 'function') {
    var resp = await fetch(url);
    if (!resp.ok) throw new Error('HTTP ' + resp.status);
    body = await resp.text();
  } else {
    throw new Error('Môi trường hiện tại không hỗ trợ tải URL');
  }
  var parsed = parseWebData(body, opts);
  var allRows = [];
  if (parsed.headers && parsed.headers.length) allRows.push(parsed.headers);
  for (var i = 0; i < parsed.rows.length; i++) allRows.push(parsed.rows[i]);

  var targetSheet = doc.wb.cur;
  var r0 = 0, c0 = 0;
  if (opts.target === 'here') {
    r0 = targetSheet.sel.r;
    c0 = targetSheet.sel.c;
  } else {
    var baseTitle = opts.sheetName || ('Web_' + url.replace(/^https?:\/\/(www\.)?/i, '').replace(/[^A-Za-z0-9_]+/g, '_').slice(0, 22));
    var sname = baseTitle;
    var k = 2;
    while (doc.wb.sheet(sname)) sname = baseTitle.slice(0, 26) + '_' + (k++);
    targetSheet = doc.wb.addSheet(sname);
    doc.wb.active = doc.wb.sheets.indexOf(targetSheet);
  }
  notifyChange(doc, 'Nhập từ Web', targetSheet, 'sheet', function () {
    for (var r = 0; r < allRows.length; r++) {
      var row = allRows[r];
      for (var c = 0; c < row.length; c++) {
        var val = row[c];
        if (typeof val === 'string') {
          var p = parseInput(val);
          var cell = { v: p.v, f: null };
          if (p.nf) cell.s = internStyle({ nf: p.nf });
          targetSheet.setCell(r0 + r, c0 + c, cell);
        } else {
          targetSheet.setCell(r0 + r, c0 + c, { v: val, f: null });
        }
      }
    }
  });
  saveRecentUrl(url, opts.title || targetSheet.name);
  if (doc.renderTabs) doc.renderTabs();
  if (doc.activateSheet) doc.activateSheet(targetSheet);
  return { sheet: targetSheet, rows: allRows.length, cols: allRows[0] ? allRows[0].length : 0, format: parsed.format, tableCount: parsed.tableCount };
}

export async function fromWebDialog(doc) {
  var v = await formDlg('Lấy dữ liệu từ Web', [
    { key: 'url', label: 'URL trang web / CSV / JSON:', value: 'https://' },
    { key: 'tableIndex', type: 'number', label: 'Chỉ số bảng HTML (0 = bảng đầu tiên):', value: 0 },
    { key: 'target', type: 'select', label: 'Đặt dữ liệu tại:', options: [['new', 'Trang tính mới'], ['here', 'Tại ô hiện tại']], value: 'new' }
  ], { width: 520 });
  if (!v || !v.url || v.url === 'https://') return;
  try {
    var res = await importFromWeb(doc, v.url, { tableIndex: +v.tableIndex || 0, target: v.target });
    toast('Đã nhập ' + res.rows + '×' + res.cols + ' ô (' + res.format.toUpperCase() + ') từ Web', 'ok');
  } catch (e) {
    toast('Lỗi tải từ Web: ' + (e.message || e), 'err');
  }
}

export function recentSourcesDialog(doc) {
  var body = h('div');
  var draw = function () {
    body.innerHTML = '';
    var list = getRecentUrls();
    if (!list.length) {
      body.appendChild(h('div.muted', 'Chưa có nguồn dữ liệu Web gần đây.'));
      return;
    }
    list.forEach(function (item) {
      body.appendChild(h('div.cm-card', { style: { display: 'flex', alignItems: 'center', gap: '8px', padding: '6px' } },
        h('div', { style: { flex: '1', overflow: 'hidden' } },
          h('b', { style: { display: 'block', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' } }, item.title || item.url),
          h('span.muted', { style: { fontSize: '11px', display: 'block', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' } }, item.url)),
        h('button.btn.primary', { onclick: async function () {
          try {
            var res = await importFromWeb(doc, item.url, { target: 'new' });
            toast('Đã nhập lại ' + res.rows + ' dòng từ ' + item.url, 'ok');
          } catch (e) { toast('Lỗi tải: ' + (e.message || e), 'err'); }
        } }, 'Tải lại'),
        h('button.btn', { onclick: function () {
          var next = getRecentUrls().filter(function (x) { return x.url !== item.url; });
          try { localStorage.setItem(RECENT_URLS_KEY, JSON.stringify(next)); } catch (e) {}
          draw();
        } }, 'Xóa')
      ));
    });
  };
  draw();
  dialog({
    title: 'Nguồn gần đây (Recent Sources)',
    width: 600,
    body: body,
    buttons: [
      { label: 'Xóa tất cả', run: function () { try { localStorage.removeItem(RECENT_URLS_KEY); } catch (e) {} draw(); return false; } },
      { label: 'Đóng', primary: true }
    ]
  });
}

// ================================================================
// P1 #9: Workbook Links (list / change / refresh / break)
// ================================================================
export function listWorkbookLinks(doc) {
  var wb = doc.wb;
  var links = Array.isArray(wb._externalLinks) ? wb._externalLinks : [];
  var counts = {};
  wb.sheets.forEach(function (s) {
    s.cells.forEach(function (cell) {
      if (!cell || !cell.f) return;
      var re = /\[(\d+)\]/g;
      var m;
      while ((m = re.exec(cell.f))) {
        var idx = +m[1];
        counts[idx] = (counts[idx] || 0) + 1;
      }
    });
  });
  var out = [];
  for (var i = 0; i < links.length; i++) {
    var lk = links[i];
    out.push({
      index: lk.index || (i + 1),
      rId: lk.rId,
      target: lk.displayTarget || lk.target || '',
      path: lk.path,
      sheetNames: lk.sheetNames || [],
      formulaCount: counts[lk.index || (i + 1)] || 0
    });
  }
  return out;
}

export function changeWorkbookLink(doc, index, newTarget) {
  var wb = doc.wb;
  if (!Array.isArray(wb._externalLinks)) return false;
  var lk = wb._externalLinks.find(function (x, i) { return (x.index || (i + 1)) === index; });
  if (!lk) return false;
  lk.displayTarget = String(newTarget || '');
  var escTarget = String(newTarget || '').replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  if (lk.relsXml && /Target="[^"]*"/.test(lk.relsXml)) {
    lk.relsXml = lk.relsXml.replace(/Target="[^"]*"/, 'Target="' + escTarget + '"');
  } else {
    lk.relsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="' + escTarget + '" TargetMode="External"/></Relationships>';
    if (!lk.relsPath) lk.relsPath = 'xl/externalLinks/_rels/externalLink' + index + '.xml.rels';
  }
  if (doc.markDirty) doc.markDirty();
  return true;
}

export async function refreshWorkbookLink(doc, index) {
  var wb = doc.wb;
  var lk = (wb._externalLinks || []).find(function (x, i) { return (x.index || (i + 1)) === index; });
  if (!lk) return { ok: false, error: 'Không tìm thấy liên kết' };
  if (doc.recalc) doc.recalc(true);
  if (doc.grid && doc.grid.redraw) doc.grid.redraw();
  return { ok: true, target: lk.displayTarget || lk.target, note: 'Đã giữ giá trị lưu đệm (cached values)' };
}

export function breakWorkbookLink(doc, index) {
  var wb = doc.wb;
  var broken = 0;
  var reMatch = new RegExp('\\[' + index + '\\]');
  notifyChange(doc, 'Ngắt liên kết sổ làm việc', wb.cur, 'book', function () {
    wb.sheets.forEach(function (s) {
      s.cells.forEach(function (cell, k) {
        if (!cell || !cell.f) return;
        if (reMatch.test(cell.f)) {
          var v = cell.v === undefined ? null : cell.v;
          delete cell.f;
          delete cell._ast;
          cell.v = v;
          broken++;
        } else if (/\[\d+\]/.test(cell.f)) {
          cell.f = cell.f.replace(/\[(\d+)\]/g, function (m, numStr) {
            var n = +numStr;
            return n > index ? '[' + (n - 1) + ']' : m;
          });
          delete cell._ast;
        }
      });
    });
    if (Array.isArray(wb._externalLinks)) {
      wb._externalLinks = wb._externalLinks.filter(function (x, i) { return (x.index || (i + 1)) !== index; });
      wb._externalLinks.forEach(function (x, i) { x.index = i + 1; });
    }
  });
  return broken;
}

export function workbookLinksDialog(doc) {
  var body = h('div');
  var draw = function () {
    body.innerHTML = '';
    var list = listWorkbookLinks(doc);
    if (!list.length) {
      body.appendChild(h('div.muted', 'Sổ làm việc này không có liên kết ngoài (externalLinks).'));
      return;
    }
    list.forEach(function (lk) {
      body.appendChild(h('div.cm-card', { style: { display: 'flex', flexDirection: 'column', gap: '4px', padding: '8px' } },
        h('div', h('b', '[' + lk.index + '] ' + (lk.target || lk.path || '(không rõ nguồn)'))),
        h('div.muted', { style: { fontSize: '12px' } }, 'Số công thức tham chiếu: ' + lk.formulaCount + (lk.sheetNames.length ? ' · Sheet: ' + lk.sheetNames.join(', ') : '')),
        h('div', { style: { display: 'flex', gap: '6px', marginTop: '4px' } },
          h('button.btn', { onclick: async function () {
            var nt = await promptDlg('Đường dẫn / tên tệp nguồn mới:', lk.target || '', 'Đổi nguồn liên kết');
            if (nt != null && nt !== '') { changeWorkbookLink(doc, lk.index, nt); toast('Đã cập nhật nguồn liên kết', 'ok'); draw(); }
          } }, 'Đổi nguồn'),
          h('button.btn', { onclick: async function () {
            var res = await refreshWorkbookLink(doc, lk.index);
            toast(res.ok ? 'Đã làm mới liên kết' : res.error, res.ok ? 'ok' : 'err');
          } }, 'Làm mới'),
          h('button.btn.danger', { onclick: async function () {
            var ok = await confirmDlg('Ngắt liên kết [' + lk.index + ']? Mọi công thức tham chiếu sẽ chuyển thành giá trị tĩnh.', 'Ngắt liên kết', 'Ngắt');
            if (ok) { var n = breakWorkbookLink(doc, lk.index); toast('Đã ngắt liên kết (' + n + ' ô chuyển thành giá trị)', 'ok'); draw(); }
          } }, 'Ngắt liên kết')
        )
      ));
    });
  };
  draw();
  dialog({ title: 'Liên kết Sổ làm việc (Workbook Links)', width: 620, body: body, buttons: [{ label: 'Đóng', primary: true }] });
}

// ================================================================
// P2 #16: Focus Cell (row + column crosshair highlight)
// ================================================================
export function toggleFocusCell(doc, val) {
  var s = doc.wb.cur;
  s.focusCell = typeof val === 'boolean' ? val : !s.focusCell;
  if (doc.grid && doc.grid.redraw) doc.grid.redraw();
  if (doc.refreshUi) doc.refreshUi();
  toast(s.focusCell ? 'Đã bật Ô tiêu điểm (Focus Cell)' : 'Đã tắt Ô tiêu điểm');
  return s.focusCell;
}

// ================================================================
// P2 #12: Scenario Manager + Data Table (1-var & 2-var What-If)
// ================================================================
export function saveScenario(doc, def) {
  var s = doc.wb.cur;
  if (!Array.isArray(s.scenarios)) s.scenarios = [];
  var sc = {
    name: String(def.name || ('Kịch bản ' + (s.scenarios.length + 1))).trim(),
    changingCells: Array.isArray(def.changingCells) ? def.changingCells.slice() : String(def.changingCells || '').split(/[,;]/).map(function (x) { return x.trim(); }).filter(Boolean),
    values: Array.isArray(def.values) ? def.values.slice() : [],
    comment: def.comment || '',
    created: new Date().toISOString()
  };
  if (!sc.values.length) {
    sc.values = sc.changingCells.map(function (a) {
      var p = parseAddr(a);
      return p ? s.value(p.r, p.c) : null;
    });
  }
  var idx = s.scenarios.findIndex(function (x) { return x.name === sc.name; });
  if (idx >= 0) s.scenarios[idx] = sc;
  else s.scenarios.push(sc);
  if (doc.markDirty) doc.markDirty();
  return sc;
}

export function showScenario(doc, name) {
  var s = doc.wb.cur;
  var sc = (s.scenarios || []).find(function (x) { return x.name === name; });
  if (!sc) return false;
  notifyChange(doc, 'Áp dụng kịch bản: ' + sc.name, s, 'sheet', function () {
    for (var i = 0; i < sc.changingCells.length; i++) {
      var p = parseAddr(sc.changingCells[i]);
      if (!p) continue;
      var raw = sc.values[i];
      var v = typeof raw === 'string' ? parseInput(raw).v : raw;
      s.setCell(p.r, p.c, { v: v, f: null });
    }
  });
  return true;
}

export function deleteScenario(doc, name) {
  var s = doc.wb.cur;
  if (!Array.isArray(s.scenarios)) return false;
  var before = s.scenarios.length;
  s.scenarios = s.scenarios.filter(function (x) { return x.name !== name; });
  if (doc.markDirty) doc.markDirty();
  return s.scenarios.length < before;
}

export function scenarioSummary(doc, resultCells) {
  var s = doc.wb.cur;
  var list = s.scenarios || [];
  if (!list.length) return null;
  var resAddrs = Array.isArray(resultCells) ? resultCells : String(resultCells || '').split(/[,;]/).map(function (x) { return x.trim(); }).filter(Boolean);
  var origVals = {};
  var allChg = [];
  list.forEach(function (sc) {
    sc.changingCells.forEach(function (a) {
      var ua = a.toUpperCase();
      if (allChg.indexOf(ua) < 0) allChg.push(ua);
    });
  });
  allChg.forEach(function (a) {
    var p = parseAddr(a);
    if (p) { var cell = s.get(p.r, p.c); origVals[a] = cell ? { v: cell.v, f: cell.f } : null; }
  });
  var ns = doc.wb.addSheet('Tóm tắt kịch bản');
  ns.setCell(0, 0, { v: 'Tóm tắt kịch bản — ' + s.name, s: internStyle({ b: true, sz: 13 }) });
  ns.setCell(2, 0, { v: 'Ô thay đổi / Kết quả', s: internStyle({ b: true, fill: '#d9e1f2' }) });
  allChg.forEach(function (a, i) { ns.setCell(3 + i, 0, { v: a }); });
  var resRow0 = 3 + allChg.length + 1;
  if (resAddrs.length) {
    ns.setCell(resRow0 - 1, 0, { v: 'Ô kết quả', s: internStyle({ b: true }) });
    resAddrs.forEach(function (a, i) { ns.setCell(resRow0 + i, 0, { v: a.toUpperCase() }); });
  }
  list.forEach(function (sc, colIdx) {
    ns.setCell(2, 1 + colIdx, { v: sc.name, s: internStyle({ b: true, fill: '#d9e1f2' }) });
    for (var i = 0; i < sc.changingCells.length; i++) {
      var p = parseAddr(sc.changingCells[i]);
      if (p) s.setCell(p.r, p.c, { v: typeof sc.values[i] === 'string' ? parseInput(sc.values[i]).v : sc.values[i], f: null });
    }
    if (doc.calc && doc.calc.recalc) doc.calc.recalc(true);
    allChg.forEach(function (a, i) {
      var p = parseAddr(a);
      ns.setCell(3 + i, 1 + colIdx, { v: p ? s.value(p.r, p.c) : null });
    });
    resAddrs.forEach(function (a, i) {
      var p = parseAddr(a);
      ns.setCell(resRow0 + i, 1 + colIdx, { v: p ? s.value(p.r, p.c) : null });
    });
  });
  // Restore original cells
  allChg.forEach(function (a) {
    var p = parseAddr(a);
    if (!p) return;
    var orig = origVals[a];
    if (orig) s.setCell(p.r, p.c, { v: orig.v, f: orig.f || null });
    else s.cells.delete(key(p.r, p.c));
  });
  if (doc.calc && doc.calc.recalc) doc.calc.recalc(true);
  if (doc.renderTabs) doc.renderTabs();
  if (doc.markDirty) doc.markDirty();
  return ns;
}

export function scenarioManagerDialog(doc) {
  var body = h('div');
  var draw = function () {
    body.innerHTML = '';
    var s = doc.wb.cur;
    var list = s.scenarios || [];
    if (!list.length) body.appendChild(h('div.muted', 'Chưa có kịch bản nào trên trang tính này.'));
    list.forEach(function (sc) {
      body.appendChild(h('div.cm-card', { style: { display: 'flex', alignItems: 'center', gap: '6px', padding: '6px' } },
        h('div', { style: { flex: '1' } },
          h('b', sc.name),
          h('div.muted', { style: { fontSize: '11px' } }, sc.changingCells.map(function (a, i) { return a + '=' + sc.values[i]; }).join(', '))),
        h('button.btn.primary', { onclick: function () { showScenario(doc, sc.name); toast('Đã áp dụng kịch bản: ' + sc.name, 'ok'); } }, 'Hiện'),
        h('button.btn.danger', { onclick: function () { deleteScenario(doc, sc.name); draw(); } }, 'Xóa')
      ));
    });
  };
  draw();
  dialog({
    title: 'Trình quản lý kịch bản (Scenario Manager)',
    width: 600,
    body: body,
    buttons: [
      { label: 'Thêm…', run: async function () {
        var v = await formDlg('Thêm kịch bản', [
          { key: 'name', label: 'Tên kịch bản:', value: '' },
          { key: 'cells', label: 'Các ô thay đổi (vd: B1, B2):', value: addr(doc.wb.cur.sel.r, doc.wb.cur.sel.c) },
          { key: 'values', label: 'Giá trị tương ứng (phân cách bằng dấu phẩy):', value: '' },
          { key: 'comment', label: 'Ghi chú:', value: '' }
        ]);
        if (v && v.name) {
          var vals = v.values ? v.values.split(',').map(function (x) { return parseInput(x.trim()).v; }) : [];
          saveScenario(doc, { name: v.name, changingCells: v.cells, values: vals, comment: v.comment });
          draw();
        }
        return false;
      } },
      { label: 'Tóm tắt…', run: async function () {
        var rc = await promptDlg('Các ô kết quả cần so sánh (vd: C5, D5):', '', 'Tóm tắt kịch bản');
        if (rc != null) {
          var ns = scenarioSummary(doc, rc);
          if (ns) toast('Đã tạo trang tính Tóm tắt kịch bản', 'ok');
        }
        return false;
      } },
      { label: 'Đóng', primary: true }
    ]
  });
}

export function runDataTable(doc, opts) {
  opts = opts || {};
  var ref = resolveSheetAndRange(doc, opts.range, doc.wb.cur);
  if (!ref) throw new Error('Vùng Bảng dữ liệu không hợp lệ');
  var s = ref.sheet;
  var rg = ref.range;
  var rIn = opts.rowInput ? parseAddr(String(opts.rowInput).replace(/^.*!/, '')) : null;
  var cIn = opts.colInput ? parseAddr(String(opts.colInput).replace(/^.*!/, '')) : null;
  if (!rIn && !cIn) throw new Error('Cần ít nhất một ô đầu vào (Row input hoặc Column input)');

  var origR = rIn ? (s.get(rIn.r, rIn.c) ? cloneObj(s.get(rIn.r, rIn.c)) : null) : null;
  var origC = cIn ? (s.get(cIn.r, cIn.c) ? cloneObj(s.get(cIn.r, cIn.c)) : null) : null;
  var restoreInputs = function () {
    if (rIn) { if (origR) s.cells.set(key(rIn.r, rIn.c), cloneObj(origR)); else s.cells.delete(key(rIn.r, rIn.c)); }
    if (cIn) { if (origC) s.cells.set(key(cIn.r, cIn.c), cloneObj(origC)); else s.cells.delete(key(cIn.r, cIn.c)); }
  };

  var computed = [];
  if (rIn && cIn) {
    // 2-variable data table: formula at (rg.r1, rg.c1), row inputs across rg.r1, col inputs down rg.c1
    for (var r = rg.r1 + 1; r <= rg.r2; r++) {
      var colVal = s.value(r, rg.c1);
      for (var c = rg.c1 + 1; c <= rg.c2; c++) {
        var rowVal = s.value(rg.r1, c);
        s.setCell(rIn.r, rIn.c, { v: rowVal, f: null });
        s.setCell(cIn.r, cIn.c, { v: colVal, f: null });
        doc.calc.recalc(true);
        computed.push([r, c, s.value(rg.r1, rg.c1)]);
      }
    }
  } else if (cIn) {
    // 1-variable vertical data table: inputs in rg.c1 (r1+1..r2), formulas in row rg.r1 (c1+1..c2)
    for (var r2 = rg.r1 + 1; r2 <= rg.r2; r2++) {
      var cv = s.value(r2, rg.c1);
      s.setCell(cIn.r, cIn.c, { v: cv, f: null });
      doc.calc.recalc(true);
      for (var c2 = rg.c1 + 1; c2 <= rg.c2; c2++) {
        computed.push([r2, c2, s.value(rg.r1, c2)]);
      }
    }
  } else {
    // 1-variable horizontal data table: inputs in rg.r1 (c1+1..c2), formulas in col rg.c1 (r1+1..r2)
    for (var c3 = rg.c1 + 1; c3 <= rg.c2; c3++) {
      var rv = s.value(rg.r1, c3);
      s.setCell(rIn.r, rIn.c, { v: rv, f: null });
      doc.calc.recalc(true);
      for (var r3 = rg.r1 + 1; r3 <= rg.r2; r3++) {
        computed.push([r3, c3, s.value(r3, rg.c1)]);
      }
    }
  }
  restoreInputs();
  notifyChange(doc, 'Bảng dữ liệu (Data Table)', s, rg, function () {
    for (var i = 0; i < computed.length; i++) {
      s.setCell(computed[i][0], computed[i][1], { v: computed[i][2], f: null });
    }
  });
  return { count: computed.length };
}

export async function dataTableDialog(doc) {
  var rg = doc.grid && doc.grid.selRange ? doc.grid.selRange() : currentRegionSafe(doc);
  var v = await formDlg('Bảng dữ liệu (Data Table)', [
    { key: 'range', label: 'Vùng bảng:', value: rangeAddr(rg) },
    { key: 'rowInput', label: 'Ô đầu vào theo hàng (Row input cell):', value: '' },
    { key: 'colInput', label: 'Ô đầu vào theo cột (Column input cell):', value: '' }
  ], { width: 420 });
  if (!v) return;
  try {
    var res = runDataTable(doc, v);
    toast('Đã tính toán Bảng dữ liệu (' + res.count + ' ô)', 'ok');
  } catch (e) {
    toast(e.message || String(e), 'err');
  }
}

// ================================================================
// P2 #15: Custom Views (save/apply/delete hiddenR/hiddenC/filter/freeze/zoom/pageSetup)
// ================================================================
export function saveCustomView(doc, name) {
  var wb = doc.wb;
  var s = wb.cur;
  if (!Array.isArray(wb.customViews)) wb.customViews = [];
  var vName = String(name || ('View ' + (wb.customViews.length + 1))).trim();
  var view = {
    name: vName,
    sheetName: s.name,
    hiddenR: cloneObj(s.hiddenR || {}),
    hiddenC: cloneObj(s.hiddenC || {}),
    filter: cloneObj(s.filter || null),
    freeze: cloneObj(s.freeze || { r: 0, c: 0 }),
    zoom: s.zoom || 100,
    pageSetup: cloneObj(s.pageSetup || {})
  };
  var idx = wb.customViews.findIndex(function (x) { return x.name === vName; });
  if (idx >= 0) wb.customViews[idx] = view;
  else wb.customViews.push(view);
  if (doc.markDirty) doc.markDirty();
  return view;
}

export function applyCustomView(doc, name) {
  var wb = doc.wb;
  var view = (wb.customViews || []).find(function (x) { return x.name === name; });
  if (!view) return false;
  var s = wb.sheet(view.sheetName) || wb.cur;
  if (s !== wb.cur && doc.activateSheet) doc.activateSheet(s);
  notifyChange(doc, 'Áp dụng dạng xem: ' + view.name, s, 'props', function () {
    s.hiddenR = cloneObj(view.hiddenR || {});
    s.hiddenC = cloneObj(view.hiddenC || {});
    s.filter = cloneObj(view.filter || null);
    s.freeze = cloneObj(view.freeze || { r: 0, c: 0 });
    s.zoom = view.zoom || 100;
    s.pageSetup = cloneObj(view.pageSetup || {});
    if (s._ax) { s._ax.r.dirty = true; s._ax.c.dirty = true; }
  });
  if (doc.shell && doc.shell.setZoom) doc.shell.setZoom(s.zoom);
  if (doc.grid && doc.grid.invalidateAxes) doc.grid.invalidateAxes();
  if (doc.grid && doc.grid.redraw) doc.grid.redraw();
  return true;
}

export function deleteCustomView(doc, name) {
  var wb = doc.wb;
  if (!Array.isArray(wb.customViews)) return false;
  var before = wb.customViews.length;
  wb.customViews = wb.customViews.filter(function (x) { return x.name !== name; });
  if (doc.markDirty) doc.markDirty();
  return wb.customViews.length < before;
}

export function customViewsDialog(doc) {
  var body = h('div');
  var draw = function () {
    body.innerHTML = '';
    var list = doc.wb.customViews || [];
    if (!list.length) body.appendChild(h('div.muted', 'Chưa có dạng xem tùy chỉnh nào.'));
    list.forEach(function (v) {
      body.appendChild(h('div.cm-card', { style: { display: 'flex', alignItems: 'center', gap: '6px', padding: '6px' } },
        h('div', { style: { flex: '1' } },
          h('b', v.name),
          h('div.muted', { style: { fontSize: '11px' } }, v.sheetName + ' · Zoom ' + (v.zoom || 100) + '%')),
        h('button.btn.primary', { onclick: function () { applyCustomView(doc, v.name); toast('Đã áp dụng dạng xem: ' + v.name, 'ok'); } }, 'Áp dụng'),
        h('button.btn.danger', { onclick: function () { deleteCustomView(doc, v.name); draw(); } }, 'Xóa')
      ));
    });
  };
  draw();
  dialog({
    title: 'Dạng xem tùy chỉnh (Custom Views)',
    width: 560,
    body: body,
    buttons: [
      { label: 'Lưu dạng xem hiện tại…', run: async function () {
        var nm = await promptDlg('Tên dạng xem:', 'View ' + ((doc.wb.customViews || []).length + 1), 'Lưu dạng xem tùy chỉnh');
        if (nm) { saveCustomView(doc, nm); toast('Đã lưu dạng xem: ' + nm, 'ok'); draw(); }
        return false;
      } },
      { label: 'Đóng', primary: true }
    ]
  });
}

// ================================================================
// P2 #13: Outline Settings (olBelow / olRight)
// ================================================================
export function setOutlineSettings(doc, opts) {
  var s = doc.wb.cur;
  notifyChange(doc, 'Cài đặt dàn bài', s, 'props', function () {
    if (opts.olBelow !== undefined) s.olBelow = !!opts.olBelow;
    if (opts.olRight !== undefined) s.olRight = !!opts.olRight;
  });
  if (doc.grid && doc.grid.redraw) doc.grid.redraw();
  return { olBelow: s.olBelow !== false, olRight: s.olRight !== false };
}

export async function outlineSettingsDialog(doc) {
  var s = doc.wb.cur;
  var v = await formDlg('Cài đặt dàn bài (Outline Settings)', [
    { key: 'olBelow', type: 'checkbox', label: 'Hàng tổng nằm bên dưới hàng chi tiết (Summary rows below detail)', value: s.olBelow !== false },
    { key: 'olRight', type: 'checkbox', label: 'Cột tổng nằm bên phải cột chi tiết (Summary columns right of detail)', value: s.olRight !== false }
  ], { width: 480 });
  if (!v) return;
  setOutlineSettings(doc, { olBelow: !!v.olBelow, olRight: !!v.olRight });
  toast('Đã cập nhật cài đặt dàn bài', 'ok');
}
