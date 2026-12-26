// Excel v0.2.1 self-tests (A6): P1 (#10, #4, #1, #3, #2, #6, #8, #9 + externalLinks) + P2 (#16, #12, #15, #13) + >1,500 CF perf
// Android 6 (Chrome 44) ES5 compatible: no object spread, no ?., no ??, no regex lookbehind, no firstElementChild on XML.
import * as F21 from './features021.js';
import { cfStyleImpl, cfPrepareViewport } from './features.js';
import { CHART_TYPES, renderChart, chartData } from './charts.js';
import { readXlsx, writeXlsx } from './xlsx.js';
import { Workbook, key, dateToSerial, parseRangeAddr, rangeAddr } from './model.js';
import { Calc } from './formula.js';
import { JSZipLib } from '../core/util.js';

export async function run(t, shellArg) {
  var win = typeof window !== 'undefined' ? window : {};
  var shell = shellArg || (win.OOS && win.OOS.shell ? win.OOS.shell : (win.OOS || win.__oosShell));
  var wait = function (ms) { return new Promise(function (r) { setTimeout(r, ms); }); };

  var makeDoc = async function () {
    if (shell && typeof shell.newDoc === 'function') {
      var prev = shell.cur;
      shell.newDoc('excel');
      for (var i = 0; i < 60 && !(shell.cur && shell.cur !== prev && shell.cur.kind === 'excel'); i++) await wait(50);
      await wait(120);
      return shell.cur;
    }
    var wb = new Workbook();
    wb.addSheet('Sheet1');
    var calc = new Calc(wb);
    return {
      kind: 'excel',
      wb: wb,
      calc: calc,
      objects: {
        selected: null,
        selectedIds: [],
        get list() { return wb.cur.objects; },
        add: function (o) { wb.cur.objects.push(o); this.selected = o; this.selectedIds = [o.id]; },
        mutate: function (_l, fn) { fn(); },
        render: function () {},
        defaultPos: function (w, h) { return { x: 20, y: 20, w: w || 200, h: h || 150 }; },
        select: function (o) { this.selected = o; this.selectedIds = o ? [o.id] : []; }
      },
      grid: {
        z: 1,
        selRange: function () { return wb.cur.sel.ranges[wb.cur.sel.ranges.length - 1]; },
        invalidateAxes: function () {},
        redraw: function () {},
        cellHasContent: function (r, c) { var x = wb.cur.get(r, c); return !!(x && x.v != null && x.v !== ''); }
      },
      change: function (_label, _s, _scope, fn) { var res = fn(); calc.recalc(true); return res; },
      recalc: function (force) { return calc.recalc(!!force); },
      markDirty: function () {},
      refreshUi: function () {},
      renderTabs: function () {},
      activateSheet: function (s) { wb.active = wb.sheets.indexOf(s); }
    };
  };

  // ---------------- 1. P1 #10 Advanced Filter + P1 #4 Scale %
  await t('v021 Excel P1 #10: Advanced Filter (AND/OR, operators, wildcards, in-place, copyTo, uniqueOnly)', async function () {
    var d = await makeDoc();
    var s = d.wb.cur;
    var data = [
      ['Name', 'Dept', 'Salary'],
      ['An', 'IT', 1000],
      ['Binh', 'HR', 800],
      ['Anh', 'IT', 1500],
      ['Cuong', 'Sales', 1200],
      ['An', 'IT', 1000]
    ];
    for (var r = 0; r < data.length; r++) {
      for (var c = 0; c < 3; c++) s.setCell(r, c, { v: data[r][c] });
    }
    // Criteria: (Name='A*' AND Salary>=1200) OR (Dept='HR')
    s.setCell(0, 5, { v: 'Name' }); s.setCell(0, 6, { v: 'Dept' }); s.setCell(0, 7, { v: 'Salary' });
    s.setCell(1, 5, { v: 'A*' }); s.setCell(1, 7, { v: '>=1200' });
    s.setCell(2, 6, { v: 'HR' });

    var res = F21.runAdvancedFilter(d, { listRange: 'A1:C6', criteriaRange: 'F1:H3', uniqueOnly: false });
    if (res.matched !== 2 || !s.hiddenR[1] || s.hiddenR[2] || s.hiddenR[3] || !s.hiddenR[4]) {
      throw new Error('In-place AND/OR filter failed: ' + JSON.stringify(res) + ' hidden=' + JSON.stringify(s.hiddenR));
    }

    // Copy unique IT rows using wildcard & operator <>
    s.setCell(4, 5, { v: 'Dept' }); s.setCell(4, 6, { v: 'Name' });
    s.setCell(5, 5, { v: '=IT' }); s.setCell(5, 6, { v: '<>Anh' });
    var res2 = F21.runAdvancedFilter(d, { listRange: 'A1:C6', criteriaRange: 'E5:G6', copyTo: 'A10', uniqueOnly: true });
    if (res2.copied !== 1 || s.value(10, 0) !== 'An') {
      throw new Error('copyTo uniqueOnly failed: ' + JSON.stringify(res2) + ' got ' + s.value(10, 0));
    }
    // Check wildcard '?' and '<'
    if (!F21.matchCriteriaValue('An', 'A?') || F21.matchCriteriaValue('Anh', 'A?')) throw new Error('wildcard ? failed');
    if (!F21.matchCriteriaValue(50, '<100') || !F21.matchCriteriaValue(100, '<=100')) throw new Error('operator </<= failed');
    return 'AND/OR + wildcards + operators + in-place + copyTo + uniqueOnly OK';
  });

  await t('v021 Excel P1 #4: Scale % (10-400) + XLSX <pageSetup scale="..."/> round-trip', async function () {
    var d = await makeDoc();
    if (F21.setPageScale(d, 500) !== 400) throw new Error('upper clamp failed');
    if (F21.setPageScale(d, 2) !== 10) throw new Error('lower clamp failed');
    if (F21.setPageScale(d, 75) !== 75) throw new Error('set 75 failed');
    var bytes = await writeXlsx(d.wb);
    var JSZip = await JSZipLib();
    var zip = await JSZip.loadAsync(bytes);
    var shXml = await zip.file('xl/worksheets/sheet1.xml').async('string');
    if (shXml.indexOf('scale="75"') < 0) throw new Error('sheet1.xml missing scale="75"');
    var wb2 = new Workbook();
    await readXlsx(wb2, bytes);
    if (wb2.sheets[0].pageSetup.scale !== 75) throw new Error('scale round-trip mismatch: ' + wb2.sheets[0].pageSetup.scale);
    return 'scale 75% clamp + XLSX round-trip OK';
  });

  // ---------------- 2. P1 #1 In-Cell Checkbox + XLSX round-trip
  await t('v021 Excel P1 #1: In-Cell Checkbox toggle + Excel boolean t="b" + oos/checkboxes.json round-trip', async function () {
    var d = await makeDoc();
    var s = d.wb.cur;
    F21.insertCheckbox(d, { r1: 0, c1: 0, r2: 1, c2: 0 });
    if (!F21.isCheckboxCell(s, 0, 0) || s.value(0, 0) !== false) throw new Error('insertCheckbox initial state failed');
    if (F21.toggleCheckboxAt(d, 0, 0) !== true || s.value(0, 0) !== true) throw new Error('toggleCheckboxAt true failed');
    if (F21.toggleCheckboxAt(d, 0, 0) !== false || s.value(0, 0) !== false) throw new Error('toggleCheckboxAt false failed');
    F21.toggleCheckboxAt(d, 0, 0); // leave A1 = true, A2 = false

    var bytes = await writeXlsx(d.wb);
    var JSZip = await JSZipLib();
    var zip = await JSZip.loadAsync(bytes);
    var shXml = await zip.file('xl/worksheets/sheet1.xml').async('string');
    if (shXml.indexOf('t="b"><v>1</v>') < 0 || shXml.indexOf('t="b"><v>0</v>') < 0) throw new Error('checkbox cells not written as standard boolean t="b"');
    if (!zip.file('oos/checkboxes.json')) throw new Error('missing oos/checkboxes.json');

    var wb2 = new Workbook();
    await readXlsx(wb2, bytes);
    var s2 = wb2.sheets[0];
    if (!F21.isCheckboxCell(s2, 0, 0) || s2.value(0, 0) !== true || !F21.isCheckboxCell(s2, 1, 0) || s2.value(1, 0) !== false) {
      throw new Error('checkbox round-trip failed');
    }
    return 'Checkbox toggle + t="b" + oos/checkboxes.json OK';
  });

  // ---------------- 3. P1 #3 Slicer + Timeline + XLSX round-trip
  await t('v021 Excel P1 #3: Slicer + Timeline (Year/Quarter/Month/Day) + filter + oos/slicers.json round-trip', async function () {
    var d = await makeDoc();
    var s = d.wb.cur;
    s.setCell(0, 0, { v: 'Region' }); s.setCell(0, 1, { v: 'Date' }); s.setCell(0, 2, { v: 'Sales' });
    s.setCell(1, 0, { v: 'North' }); s.setCell(1, 1, { v: dateToSerial(2026, 1, 15) }); s.setCell(1, 2, { v: 100 });
    s.setCell(2, 0, { v: 'South' }); s.setCell(2, 1, { v: dateToSerial(2026, 4, 20) }); s.setCell(2, 2, { v: 200 });
    s.setCell(3, 0, { v: 'North' }); s.setCell(3, 1, { v: dateToSerial(2025, 11, 5) }); s.setCell(3, 2, { v: 150 });

    var sl = F21.insertSlicer(d, { srcRange: 'A1:C4', col: 0 });
    var slVals = F21.slicerValues(d, sl);
    if (slVals.join(',') !== 'North,South') throw new Error('slicerValues unexpected: ' + JSON.stringify(slVals));

    var tl = F21.insertTimeline(d, { srcRange: 'A1:C4', col: 1, level: 'quarter' });
    var qVals = F21.slicerValues(d, tl);
    if (qVals.indexOf('2026-Q1') < 0 || qVals.indexOf('2026-Q2') < 0 || qVals.indexOf('2025-Q4') < 0) {
      throw new Error('timeline quarter buckets unexpected: ' + JSON.stringify(qVals));
    }
    tl.level = 'year';
    if (F21.slicerValues(d, tl).join(',') !== '2025,2026') throw new Error('timeline year buckets failed');
    tl.level = 'month';
    if (F21.slicerValues(d, tl).indexOf('2026-01') < 0) throw new Error('timeline month buckets failed');
    tl.level = 'day';
    if (F21.slicerValues(d, tl).indexOf('2026-04-20') < 0) throw new Error('timeline day buckets failed');

    F21.applySlicerFilter(d, sl, 'North', false);
    await wait(50);
    if (!s.hiddenR[2] || s.hiddenR[1]) throw new Error('applySlicerFilter did not hide South row');
    F21.clearSlicerFilter(d, sl);
    await wait(50);
    if (s.hiddenR[2]) throw new Error('clearSlicerFilter did not restore South row');

    var bytes = await writeXlsx(d.wb);
    var JSZip = await JSZipLib();
    var zip = await JSZip.loadAsync(bytes);
    if (!zip.file('oos/slicers.json')) throw new Error('missing oos/slicers.json');
    var wb2 = new Workbook();
    await readXlsx(wb2, bytes);
    var objs = wb2.sheets[0].objects;
    if (!objs.some(function (o) { return o.type === 'slicer'; }) || !objs.some(function (o) { return o.type === 'timeline'; })) {
      throw new Error('slicer/timeline round-trip missing');
    }
    return 'Slicer + Timeline (Y/Q/M/D) + filter + oos/slicers.json OK';
  });

  // ---------------- 4. P1 #2 8 New Chart Types + XLSX round-trip
  await t('v021 Excel P1 #2: 8 new chart types (radar, stock, histogram, boxwhisker, treemap, sunburst, waterfall, funnel) + XLSX', async function () {
    var d = await makeDoc();
    var s = d.wb.cur;
    var tbl = [
      ['Cat', 'Open', 'High', 'Low', 'Close'],
      ['Q1', 10, 25, 8, 22],
      ['Q2', 22, 30, 18, 20],
      ['Q3', 20, 35, 19, 32],
      ['Q4', 32, 40, 28, 38],
      ['Q5', 38, 42, 30, 34]
    ];
    for (var r = 0; r < tbl.length; r++) for (var c = 0; c < 5; c++) s.setCell(r, c, { v: tbl[r][c] });
    var kinds = ['radar', 'stock', 'histogram', 'boxwhisker', 'treemap', 'sunburst', 'waterfall', 'funnel'];
    var haveDoc = typeof document !== 'undefined' && typeof document.createElementNS === 'function';
    kinds.forEach(function (k, idx) {
      if (!CHART_TYPES.some(function (x) { return x[0] === k; })) throw new Error('CHART_TYPES missing ' + k);
      if (haveDoc) {
        var box = document.createElement('div');
        var svg = renderChart(box, chartData(s, 'A1:E6', { kind: k }), { kind: k, w: 320, h: 200 });
        if (!svg) throw new Error('renderChart returned null for ' + k);
      }
      s.objects.push({ id: 'ch_' + k, type: 'chart', kind: k, src: 'A1:E6', x: 10 + idx * 10, y: 10, w: 320, h: 200, title: k });
    });

    var bytes = await writeXlsx(d.wb);
    var JSZip = await JSZipLib();
    var zip = await JSZip.loadAsync(bytes);
    var c1 = await zip.file('xl/charts/chart1.xml').async('string');
    var c2 = await zip.file('xl/charts/chart2.xml').async('string');
    if (c1.indexOf('<c:radarChart>') < 0) throw new Error('radar not written as native <c:radarChart>');
    if (c2.indexOf('<c:stockChart>') < 0) throw new Error('stock not written as native <c:stockChart>');
    if (!zip.file('oos/charts.json')) throw new Error('missing oos/charts.json for custom chart kinds');

    var wb2 = new Workbook();
    await readXlsx(wb2, bytes);
    var reloaded = wb2.sheets[0].objects.filter(function (o) { return o.type === 'chart'; }).map(function (o) { return o.kind; });
    if (reloaded.join(',') !== kinds.join(',')) throw new Error('chart kinds round-trip mismatch: ' + reloaded.join(','));
    return '8/8 chart types + native radar/stock + 6 sidecar markers OK';
  });

  // ---------------- 5. P1 #6 Selection Pane / Align / Group / Ungroup
  await t('v021 Excel P1 #6: Align (left/center/right/top/middle/bottom/distH/distV) + Group/Ungroup', async function () {
    var d = await makeDoc();
    var o1 = { id: 'a1', type: 'shape', shape: 'rect', x: 10, y: 20, w: 50, h: 40 };
    var o2 = { id: 'a2', type: 'shape', shape: 'rect', x: 100, y: 80, w: 50, h: 40 };
    var o3 = { id: 'a3', type: 'shape', shape: 'rect', x: 310, y: 200, w: 50, h: 40 };
    d.wb.cur.objects.push(o1, o2, o3);
    F21.alignObjects(d, 'left', [o1, o2, o3]);
    if (o2.x !== 10 || o3.x !== 10) throw new Error('align left failed');
    o1.x = 0; o2.x = 50; o3.x = 200;
    F21.alignObjects(d, 'distH', [o1, o2, o3]);
    if (Math.abs(o2.x - 100) > 0.1) throw new Error('distH failed: ' + o2.x);
    F21.alignObjects(d, 'top', [o1, o2, o3]);
    if (o2.y !== 20 || o3.y !== 20) throw new Error('align top failed');

    var grp = F21.groupObjects(d, [o1, o2]);
    if (!grp || grp.type !== 'group' || grp.children.length !== 2 || d.wb.cur.objects.length !== 2) throw new Error('groupObjects failed');
    var rest = F21.ungroupObjects(d, grp);
    if (rest.length !== 2 || d.wb.cur.objects.length !== 3) throw new Error('ungroupObjects failed');
    return 'Align + distH + Group/Ungroup OK';
  });

  // ---------------- 6. P1 #8 From Web + Recent Sources
  await t('v021 Excel P1 #8: From Web parser (HTML table / CSV / JSON) + import + recent URLs', async function () {
    var d = await makeDoc();
    var html = '<table><tr><th>SP</th><th>Gia</th></tr><tr><td>A</td><td>100</td></tr><tr><td>B</td><td>200</td></tr></table>';
    var pHtml = F21.parseWebData(html);
    if (pHtml.format !== 'html' || pHtml.rows.length !== 2 || pHtml.headers[0] !== 'SP') throw new Error('HTML table parse failed');
    var pCsv = F21.parseWebData('Col1,Col2\nX,10\nY,20');
    if (pCsv.format !== 'csv' || pCsv.rows.length !== 2) throw new Error('CSV parse failed');
    var pJson = F21.parseWebData('[{"k":"v1","n":1},{"k":"v2","n":2}]');
    if (pJson.format !== 'json' || pJson.rows.length !== 2 || pJson.headers.join(',') !== 'k,n') throw new Error('JSON parse failed');

    var res = await F21.importFromWeb(d, 'https://example.com/data.csv', { rawText: 'Item,Qty\nPen,5\nBook,3' });
    if (res.rows !== 3 || res.cols !== 2 || res.sheet.value(1, 1) !== 5) throw new Error('importFromWeb failed');
    return 'HTML/CSV/JSON parse + importFromWeb OK';
  });

  // ---------------- 7. P1 #9 Workbook Links + CRITICAL xl/externalLinks/* preservation
  await t('v021 Excel P1 #9: CRITICAL xl/externalLinks/* preservation + Workbook Links API', async function () {
    var JSZip = await JSZipLib();
    var srcZip = new JSZip();
    srcZip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/></Types>');
    srcZip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
    srcZip.file('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets><externalReferences><externalReference r:id="rId10"/></externalReferences><definedNames><definedName name="MyName">Sheet1!$A$1</definedName></definedNames></workbook>');
    srcZip.file('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId10" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>');
    srcZip.file('xl/worksheets/sheet1.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><f>[1]Source!B2</f><v>42</v></c></row></sheetData></worksheet>');
    srcZip.file('xl/externalLinks/externalLink1.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalBook r:id="rId1"><sheetNames><sheetName val="Source"/></sheetNames><sheetDataSet><sheetData sheetId="0"><row r="2"><cell r="B2"><v>42</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>');
    srcZip.file('xl/externalLinks/_rels/externalLink1.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="Book2.xlsx" TargetMode="External"/></Relationships>');

    var srcBytes = await srcZip.generateAsync({ type: 'uint8array' });
    var wb = new Workbook();
    await readXlsx(wb, srcBytes);
    if (!wb._externalLinks || wb._externalLinks.length !== 1 || wb._externalLinks[0].displayTarget !== 'Book2.xlsx') {
      throw new Error('readXlsx failed to capture _externalLinks');
    }

    var savedBytes = await writeXlsx(wb);
    var savedZip = await JSZip.loadAsync(savedBytes);
    if (!savedZip.file('xl/externalLinks/externalLink1.xml')) throw new Error('writeXlsx dropped externalLink1.xml');
    if (!savedZip.file('xl/externalLinks/_rels/externalLink1.xml.rels')) throw new Error('writeXlsx dropped externalLink1.xml.rels');
    var wbXmlOut = await savedZip.file('xl/workbook.xml').async('string');
    var posSheets = wbXmlOut.indexOf('</sheets>');
    var posExt = wbXmlOut.indexOf('<externalReferences>');
    var posDn = wbXmlOut.indexOf('<definedNames>');
    if (posExt < 0 || posExt < posSheets || (posDn >= 0 && posExt > posDn)) {
      throw new Error('Invalid OOXML order for <externalReferences> in workbook.xml');
    }
    var ctOut = await savedZip.file('[Content_Types].xml').async('string');
    if (ctOut.indexOf('/xl/externalLinks/externalLink1.xml') < 0) throw new Error('missing Content_Types Override for externalLink1.xml');
    var wbRelsOut = await savedZip.file('xl/_rels/workbook.xml.rels').async('string');
    if (wbRelsOut.indexOf('externalLinks/externalLink1.xml') < 0) throw new Error('missing externalLink Relationship in workbook.xml.rels');

    // Reload and verify links API
    var wbReload = new Workbook();
    await readXlsx(wbReload, savedBytes);
    if (wbReload.sheets[0].get(0, 0).f !== '[1]Source!B2') throw new Error('formula [1]Source!B2 lost on reload');
    var d = { wb: wbReload, calc: new Calc(wbReload), markDirty: function () {}, change: function (_l, _s, _sc, fn) { fn(); } };
    var list = F21.listWorkbookLinks(d);
    if (list.length !== 1 || list[0].formulaCount !== 1 || list[0].target !== 'Book2.xlsx') throw new Error('listWorkbookLinks mismatch: ' + JSON.stringify(list));
    F21.changeWorkbookLink(d, 1, 'Book3_New.xlsx');
    if (F21.listWorkbookLinks(d)[0].target !== 'Book3_New.xlsx') throw new Error('changeWorkbookLink failed');
    var broken = F21.breakWorkbookLink(d, 1);
    if (broken !== 1 || wbReload.sheets[0].get(0, 0).f || wbReload.sheets[0].value(0, 0) !== 42) throw new Error('breakWorkbookLink failed');
    return 'externalLinks preserved + valid OOXML order + list/change/break OK';
  });

  // ---------------- 8. P2 #16 Focus Cell, #12 Scenarios & Data Table, #15 Custom Views, #13 Outline Settings
  await t('v021 Excel P2: Focus Cell + Scenario Manager + Data Table (1-var & 2-var) + Custom Views + Outline Settings + XLSX', async function () {
    var d = await makeDoc();
    var s = d.wb.cur;
    // Focus Cell
    if (!F21.toggleFocusCell(d, true) || !s.focusCell) throw new Error('toggleFocusCell(true) failed');
    if (F21.toggleFocusCell(d, false) || s.focusCell) throw new Error('toggleFocusCell(false) failed');

    // Outline Settings
    F21.setOutlineSettings(d, { olBelow: false, olRight: false });
    if (s.olBelow !== false || s.olRight !== false) throw new Error('setOutlineSettings failed');

    // Scenario Manager
    s.setCell(0, 0, { v: 10 }); // A1
    s.setCell(1, 0, { v: 20 }); // A2
    s.setCell(2, 0, { f: 'A1+A2' }); // A3
    d.recalc(true);
    F21.saveScenario(d, { name: 'Best', changingCells: ['A1', 'A2'], values: [100, 200] });
    F21.saveScenario(d, { name: 'Worst', changingCells: ['A1', 'A2'], values: [5, 10] });
    F21.showScenario(d, 'Best');
    if (s.value(2, 0) !== 300) throw new Error('showScenario Best failed: ' + s.value(2, 0));
    var sumSh = F21.scenarioSummary(d, ['A3']);
    if (!sumSh) throw new Error('scenarioSummary failed');

    // 2-variable Data Table at D1:F3 with formula =A1*A2 at D1, row inputs E1=2, F1=3, col inputs D2=10, D3=20
    s.setCell(0, 3, { f: 'A1*A2' });
    s.setCell(0, 4, { v: 2 }); s.setCell(0, 5, { v: 3 });
    s.setCell(1, 3, { v: 10 }); s.setCell(2, 3, { v: 20 });
    F21.runDataTable(d, { range: 'D1:F3', rowInput: 'A1', colInput: 'A2' });
    if (s.value(1, 4) !== 20 || s.value(2, 5) !== 60) throw new Error('2-var Data Table failed: ' + s.value(1, 4) + ',' + s.value(2, 5));

    // 1-variable vertical Data Table at H1:I3 (inputs in H2=5, H3=7, formula in I1 =A1*10)
    s.setCell(0, 8, { f: 'A1*10' });
    s.setCell(1, 7, { v: 5 }); s.setCell(2, 7, { v: 7 });
    F21.runDataTable(d, { range: 'H1:I3', colInput: 'A1' });
    if (s.value(1, 8) !== 50 || s.value(2, 8) !== 70) throw new Error('1-var Data Table failed');

    // Custom Views
    s.hiddenR[5] = true;
    s.zoom = 125;
    s.freeze = { r: 1, c: 1 };
    F21.saveCustomView(d, 'Compact');
    s.hiddenR = {}; s.zoom = 100; s.freeze = { r: 0, c: 0 };
    F21.applyCustomView(d, 'Compact');
    if (!s.hiddenR[5] || s.zoom !== 125 || s.freeze.r !== 1) throw new Error('applyCustomView failed');

    // Round-trip scenarios, customViews, outlinePr
    var bytes = await writeXlsx(d.wb);
    var JSZip = await JSZipLib();
    var zip = await JSZip.loadAsync(bytes);
    if (!zip.file('oos/scenarios.json') || !zip.file('oos/customViews.json')) throw new Error('missing scenarios/customViews sidecar');
    var wb2 = new Workbook();
    await readXlsx(wb2, bytes);
    if (wb2.sheets[0].olBelow !== false || wb2.sheets[0].olRight !== false) throw new Error('outlinePr round-trip failed');
    if (!wb2.sheets[0].scenarios || wb2.sheets[0].scenarios.length !== 2) throw new Error('scenarios round-trip failed');
    if (!wb2.customViews || wb2.customViews.length !== 1 || wb2.customViews[0].name !== 'Compact') throw new Error('customViews round-trip failed');
    return 'FocusCell + Outline + Scenarios + 1v/2v DataTable + CustomViews + XLSX OK';
  });

  // ---------------- 9. Perf benchmark: >1,500 CF rules
  await t('v021 Excel Perf: cfStyleImpl >1,500 CF rules exact equivalence & speedup', async function () {
    var d = await makeDoc();
    var s = d.wb.cur;
    // Build 1,600 CF rules scattered across rows 0..3199
    s.cf = [];
    for (var i = 0; i < 1600; i++) {
      var r = i * 2;
      s.cf.push({
        type: 'cell',
        op: 'gt',
        v1: 50,
        fill: i % 2 === 0 ? '#ffc7ce' : '#c6efce',
        stopIfTrue: (i % 7 === 0),
        range: { r1: r, c1: 0, r2: r + 1, c2: 5 }
      });
    }
    for (var vr = 0; vr < 40; vr++) {
      for (var vc = 0; vc < 8; vc++) s.setCell(vr, vc, { v: (vr * 7 + vc * 13) % 100 });
    }
    // Naive reference
    var naiveCf = function (r, c, v) {
      var out = null;
      for (var j = 0; j < s.cf.length; j++) {
        var rule = s.cf[j];
        var rg = rule.range;
        if (r < rg.r1 || r > rg.r2 || c < rg.c1 || c > rg.c2) continue;
        if (typeof v === 'number' && v > 50) {
          out = Object.assign(out || {}, { fill: rule.fill || null, color: null, b: null });
          if (rule.stopIfTrue) break;
        }
      }
      return out;
    };
    // Verify exact equivalence
    cfPrepareViewport(s, 0, 0, 39, 7);
    for (var rr = 0; rr < 40; rr++) {
      for (var cc = 0; cc < 8; cc++) {
        var val = s.value(rr, cc);
        var a = JSON.stringify(cfStyleImpl(d, s, rr, cc, val));
        var b = JSON.stringify(naiveCf(rr, cc, val));
        if (a !== b) throw new Error('CF mismatch at (' + rr + ',' + cc + '): ' + a + ' vs ' + b);
      }
    }
    // Benchmark 10 full viewport redraws (10 * 320 cells)
    var t0 = Date.now();
    for (var rep = 0; rep < 10; rep++) {
      for (var rr2 = 0; rr2 < 40; rr2++) for (var cc2 = 0; cc2 < 8; cc2++) naiveCf(rr2, cc2, s.value(rr2, cc2));
    }
    var msNaive = Date.now() - t0;

    s._cfVis = null;
    var t1 = Date.now();
    for (var rep2 = 0; rep2 < 10; rep2++) {
      cfPrepareViewport(s, 0, 0, 39, 7);
      for (var rr3 = 0; rr3 < 40; rr3++) for (var cc3 = 0; cc3 < 8; cc3++) cfStyleImpl(d, s, rr3, cc3, s.value(rr3, cc3));
    }
    var msOpt = Date.now() - t1;
    var speedup = msNaive / Math.max(1, msOpt);
    return '1600 rules exact match; naive=' + msNaive + 'ms opt=' + msOpt + 'ms (~' + speedup.toFixed(1) + 'x)';
  });

  // ---------------- 10. Data-loss fix: shape, textbox, equation XLSX round-trip
  await t('v021 Excel Fix: shape, textbox, equation XLSX round-trip (<xdr:sp> & <xdr:pic>)', async function () {
    var d = await makeDoc();
    var s = d.wb.cur;
    s.objects.push(
      { id: 'sh1', type: 'shape', shape: 'roundRect', x: 64, y: 40, w: 160, h: 90, fill: '#ED7D31', stroke: '#C00000', strokeW: 2, text: 'Nút nhấn', color: '#FFFFFF', sz: 14, b: true, align: 'center', rot: 15 },
      { id: 'sh2', type: 'shape', shape: 'arrowLine', x: 64, y: 150, w: 140, h: 40, fill: 'transparent', stroke: '#107C41', strokeW: 2.5 },
      { id: 'sh3', type: 'shape', shape: 'callout', x: 240, y: 40, w: 140, h: 80, fill: '#4472C4', stroke: '#2F528F', text: 'Ghi chú' },
      { id: 'tb1', type: 'textbox', x: 240, y: 150, w: 200, h: 70, text: 'Dòng 1\nDòng 2', fill: '#FFFFCC', color: '#1F3864', sz: 12, font: 'Arial', align: 'right' },
      { id: 'tb2', type: 'textbox', x: 64, y: 240, w: 260, h: 60, text: 'WordArt Demo', wordart: true, color: '#4472C4', noBorder: true },
      { id: 'eq1', type: 'equation', x: 350, y: 240, w: 240, h: 60, latex: 'E = mc^2' }
    );

    var bytes = await writeXlsx(d.wb);
    var JSZip = await JSZipLib();
    var zip = await JSZip.loadAsync(bytes);
    var drw = await zip.file('xl/drawings/drawing1.xml').async('string');
    if (drw.indexOf('<xdr:sp ') < 0 || drw.indexOf('prst="roundRect"') < 0 || drw.indexOf('prst="wedgeRectCallout"') < 0) {
      throw new Error('drawing1.xml missing expected <xdr:sp> prstGeom elements');
    }
    if (drw.indexOf('txBox="1"') < 0 || drw.indexOf('yomi-eq:E = mc^2') < 0) {
      throw new Error('drawing1.xml missing textbox or equation pic marker');
    }
    if (drw.indexOf('<a:tailEnd type="triangle"/>') < 0) {
      throw new Error('drawing1.xml missing arrowLine tailEnd');
    }
    if (!zip.file('oos/equations.json')) throw new Error('missing oos/equations.json');
    var ctXml = await zip.file('[Content_Types].xml').async('string');
    if (drw.indexOf('a14:m') < 0 || drw.indexOf('m:sSup') < 0) throw new Error('phương trình chưa phải OMML');

    var wb2 = new Workbook();
    await readXlsx(wb2, bytes);
    var objs = wb2.sheets[0].objects;
    var rSh1 = objs.find(function (o) { return o.type === 'shape' && o.shape === 'roundRect'; });
    var rSh2 = objs.find(function (o) { return o.type === 'shape' && o.shape === 'arrowLine'; });
    var rSh3 = objs.find(function (o) { return o.type === 'shape' && o.shape === 'callout'; });
    var rTb1 = objs.find(function (o) { return o.type === 'textbox' && !o.wordart; });
    var rTb2 = objs.find(function (o) { return o.type === 'textbox' && o.wordart; });
    var rEq1 = objs.find(function (o) { return o.type === 'equation'; });

    if (!rSh1 || rSh1.fill !== '#ED7D31' || rSh1.stroke !== '#C00000' || rSh1.text !== 'Nút nhấn' || rSh1.color !== '#FFFFFF' || rSh1.rot !== 15 || !rSh1.b || rSh1.align !== 'center') {
      throw new Error('shape roundRect round-trip mismatch: ' + JSON.stringify(rSh1));
    }
    if (!rSh2 || rSh2.stroke !== '#107C41' || rSh2.w < 130) {
      throw new Error('shape arrowLine round-trip mismatch: ' + JSON.stringify(rSh2));
    }
    if (!rSh3 || rSh3.text !== 'Ghi chú') {
      throw new Error('shape callout round-trip mismatch: ' + JSON.stringify(rSh3));
    }
    if (!rTb1 || rTb1.text !== 'Dòng 1\nDòng 2' || rTb1.fill !== '#FFFFCC' || rTb1.color !== '#1F3864' || rTb1.font !== 'Arial' || rTb1.align !== 'right') {
      throw new Error('textbox round-trip mismatch: ' + JSON.stringify(rTb1));
    }
    if (!rTb2 || rTb2.text !== 'WordArt Demo' || !rTb2.noBorder) {
      throw new Error('wordart textbox round-trip mismatch: ' + JSON.stringify(rTb2));
    }
    if (!rEq1 || rEq1.latex !== 'E = mc^2' || objs.filter(function (o) { return o.type === 'equation'; }).length !== 1) {
      throw new Error('equation round-trip mismatch: ' + JSON.stringify(rEq1));
    }
    // Check Claude's coreXml is still emitted properly
    var coreTxt = await zip.file('docProps/core.xml').async('string');
    if (coreTxt.indexOf('coreProperties') < 0) throw new Error('docProps/core.xml missing');
    return '3 shapes + 2 textboxes (incl. WordArt) + 1 equation SVG/pic + core.xml OK';
  });
}
