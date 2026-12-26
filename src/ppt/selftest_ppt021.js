// PowerPoint v0.2.1 self-tests (A5): P1 (#10, #11, #4, #2, #3, #19, #17, #14) + P2 (#1, #5, #6, #13, #16) + PPTX round-trip
import * as P from './cmds.js';
import * as AN from './anim.js';
import { readPptx, writePptx } from './pptx.js';
import { ribbonDef as pptRibbon } from './ribbon.js';
import { JSZipLib } from '../core/util.js';

export async function run(t, shellArg) {
  var win = typeof window !== 'undefined' ? window : {};
  var shell = shellArg || (win.OOS && win.OOS.shell ? win.OOS.shell : (win.OOS || win.__oosShell));
  if (!shell || typeof shell.newDoc !== 'function') throw new Error('Không tìm thấy Shell để chạy selftest_ppt021');
  var wait = function (ms) { return new Promise(function (r) { setTimeout(r, ms); }); };
  var newPpt = async function () {
    var prev = shell.cur;
    shell.newDoc('ppt');
    for (var i = 0; i < 60 && !(shell.cur && shell.cur !== prev && shell.cur.kind === 'ppt'); i++) await wait(50);
    await wait(120);
    return shell.cur;
  };
  var addShapeObj = function (d, extra) {
    var o = Object.assign({ id: 'sh_' + Math.random().toString(36).slice(2, 8), type: 'shape', shape: 'roundRect', x: 100, y: 120, w: 320, h: 160, fill: '#4472C4', stroke: 'none', text: 'Nội dung mẫu', color: '#FFFFFF', fontSize: 18 }, extra || {});
    d.slide.objects.push(o);
    d.selectedObj = o;
    d.renderSlide();
    return o;
  };

  // ---------------- #10 Animation Painter + #11 Move Earlier/Later + Delay + PPTX round-trip
  await t('v021 PPT P1 #10/#11: Animation Painter + Move Earlier/Later + Delay + PPTX round-trip', async function () {
    var d = await newPpt();
    var o1 = addShapeObj(d, { text: 'Obj 1' });
    var o2 = addShapeObj(d, { x: 500, text: 'Obj 2' });
    AN.setEffect(d.slide, o1, 'entr', 'fadeIn');
    AN.setEffect(d.slide, o1, 'emph', 'pulse');
    P.setAnimStart(d, o1, 'click', 'entr');
    P.setAnimDuration(d, o1, 1.2, 'entr');
    P.setAnimDelay(d, o1, 0.5, 'entr');
    P.setAnimStart(d, o1, 'after', 'emph');
    P.setAnimDuration(d, o1, 0.8, 'emph');
    P.setAnimDelay(d, o1, 0.3, 'emph');

    // Animation Painter copies all animations + timing + delay
    var copied = P.copyAnimFromObj(d, o1);
    if (!copied || copied.entries.length < 2) throw new Error('copyAnimFromObj failed');
    P.applyAnimPainter(d, o2);
    if (o2.anim !== 'fadeIn' || o2.animEmph !== 'pulse' || Math.abs((o2.animDelay || 0) - 0.3) > 0.01 && Math.abs((o2.animDelay || 0) - 0.5) > 0.01) {
      throw new Error('applyAnimPainter did not copy props');
    }

    // Move Earlier/Later
    var seqBefore = AN.sequence(d.slide);
    var moved = P.moveAnimOrder(d, 0, 1);
    var seqAfter = AN.sequence(d.slide);
    if (!moved || seqAfter[0].o.id !== seqBefore[1].o.id || seqAfter[0].cls !== seqBefore[1].cls) {
      throw new Error('moveAnimOrder failed');
    }
    // Restore order before PPTX round-trip check
    P.moveAnimOrder(d, 1, -1);

    // PPTX round-trip of delay
    var bytes = await writePptx(d);
    var JSZip = await JSZipLib();
    var zip = await JSZip.loadAsync(bytes);
    var sXml = await zip.file('ppt/slides/slide1.xml').async('string');
    if (sXml.indexOf('delay="500"') < 0) throw new Error('slide1.xml missing <p:cond delay="500"/>');
    var back = await readPptx(bytes);
    var bs = back.slides[0];
    var bSeq = AN.sequence(bs);
    if (!bSeq.length || Math.abs((bSeq[0].delay || 0) - 0.5) > 0.01) {
      throw new Error('anim delay round-trip mismatch: ' + JSON.stringify(bSeq.map(function (x) { return [x.cls, x.start, x.dur, x.delay]; })));
    }
    var afterItem = bSeq.find(function (x) { return x.start === 'after' && x.cls === 'emph'; });
    if (!afterItem || Math.abs((afterItem.delay || 0) - 0.3) > 0.05) {
      throw new Error('afterEffect delay round-trip mismatch: ' + JSON.stringify(afterItem));
    }
    return 'Painter + Move + Delay(0.5s/0.3s) + PPTX OK';
  });

  // ---------------- #4 Replace Fonts
  await t('v021 PPT P1 #4: Replace Fonts across slides, objects, HTML, theme, master', async function () {
    var d = await newPpt();
    d.theme = Object.assign({}, d.theme, { font: 'Calibri' });
    d.master = { font: 'Calibri' };
    d.slide.objects[0].font = 'Calibri';
    d.slide.objects[0].html = '<span style="font-family: Calibri">Xin chào</span>';
    P.newSlide(d, 'content');
    d.slide.objects[0].font = 'Calibri';
    var res = P.replaceFonts(d, 'Calibri', 'Arial');
    if (res.total < 4 || d.theme.font !== 'Arial' || d.master.font !== 'Arial' || d.slides[0].objects[0].font !== 'Arial' || d.slides[0].objects[0].html.indexOf('Arial') < 0 || d.slides[1].objects[0].font !== 'Arial') {
      throw new Error('replaceFonts incomplete: ' + JSON.stringify(res));
    }
    return 'Replaced ' + res.total + ' occurrences OK';
  });

  // ---------------- #2 Text Columns / Direction / Vertical Align + PPTX round-trip
  await t('v021 PPT P1 #2: Text Columns, Direction, Vertical Align + PPTX round-trip', async function () {
    var d = await newPpt();
    var tb = d.slide.objects[0];
    tb.html = 'Dòng văn bản kiểm thử cột và hướng chữ';
    d.selectedObj = tb;
    P.setTextColumns(d, 2);
    P.setTextDir(d, 'vert270');
    P.setTextValign(d, 'ctr');
    d.renderSlide();
    var bytes = await writePptx(d);
    var JSZip = await JSZipLib();
    var zip = await JSZip.loadAsync(bytes);
    var xml = await zip.file('ppt/slides/slide1.xml').async('string');
    if (xml.indexOf('numCol="2"') < 0 || xml.indexOf('vert="vert270"') < 0 || xml.indexOf('anchor="ctr"') < 0) {
      throw new Error('bodyPr attributes missing in XML');
    }
    var back = await readPptx(bytes);
    var btb = back.slides[0].objects[0];
    if (btb.cols !== 2 || btb.textDir !== 'vert270' || btb.valign !== 'middle') {
      throw new Error('bodyPr round-trip mismatch: ' + JSON.stringify({ cols: btb.cols, textDir: btb.textDir, valign: btb.valign }));
    }
    return 'numCol=2 + vert=vert270 + anchor=ctr OK';
  });

  // ---------------- #3 Shape Quick Styles + Shape Effects + Format Object Pane + PPTX round-trip
  await t('v021 PPT P1 #3: Shape Quick Styles, Shadow/Glow Effects, Format Object Pane + PPTX round-trip', async function () {
    var d = await newPpt();
    var sh = addShapeObj(d, { text: 'Khối kiểu nhanh' });
    P.applyShapeQuickStyle(d, 'accent2');
    if (sh.fill !== '#ED7D31' || sh.stroke !== '#AE5A21') throw new Error('applyShapeQuickStyle failed');
    P.setShapeEffect(d, 'both', { shadowColor: '#112233', shadowBlur: 9, shadowDist: 6, shadowDir: 45, glowColor: '#00AAFF', glowRad: 11 });
    sh.opacity = 0.8;
    var css = P.effectCss(sh, 1);
    if (css.indexOf('drop-shadow') < 0) throw new Error('effectCss missing drop-shadow');
    var pane = P.formatObjectPane(d, true);
    if (!pane || !d.el.querySelector('.pp-fmt-pane')) throw new Error('formatObjectPane failed to open');
    P.formatObjectPane(d); // close

    var bytes = await writePptx(d);
    var JSZip = await JSZipLib();
    var zip = await JSZip.loadAsync(bytes);
    var xml = await zip.file('ppt/slides/slide1.xml').async('string');
    if (xml.indexOf('<a:effectLst>') < 0 || xml.indexOf('<a:outerShdw') < 0 || xml.indexOf('<a:glow') < 0) {
      throw new Error('effectLst missing in XML');
    }
    var back = await readPptx(bytes);
    var bsh = back.slides[0].objects.find(function (o) { return o.type === 'shape'; });
    if (!bsh || bsh.effect !== 'both' || !bsh.effectCfg || bsh.effectCfg.shadowColor !== '#112233' || bsh.effectCfg.glowColor !== '#00AAFF') {
      throw new Error('effect round-trip mismatch: ' + JSON.stringify(bsh && { effect: bsh.effect, effectCfg: bsh.effectCfg }));
    }
    return 'QuickStyle + outerShdw + glow + FormatPane + PPTX OK';
  });

  // ---------------- #19 Guides + Grid Settings
  await t('v021 PPT P1 #19: Guides + Grid overlay + snap spacing', async function () {
    var d = await newPpt();
    d._grid = { show: true, guides: true, snap: true, spacing: 50 };
    P.applyGridOverlay(d);
    if (!d.canvas.querySelector('.pp-grid-overlay') || !d.canvas.querySelector('.pp-guides')) {
      throw new Error('Grid or Guides overlay missing');
    }
    if (P.snapToGridVal(d, 73) !== 50 || P.snapToGridVal(d, 78) !== 100) {
      throw new Error('snapToGridVal incorrect');
    }
    P.toggleGuides(d, false);
    if (d.canvas.querySelector('.pp-guides')) throw new Error('toggleGuides(false) did not remove guides');
    return 'Grid + Guides + Snap(50px) OK';
  });

  // ---------------- #17 Outline View
  await t('v021 PPT P1 #17: Outline View editable sidebar synced with slides', async function () {
    var d = await newPpt();
    var on = P.toggleOutlineView(d, true);
    if (!on || !d.el.querySelector('.pp-outline')) throw new Error('Outline View did not open');
    var tInp = d.el.querySelector('.pp-outline-title');
    if (!tInp) throw new Error('Outline title input missing');
    tInp.value = 'Tiêu đề từ Dàn bài';
    var ev = document.createEvent ? document.createEvent('Event') : new Event('input');
    if (ev.initEvent) ev.initEvent('input', true, true);
    tInp.dispatchEvent(ev);
    var titleObj = d.slides[0].objects.find(function (o) { return o.ph === 'title'; });
    if (!titleObj || titleObj.html.indexOf('Tiêu đề từ Dàn bài') < 0) {
      throw new Error('Outline edit did not sync to slide');
    }
    P.toggleOutlineView(d, false);
    return 'Outline View sync OK';
  });

  // ---------------- #14 Presenter View toggle
  await t('v021 PPT P1 #14: Presenter View toggle & startShow HUD', async function () {
    var d = await newPpt();
    d.slides[0].notes = 'Ghi chú cho diễn giả';
    P.togglePresenterView(d, true);
    if (!d.showOpts || !d.showOpts.presenterView) throw new Error('presenterView not saved');
    P.startShow(d, 0);
    var pres = document.querySelector('.pp-presenter');
    var notesText = pres ? (pres.querySelector('.pp-pres-notes') || {}).textContent : '';
    P.endShow(d);
    if (!pres || String(notesText).indexOf('Ghi chú cho diễn giả') < 0) {
      throw new Error('Presenter View HUD failed to render');
    }
    return 'Presenter View toggle + HUD OK';
  });

  // ---------------- P2 #1 Character Spacing + PPTX round-trip
  await t('v021 PPT P2 #1: Character Spacing (spc) + PPTX round-trip', async function () {
    var d = await newPpt();
    var tb = d.slide.objects[0];
    tb.html = 'Giãn cách ký tự';
    d.selectedObj = tb;
    P.setCharSpacing(d, 300);
    var bytes = await writePptx(d);
    var JSZip = await JSZipLib();
    var zip = await JSZip.loadAsync(bytes);
    var xml = await zip.file('ppt/slides/slide1.xml').async('string');
    if (xml.indexOf('spc="300"') < 0) throw new Error('spc="300" missing in XML');
    var back = await readPptx(bytes);
    if (back.slides[0].objects[0].charSpacing !== 300) {
      throw new Error('charSpacing round-trip failed: ' + back.slides[0].objects[0].charSpacing);
    }
    return 'spc=300 round-trip OK';
  });

  // ---------------- P2 #5 Photo Album
  await t('v021 PPT P2 #5: Photo Album (title slide + captions + 2/4 pics per slide)', async function () {
    var d = await newPpt();
    var px = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
    var imgs = [
      { name: 'A', caption: 'Ảnh A', src: px },
      { name: 'B', caption: 'Ảnh B', src: px },
      { name: 'C', caption: 'Ảnh C', src: px }
    ];
    var added = P.createPhotoAlbum(d, imgs, { perSlide: 2, titleSlide: true, captions: true, title: 'Album Test' });
    // 1 title slide + 2 content slides (2 imgs + 1 img)
    if (added.length !== 3) throw new Error('Expected 3 album slides, got ' + added.length);
    var firstContent = added[1];
    if (firstContent.objects.filter(function (o) { return o.type === 'image'; }).length !== 2) throw new Error('Slide 1 should have 2 images');
    if (firstContent.objects.filter(function (o) { return o.type === 'text'; }).length !== 2) throw new Error('Slide 1 should have 2 captions');
    return 'Album 3 imgs @ 2/slide + title + captions OK';
  });

  // ---------------- P2 #6 Slide Zoom / Summary Zoom + PPTX round-trip
  await t('v021 PPT P2 #6: Slide Zoom & Summary Zoom + PPTX round-trip', async function () {
    var d = await newPpt();
    d.slides[0].objects[0].html = 'Trang 1';
    P.newSlide(d, 'content');
    d.slides[1].objects[0].html = 'Trang 2';
    d.goto(0);
    P.insertSlideZoom(d, 1, { label: 'Đi tới 2' });
    var sum = P.insertSummaryZoom(d, [0, 1], { title: 'Mục lục', atStart: true });
    if (!sum || d.slides[0] !== sum) throw new Error('Summary Zoom slide not inserted at start');
    var bytes = await writePptx(d);
    var JSZip = await JSZipLib();
    var zip = await JSZip.loadAsync(bytes);
    var xml1 = await zip.file('ppt/slides/slide1.xml').async('string');
    if (xml1.indexOf('ppaction://hlinksldjump') < 0 || xml1.indexOf('yomi:zoom:') < 0) {
      throw new Error('Zoom metadata missing in slide1.xml');
    }
    var back = await readPptx(bytes);
    var zObjs = back.slides[0].objects.filter(function (o) { return o.zoomTarget != null; });
    if (zObjs.length !== 2 || zObjs[0].zoomTarget !== 1 || zObjs[1].zoomTarget !== 2) {
      throw new Error('Summary Zoom round-trip mismatch: ' + JSON.stringify(zObjs.map(function (o) { return o.zoomTarget; })));
    }
    return 'Slide Zoom + Summary Zoom (targets 1,2) + PPTX OK';
  });

  // ---------------- P2 #13 Slide Show Options (<p:showPr>) + PPTX round-trip
  await t('v021 PPT P2 #13: Slide Show Options (<p:showPr>) round-trip', async function () {
    var d = await newPpt();
    P.setShowOpts(d, {
      loop: true,
      noanim: true,
      playNarrations: false,
      useTimings: false,
      showMediaControls: false,
      keepSlidesUpdated: true,
      presenterView: true,
      pen: '#00AA55'
    });
    var bytes = await writePptx(d);
    var JSZip = await JSZipLib();
    var zip = await JSZip.loadAsync(bytes);
    var presXml = await zip.file('ppt/presProps.xml').async('string');
    if (presXml.indexOf('<p:showPr') < 0 || presXml.indexOf('loop="1"') < 0 || presXml.indexOf('showNarration="0"') < 0 || presXml.indexOf('useTimings="0"') < 0) {
      throw new Error('presentation.xml missing <p:showPr> attrs');
    }
    var back = await readPptx(bytes);
    var so = back.showOpts;
    if (!so || !so.loop || !so.noanim || so.playNarrations !== false || so.useTimings !== false || so.showMediaControls !== false || !so.keepSlidesUpdated || !so.presenterView || String(so.pen).toUpperCase() !== '#00AA55') {
      throw new Error('showOpts round-trip mismatch: ' + JSON.stringify(so));
    }
    return '<p:showPr> all 8 opts round-trip OK';
  });

  // ---------------- P2 #16 Compare Presentations + Accept slide
  await t('v021 PPT P2 #16: Compare Presentations + Accept slide change', async function () {
    var d1 = await newPpt();
    d1.slides[0].objects[0].html = 'Bản gốc Slide 1';
    var d2 = await newPpt();
    d2.slides[0].objects[0].html = 'Bản mới Slide 1';
    P.newSlide(d2, 'content');
    d2.slides[1].objects[0].html = 'Slide 2 mới thêm';
    var otherBytes = await writePptx(d2);
    var cmp = await P.comparePresentations(d1, otherBytes);
    if (cmp.stats.modified !== 1 || cmp.stats.added !== 1) {
      throw new Error('Compare stats mismatch: ' + JSON.stringify(cmp.stats));
    }
    P.acceptComparedSlide(d1, cmp.diffs[0]);
    P.acceptComparedSlide(d1, cmp.diffs[1]);
    if (d1.slides.length !== 2 || d1.slides[0].objects[0].html.indexOf('Bản mới Slide 1') < 0) {
      throw new Error('acceptComparedSlide failed');
    }
    return 'Compare (+1 added, ~1 modified) + Accept OK';
  });

  // ---------------- Ribbon check
  await t('v021 PPT Ribbon: All new P1/P2 commands wired cleanly', async function () {
    var d = await newPpt();
    addShapeObj(d);
    var def = pptRibbon(d);
    var labels = [];
    var walk = function (arr) {
      if (!Array.isArray(arr)) return;
      arr.forEach(function (it) {
        if (!it) return;
        if (it.label) labels.push(it.label);
        if (it.title) labels.push(it.title);
        if (Array.isArray(it.items)) walk(it.items);
      });
    };
    def.tabs.forEach(function (tb) {
      (tb.groups || []).forEach(function (g) { walk(g.items); });
    });
    var required = ['Giãn cách ký tự', 'Cột văn bản', 'Hướng chữ', 'Căn dọc', 'Thay phông chữ', 'Album ảnh', 'Thu phóng slide', 'Sao chép hoạt ảnh', 'Độ trễ', 'Sớm hơn', 'Muộn hơn', 'Chế độ Diễn giả', 'So sánh bài trình bày', 'Dàn bài', 'Đường hướng dẫn', 'Cài đặt lưới', 'Định dạng đối tượng'];
    var missing = required.filter(function (r) { return labels.indexOf(r) < 0; });
    if (missing.length) throw new Error('Missing ribbon controls: ' + missing.join(', '));
    return required.length + '/' + required.length + ' controls OK';
  });
}
