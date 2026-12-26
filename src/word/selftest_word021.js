// Word v0.2.1 self-tests (A2): P1 (#29) + P2 (#9, #10, #13, #14, #15, #5, #1, #8, #21, #28) + DOCX round-trip
import * as W from './cmds.js';
import { readDocx, writeDocx } from './docx.js';
import { ribbonDef as wordRibbon } from './ribbon.js';
import { JSZipLib, utf8Encode } from '../core/util.js';
import { settings } from '../core/store.js';

export async function run(t, shellArg) {
  var win = typeof window !== 'undefined' ? window : {};
  var shell = shellArg || (win.OOS && win.OOS.shell ? win.OOS.shell : (win.OOS || win.__oosShell));
  if (!shell || typeof shell.newDoc !== 'function') throw new Error('Không tìm thấy Shell để chạy selftest_word021');
  var wait = function (ms) { return new Promise(function (r) { setTimeout(r, ms); }); };
  var newWord = async function () {
    var prev = shell.cur;
    shell.newDoc('word');
    for (var i = 0; i < 60 && !(shell.cur && shell.cur !== prev && shell.cur.kind === 'word'); i++) await wait(50);
    await wait(20);
    return shell.cur;
  };
  var placeCaretIn = function (el, collapseToEnd) {
    var r = document.createRange();
    r.selectNodeContents(el);
    r.collapse(!collapseToEnd);
    var s = window.getSelection();
    s.removeAllRanges();
    s.addRange(r);
  };
  var selectNodeText = function (el) {
    var r = document.createRange();
    r.selectNodeContents(el);
    var s = window.getSelection();
    s.removeAllRanges();
    s.addRange(r);
  };

  // ---------------- #29 (P1): Gridlines, Split Window, View Side by Side, Sync Scroll
  await t('v021 Word P1 #29: Gridlines + Split Window + Side by Side + Sync Scroll', async function () {
    var w1 = await newWord();
    w1.body.innerHTML = '<p>Tài liệu 1 nội dung dài</p>';
    var w2 = await newWord();
    w2.body.innerHTML = '<p>Tài liệu 2 đối chiếu</p>';

    W.toggleGridlines(w1, true);
    if (!w1.showGridlines || !w1.body.classList.contains('wd-gridlines')) throw new Error('Gridlines không bật');
    W.toggleGridlines(w1, false);
    if (w1.showGridlines || w1.body.classList.contains('wd-gridlines')) throw new Error('Gridlines không tắt');

    W.toggleSplitView(w1, true);
    if (!w1._splitView || !w1.el.querySelector('.wd-split-pane')) throw new Error('Split view không tạo pane thứ 2');
    W.toggleSyncScroll(w1, true);
    if (!w1._syncScroll) throw new Error('Sync scroll không bật');
    W.toggleSplitView(w1, false);
    if (w1._splitView || w1.el.querySelector('.wd-split-pane')) throw new Error('Split view không đóng');

    W.viewSideBySide(w1, w2);
    if (!w1._sideBySide || !w1.el.querySelector('.wd-sbs-wrap')) throw new Error('View Side by Side không mở');
    if (w1._sbsPaneEl && w1._sbsPaneEl.textContent.indexOf('Tài liệu 2') < 0) throw new Error('Nội dung pane song song sai');
    W.toggleSyncScroll(w1, false);
    if (w1._syncScroll !== false) throw new Error('Sync scroll không tắt');
    W.viewSideBySide(w1);
    if (w1._sideBySide || w1.el.querySelector('.wd-sbs-wrap')) throw new Error('View Side by Side không đóng');
    return 'Gridlines + Split + SideBySide + SyncScroll OK';
  });

  // ---------------- #9: Line Numbers (<w:lnNumType>) & #10: Auto Hyphenation (<w:autoHyphenation/>)
  await t('v021 Word P2 #9/#10: Đánh số dòng (w:lnNumType) + Gạch nối từ (w:autoHyphenation) + khứ hồi DOCX', async function () {
    var w = await newWord();
    w.body.innerHTML = '<p>Đoạn văn bản kiểm thử đánh số dòng và gạch nối từ.</p>';
    W.setLineNumbers(w, 'restartPage');
    W.toggleHyphenation(w, 'auto');
    if (!w.body.classList.contains('wd-ln-nums') || w.lineNumbers !== 'restartPage') throw new Error('setLineNumbers lỗi');
    if (!w.body.classList.contains('wd-hyphen-auto') || w.hyphenation !== 'auto') throw new Error('toggleHyphenation auto lỗi');

    var bytes = await writeDocx(w);
    var JSZip = await JSZipLib();
    var zip = await JSZip.loadAsync(bytes);
    var docXml = await zip.file('word/document.xml').async('string');
    var setXml = await zip.file('word/settings.xml').async('string');
    if (docXml.indexOf('<w:lnNumType') < 0 || docXml.indexOf('w:restart="newPage"') < 0) throw new Error('thiếu w:lnNumType newPage trong document.xml');
    if (setXml.indexOf('<w:autoHyphenation/>') < 0) throw new Error('thiếu w:autoHyphenation trong settings.xml');

    var back = await readDocx(bytes);
    if (!back.sectPr || back.sectPr.lineNumbers !== 'restartPage') throw new Error('khứ hồi lineNumbers sai: ' + JSON.stringify(back.sectPr));
    if (back.hyphenation !== 'auto') throw new Error('khứ hồi hyphenation auto sai: ' + back.hyphenation);

    // Check manual hyphenation round-trip too
    W.toggleHyphenation(w, 'manual');
    W.setLineNumbers(w, 'restartSection');
    var bytes2 = await writeDocx(w);
    var back2 = await readDocx(bytes2);
    if (back2.hyphenation !== 'manual' || !back2.sectPr || back2.sectPr.lineNumbers !== 'restartSection') {
      throw new Error('khứ hồi manual/restartSection sai');
    }
    return 'lnNumType(restartPage/restartSection) + autoHyphenation(auto/manual) OK';
  });

  // ---------------- #13: Add Text to TOC (w:outlineLvl) & #14: Footnote/Endnote nav + dialog
  await t('v021 Word P2 #13/#14: Add Text to TOC (w:outlineLvl) + Footnote/Endnote nav/dialog + khứ hồi DOCX', async function () {
    var w = await newWord();
    w.body.innerHTML = '<p id="ptoc">Mục tùy chỉnh cấp 2</p><p>Nội dung <sup class="wd-fnref" data-note-id="1">[1]</sup> và <sup class="wd-enref" data-note-id="1">[i]</sup></p><div class="wd-footnote" data-note-id="1">Nội dung chú thích chân 1</div><div class="wd-endnote" data-note-id="1">Nội dung chú thích cuối 1</div>';
    placeCaretIn(w.body.querySelector('#ptoc'));
    W.addTextToToc(w, 2);
    if (w.body.querySelector('#ptoc').getAttribute('data-toc-level') !== '2') throw new Error('data-toc-level không đặt được');

    W.setNoteOptions(w, { kind: 'footnote', numFmt: 'upperRoman', start: 3, restart: 'eachSect' });
    W.setNoteOptions(w, { kind: 'endnote', numFmt: 'lowerLetter', start: 2, restart: 'continuous' });
    if (w.body.querySelector('.wd-fnref').textContent !== '[III]') throw new Error('định dạng số footnote sai: ' + w.body.querySelector('.wd-fnref').textContent);
    if (w.body.querySelector('.wd-enref').textContent !== '[b]') throw new Error('định dạng số endnote sai: ' + w.body.querySelector('.wd-enref').textContent);

    var n1 = W.navNote(w, 1);
    var n2 = W.navNote(w, 1);
    var n3 = W.navNote(w, -1);
    if (!n1 || n1.kind !== 'footnote' || !n2 || n2.kind !== 'endnote' || !n3 || n3.kind !== 'footnote') {
      throw new Error('navNote sai');
    }
    var cnt = W.showNotes(w);
    if (cnt !== 2 || !w.el.querySelector('.wd-pane.notes')) throw new Error('showNotes không mở đủ 2 ghi chú');
    W.showNotes(w); // close

    // Test TOC insertion includes data-toc-level
    W.insertTOC(w);
    var toc = w.body.querySelector('.wd-toc');
    if (!toc || toc.textContent.indexOf('Mục tùy chỉnh cấp 2') < 0) throw new Error('insertTOC không lấy mục data-toc-level');

    var bytes = await writeDocx(w);
    var JSZip = await JSZipLib();
    var zip = await JSZip.loadAsync(bytes);
    var docXml = await zip.file('word/document.xml').async('string');
    if (docXml.indexOf('<w:outlineLvl w:val="1"/>') < 0) throw new Error('thiếu w:outlineLvl val=1');
    if (docXml.indexOf('<w:footnotePr>') < 0 || docXml.indexOf('<w:numFmt w:val="upperRoman"/>') < 0) throw new Error('thiếu w:footnotePr');
    if (!zip.file('word/footnotes.xml') || !zip.file('word/endnotes.xml')) throw new Error('thiếu footnotes.xml/endnotes.xml');

    var back = await readDocx(bytes);
    if (back.html.indexOf('data-toc-level="2"') < 0) throw new Error('khứ hồi data-toc-level thất bại');
    if (!back.sectPr || !back.sectPr.noteOptions || back.sectPr.noteOptions.footnote.numFmt !== 'upperRoman' || back.sectPr.noteOptions.footnote.start !== 3 || back.sectPr.noteOptions.footnote.restart !== 'eachSect') {
      throw new Error('khứ hồi noteOptions sai: ' + JSON.stringify(back.sectPr && back.sectPr.noteOptions));
    }
    if (back.html.indexOf('wd-fnref') < 0 || back.html.indexOf('wd-footnote') < 0 || back.html.indexOf('Nội dung chú thích chân 1') < 0) {
      throw new Error('khứ hồi nội dung footnote thất bại');
    }
    return 'outlineLvl + navNote + showNotes + footnotePr/endnotePr + XML round-trip OK';
  });

  // ---------------- #15: Citations & Bibliography (APA/IEEE/MLA/Chicago) + DOCX round-trip
  await t('v021 Word P2 #15: Nguồn & Trích dẫn (APA/IEEE/MLA/Chicago) + khứ hồi DOCX', async function () {
    var w = await newWord();
    w.body.innerHTML = '<p id="pc">Theo nghiên cứu </p>';
    var s1 = W.upsertSource(w, { id: 'src1', author: 'Nguyen, V. A.', title: 'Yomi Office', year: '2026', publisher: 'Open Press' });
    var s2 = W.upsertSource(w, { id: 'src2', author: 'Tran, B.', title: 'Open XML Guide', year: '2025', publisher: 'Tech Pub' });
    placeCaretIn(w.body.querySelector('#pc'), true);
    W.insertCitation(w, s1.id);
    W.insertBibliography(w);

    W.setCitationStyle(w, 'APA');
    if (w.body.querySelector('.wd-citation').textContent !== '(Nguyen, 2026)') throw new Error('APA sai: ' + w.body.querySelector('.wd-citation').textContent);
    W.setCitationStyle(w, 'IEEE');
    if (w.body.querySelector('.wd-citation').textContent !== '[1]') throw new Error('IEEE sai');
    W.setCitationStyle(w, 'MLA');
    if (w.body.querySelector('.wd-citation').textContent !== '(Nguyen)') throw new Error('MLA sai');
    W.setCitationStyle(w, 'Chicago');
    if (w.body.querySelector('.wd-citation').textContent !== '(Nguyen 2026)') throw new Error('Chicago sai');

    var bytes = await writeDocx(w);
    var JSZip = await JSZipLib();
    var zip = await JSZip.loadAsync(bytes);
    if (!zip.file('customXml/yomiSources.xml')) throw new Error('thiếu customXml/yomiSources.xml');

    var back = await readDocx(bytes);
    if (back.citationStyle !== 'Chicago' || !back.sources || back.sources.length !== 2) {
      throw new Error('khứ hồi sources/style sai: ' + JSON.stringify({ st: back.citationStyle, n: back.sources && back.sources.length }));
    }
    if (back.html.indexOf('wd-citation') < 0 || back.html.indexOf('wd-bib') < 0) {
      throw new Error('khứ hồi wd-citation/wd-bib thất bại');
    }
    W.deleteSource(w, s2.id);
    if (w.sources.length !== 1) throw new Error('deleteSource lỗi');
    return 'APA/IEEE/MLA/Chicago + upsert/delete + yomiSources.xml round-trip OK';
  });

  // ---------------- #5 Insert Text from File + #1 Text Effects + #8 Set as Default
  await t('v021 Word P2 #5/#1/#8: Chèn tệp (Range.insertNode) + Hiệu ứng chữ + Đặt làm mặc định + DOCX', async function () {
    var w = await newWord();
    w.body.innerHTML = '<p id="pfx">Tiêu đề nổi bật</p><p id="pf"></p>';
    selectNodeText(w.body.querySelector('#pfx'));
    W.applyTextEffect(w, 'glow');
    var fxEl = w.body.querySelector('[data-text-effect="glow"]');
    if (!fxEl || !fxEl.classList.contains('wd-fx-glow')) throw new Error('applyTextEffect glow lỗi');

    placeCaretIn(w.body.querySelector('#pf'));
    var okTxt = await W.insertTextFromFile(w, { name: 'mau.txt', bytes: utf8Encode('Dòng từ tệp TXT') });
    if (!okTxt || w.body.textContent.indexOf('Dòng từ tệp TXT') < 0) throw new Error('insertTextFromFile txt lỗi');
    var okRtf = await W.insertTextFromFile(w, { name: 'mau.rtf', bytes: utf8Encode('{\\rtf1\\ansi Hello RTF}') });
    if (!okRtf || w.body.textContent.indexOf('Hello RTF') < 0) throw new Error('insertTextFromFile rtf lỗi');

    // Insert text from a generated DOCX file
    var wSrc = await newWord();
    wSrc.body.innerHTML = '<p>Nội dung chèn từ DOCX</p>';
    var srcBytes = await writeDocx(wSrc);
    var okDocx = await W.insertTextFromFile(w, { name: 'mau.docx', bytes: srcBytes });
    if (!okDocx || w.body.textContent.indexOf('Nội dung chèn từ DOCX') < 0) throw new Error('insertTextFromFile docx lỗi');

    W.setAsDefaultStyle(w, { font: 'Georgia', size: 13, lineHeight: 1.5, spaceAfter: 10, color: '#1F3864' });
    if (settings().wordFont !== 'Georgia' || settings().wordSize !== 13) throw new Error('setAsDefaultStyle không lưu settings/localStorage');

    var bytes = await writeDocx(w);
    var JSZip = await JSZipLib();
    var zip = await JSZip.loadAsync(bytes);
    var docXml = await zip.file('word/document.xml').async('string');
    var styXml = await zip.file('word/styles.xml').async('string');
    if (docXml.indexOf('<w14:glow') < 0) throw new Error('thiếu w14:glow trong document.xml');
    if (styXml.indexOf('Georgia') < 0 || styXml.indexOf('w:val="26"') < 0) throw new Error('thiếu docDefaults Georgia 13pt trong styles.xml');

    var back = await readDocx(bytes);
    if (back.html.indexOf('wd-fx-glow') < 0) throw new Error('khứ hồi text effect thất bại');
    if (!back.defaults || back.defaults.font !== 'Georgia' || back.defaults.size !== 13 || back.defaults.spaceAfter !== 10) {
      throw new Error('khứ hồi docDefaults sai: ' + JSON.stringify(back.defaults));
    }
    return 'insertTextFromFile(txt/rtf/docx) + w14:glow + docDefaults OK';
  });

  // ---------------- #21 Mailings (AddressBlock, MergeRule If/Then/Else, MatchFields, UpdateLabels)
  await t('v021 Word P2 #21: AddressBlock + If/Then/Else Rule + MatchFields + UpdateLabels + khứ hồi DOCX', async function () {
    var w = await newWord();
    w.body.innerHTML = '<p id="pm"></p><p id="pr"></p>';
    w._mergeFields = ['HoTen', 'CongTy', 'DiaChi', 'Tinh', 'Hang'];
    w._mergeData = [
      { HoTen: 'An', CongTy: 'ABC', DiaChi: '123 Lê Lợi', Tinh: 'HCM', Hang: 'VIP', _selected: true },
      { HoTen: 'Bình', CongTy: 'XYZ', DiaChi: '45 Nguyễn Huệ', Tinh: 'HN', Hang: 'STD', _selected: true }
    ];
    W.setFieldMap(w, { name: 'HoTen', company: 'CongTy', address: 'DiaChi', city: 'Tinh' });
    placeCaretIn(w.body.querySelector('#pm'));
    W.insertAddressBlock(w);
    placeCaretIn(w.body.querySelector('#pr'));
    W.insertMergeRule(w, { field: 'Hang', op: 'eq', value: 'VIP', thenText: 'Ưu đãi 20%', elseText: 'Ưu đãi 5%' });

    if (!w.body.querySelector('.wd-addrblock') || !w.body.querySelector('.wd-mergerule')) throw new Error('thiếu wd-addrblock hoặc wd-mergerule');

    // DOCX round-trip before finishing merge
    var bytes = await writeDocx(w);
    var back = await readDocx(bytes);
    if (back.html.indexOf('wd-addrblock') < 0 || back.html.indexOf('wd-mergerule') < 0) {
      throw new Error('khứ hồi wd-addrblock/wd-mergerule thất bại');
    }
    if (!back.fieldMap || back.fieldMap.name !== 'HoTen') {
      throw new Error('khứ hồi fieldMap thất bại: ' + JSON.stringify(back.fieldMap));
    }

    // Preview & nav rule evaluation
    W.toggleMergePreview(w, true);
    if (w.body.textContent.indexOf('Ưu đãi 20%') < 0) throw new Error('preview rule bản ghi VIP sai');
    W.mergeRecordNav(w, 'next');
    if (w.body.textContent.indexOf('Ưu đãi 5%') < 0) throw new Error('preview rule bản ghi STD sai');
    W.mergeFinishFiltered(w);
    if (w.body.textContent.indexOf('Ưu đãi 20%') < 0 || w.body.textContent.indexOf('Ưu đãi 5%') < 0 || w.body.textContent.indexOf('ABC') < 0) {
      throw new Error('mergeFinishFiltered không đánh giá đủ rule/addrblock');
    }

    // updateLabels
    var wL = await newWord();
    wL.body.innerHTML = '<table class="wd-labels"><tbody><tr><td><b>NHÃN MẪU</b></td><td></td></tr><tr><td></td><td></td></tr></tbody></table>';
    var nUpd = W.updateLabels(wL);
    if (nUpd !== 3 || wL.body.querySelectorAll('td')[3].textContent.indexOf('NHÃN MẪU') < 0) throw new Error('updateLabels sai');
    return 'AddressBlock + If/Then/Else + MatchFields + UpdateLabels + DOCX OK';
  });

  // ---------------- #28 Views (print/outline/draft/focus) + Ribbon wiring check
  await t('v021 Word P2 #28: View modes (print/outline/draft/focus) & kiểm tra wiring Ribbon', async function () {
    var w = await newWord();
    var modes = ['outline', 'draft', 'focus', 'print'];
    for (var i = 0; i < modes.length; i++) {
      var m = modes[i];
      W.setWordViewMode(w, m);
      if (w.viewMode !== m) throw new Error('viewMode sai: ' + w.viewMode);
      if (m !== 'print' && !w.el.classList.contains('view-' + m)) throw new Error('thiếu class view-' + m);
    }
    var st = document.getElementById('wd-v021-style');
    if (!st || st.textContent.indexOf('.view-outline') < 0 || st.textContent.indexOf('.view-draft') < 0 || st.textContent.indexOf('.view-focus') < 0) {
      throw new Error('thiếu CSS view modes trong ensureWord2Styles');
    }
    var rdef = wordRibbon(w);
    if (!rdef || !rdef.tabs || rdef.tabs.length < 10) throw new Error('ribbonDef lỗi');
    return 'print/outline/draft/focus + CSS + ribbon wiring OK';
  });
}
