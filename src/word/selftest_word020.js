// Word v0.2.0 self-tests (A7): P0 (#11, #23, #30, #31) + P1 (#2, #4, #6, #12, Captions/LOF, Track Changes, Compare, Mail Merge) + DOCX round-trip
import * as W from './cmds.js';
import { readDocx, writeDocx } from './docx.js';
import { ribbonDef as wordRibbon } from './ribbon.js';
import { JSZipLib } from '../core/util.js';

export async function run(t, shellArg) {
  const win = typeof window !== 'undefined' ? window : {};
  const shell = shellArg || (win.OOS && win.OOS.shell ? win.OOS.shell : (win.OOS || win.__oosShell));
  if (!shell || typeof shell.newDoc !== 'function') throw new Error('Không tìm thấy Shell để chạy selftest_word020');
  const wait = ms => new Promise(r => setTimeout(r, ms));
  const newWord = async () => {
    const prev = shell.cur;
    shell.newDoc('word');
    for (let i = 0; i < 60 && !(shell.cur && shell.cur !== prev && shell.cur.kind === 'word'); i++) await wait(50);
    await wait(120);
    return shell.cur;
  };
  const placeCaretIn = el => {
    const r = document.createRange();
    r.selectNodeContents(el); r.collapse(true);
    const s = window.getSelection(); s.removeAllRanges(); s.addRange(r);
  };

  // ---------------- P0 #11: Thụt lề Trái/Phải (cm) & Giãn cách Trước/Sau (pt) + khứ hồi DOCX
  await t('v020 Word P0 #11: Thụt lề trái/phải (cm) & giãn cách trước/sau (pt) + khứ hồi DOCX', async () => {
    const w = await newWord();
    w.body.innerHTML = '<p id="p11">Đoạn kiểm thử thụt lề và khoảng cách</p>';
    const p = w.body.querySelector('#p11');
    placeCaretIn(p);
    W.setIndentCm(w, 'left', 2.0);
    W.setIndentCm(w, 'right', 1.5);
    W.setSpacingPt(w, 'before', 12);
    W.setSpacingPt(w, 'after', 18);
    const li = W.getIndentCm(w, 'left'), ri = W.getIndentCm(w, 'right');
    const sb = W.getSpacingPt(w, 'before'), sa = W.getSpacingPt(w, 'after');
    if (Math.abs(li - 2.0) > 0.05 || Math.abs(ri - 1.5) > 0.05 || sb !== 12 || sa !== 18) {
      throw new Error('giá trị đặt sai: ' + JSON.stringify({ li, ri, sb, sa }));
    }
    const bytes = await writeDocx(w);
    const r = await readDocx(bytes);
    const w2 = await newWord();
    w2.body.innerHTML = r.html;
    const p2 = w2.body.querySelector('p');
    placeCaretIn(p2);
    const li2 = W.getIndentCm(w2, 'left'), ri2 = W.getIndentCm(w2, 'right');
    const sb2 = W.getSpacingPt(w2, 'before'), sa2 = W.getSpacingPt(w2, 'after');
    if (Math.abs(li2 - 2.0) > 0.1 || Math.abs(ri2 - 1.5) > 0.1 || Math.abs(sb2 - 12) > 0.5 || Math.abs(sa2 - 18) > 0.5) {
      throw new Error('khứ hồi DOCX sai: ' + JSON.stringify({ li2, ri2, sb2, sa2 }));
    }
    return 'L=' + li2 + 'cm R=' + ri2 + 'cm Before=' + sb2 + 'pt After=' + sa2 + 'pt';
  });

  // ---------------- P0 #23: Bình luận Trước / Tiếp
  await t('v020 Word P0 #23: Bình luận Trước / Tiếp + khứ hồi DOCX', async () => {
    const w = await newWord();
    w.body.innerHTML = '<p>Đoạn <span class="wd-comment" data-cid="c1">một</span> và <span class="wd-comment" data-cid="c2">hai</span></p>';
    w.comments = [
      { id: 'c1', author: 'A', time: '2026-12-07', text: 'Ghi chú 1', anchor: 'một' },
      { id: 'c2', author: 'B', time: '2026-12-07', text: 'Ghi chú 2', anchor: 'hai' }
    ];
    const r1 = W.navComment(w, 1);
    const r2 = W.navComment(w, 1);
    const r3 = W.navComment(w, -1);
    if (!r1 || r1.cid !== 'c1' || !r2 || r2.cid !== 'c2' || !r3 || r3.cid !== 'c1') {
      throw new Error('điều hướng bình luận sai: ' + JSON.stringify([r1 && r1.cid, r2 && r2.cid, r3 && r3.cid]));
    }
    const bytes = await writeDocx(w);
    const back = await readDocx(bytes);
    if (!back.comments || back.comments.length !== 2 || back.html.indexOf('wd-comment') < 0) {
      throw new Error('khứ hồi comment DOCX thất bại');
    }
    return '2 bình luận · Trước/Tiếp & DOCX OK';
  });

  // ---------------- P0 #30: Đầu trang & Chân trang + khứ hồi DOCX
  await t('v020 Word P0 #30: Đầu/Chân trang (titlePg, evenAndOddHeaders, LinkToPrev, header/footer dist) + DOCX', async () => {
    const w = await newWord();
    w.body.innerHTML = '<p>Trang 1 phần 1</p><div class="wd-sectionbreak" contenteditable="false"></div><p>Phần 2</p>';
    W.setHfOption(w, 'differentFirst', true);
    W.setHfOption(w, 'differentOddEven', true);
    W.setHfOption(w, 'headerDist', 1.8);
    W.setHfOption(w, 'footerDist', 1.4);
    W.setHfText(w, 'header', 'default', 'Đầu trang lẻ {PAGE}', 0);
    W.setHfText(w, 'header', 'first', 'Đầu trang bìa', 0);
    W.setHfText(w, 'header', 'even', 'Đầu trang chẵn', 0);
    W.setHfText(w, 'footer', 'default', 'Chân trang mặc định', 0);
    W.setHfOption(w, 'linkToPrev', true, 1);

    W.enterHfEdit(w, 'header', 0, 'default');
    const hasCtxTab = wordRibbon(w).tabs.some(tb => tb.id === 'hfdesign' && tb.contextual);
    W.exitHfEdit(w);
    if (!hasCtxTab) throw new Error('thiếu tab ngữ cảnh Đầu & Chân trang');

    const bytes = await writeDocx(w);
    const JSZip = await JSZipLib();
    const zip = await JSZip.loadAsync(bytes);
    const docXml = await zip.file('word/document.xml').async('string');
    const setXml = await zip.file('word/settings.xml').async('string');
    if (docXml.indexOf('<w:titlePg/>') < 0 || docXml.indexOf('w:type="first"') < 0 || docXml.indexOf('w:type="even"') < 0 || setXml.indexOf('<w:evenAndOddHeaders/>') < 0) {
      throw new Error('thiếu thẻ OOXML đầu/chân trang');
    }
    const back = await readDocx(bytes);
    const s0 = back.hf && back.hf.sections && back.hf.sections[0];
    if (!back.hf || !back.hf.differentFirst || !back.hf.differentOddEven || !s0 || s0.header.first !== 'Đầu trang bìa' || s0.header.even !== 'Đầu trang chẵn' || Math.abs(back.hf.headerDist - 1.8) > 0.05 || !back.hf.sections[1] || !back.hf.sections[1].linkToPrev) {
      throw new Error('khứ hồi hf sai: ' + JSON.stringify(back.hf));
    }
    return 'titlePg + evenAndOdd + first/even/default + linkToPrev + dist OK';
  });

  // ---------------- P0 #31: Thẻ ngữ cảnh Bảng + khứ hồi DOCX (gridSpan, vMerge, tblHeader)
  await t('v020 Word P0 #31: Bảng (Gộp/Tách/Chia/AutoFit/Lặp tiêu đề/Căn 9/Hướng chữ/Công thức/Kiểu) + DOCX', async () => {
    const w = await newWord();
    w.body.innerHTML = '<table class="wd-table"><tbody><tr><td>H1</td><td>H2</td><td>H3</td></tr><tr><td>10</td><td>20</td><td></td></tr><tr><td>30</td><td>40</td><td></td></tr></tbody></table>';
    const tbl = w.body.querySelector('table');
    placeCaretIn(tbl.rows[0].cells[0]);
    const tabs = wordRibbon(w).tabs;
    if (!tabs.some(tb => tb.id === 'tbl-design' && tb.contextual) || !tabs.some(tb => tb.id === 'tbl-layout' && tb.contextual)) {
      throw new Error('thiếu tab ngữ cảnh Bảng');
    }
    W.tableRepeatHeader(w);
    W.applyTableStyle(w, 'GridTable4Accent1');
    W.tableAutoFit(w, 'window');
    W.tableAlign9(w, 'center', 'middle');
    W.tableTextDir(w, 'tbRl');
    // Formula in row 1 last cell (=SUM(LEFT) -> 10+20 = 30)
    const fCell = tbl.rows[1].cells[tbl.rows[1].cells.length - 1];
    const fVal = W.applyTableFormula(w, fCell, '=SUM(LEFT)', '');
    if (fVal !== 30) throw new Error('công thức bảng sai: ' + fVal);
    // Merge cells horizontally in row 2 (col 0..1) -> gridSpan=2
    W.tableMergeCells(w, [tbl.rows[2].cells[0], tbl.rows[2].cells[1]]);
    if (tbl.rows[2].cells[0].colSpan !== 2) throw new Error('gridSpan sai');

    // Vertical merge in a second table to test vMerge + splitCells + splitTable cleanly
    w.body.insertAdjacentHTML('beforeend', '<table id="t2" class="wd-table"><tbody><tr><th>A</th><th>B</th></tr><tr><td>X</td><td>Y</td></tr><tr><td>Z</td><td>W</td></tr></tbody></table>');
    const t2 = w.body.querySelector('#t2');
    W.tableMergeCells(w, [t2.rows[1].cells[0], t2.rows[2].cells[0]]);
    if (t2.rows[1].cells[0].rowSpan !== 2) throw new Error('vMerge rowspan sai: ' + t2.rows[1].cells[0].rowSpan);

    const bytes = await writeDocx(w);
    const JSZip = await JSZipLib();
    const zip = await JSZip.loadAsync(bytes);
    const xml = await zip.file('word/document.xml').async('string');
    if (xml.indexOf('<w:tblHeader/>') < 0 || xml.indexOf('<w:gridSpan w:val="2"/>') < 0 || xml.indexOf('<w:vMerge w:val="restart"/>') < 0) {
      throw new Error('thiếu tblHeader/gridSpan/vMerge trong DOCX XML');
    }
    const back = await readDocx(bytes);
    const d = document.createElement('div'); d.innerHTML = back.html;
    const bt1 = d.querySelectorAll('table')[0], bt2 = d.querySelectorAll('table')[1];
    if (!bt1.rows[0].getAttribute('data-tbl-header') || bt1.rows[2].cells[0].colSpan !== 2 || bt2.rows[1].cells[0].rowSpan !== 2) {
      throw new Error('khứ hồi bảng sai');
    }
    // Split cells & Split table
    placeCaretIn(tbl.rows[1].cells[0]);
    await W.tableSplitCells(w, 2, 1);
    placeCaretIn(tbl.rows[2].cells[0]);
    W.tableSplitTable(w);
    if (w.body.querySelectorAll('table').length < 3) throw new Error('chia bảng thất bại');
    return 'gridSpan + vMerge + tblHeader + formula(=30) + split OK';
  });

  // ---------------- P1 #2: Ngăn Quản lý Kiểu
  await t('v020 Word P1 #2: Ngăn Quản lý Kiểu (tạo/áp dụng/sửa/xóa)', async () => {
    const w = await newWord();
    w.body.innerHTML = '<p id="ps">Đoạn kiểm thử kiểu</p>';
    placeCaretIn(w.body.querySelector('#ps'));
    W.upsertCustomStyle(w, { name: 'MucNhanManh', font: 'Arial', size: 14, color: '#c00000', bold: true });
    W.applyStyle(w, 'MucNhanManh');
    if (w.body.querySelector('#ps').getAttribute('data-style') !== 'MucNhanManh') throw new Error('không áp dụng được kiểu mới');
    W.stylesPane(w, W.STYLES, W.applyStyle, W.clearFormat);
    const opened = !!w.el.querySelector('.wd-pane.styles');
    W.stylesPane(w, W.STYLES, W.applyStyle, W.clearFormat); // close
    W.deleteCustomStyle(w, 'MucNhanManh');
    if (!opened || w.body.querySelector('#ps').getAttribute('data-style') === 'MucNhanManh') throw new Error('mở/xóa kiểu thất bại');
    return 'Styles Pane + tạo/áp dụng/xóa OK';
  });

  // ---------------- P1 #4: Tham chiếu chéo
  await t('v020 Word P1 #4: Tham chiếu chéo (Heading / Bookmark)', async () => {
    const w = await newWord();
    w.body.innerHTML = '<h1 id="h_intro">Giới thiệu chung</h1><p id="px"></p>';
    placeCaretIn(w.body.querySelector('#px'));
    W.insertCrossRef(w, { type: 'heading', targetId: 'h_intro', insertAs: 'text', hyperlink: true });
    const xr = w.body.querySelector('.wd-xref');
    if (!xr || xr.textContent.indexOf('Giới thiệu chung') < 0 || xr.getAttribute('href') !== '#h_intro') throw new Error('tham chiếu chéo sai');
    w.body.querySelector('#h_intro').textContent = 'Tổng quan dự án';
    W.updateCrossRefs(w);
    if (xr.textContent.indexOf('Tổng quan dự án') < 0) throw new Error('cập nhật tham chiếu chéo thất bại');
    return 'Cross-reference + cập nhật OK';
  });

  // ---------------- P1 #6: Bộ kiểu tài liệu
  await t('v020 Word P1 #6: Bộ kiểu tài liệu (Document Style Sets)', async () => {
    const w = await newWord();
    W.applyStyleSet(w, 'formal');
    const st = w.el.querySelector('.wd-styleset-style');
    if (w._styleSet !== 'formal' || !st || st.textContent.indexOf('Times New Roman') < 0) throw new Error('Style Set không áp dụng');
    return 'Style Set formal OK';
  });

  // ---------------- P1 #12: Căn chỉnh / Nhóm / Xoay đối tượng
  await t('v020 Word P1 #12: Căn chỉnh / Nhóm / Xoay đối tượng', async () => {
    const w = await newWord();
    w.body.innerHTML = '<p><span id="s1" class="wd-shape" contenteditable="false">H1</span><span id="s2" class="wd-shape" contenteditable="false">H2</span></p>';
    const s1 = w.body.querySelector('#s1'), s2 = w.body.querySelector('#s2');
    W.selectWordObject(w, s1, false);
    W.rotateObject(w, 'cw90');
    W.alignObject(w, 'center');
    if (s1.getAttribute('data-rot') !== '90' || s1.style.margin.indexOf('auto') < 0) throw new Error('xoay/căn chỉnh sai');
    W.selectWordObject(w, s2, true);
    W.groupObjects(w);
    const grp = w.body.querySelector('.wd-obj-group');
    if (!grp || grp.children.length !== 2) throw new Error('nhóm đối tượng thất bại');
    W.ungroupObjects(w);
    if (w.body.querySelector('.wd-obj-group')) throw new Error('rã nhóm thất bại');
    return 'Align + Rotate 90° + Group/Ungroup OK';
  });

  // ---------------- P1: Danh mục Hình/Bảng
  await t('v020 Word P1: Chèn chú thích tự đánh số + Danh mục Hình/Bảng', async () => {
    const w = await newWord();
    w.body.innerHTML = '<p id="cbox"></p><p id="lbox"></p>';
    placeCaretIn(w.body.querySelector('#cbox'));
    W.insertCaption(w, 'Hình', 'Sơ đồ hệ thống');
    W.insertCaption(w, 'Hình', 'Giao diện chính');
    placeCaretIn(w.body.querySelector('#lbox'));
    const ok = W.insertListOfFigures(w, 'Hình');
    const lof = w.body.querySelector('.wd-lof');
    if (!ok || !lof || lof.querySelectorAll('.wd-lof-item').length !== 2) throw new Error('danh mục hình thiếu mục');
    return 'Caption Hình 1..2 + Danh mục Hình OK';
  });

  // ---------------- P1: Theo dõi thay đổi (Simple/All/No Markup + Chấp nhận/Từ chối & Tiếp)
  await t('v020 Word P1: Theo dõi thay đổi (chế độ hiển thị + Chấp nhận/Từ chối & Tiếp)', async () => {
    const w = await newWord();
    w.body.innerHTML = '<p>A <ins class="wd-ins">thêm1</ins> <del class="wd-del">xóa1</del> <ins class="wd-ins">thêm2</ins></p>';
    W.setMarkupMode(w, 'simple');
    if (!w.body.classList.contains('wd-mk-simple')) throw new Error('chế độ Simple Markup lỗi');
    W.setMarkupMode(w, 'none');
    if (!w.body.classList.contains('wd-mk-none')) throw new Error('chế độ No Markup lỗi');
    W.setMarkupMode(w, 'all');
    W.acceptAndNext(w); // accepts thêm1 (keeps thêm1)
    W.rejectAndNext(w); // rejects xóa1 deletion (restores xóa1)
    W.rejectAndNext(w); // rejects thêm2 insertion (removes thêm2)
    if (w.body.querySelectorAll('ins.wd-ins,del.wd-del').length !== 0 || w.body.textContent.indexOf('thêm1') < 0 || w.body.textContent.indexOf('xóa1') < 0 || w.body.textContent.indexOf('thêm2') >= 0) {
      throw new Error('acceptAndNext/rejectAndNext sai: ' + w.body.innerHTML);
    }
    return 'Simple/All/No Markup + Accept/Reject & Next OK';
  });

  // ---------------- P1: So sánh tài liệu
  await t('v020 Word P1: So sánh tài liệu (Compare Documents)', async () => {
    const w = await newWord();
    w.body.innerHTML = '<p>Dòng một giữ nguyên.</p><p>Dòng hai cũ.</p>';
    const r = await W.compareDocumentsAsync(w, '<p>Dòng một giữ nguyên.</p><p>Dòng hai mới.</p><p>Dòng ba thêm.</p>', { apply: true });
    if (r.insCount < 1 || r.delCount < 1 || !w.body.querySelector('ins.wd-ins') || !w.body.querySelector('del.wd-del')) {
      throw new Error('so sánh không sinh ins/del: ' + JSON.stringify(r));
    }
    return '+' + r.insCount + ' thêm, -' + r.delCount + ' xóa OK';
  });

  // ---------------- P1: Trộn thư (Sửa DS, Tô sáng, Xem trước & Điều hướng, Hoàn tất)
  await t('v020 Word P1: Trộn thư (Tô sáng + Xem trước + Điều hướng + Lọc người nhận)', async () => {
    const w = await newWord();
    w.body.innerHTML = '<p>Kính gửi <span class="wd-mergefield" data-mf="Tên">«Tên»</span> ở <span class="wd-mergefield" data-mf="TP">«TP»</span></p>';
    w._mergeFields = ['Tên', 'TP'];
    w._mergeData = [
      { Tên: 'An', TP: 'Hà Nội', _selected: true },
      { Tên: 'Bình', TP: 'Đà Nẵng', _selected: false },
      { Tên: 'Châu', TP: 'TP.HCM', _selected: true }
    ];
    W.toggleMergeHighlight(w, true);
    if (!w.body.classList.contains('wd-merge-hl')) throw new Error('không bật tô sáng trường');
    W.toggleMergePreview(w, true);
    if (w.body.textContent.indexOf('An') < 0) throw new Error('xem trước bản ghi 1 sai');
    W.mergeRecordNav(w, 'next');
    if (w.body.textContent.indexOf('Châu') < 0) throw new Error('điều hướng bỏ qua bản ghi bị tắt lọc sai');
    W.mergeRecordNav(w, 'first');
    if (w.body.textContent.indexOf('An') < 0) throw new Error('về bản ghi đầu sai');
    W.mergeFinishFiltered(w);
    if (w.body.textContent.indexOf('Bình') >= 0 || w.body.textContent.indexOf('Châu') < 0 || w.body.querySelectorAll('.wd-pagebreak').length !== 1) {
      throw new Error('trộn thư có lọc sai');
    }
    return 'Highlight + Preview + Nav + Filtered Merge (2/3) OK';
  });
}
