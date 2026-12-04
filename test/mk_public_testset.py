# -*- coding: utf-8 -*-
"""Tạo bộ tài liệu thử "Test Office Public" cho Yomi-Office Open Source.

Mọi nội dung đều là dữ liệu giả lập (không có tên người, số điện thoại hay
đường dẫn thật), nên ảnh/video mở các tệp này có thể đăng công khai.
Tạo bằng thư viện độc lập (python-docx, openpyxl, python-pptx) và LibreOffice
(chuyển sang .doc/.xls/.ppt) để đối chiếu khách quan với Microsoft Office.

Chạy:  python3 mk_public_testset.py <thư_mục_đầu_ra>
"""
import os, sys, random, subprocess, datetime, io, copy
from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.comments import Comment
from pptx import Presentation
from pptx.util import Inches as PI, Pt as PPt, Emu
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor as PRGB
from lxml import etree

random.seed(20261204)
OUT = sys.argv[1] if len(sys.argv) > 1 else "Test Office Public"
os.makedirs(OUT, exist_ok=True)
TMP = os.path.join(OUT, "_img")
os.makedirs(TMP, exist_ok=True)

HO = ["Nguyễn", "Trần", "Lê", "Phạm", "Hoàng", "Võ", "Đặng", "Bùi", "Đỗ", "Hồ"]
LOT = ["Văn", "Thị", "Minh", "Ngọc", "Đức", "Thanh", "Quốc", "Hải"]
TEN = ["An", "Bình", "Châu", "Dũng", "Giang", "Hạnh", "Khoa", "Lan", "Nam", "Phúc", "Quỳnh", "Sơn", "Tâm", "Uyên", "Vy"]
PHONG = ["Kế toán", "Kỹ thuật", "Kinh doanh", "Hành chính", "Sản xuất"]
VATTU = [("VT001", "Xi măng PCB40", "bao"), ("VT002", "Thép D10", "kg"), ("VT003", "Cát vàng", "m³"),
         ("VT004", "Đá 1x2", "m³"), ("VT005", "Gạch đặc", "viên"), ("VT006", "Sơn nước", "thùng"),
         ("VT007", "Ống PVC D90", "m"), ("VT008", "Dây điện 2.5", "cuộn")]
FONT = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"


def fake_name():
    return f"{random.choice(HO)} {random.choice(LOT)} {random.choice(TEN)} (giả lập)"


def make_img(name, title, w=900, h=500, kind="bars"):
    im = Image.new("RGB", (w, h), (246, 248, 252))
    d = ImageDraw.Draw(im)
    f = ImageFont.truetype(FONT, 28); fs = ImageFont.truetype(FONT, 18)
    d.text((30, 20), title, fill=(30, 50, 90), font=f)
    if kind == "bars":
        cols = [(66, 133, 244), (52, 168, 83), (251, 188, 5), (234, 67, 53), (124, 77, 255)]
        for i in range(8):
            v = random.randint(60, h - 140)
            x = 60 + i * 100
            d.rectangle([x, h - 50 - v, x + 60, h - 50], fill=cols[i % 5])
            d.text((x + 8, h - 42), f"Q{i % 4 + 1}", fill=(60, 60, 60), font=fs)
    else:
        for r in range(12):
            d.ellipse([w // 2 - 20 * r, h // 2 - 12 * r + 20, w // 2 + 20 * r, h // 2 + 12 * r + 20],
                      outline=(40 + r * 15, 90, 200 - r * 10), width=3)
    p = os.path.join(TMP, name)
    im.save(p)
    return p


# ------------------------------------------------------------------ WORD
def word_01_hanh_chinh():
    d = Document()
    st = d.styles["Normal"]; st.font.name = "Times New Roman"; st.font.size = Pt(13)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    sec = d.sections[0]
    sec.page_height, sec.page_width = Cm(29.7), Cm(21)
    sec.left_margin, sec.right_margin, sec.top_margin, sec.bottom_margin = Cm(3), Cm(2), Cm(2), Cm(2)
    t = d.add_table(rows=2, cols=2); t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.cell(0, 0).text = "CÔNG TY MẪU ABC\n(dữ liệu giả lập)"
    t.cell(0, 1).text = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\nĐộc lập - Tự do - Hạnh phúc"
    t.cell(1, 0).text = "Số: 01/2026/CV-ABC"
    t.cell(1, 1).text = "Hà Nội, ngày 04 tháng 12 năm 2026"
    for c in t._cells:
        for p in c.paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for r in p.runs: r.font.bold = c is not t.cell(1, 1); r.font.size = Pt(12)
    d.add_paragraph()
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("CÔNG VĂN\nV/v kiểm thử khả năng hiển thị văn bản hành chính"); r.bold = True; r.font.size = Pt(14)
    p = d.add_paragraph("Kính gửi: Phòng Kỹ thuật – Công ty Mẫu XYZ (giả lập)"); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for i in range(1, 6):
        p = d.add_paragraph(
            f"{i}. Nội dung đoạn văn thứ {i}: văn bản được căn đều hai bên, thụt lề dòng đầu 1 cm, giãn dòng 1,15. "
            "Tiếng Việt có dấu: Ắ Ằ Ẳ Ẵ Ặ ắ ằ ẳ ẵ ặ – Ố Ồ Ổ Ỗ Ộ – Ứ Ừ Ử Ữ Ự. Ký hiệu: ≥ ≤ ± × ÷ ° ‰ € ₫.")
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.first_line_indent = Cm(1); p.paragraph_format.line_spacing = 1.15
    sig = d.add_table(rows=1, cols=2)
    sig.cell(0, 0).text = "Nơi nhận:\n- Như trên;\n- Lưu: VT."
    sig.cell(0, 1).text = "GIÁM ĐỐC\n(ký, ghi rõ họ tên)\n\n\n\nNgười ký mẫu"
    sig.cell(0, 1).paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    hp = sec.header.paragraphs[0]; hp.text = "Tài liệu thử công khai – Yomi-Office Open Source"; hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    fp = sec.footer.paragraphs[0]; fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.add_run("Trang ")
    fp._p.append(parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple>'))
    d.save(os.path.join(OUT, "Word-01 Cong van hanh chinh.docx"))


def word_02_bao_cao_dai():
    d = Document()
    d.add_heading("BÁO CÁO TỔNG HỢP (giả lập)", 0)
    p = d.add_paragraph()
    p._p.append(parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr="TOC \\o &quot;1-3&quot; \\h \\z \\u"><w:r><w:t>[Mục lục – bấm Cập nhật trường]</w:t></w:r></w:fldSimple>'))
    p.add_run().add_break(WD_BREAK.PAGE)
    for ch in range(1, 5):
        d.add_heading(f"Chương {ch}. Nội dung chương {ch}", 1)
        for sub in range(1, 3):
            d.add_heading(f"{ch}.{sub}. Mục con", 2)
            d.add_heading(f"{ch}.{sub}.1. Mục cấp 3", 3)
            for _ in range(3):
                d.add_paragraph("Đoạn văn mẫu dùng để kiểm tra ngắt trang, thước, số trang và mục lục. " * 6)
        if ch == 2:
            ns = d.add_section(); ns.orientation = WD_ORIENT.LANDSCAPE
            ns.page_width, ns.page_height = ns.page_height, ns.page_width
            d.add_paragraph("Phần này nằm trong section khổ NGANG (landscape).")
            ns2 = d.add_section(); ns2.orientation = WD_ORIENT.PORTRAIT
            ns2.page_width, ns2.page_height = ns2.page_height, ns2.page_width
        else:
            d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    d.save(os.path.join(OUT, "Word-02 Bao cao dai co muc luc va section ngang.docx"))


def word_03_bang():
    d = Document()
    d.add_heading("Bảng biểu phức tạp", 1)
    t = d.add_table(rows=7, cols=6); t.style = "Table Grid"
    hdr = ["STT", "Mã VT", "Tên vật tư", "ĐVT", "Số lượng", "Thành tiền (₫)"]
    for i, h in enumerate(hdr):
        c = t.cell(0, i); c.text = h
        c._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:fill="1F4E79"/>'))
        for r in c.paragraphs[0].runs: r.font.bold = True; r.font.color.rgb = RGBColor(255, 255, 255)
    for i, (ma, ten, dvt) in enumerate(VATTU[:5], 1):
        sl = random.randint(5, 500)
        for j, v in enumerate([str(i), ma, ten, dvt, f"{sl:,}".replace(",", "."), f"{sl * random.randint(20, 900) * 1000:,}".replace(",", ".")]):
            t.cell(i, j).text = v
    m = t.cell(6, 0).merge(t.cell(6, 4)); m.text = "TỔNG CỘNG (ô gộp 5 cột)"
    t.cell(6, 5).text = "—"
    d.add_paragraph()
    d.add_paragraph("Bảng lồng trong ô và ô gộp dọc:")
    t2 = d.add_table(rows=3, cols=3); t2.style = "Table Grid"
    t2.cell(0, 0).merge(t2.cell(2, 0)).text = "Gộp dọc 3 hàng"
    t2.cell(0, 1).text = "A"; t2.cell(0, 2).text = "B"
    inner = t2.cell(1, 1).add_table(rows=2, cols=2)
    inner.cell(0, 0).text = "lồng 1"; inner.cell(1, 1).text = "lồng 2"
    d.save(os.path.join(OUT, "Word-03 Bang gop o va bang long.docx"))


def word_04_danh_sach():
    d = Document()
    d.add_heading("Danh sách đánh số và gạch đầu dòng nhiều cấp", 1)
    for i in range(1, 5):
        d.add_paragraph(f"Mục đánh số {i}", style="List Number")
        d.add_paragraph(f"Gạch đầu dòng con {i}.a", style="List Bullet 2")
        d.add_paragraph(f"Gạch đầu dòng con {i}.b", style="List Bullet 2")
    d.add_paragraph("Định dạng ký tự:")
    p = d.add_paragraph()
    for txt, kw in [("Đậm ", dict(bold=True)), ("Nghiêng ", dict(italic=True)), ("Gạch chân ", dict(underline=True)),
                    ("Gạch ngang ", dict(strike=True)), ("Chỉ số dưới", dict(subscript=True)), (" Chỉ số trên", dict(superscript=True))]:
        r = p.add_run(txt)
        for k, v in kw.items():
            if k in ("strike", "subscript", "superscript"): setattr(r.font, k, v)
            else: setattr(r, k, v)
    r = p.add_run(" Màu đỏ, cỡ 16"); r.font.color.rgb = RGBColor(0xC0, 0, 0); r.font.size = Pt(16)
    r = p.add_run(" Tô sáng vàng"); r.font.highlight_color = 7
    d.save(os.path.join(OUT, "Word-04 Danh sach nhieu cap va dinh dang ky tu.docx"))


def word_05_anh():
    d = Document()
    d.add_heading("Ảnh, chú thích và văn bản bao quanh", 1)
    d.add_picture(make_img("w5a.png", "Biểu đồ minh họa (ảnh PNG)"), width=Cm(15))
    c = d.add_paragraph("Hình 1. Ảnh chèn cùng dòng, rộng 15 cm"); c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    c.runs[0].italic = True
    d.add_picture(make_img("w5b.png", "Hoa văn đồng tâm", 600, 600, "rings"), width=Cm(8))
    d.add_paragraph("Hình 2. Ảnh vuông 8 cm").alignment = WD_ALIGN_PARAGRAPH.CENTER
    d.save(os.path.join(OUT, "Word-05 Anh va chu thich.docx"))


def word_06_da_ngon_ngu_cong_thuc():
    d = Document()
    d.add_heading("Đa ngôn ngữ và công thức toán (OMML)", 1)
    d.add_paragraph("Tiếng Việt: Kiểm thử hiển thị chữ có dấu.")
    d.add_paragraph("中文（简体）：办公软件兼容性测试。")
    d.add_paragraph("中文（繁體）：辦公軟體相容性測試。")
    d.add_paragraph("日本語：オフィス互換性テスト。")
    d.add_paragraph("한국어: 오피스 호환성 테스트.")
    d.add_paragraph("Công thức nghiệm phương trình bậc hai:")
    M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
    omml = (f'<m:oMathPara {M}><m:oMath><m:r><m:t>x=</m:t></m:r><m:f><m:num><m:r><m:t>-b±</m:t></m:r>'
            '<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e><m:sSup><m:e><m:r><m:t>b</m:t></m:r></m:e>'
            '<m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup><m:r><m:t>-4ac</m:t></m:r></m:e></m:rad></m:num>'
            '<m:den><m:r><m:t>2a</m:t></m:r></m:den></m:f></m:oMath></m:oMathPara>')
    d.add_paragraph()._p.append(parse_xml(omml))
    d.add_paragraph("Tích phân:")
    omml2 = (f'<m:oMathPara {M}><m:oMath><m:nary><m:naryPr><m:chr m:val="∫"/></m:naryPr><m:sub><m:r><m:t>0</m:t></m:r></m:sub>'
             '<m:sup><m:r><m:t>1</m:t></m:r></m:sup><m:e><m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup>'
             '</m:sSup><m:r><m:t>dx=</m:t></m:r><m:f><m:num><m:r><m:t>1</m:t></m:r></m:num><m:den><m:r><m:t>3</m:t></m:r></m:den></m:f></m:e></m:nary></m:oMath></m:oMathPara>')
    d.add_paragraph()._p.append(parse_xml(omml2))
    d.save(os.path.join(OUT, "Word-06 Da ngon ngu va cong thuc toan.docx"))


def word_07_mau_don():
    d = Document()
    d.add_heading("SƠ YẾU LÝ LỊCH (mẫu trống)", 0)
    t = d.add_table(rows=8, cols=2); t.style = "Table Grid"
    for i, k in enumerate(["Họ và tên", "Ngày sinh", "Giới tính", "Quê quán", "Địa chỉ", "Trình độ", "Điện thoại", "Email"]):
        t.cell(i, 0).text = k; t.cell(i, 1).text = "…………………………"
    d.add_paragraph("☐ Đồng ý   ☐ Không đồng ý   ☑ Đã đánh dấu")
    d.save(os.path.join(OUT, "Word-07 Mau don trong.docx"))


# ------------------------------------------------------------------ EXCEL
THIN = Side(style="thin", color="999999"); BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HFILL = PatternFill("solid", fgColor="1F4E79"); HFONT = Font(bold=True, color="FFFFFF")


def hdr(ws, row, values):
    for i, v in enumerate(values, 1):
        c = ws.cell(row, i, v); c.fill = HFILL; c.font = HFONT; c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); c.border = BOX


def excel_01_bang_luong():
    wb = Workbook(); ws = wb.active; ws.title = "Bảng lương"
    ws.merge_cells("A1:I1"); ws["A1"] = "BẢNG LƯƠNG THÁNG 11/2026 (dữ liệu giả lập)"; ws["A1"].font = Font(bold=True, size=14)
    ws["A1"].alignment = Alignment(horizontal="center")
    hdr(ws, 3, ["STT", "Họ tên", "Phòng", "Lương CB", "Ngày công", "Phụ cấp", "Thực lĩnh", "Xếp loại", "Ghi chú"])
    n = 40
    for i in range(n):
        r = 4 + i
        ws.cell(r, 1, i + 1); ws.cell(r, 2, fake_name()); ws.cell(r, 3, random.choice(PHONG))
        ws.cell(r, 4, random.randint(60, 250) * 100000); ws.cell(r, 5, random.randint(18, 26)); ws.cell(r, 6, random.choice([0, 500000, 1000000]))
        ws.cell(r, 7, f"=ROUND(D{r}/26*E{r}+F{r},0)")
        ws.cell(r, 8, f'=IF(E{r}>=24,"Tốt",IF(E{r}>=20,"Khá","Cần cải thiện"))')
        for c in range(1, 10): ws.cell(r, c).border = BOX
        for c in (4, 6, 7): ws.cell(r, c).number_format = '#,##0" ₫"'
    t = 4 + n
    ws.cell(t, 2, "TỔNG CỘNG").font = Font(bold=True)
    for col in "DFG": ws[f"{col}{t}"] = f"=SUBTOTAL(9,{col}4:{col}{t - 1})"; ws[f"{col}{t}"].number_format = '#,##0" ₫"'; ws[f"{col}{t}"].font = Font(bold=True)
    ws[f"E{t}"] = f"=AVERAGE(E4:E{t - 1})"; ws[f"E{t}"].number_format = "0.0"
    for col, w in zip("ABCDEFGHI", [6, 30, 14, 14, 10, 12, 16, 14, 14]): ws.column_dimensions[col].width = w
    ws.freeze_panes = "C4"; ws.auto_filter.ref = f"A3:I{t - 1}"
    ws["I4"].comment = Comment("Ghi chú thử nghiệm", "Kiểm thử")
    s2 = wb.create_sheet("Tra cứu")
    s2["A1"] = "Nhập STT:"; s2["B1"] = 5
    s2["A2"] = "Họ tên (VLOOKUP):"; s2["B2"] = "=VLOOKUP(B1,'Bảng lương'!A4:I43,2,FALSE)"
    s2["A3"] = "Thực lĩnh (INDEX/MATCH):"; s2["B3"] = "=INDEX('Bảng lương'!G4:G43,MATCH(B1,'Bảng lương'!A4:A43,0))"
    s2["A4"] = "Số người phòng Kế toán:"; s2["B4"] = "=COUNTIF('Bảng lương'!C4:C43,\"Kế toán\")"
    s2["A5"] = "Tổng lương Kỹ thuật:"; s2["B5"] = "=SUMIFS('Bảng lương'!G4:G43,'Bảng lương'!C4:C43,\"Kỹ thuật\")"
    s2["A6"] = "XLOOKUP:"; s2["B6"] = "=_xlfn.XLOOKUP(B1,'Bảng lương'!A4:A43,'Bảng lương'!C4:C43,\"không có\")"
    s2.column_dimensions["A"].width = 26; s2.column_dimensions["B"].width = 32
    wb.save(os.path.join(OUT, "Excel-01 Bang luong gia lap.xlsx"))


def excel_02_nhieu_sheet():
    wb = Workbook(); wb.remove(wb.active)
    thang = ["T10", "T11", "T12"]
    for t in thang:
        ws = wb.create_sheet(t); hdr(ws, 1, ["Mã VT", "Tên", "ĐVT", "Nhập", "Xuất", "Tồn"])
        for i, (ma, ten, dvt) in enumerate(VATTU, 2):
            ws.cell(i, 1, ma); ws.cell(i, 2, ten); ws.cell(i, 3, dvt)
            ws.cell(i, 4, random.randint(50, 500)); ws.cell(i, 5, random.randint(10, 300)); ws.cell(i, 6, f"=D{i}-E{i}")
    s = wb.create_sheet("Tổng hợp", 0); hdr(s, 1, ["Mã VT", "Tên", "Nhập Q4", "Xuất Q4", "Tồn cuối", "3D SUM nhập"])
    for i in range(2, 2 + len(VATTU)):
        s.cell(i, 1, f"=T10!A{i}"); s.cell(i, 2, f"=T10!B{i}")
        s.cell(i, 3, f"=T10!D{i}+T11!D{i}+T12!D{i}"); s.cell(i, 4, f"=T10!E{i}+T11!E{i}+T12!E{i}")
        s.cell(i, 5, f"=C{i}-D{i}"); s.cell(i, 6, f"=SUM(T10:T12!D{i})")
    wb.defined_names["TongNhap"] = DefinedName("TongNhap", attr_text=f"'Tổng hợp'!$C$2:$C${1 + len(VATTU)}")
    s.cell(12, 1, "Tổng nhập (tên vùng):"); s.cell(12, 3, "=SUM(TongNhap)")
    s.cell(13, 1, "INDIRECT tới T11!D2:"); s.cell(13, 3, '=INDIRECT("T11!D2")')
    s.column_dimensions["A"].width = 22; s.column_dimensions["B"].width = 18
    wb.save(os.path.join(OUT, "Excel-02 Nhieu sheet lien ket va 3D SUM.xlsx"))


def excel_03_table():
    wb = Workbook(); ws = wb.active; ws.title = "Đơn hàng"
    ws.append(["Mã VT", "Tên vật tư", "Số lượng", "Đơn giá", "Thành tiền"])
    for ma, ten, _ in VATTU:
        r = ws.max_row + 1
        ws.append([ma, ten, random.randint(1, 200), random.randint(10, 900) * 1000, None])
        ws.cell(r, 5, "=Table1[[#This Row],[Số lượng]]*Table1[[#This Row],[Đơn giá]]")
    last = ws.max_row
    tb = Table(displayName="Table1", ref=f"A1:E{last}")
    tb.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(tb)
    for r in range(2, last + 1):
        for c in (4, 5): ws.cell(r, c).number_format = "#,##0"
    ws["G1"] = "Tổng thành tiền:"; ws["H1"] = "=SUM(Table1[Thành tiền])"; ws["H1"].number_format = "#,##0"
    ws["G2"] = "Số dòng:"; ws["H2"] = "=ROWS(Table1)"
    ws["G3"] = "Lớn nhất:"; ws["H3"] = "=MAX(Table1[Thành tiền])"; ws["H3"].number_format = "#,##0"
    for col, w in zip("ABCDEFGH", [10, 18, 10, 12, 14, 2, 16, 16]): ws.column_dimensions[col].width = w
    wb.save(os.path.join(OUT, "Excel-03 Bang Table va tham chieu cau truc.xlsx"))


def excel_04_dinh_dang():
    wb = Workbook(); ws = wb.active; ws.title = "Định dạng"
    hdr(ws, 1, ["Mã", "Hạng mục", "Ẩn E", "Ẩn F", "Giá trị", "Tỷ lệ", "Trạng thái", "Nhóm"])
    for i in range(2, 32):
        ws.cell(i, 1, f"HM{i - 1:03d}"); ws.cell(i, 2, f"Hạng mục {i - 1}")
        ws.cell(i, 3, "cột ẩn"); ws.cell(i, 4, "cột ẩn")
        ws.cell(i, 5, random.randint(-500, 1500)); ws.cell(i, 6, random.random()); ws.cell(i, 6).number_format = "0.0%"
        ws.cell(i, 7, random.choice(["Đạt", "Chưa đạt", "Đang làm"])); ws.cell(i, 8, (i - 2) // 10 + 1)
    ws.column_dimensions.group("C", "D", hidden=True, outline_level=1)
    ws.row_dimensions.group(12, 21, hidden=False, outline_level=1)
    ws.row_dimensions.group(22, 31, hidden=True, outline_level=1)
    ws.conditional_formatting.add("E2:E31", CellIsRule(operator="lessThan", formula=["0"], font=Font(color="C00000"), fill=PatternFill("solid", fgColor="FDE9E7")))
    ws.conditional_formatting.add("E2:E31", DataBarRule(start_type="min", end_type="max", color="5B9BD5"))
    ws.conditional_formatting.add("F2:F31", ColorScaleRule(start_type="min", start_color="F8696B", mid_type="percentile", mid_value=50, mid_color="FFEB84", end_type="max", end_color="63BE7B"))
    ws.conditional_formatting.add("G2:G31", FormulaRule(formula=['$G2="Đạt"'], fill=PatternFill("solid", fgColor="E2F0D9")))
    dv = DataValidation(type="list", formula1='"Đạt,Chưa đạt,Đang làm"', allow_blank=True); ws.add_data_validation(dv); dv.add("G2:G31")
    dv2 = DataValidation(type="whole", operator="between", formula1="-1000", formula2="2000", showErrorMessage=True, error="Ngoài phạm vi"); ws.add_data_validation(dv2); dv2.add("E2:E31")
    ws.merge_cells("J2:L4"); ws["J2"] = "Ô gộp 3x3, căn giữa, xuống dòng tự động"; ws["J2"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws["J6"] = "Xoay chữ 45°"; ws["J6"].alignment = Alignment(text_rotation=45)
    ws["J8"] = 0.125; ws["J8"].number_format = "# ?/?"
    ws["J9"] = 45678.75; ws["J9"].number_format = "dd/mm/yyyy hh:mm"
    ws["J10"] = 1234567.891; ws["J10"].number_format = "#,##0.00;[Red]-#,##0.00"
    ws["J11"] = -1234.5; ws["J11"].number_format = "#,##0.00;[Red]-#,##0.00"
    ws["J12"] = 0.000123; ws["J12"].number_format = "0.00E+00"
    ws.sheet_view.zoomScale = 90
    ws.print_title_rows = "1:1"
    wb.save(os.path.join(OUT, "Excel-04 Dinh dang co dieu kien nhom outline cot an.xlsx"))


def excel_05_bieu_do():
    wb = Workbook(); ws = wb.active; ws.title = "Doanh thu"
    ws.append(["Tháng", "Miền Bắc", "Miền Trung", "Miền Nam"])
    for m in range(1, 13): ws.append([f"T{m}", random.randint(200, 900), random.randint(100, 600), random.randint(300, 1100)])
    data = Reference(ws, min_col=2, min_row=1, max_col=4, max_row=13); cats = Reference(ws, min_col=1, min_row=2, max_row=13)
    b = BarChart(); b.title = "Doanh thu theo miền (cột)"; b.y_axis.title = "Triệu ₫"; b.add_data(data, titles_from_data=True); b.set_categories(cats); b.width, b.height = 18, 9
    ws.add_chart(b, "F2")
    l = LineChart(); l.title = "Xu hướng (đường)"; l.add_data(data, titles_from_data=True); l.set_categories(cats); l.width, l.height = 18, 9
    ws.add_chart(l, "F21")
    ws["A16"] = "Tổng"; [ws.cell(16, c, f"=SUM({ch}2:{ch}13)") for c, ch in zip((2, 3, 4), "BCD")]
    p = PieChart(); p.title = "Tỷ trọng cả năm (tròn)"
    p.add_data(Reference(ws, min_col=2, min_row=16, max_col=4, max_row=16), from_rows=True); p.set_categories(Reference(ws, min_col=2, min_row=1, max_col=4, max_row=1))
    ws.add_chart(p, "F40")
    wb.save(os.path.join(OUT, "Excel-05 Bieu do cot duong tron.xlsx"))


def excel_06_ham():
    wb = Workbook(); ws = wb.active; ws.title = "Hàm"
    hdr(ws, 1, ["Nhóm", "Công thức (chữ)", "Kết quả", "Kỳ vọng"])
    rows = [
        ("Toán", "=SUMPRODUCT({1,2,3},{4,5,6})", 32), ("Toán", "=ROUND(PI(),4)", 3.1416), ("Toán", "=MOD(-7,3)", 2),
        ("Toán", "=POWER(2,10)", 1024), ("Toán", "=GCD(48,36)", 12), ("Toán", "=FACT(6)", 720),
        ("Thống kê", "=MEDIAN(1,3,5,7,100)", 5), ("Thống kê", "=ROUND(_xlfn.STDEV.S(2,4,4,4,5,5,7,9),4)", 2.1381),
        ("Thống kê", "=LARGE({5,9,1,7},2)", 7), ("Thống kê", "=_xlfn.MAXIFS({1,5,3},{\"a\",\"b\",\"a\"},\"a\")", 3),
        ("Logic", "=_xlfn.IFS(5>3,\"đúng\",TRUE,\"sai\")", "đúng"), ("Logic", "=_xlfn.SWITCH(2,1,\"một\",2,\"hai\",\"khác\")", "hai"),
        ("Logic", "=IFERROR(1/0,\"lỗi chia 0\")", "lỗi chia 0"), ("Logic", "=AND(TRUE,NOT(FALSE))", True),
        ("Văn bản", "=_xlfn.TEXTJOIN(\", \",TRUE,\"Word\",\"\",\"Excel\",\"PowerPoint\")", "Word, Excel, PowerPoint"),
        ("Văn bản", "=_xlfn.CONCAT(\"Yomi\",\"-\",\"Office\")", "Yomi-Office"), ("Văn bản", "=UPPER(\"tiếng việt\")", "TIẾNG VIỆT"),
        ("Văn bản", "=LEN(\"Hà Nội\")", 6), ("Văn bản", "=SUBSTITUTE(\"a-b-c\",\"-\",\"/\")", "a/b/c"), ("Văn bản", "=TEXT(1234.5,\"#,##0.00\")", "1,234.50"),
        ("Ngày giờ", "=DATE(2026,12,4)-DATE(2026,1,1)", 337), ("Ngày giờ", "=NETWORKDAYS(DATE(2026,12,1),DATE(2026,12,31))", 23),
        ("Ngày giờ", "=EOMONTH(DATE(2026,2,10),0)", datetime.date(2026, 2, 28)), ("Ngày giờ", "=WEEKDAY(DATE(2026,12,4),2)", 5),
        ("Tài chính", "=ROUND(PMT(0.01,12,-1000000),0)", 88849), ("Tài chính", "=ROUND(FV(0.05,10,0,-1000),2)", 1628.89),
        ("Tài chính", "=ROUND(NPV(0.1,100,200,300),2)", 481.59), ("Tra cứu", "=_xlfn.XLOOKUP(\"b\",{\"a\",\"b\",\"c\"},{10,20,30})", 20),
        ("Tra cứu", "=CHOOSE(3,\"x\",\"y\",\"z\")", "z"), ("Tra cứu", "=MATCH(7,{1,4,7,9},0)", 3),
        ("Kỹ thuật", "=DEC2BIN(10)", "1010"), ("Kỹ thuật", "=HEX2DEC(\"FF\")", 255), ("Thông tin", "=ISNUMBER(42)", True),
        ("Mảng", "=SUM(IF({1,2,3,4}>2,{1,2,3,4}))", 7),
    ]
    for i, (nhom, f, ky) in enumerate(rows, 2):
        ws.cell(i, 1, nhom); ws.cell(i, 2, f[1:] if f.startswith("=") else f).number_format = "@"
        ws.cell(i, 3, f); ws.cell(i, 4, ky)
        if "EOMONTH" in f: ws.cell(i, 3).number_format = ws.cell(i, 4).number_format = "dd/mm/yyyy"
    n = len(rows) + 1
    ws.cell(n + 2, 2, "Số dòng khớp kỳ vọng:"); ws.cell(n + 2, 3, f"=SUMPRODUCT(--(C2:C{n}=D2:D{n}))")
    ws.cell(n + 3, 2, "Tổng số dòng:"); ws.cell(n + 3, 3, n - 1)
    for col, w in zip("ABCD", [12, 52, 26, 26]): ws.column_dimensions[col].width = w
    wb.save(os.path.join(OUT, "Excel-06 Ham Excel nhieu nhom.xlsx"))


def excel_07_lon():
    wb = Workbook(write_only=True); ws = wb.create_sheet("Dữ liệu lớn")
    ws.append(["ID", "Ngày", "Phòng", "Mã VT", "Số lượng", "Đơn giá", "Thành tiền"])
    base = datetime.date(2026, 1, 1)
    for i in range(1, 30001):
        r = i + 1; ma = random.choice(VATTU)[0]
        ws.append([i, base + datetime.timedelta(days=i % 340), random.choice(PHONG), ma, random.randint(1, 100), random.randint(10, 900) * 100, f"=E{r}*F{r}"])
    wb.save(os.path.join(OUT, "Excel-07 Bang tinh lon 30000 dong.xlsx"))


# ------------------------------------------------------------------ POWERPOINT
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"


def add_transition(slide, kind="fade"):
    xml = {"fade": f'<p:transition xmlns:p="{P_NS}" spd="med"><p:fade/></p:transition>',
           "push": f'<p:transition xmlns:p="{P_NS}" spd="med"><p:push dir="u"/></p:transition>',
           "wipe": f'<p:transition xmlns:p="{P_NS}" spd="slow"><p:wipe dir="r"/></p:transition>'}[kind]
    el = etree.fromstring(xml)
    sld = slide._element
    # transition phải đứng sau clrMapOvr, trước timing
    timing = sld.find(f"{{{P_NS}}}timing")
    if timing is not None: timing.addprevious(el)
    else: sld.append(el)


def add_fade_in(slide, shape_ids):
    """Hiệu ứng xuất hiện dần (Fade, entrance) lần lượt theo cú bấm."""
    pars = []
    ctn = 3
    for sid in shape_ids:
        pars.append(f'''<p:par><p:cTn id="{ctn}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>
<p:par><p:cTn id="{ctn + 1}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
<p:par><p:cTn id="{ctn + 2}" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
<p:set><p:cBhvr><p:cTn id="{ctn + 3}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="{sid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>
<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{ctn + 4}" dur="500"/><p:tgtEl><p:spTgt spid="{sid}"/></p:tgtEl></p:cBhvr></p:animEffect>
</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>''')
        ctn += 5
    xml = (f'<p:timing xmlns:p="{P_NS}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
           f'<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>{"".join(pars)}</p:childTnLst></p:cTn>'
           '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
           '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>'
           '</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>')
    slide._element.append(etree.fromstring(xml))


def ppt_new(wide=True):
    p = Presentation()
    if wide: p.slide_width, p.slide_height = PI(13.333), PI(7.5)
    return p


def ppt_01_noi_dung():
    p = ppt_new()
    s = p.slides.add_slide(p.slide_layouts[0]); s.shapes.title.text = "Giới thiệu sản phẩm mẫu"; s.placeholders[1].text = "Bản trình chiếu thử công khai – dữ liệu giả lập"
    for i in range(1, 5):
        s = p.slides.add_slide(p.slide_layouts[1]); s.shapes.title.text = f"Nội dung {i}"
        tf = s.placeholders[1].text_frame; tf.text = f"Ý chính {i}.1"
        for lv, txt in [(1, "Ý phụ cấp 2"), (2, "Ý phụ cấp 3"), (0, f"Ý chính {i}.2"), (0, "Tiếng Việt: Ắ Ằ Ẳ Ẵ Ặ – Ố Ồ Ổ Ỗ Ộ")]:
            para = tf.add_paragraph(); para.text = txt; para.level = lv
        s.notes_slide.notes_text_frame.text = f"Ghi chú người thuyết trình cho trang {i + 1}."
    p.save(os.path.join(OUT, "PowerPoint-01 Noi dung nhieu cap va ghi chu.pptx"))


def ppt_02_bang_bieu_do():
    p = ppt_new(); blank = p.slide_layouts[5]
    s = p.slides.add_slide(blank); s.shapes.title.text = "Bảng số liệu"
    rows, cols = 6, 4
    tbl = s.shapes.add_table(rows, cols, PI(0.8), PI(1.6), PI(11.5), PI(4)).table
    for c, h in enumerate(["Miền", "Q1", "Q2", "Q3"]): tbl.cell(0, c).text = h
    for r, m in enumerate(["Bắc", "Trung", "Nam", "Tây Nguyên", "Tổng"], 1):
        tbl.cell(r, 0).text = m
        for c in range(1, 4): tbl.cell(r, c).text = str(random.randint(100, 999))
    s = p.slides.add_slide(blank); s.shapes.title.text = "Biểu đồ cột cụm"
    cd = CategoryChartData(); cd.categories = ["Q1", "Q2", "Q3", "Q4"]
    for m in ["Bắc", "Trung", "Nam"]: cd.add_series(m, [random.randint(100, 900) for _ in range(4)])
    ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, PI(0.8), PI(1.5), PI(11.5), PI(5.5), cd).chart
    ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM
    s = p.slides.add_slide(blank); s.shapes.title.text = "Biểu đồ tròn"
    cd2 = CategoryChartData(); cd2.categories = ["Word", "Excel", "PowerPoint", "PDF"]; cd2.add_series("Tỷ lệ", (35, 30, 20, 15))
    pc = s.shapes.add_chart(XL_CHART_TYPE.PIE, PI(3), PI(1.5), PI(7), PI(5.5), cd2).chart
    pc.has_legend = True; pc.plots[0].has_data_labels = True
    p.save(os.path.join(OUT, "PowerPoint-02 Bang va bieu do.pptx"))


def ppt_03_hinh_anh():
    p = ppt_new(); s = p.slides.add_slide(p.slide_layouts[6])
    s.shapes.add_picture(make_img("p3a.png", "Ảnh trong trang chiếu"), PI(0.5), PI(0.5), width=PI(6))
    shapes = [(MSO_SHAPE.ROUNDED_RECTANGLE, "Hình chữ nhật bo góc", "4472C4"), (MSO_SHAPE.OVAL, "Hình elip", "ED7D31"),
              (MSO_SHAPE.RIGHT_ARROW, "Mũi tên", "70AD47"), (MSO_SHAPE.STAR_5_POINT, "Ngôi sao", "FFC000")]
    for i, (st, txt, col) in enumerate(shapes):
        sh = s.shapes.add_shape(st, PI(7 + (i % 2) * 3), PI(0.8 + (i // 2) * 2.4), PI(2.6), PI(1.8))
        sh.fill.solid(); sh.fill.fore_color.rgb = PRGB.from_string(col); sh.text_frame.text = txt
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, PI(0.5), PI(5), PI(6), PI(1.6)); sh.rotation = -5
    sh.text_frame.text = "Hình xoay -5°"
    s2 = p.slides.add_slide(p.slide_layouts[6])
    for i in range(5):
        b = s2.shapes.add_shape(MSO_SHAPE.CHEVRON, PI(0.5 + i * 2.5), PI(3), PI(2.4), PI(1.2))
        b.text_frame.text = f"Bước {i + 1}"
    p.save(os.path.join(OUT, "PowerPoint-03 Anh va hinh khoi.pptx"))


def ppt_04_hieu_ung():
    p = ppt_new()
    kinds = ["fade", "push", "wipe"]
    for i, k in enumerate(kinds):
        s = p.slides.add_slide(p.slide_layouts[6])
        tb = s.shapes.add_textbox(PI(1), PI(0.6), PI(11), PI(1)); tb.text_frame.text = f"Chuyển trang: {k}"
        tb.text_frame.paragraphs[0].runs[0].font.size = PPt(40)
        ids = []
        for j in range(3):
            sh = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, PI(1 + j * 4), PI(2.5), PI(3.4), PI(2.5))
            sh.text_frame.text = f"Xuất hiện dần #{j + 1}"; ids.append(sh.shape_id)
        add_fade_in(s, ids)
        add_transition(s, k)
    p.save(os.path.join(OUT, "PowerPoint-04 Chuyen trang va hieu ung xuat hien.pptx"))


def ppt_05_43_cjk():
    p = ppt_new(wide=False)
    s = p.slides.add_slide(p.slide_layouts[1]); s.shapes.title.text = "Khổ 4:3 và chữ CJK"
    tf = s.placeholders[1].text_frame; tf.text = "中文：演示文稿兼容性测试"
    for t in ["日本語：プレゼンテーション", "한국어: 프레젠테이션", "Tiếng Việt: Trình chiếu"]: tf.add_paragraph().text = t
    s = p.slides.add_slide(p.slide_layouts[3]); s.shapes.title.text = "Bố cục hai cột"
    s.placeholders[1].text = "Cột trái"; s.placeholders[2].text = "Cột phải"
    p.save(os.path.join(OUT, "PowerPoint-05 Kho 4-3 va chu CJK.pptx"))


def convert_legacy():
    pairs = [("Word-03 Bang gop o va bang long.docx", "doc"), ("Excel-02 Nhieu sheet lien ket va 3D SUM.xlsx", "xls"),
             ("PowerPoint-01 Noi dung nhieu cap va ghi chu.pptx", "ppt"), ("Word-04 Danh sach nhieu cap va dinh dang ky tu.docx", "odt"),
             ("Excel-04 Dinh dang co dieu kien nhom outline cot an.xlsx", "ods"), ("PowerPoint-02 Bang va bieu do.pptx", "odp")]
    for src, ext in pairs:
        subprocess.run(["soffice", "--headless", "--convert-to", ext, "--outdir", OUT, os.path.join(OUT, src)],
                       check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
        base = os.path.splitext(src)[0]
        newname = base.replace("Word-03", "Word-08").replace("Excel-02", "Excel-08").replace("PowerPoint-01", "PowerPoint-06") \
                      .replace("Word-04", "Word-09").replace("Excel-04", "Excel-09").replace("PowerPoint-02", "PowerPoint-07")
        os.replace(os.path.join(OUT, f"{base}.{ext}"), os.path.join(OUT, f"{newname} - ban {ext}.{ext}"))


if __name__ == "__main__":
    for fn in [word_01_hanh_chinh, word_02_bao_cao_dai, word_03_bang, word_04_danh_sach, word_05_anh,
               word_06_da_ngon_ngu_cong_thuc, word_07_mau_don,
               excel_01_bang_luong, excel_02_nhieu_sheet, excel_03_table, excel_04_dinh_dang, excel_05_bieu_do,
               excel_06_ham, excel_07_lon,
               ppt_01_noi_dung, ppt_02_bang_bieu_do, ppt_03_hinh_anh, ppt_04_hieu_ung, ppt_05_43_cjk, convert_legacy]:
        fn(); print("ok", fn.__name__)
    import shutil; shutil.rmtree(TMP)
