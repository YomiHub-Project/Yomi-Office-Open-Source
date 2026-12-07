# Test Office Public — bộ tài liệu thử công khai

Tạo ngày 04/12/2026 bằng `v019\src\test\mk_public_testset.py` (python-docx, openpyxl, python-pptx; .doc/.xls/.ppt/.odt/.ods/.odp chuyển bằng LibreOffice).
**Toàn bộ là dữ liệu giả lập** (tên người có hậu tố "(giả lập)", không số điện thoại/địa chỉ/đường dẫn thật) → ảnh, video mở các tệp này được phép đăng công khai lên GitHub.

| Nhóm | Tệp | Kiểm tra gì |
|---|---|---|
| Word | 01 Công văn hành chính | Khổ A4, lề NĐ30, bảng không viền, căn đều, header/footer, trường PAGE |
| Word | 02 Báo cáo dài | Heading 1–3, trường TOC, ngắt trang, section ngang giữa văn bản |
| Word | 03 Bảng | Ô gộp ngang/dọc, tô nền ô, bảng lồng trong ô |
| Word | 04 Danh sách | Đánh số + gạch đầu dòng nhiều cấp, đậm/nghiêng/gạch/chỉ số/màu/tô sáng |
| Word | 05 Ảnh | Ảnh cùng dòng, chú thích |
| Word | 06 Đa ngôn ngữ + công thức | Việt, Trung giản/phồn, Nhật, Hàn; phương trình OMML (căn, phân số, tích phân) |
| Word | 07 Mẫu đơn | Bảng biểu mẫu, ký hiệu ô đánh dấu |
| Word | 08 (.doc), 09 (.odt) | Định dạng cũ / ODF |
| Excel | 01 Bảng lương | Freeze C4, AutoFilter, SUBTOTAL, IF lồng, VLOOKUP, INDEX/MATCH, COUNTIF, SUMIFS, XLOOKUP, ghi chú ô, định dạng ₫ |
| Excel | 02 Nhiều sheet | Liên kết sheet, 3D SUM `T10:T12!D2`, tên vùng, INDIRECT |
| Excel | 03 Table | Bảng Excel, `Table1[[#This Row],[Số lượng]]`, `SUM(Table1[Thành tiền])`, `ROWS(Table1)` = 8 |
| Excel | 04 Định dạng | Định dạng có điều kiện (quy tắc, thanh dữ liệu, thang màu, công thức), xác thực dữ liệu, nhóm outline hàng/cột, cột ẩn, ô gộp, xoay chữ, định dạng số |
| Excel | 05 Biểu đồ | Cột, đường, tròn |
| Excel | 06 Hàm | 34 hàm nhiều nhóm, cột "Kỳ vọng" + ô đếm số dòng khớp (phải = 34) |
| Excel | 07 Bảng lớn | 30.000 dòng có công thức (hiệu năng) |
| Excel | 08 (.xls), 09 (.ods) | Định dạng cũ / ODF |
| PowerPoint | 01 Nội dung | Bố cục tiêu đề/nội dung, 3 cấp ý, ghi chú người thuyết trình |
| PowerPoint | 02 Bảng + biểu đồ | Bảng, biểu đồ cột cụm, biểu đồ tròn có nhãn |
| PowerPoint | 03 Ảnh + hình khối | Ảnh, hình bo góc/elip/mũi tên/sao, hình xoay, chevron |
| PowerPoint | 04 Hiệu ứng | Chuyển trang fade/push/wipe, hiệu ứng xuất hiện dần theo cú bấm |
| PowerPoint | 05 Khổ 4:3 + CJK | Khổ 4:3, chữ Trung/Nhật/Hàn, bố cục hai cột |
| PowerPoint | 06 (.ppt), 07 (.odp) | Định dạng cũ / ODF |

Chưa có: tệp macro (.xlsm/.docm/.pptm) — muốn tạo tệp có VBA phải bật "Trust access to the VBA project object model" trong MS Office (thay đổi cài đặt bảo mật, chủ dự án quyết định) hoặc dùng `test/mkoffice.js` (bộ ghi VBA của chính ứng dụng).

## Bổ sung v0.2.0 (07/12/2026) — tệp có macro VBA (tồn đọng v0.1.9)
| Tệp | Nội dung kiểm thử |
|---|---|
| `Excel-10 Macro VBA tinh lai va ham tu dinh nghia.xlsm` | Module1: `Sub TinhLai()` (vòng lặp, `Interior.Color`, `WorksheetFunction.Sum`, `MsgBox`, `Format`) + hàm tự định nghĩa `ThueVAT()` dùng trong ô D9 |
| `Word-10 Macro VBA chen ngay va dem tu.docm` | NewMacros: `Sub ChenNgayVaDemTu()` (`Content.InsertAfter`, `Format(Date)`, `Words.Count`) |
| `PowerPoint-08 Macro VBA tao slide tong ket.pptm` | Module1: `Sub TaoSlideTongKet()` (`Slides.Add`, `Shapes(n).TextFrame.TextRange.Text`) |

Tạo bằng chính Yomi-Office v0.2.0 (`v020\test\mk_macro.py`, Playwright + bản build web), dữ liệu giả lập, không chứa thông tin cá nhân. Đã đọc lại: Excel 3 module (Module1 493 ký tự), Word `NewMacros`, PowerPoint `Module1`.
