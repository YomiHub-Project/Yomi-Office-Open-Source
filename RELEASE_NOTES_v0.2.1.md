# Yomi-Office Open Source v0.2.1 — Ghi chú phát hành

*Ngày phát hành: 26/12/2026 · Bản trước: v0.2.0 (07/12/2026)*

## 1. Nên cập nhật ngay nếu đang dùng v0.2.0
Khi **lưu từ giao diện chỉnh sửa Web**, v0.2.0 có thể làm mất nội dung của tệp gốc:

| Ứng dụng | v0.2.0 làm mất khi lưu | v0.2.1 |
|---|---|---|
| Word | ảnh vừa chèn, hộp chữ, hình, biểu đồ, phương trình, kiểu, đánh số nhiều cấp, ngắt phần, đầu/chân trang riêng từng phần, nét vẽ tay | Lưu vào chính gói .docx gốc, chỉ ghi lại đoạn đã sửa |
| Excel | chủ đề, phông mặc định, chữ nhiều kiểu trong một ô, mật khẩu bảo vệ, kiểu có tên, định dạng biểu đồ, hình khối, PivotTable | Lưu vào chính gói .xlsx/.xlsm gốc, phần không sửa giữ nguyên từng byte |
| PowerPoint | biểu đồ, ghi chú, chú thích, âm thanh/video, nền, mẫu trang, nhóm hình, phương trình | Lưu vào chính gói .pptx gốc |

Ngoài ra trong Excel v0.2.0, hoàn tác cả sổ hoặc bản tự lưu có thể thiếu các trang chưa mở. Lỗi này đã sửa. Với tệp quan trọng từng lưu đè bằng v0.2.0, nên so lại với bản sao lưu cũ.

## 2. Tính năng nay mới hoạt động thật
Bốn mục sau có nút trong v0.2.0 nhưng chưa chạy đúng, nay được viết lại:
1. **Solver**: tuyến tính, số nguyên, phi tuyến; báo vô nghiệm hoặc không bị chặn.
2. **Lịch sử phiên bản**: tạo, xem bản sao, khôi phục.
3. **Thuộc tính tài liệu và xóa thông tin cá nhân** trước khi gửi tệp.
4. **Tự động sửa lỗi khi gõ** và danh sách tự động trong Word.

**Chế độ Diễn giả hai màn hình** (trước đây chỉ có ghi chú mẫu) nay chiếu trang thật ra TV, máy chiếu hoặc màn hình phụ; màn hình chính hiện trang kế tiếp, ghi chú, đồng hồ, màn đen, bút laser. **Bàn rê chuột ảo** nay điều khiển con trỏ thật (bấm, bấm đúp, chuột phải, kéo, cuộn).

## 3. Tính năng mới
**Dùng chung:** SmartArt (8 kiểu); Đọc to văn bản; hợp nhất hình, sửa điểm uốn, hình tự do; mực thành hình, khoanh vùng chọn nét, phát lại nét, thước kẻ vẽ; Ngăn Chọn; Ngăn Bảng tạm nhiều mục; dòng chữ ký; kiểm tra tương thích; công tắc Tự động lưu và thanh truy cập nhanh trên thanh tiêu đề.

**Word:** phong bì, nhãn, trộn thư điện tử (.eml); khối địa chỉ, quy tắc Nếu/Thì, khớp trường; nguồn và trích dẫn APA/IEEE/MLA/Chicago; chú thích cuối tài liệu; đánh số dòng, gạch nối từ; hiệu ứng chữ; chèn nội dung từ tệp; 12 khổ giấy và khổ tùy chỉnh; dạng xem Dàn bài, Bản nháp, Tập trung; chia đôi cửa sổ, xem song song.

**Excel:** 8 kiểu biểu đồ mới (radar, cổ phiếu, tần suất, hộp, treemap, sunburst, thác nước, phễu); hộp kiểm trong ô; Slicer và Dòng thời gian; Lọc nâng cao; lấy dữ liệu từ Web; quản lý liên kết sổ làm việc; Trình quản lý Kịch bản, Bảng dữ liệu, Dạng xem Tùy chỉnh; Ô tiêu điểm; ảnh nền trang tính; tỷ lệ in theo phần trăm; căn, nhóm đối tượng.

**PowerPoint:** Thu phóng trang và Thu phóng tóm tắt; Album ảnh; Sao chép hiệu ứng, đổi thứ tự, độ trễ; Dạng xem Dàn bài; đường gióng và lưới; Thay phông toàn bài; hiệu ứng bóng, phát sáng; cột, hướng chữ; so sánh hai bài; trình chiếu tùy chỉnh, diễn tập thời gian; âm thanh và video.

## 4. Tốc độ và kích thước
| Việc | v0.2.0 | v0.2.1 |
|---|---|---|
| Tính lại sổ 6,5 MB, 51 trang | hơn 45 giây | khoảng 2,7 giây |
| Mở sổ .xlsm 15,8 MB, hơn 100 trang | 46 giây (đo trên bản đang phát triển) | 28 giây |

Đo bằng Chromium trên máy Windows x64. Excel nay chỉ tính lại các ô bị ảnh hưởng.

## 5. Lỗi khác đã sửa
- Ảnh, hình, biểu đồ, bảng, chú thích và vùng tên trong Excel đi theo khi chèn/xóa hàng cột hoặc đổi tên trang.
- Công thức tham chiếu 3D và bảng nằm trên trang chưa mở cho kết quả đúng.
- SUMIFS, SUMIF với điều kiện là ô trống, số dạng văn bản hoặc mã số có số 0 đứng đầu.
- **Sổ có `LET`, `LAMBDA`, `MAP`, `REDUCE`… do ứng dụng lưu không mở được bằng Microsoft Excel.** Nay mở được và cho cùng kết quả. Công thức kiểu `=SUM(IF(A1:A6>2,A1:A6))` được lưu đúng dạng công thức mảng (trước đây Excel tính ra 0).
- Hỗ trợ toán tử `@` và tham chiếu vùng tràn `A1#`.
- `ISNUMBER(SEARCH(…))` trả về `FALSE` khi không tìm thấy (trước đây `#VALUE!`); `YEARFRAC` nhận ô trống và ngày dạng chữ dd/mm/yyyy.
- Nút menu ☰ và lề trang hiện đúng trên máy có WebView cũ (Android 6 đến 9 chưa cập nhật WebView).
- "Chèn ô / Xóa ô" và lệnh Insert/Delete trong macro nay dời cả công thức, ô gộp, định dạng có điều kiện, bảng và vùng tên. Trước đây macro chèn hàng không chỉnh công thức.
- Biểu đồ đường do ứng dụng tạo bị mất nét nối trong trình xem LibreOffice.
- Phương trình trong PowerPoint hiện dạng chữ dễ đọc (thay cho mã LaTeX) ở phần mềm không vẽ được phương trình Office.
- Ô giữ chỗ trống không còn hiện chữ "Bấm để thêm…" khi trình chiếu.

## 6. Kiểm thử
| Nơi thử | Kết quả |
|---|---|
| Samsung Galaxy Note 9 (Android 10, có DeX) | 35 đạt, 0 lỗi |
| Máy ảo Android 6 / Android 10 / Android 14 | 32 / 32 / 35 đạt, 0 lỗi |
| Windows 11 x64: cài, chạy, gỡ các bản Win7-8.1, Win10-11 (x86, x64) và Universal | 25 đạt, 0 lỗi |
| Tự kiểm tra trong ứng dụng, trên từng nơi ở trên | 133/133 |
| Công cụ PDF với tệp thật: ghép, PDF sang ảnh, trích ảnh, ảnh sang PDF, OCR tiếng Việt | Đạt |
| 23 tài liệu thật, mở cạnh Microsoft Office 16 | 22 tệp khớp ở phần đầu; 1 tệp xem mục 7 |

Chưa thử được trên máy thật: Windows 7, Windows ARM64, TV (chỉ mô phỏng màn hình phụ). Video và ảnh nằm trong thư mục `docs`.

## 7. Hạn chế đã biết
- Chưa có: nhúng phông vào tệp, nhúng đối tượng OLE mới, chuyển chữ viết tay thành công thức, trình quản lý Bổ trợ, mô hình 3D. Đối tượng loại này có sẵn trong tệp vẫn được giữ khi lưu.
- Sau khi khôi phục bản tự lưu do ứng dụng bị tắt đột ngột, lần lưu đầu ghi lại cả gói tệp thay vì giữ nguyên gói gốc.
- Trình xem Native (LibreOffice) không mở được một số bảng tính rất nặng; ứng dụng chuyển sang khung chỉnh sửa Web. Ô dùng hàm VBA tự viết hiện `#VALUE!` trong trình xem này, mở bằng Chỉnh sửa thì tính đúng.
- PowerPoint trên Windows: thu nhỏ cửa sổ sau khi mở thì trang chiếu chưa tự co lại, cần chỉnh thu phóng.
- Sửa chung thời gian thực và tab "Được chia sẻ với tôi" cần OAuth Client ID riêng của chủ dự án.
- A.I không đăng nhập phụ thuộc giao diện trang chat; không vượt captcha.
- WPS Office, MathType là phần mềm đóng nguồn, AirDrop là giao thức riêng của Apple: chỉ có tính năng tương đương.
- `.appxbundle` ký bằng chứng chỉ tự tạo (cài `DevCert.cer` trước), cần Windows 10 1809 trở lên. Windows 7 không có bản ARM.

## 8. Tải về
Xem bảng tải trong README hoặc mục **Assets**. Kiểm tra tính toàn vẹn bằng `SHA256_v0.2.1.md`.
