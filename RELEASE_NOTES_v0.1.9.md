# Yomi-Office Open Source v0.1.9 — Ghi chú phát hành

*Ngày phát hành: 04/12/2026 · Bản trước: v0.1.8 (25/11/2026)*

## 1. Tóm tắt
- **Excel mạnh hơn và mở tệp thật đúng hơn**: thêm 13 hàm mới của Excel 365, đọc/ghi **Bảng Excel (Table)**, sửa một loạt lỗi làm tệp .xlsx/.xlsm hiển thị khác Microsoft Office.
- **Menu ứng dụng gọn hơn**: ẩn dưới nút ☰ ở góc trên bên trái, bấm mới mở ra.
- Giữ cách chia bộ cài của v0.1.8: **9 APK** Android (Android 6–7, 8–9, 10+ × arm64-v8a, armeabi-v7a, x86_64) và Windows 7/8.1, 10/11 ở dạng **Setup .exe, .msi, portable** cùng gói **.appxbundle** cho Windows 10/11.

## 2. Tính năng mới so với v0.1.8
| # | Tính năng | Chi tiết |
|---|---|---|
| 1 | **IMPORTTEXT, IMPORTCSV** | Nhập tệp TXT/TSV/CSV (đường dẫn trên máy hoặc URL) thành mảng tràn; tự nhận dấu phân cách, bỏ/lấy hàng (kể cả số âm), mã hóa UTF-8/UTF-16 |
| 2 | **Kiểu dữ liệu tự tạo: ENTITY + hàm dấu chấm** | `=ENTITY("Ada","Team","Design")`, `=A2.Team`, `=A2.SetFields("Team","Research")`, `.RemoveFields`, `.SetEntityText`, `.GetFields`, `.GetFieldNames`, `.GetFieldValues`, `.HasField`, `.SetIcon` |
| 3 | **FORMATNUMBER / .SetNumberFormat** | Gắn định dạng số ưu tiên vào chính con số — khác TEXT, kết quả vẫn là số (SUM, so sánh dùng được) |
| 4 | **Bảng Excel (Table)** | Đọc và ghi bảng trong .xlsx/.xlsm; công thức `Table1[Cột]`, `Table1[[#This Row],[Cột]]`, `[@Cột]`, `[#All]`, `[#Totals]` |
| 5 | **Menu ☰** | Menu ứng dụng (Trang chủ, Word, Excel, PowerPoint, PDF, MathType, Mở, Quét, Đọc sách, DeX, A.I, Tùy chọn) ẩn dưới nút ☰; bấm nền mờ, chọn mục hoặc Esc để đóng |
| 6 | **Tự kiểm tra (#selftest) mở rộng** | 56 mục; thêm các mục v0.1.9: phiên bản, menu ☰, IMPORTTEXT/IMPORTCSV, ENTITY/hàm dấu chấm, bảng Excel khứ hồi .xlsx, IF mảng + tên bảng, phương trình OMML, hiệu ứng PowerPoint |

## 3. Lỗi đã sửa
1. **Công thức dùng chung (shared formula) trong tệp .xlsx bị sai tham chiếu** — ví dụ `R12` thành `R12R13` → `#NAME?` (lỗi có từ các bản trước); cũng ảnh hưởng sao chép/kéo điền công thức.
2. **Mọi công thức tham chiếu Bảng Excel ra `#REF!`** vì trước đây không đọc định nghĩa bảng trong tệp; lưu lại cũng làm mất bảng.
3. `Table1[[#This Row],[Cột]]` bị hiểu nhầm "#This Row" là tên cột.
4. **Vùng cố định (Freeze Panes) sai** khi cột/hàng đầu bị ẩn — mất chữ tiêu đề cột và hàng đánh số ở vùng cố định (so sánh với MS Office, mục 29 của bản trước).
5. Nút/hình nằm trong **cột ẩn** vẫn hiện và đè lên ô khác (vd nút "Bộ Lọc").
6. Công thức lấy dữ liệu từ **sheet nạp chậm** (sheet đứng sau các sheet ẩn) hiển thị rỗng khi mới mở tệp.
7. Tên sheet có dấu chấm (vd `'BM00.Project'!A6`) mất dấu nháy khi dịch công thức.
8. Nối chuỗi với thực thể trả `#VALUE!` đúng như Excel (dùng VALUETOTEXT để lấy văn bản).
9. `IF` với điều kiện là mảng nằm trong `SUM` (vd `SUM(IF({1,2,3,4}>2,{1,2,3,4}))`) trả 0 → nay đúng như Excel.
10. Tên bảng đứng một mình (`ROWS(Table1)`, `SUM(Table1)`) báo `#NAME?` → nay là vùng dữ liệu của bảng.
11. **Phương trình trong Word (OMML) không hiển thị** → nay vẽ bằng KaTeX (cùng bộ vẽ với MathType); lưu lại thành đối tượng phương trình thay vì chữ thường.
12. **Hiệu ứng xuất hiện trong PowerPoint bị mất khi mở/lưu .pptx** → nay đọc và ghi được (Fade, Fly In, Zoom, Bounce, Wheel); tệp lưu ra theo đúng thứ tự phần tử chuẩn để MS PowerPoint không báo sửa tệp.
13. Windows: khóa gỡ cài đặt đổi từ `OfficeOpenSource` sang `YomiOfficeOpenSource` (tự di trú, gỡ sạch bản cũ); `#selftest` đọc được trên Windows.
14. Script build: tìm thư viện dùng chung đúng chỗ; dừng build Android khi build giao diện lỗi; khóa chống chạy hai bản build cùng lúc.

## 4. Kiểm thử
### Android
| Thiết bị | Bộ cài | Kết quả |
|---|---|---|
| Samsung Galaxy Note 9 (Android 10, arm64, máy thật) | Android10plus-arm64-v8a | **35/36**: tự kiểm tra 56/56, mở 23/23 tệp thử, quét được 105 tệp, DeX desktop, không văng. Mục lỗi duy nhất: công cụ quay màn hình scrcpy ra tệp rỗng (lỗi của công cụ quay, không phải của ứng dụng). |
| Emulator Android 6.0 (API 23) | Android6-7-x86_64 | **21/21**: tự kiểm tra 56/56, mở 8/8 tệp, không văng |
| Emulator Android 14 (API 34) + màn hình TV | Android10plus-x86_64 | **22/22**: tự kiểm tra 56/56, mở 6/6 tệp, màn hình phụ TV, không văng |

### Windows
| Hạng mục | Kết quả |
|---|---|
| Cài / gỡ Windows 7–8.1 x86 và x64 (Setup.exe `/S`, `.msi`, portable) | **Đạt 10/10**: đúng phiên bản 0.1.9, khóa gỡ cài đặt mới `YomiOfficeOpenSource`, gỡ sạch cả khóa cũ |
| Bộ cài Windows 10–11 x86 / x64 / ARM64, Universal | **Đạt**: cài / gỡ sạch `.msi` (x64, x86, ARM64, Universal) và Setup.exe `/S` (di trú khóa cũ, `--uninstall /S`); ARM64 đúng kiến trúc; đủ 25/25 bộ cài |
| Menu ☰, ENTITY / hàm dấu chấm, IMPORTCSV | Đạt (đối chiếu ảnh màn hình) |
| Mở 23 tệp thử cạnh MS Office 16 | **23/23** mở được (4 tệp chậm ở đợt 1 do máy đang build, mở lại khi máy rảnh trong 2,7–7 giây) |
| Chuyển đổi DOCX → PDF bằng LibreOffice, quét tệp Office trên máy | Đạt |
| Tự kiểm tra `#selftest` trên Windows 10–11 x64 | **56/56** |
| Bộ tài liệu thử công khai | **4/4**: Excel-03 `ROWS(Table1)` = 8, Excel-06 ô đếm = 34/34, Word-06 hiện 2 phương trình (KaTeX), PowerPoint-04 chuyển trang fade/push/wipe + hiệu ứng xuất hiện |
| `.appxbundle` | Ký đúng chứng chỉ `CN=OfficeOpenSourceDev` (khớp `DevCert.cer`); cài thử cần quyền quản trị (UAC) nên chưa cài tự động được |

### Bộ tài liệu thử công khai
Từ bản này có thư mục `Test Office Public` (25 tệp Word/Excel/PowerPoint giả lập, gồm cả .doc/.xls/.ppt/.odt/.ods/.odp) để chụp ảnh và quay video kiểm thử mà không lộ dữ liệu thật. Tạo lại bằng `test/mk_public_testset.py`.

## 5. Hạn chế đã biết
- Sửa chung thời gian thực với Google Drive / OneDrive và tab "Được chia sẻ với tôi" cần OAuth Client ID riêng của chủ dự án.
- WPS Office và MathType là phần mềm đóng nguồn: chỉ có tính năng tương đương bằng mã nguồn mở. AirDrop là giao thức riêng của Apple (dùng Quick Share / chia sẻ LAN).
- Gói `.appxbundle` ký bằng chứng chỉ tự ký: cài `DevCert.cer` trước. Windows 7 không chạy được `.appxbundle` và không có bản ARM.
- Bảng tính rất lớn (> 6 MB) mở bằng engine Native vẫn chậm. Bản này hiện đồng hồ đếm giây và cho chọn **Mở bằng Web** (Android sau 8 giây; Windows có nút Hủy / Mở bằng Web), không còn treo ở "Đang mở…".
- Nút nhóm (outline +/−) ở lề trái bảng tính chưa vẽ; hàng/cột nhóm vẫn ẩn/hiện đúng theo tệp.
- `IF` với các mảng khác kích thước chưa trả `#N/A` ở phần thừa như Excel.
- Thứ tự hiệu ứng PowerPoint khi trình chiếu theo thứ tự đối tượng; các hiệu ứng nhấn mạnh/thoát (emphasis/exit) và đường chuyển động chưa hỗ trợ.
- Hàm dấu chấm: biểu tượng `.SetIcon` hiển thị dạng ký tự; thẻ chi tiết (card) của thực thể chưa có.

## 6. Tải về
Xem bảng tải trong README hoặc mục **Assets** của Release này. Kiểm tra tính toàn vẹn bằng `SHA256_v0.1.9.md`.
