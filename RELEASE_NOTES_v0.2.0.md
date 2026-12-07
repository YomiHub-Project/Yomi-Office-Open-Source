# Yomi-Office Open Source v0.2.0 — Ghi chú phát hành

*Ngày phát hành: 07/12/2026 · Bản trước: v0.1.9 (04/12/2026)*

## 1. Tóm tắt
- **Giải quyết hết các hạn chế chính của v0.1.9**: nút nhóm outline (+/−) trong Excel, `IF` với mảng khác kích thước trả `#N/A`, hoạt hình PowerPoint đủ 4 nhóm (xuất hiện, nhấn mạnh, thoát, đường chuyển động), thẻ chi tiết thực thể, bảng tính lớn mở nhanh.
- **Trợ lý A.I chế độ "không đăng nhập" tự gửi câu hỏi** lên trang chat chính thức rồi đưa câu trả lời về khung chat.
- **Bổ sung 10 lệnh quan trọng (P0) còn thiếu so với Microsoft Office 2016** và nhiều lệnh P1 cho Word: In nâng cao, Dán đặc biệt, Định dạng Ảnh, Thành phần Biểu đồ, Trang chiếu Cái, Tùy chọn hiệu ứng chuyển trang, Đầu & Chân trang, thẻ ngữ cảnh Bảng, ô nhập thụt lề/giãn cách, Bình luận Trước/Tiếp.
- Giữ cách chia bộ cài của v0.1.9: **9 APK** Android (Android 6–7, 8–9, 10+ × arm64-v8a, armeabi-v7a, x86_64) và Windows 7/8.1, 10/11, Universal ở dạng **Setup .exe, .msi, portable**, cùng gói **.appxbundle** cho Windows 10 1809 trở lên.

## 2. Tính năng mới so với v0.1.9
| # | Tính năng | Chi tiết |
|---|---|---|
| 1 | **Nút nhóm outline (+/−) trong Excel** | Lề trái cho hàng, lề trên cho cột, nút cấp 1..N ở góc; thu gọn/mở rộng giữ nhóm con; hàng tổng ở dưới/trên; đọc/ghi `outlineLevel`, `collapsed`, `summaryBelow/summaryRight` trong .xlsx; Dữ liệu › Nhóm/Bỏ nhóm |
| 2 | **IF và hàm vô hướng với mảng khác kích thước** | Kết quả lấy kích thước lớn nhất, vị trí thiếu trả `#N/A` như Excel (vd `IF({1,0,1},{10,20},5)` = `{10,5,#N/A}`) |
| 3 | **Thẻ chi tiết thực thể (Entity Card)** | Bấm biểu tượng ▣ ở ô ENTITY hoặc **Ctrl+Shift+F5**: xem trường/giá trị, chèn `=A1.Trường` vào ô bên cạnh |
| 4 | **Hoạt hình PowerPoint đủ 4 nhóm** | Xuất hiện (8), Nhấn mạnh (5), Thoát (5), Đường chuyển động (6); thứ tự phát riêng, Bấm / Cùng lúc / Sau mục trước, thời lượng; Ngăn Hoạt ảnh; đọc/ghi `<p:timing>` |
| 5 | **Tùy chọn hiệu ứng chuyển trang** | Hướng (trái/phải/lên/xuống, ngang/dọc) và tốc độ, đọc/ghi .pptx |
| 6 | **Trang chiếu Cái (Slide Master)** | Nền, phông, màu tiêu đề, chân trang, số trang, logo; áp cho mọi trang |
| 7 | **A.I tự gửi câu hỏi lên web (không đăng nhập)** | WebView ẩn nạp trang chat chính thức (ChatGPT, Copilot, Grok, Gemini, Claude, DeepSeek, AI Hay), điền câu hỏi, chờ câu trả lời rồi đưa về khung chat. Khi trang đòi đăng nhập, hiện captcha hoặc đổi giao diện: báo cho người dùng và mở trang chat. **Không vượt captcha.** |
| 8 | **In nâng cao** | Phạm vi trang (`1-3,5`, trang hiện tại, chỉ lẻ/chẵn), 1/2/4/6/9 trang mỗi tờ, hướng dẫn in 2 mặt thủ công |
| 9 | **Dán đặc biệt (PowerPoint)** | Giữ định dạng nguồn, Dùng chủ đề đích, Dán dạng ảnh, Chỉ văn bản |
| 10 | **Định dạng Ảnh** | Cắt theo lề/tỉ lệ/hình, Nén ảnh, Xóa nền đơn giản, Đổi ảnh, Đặt lại, Kích thước khóa tỉ lệ |
| 11 | **Thành phần Biểu đồ + Bố cục Nhanh** | Tiêu đề trục, đường lưới, nhãn dữ liệu, đường xu hướng tuyến tính; 5 bố cục nhanh; lưu vào .xlsx |
| 12 | **Word: Đầu & Chân trang** | Trang đầu khác, chẵn/lẻ khác, Liên kết phần trước, khoảng cách từ mép; hiển thị trên từng trang; đọc/ghi .docx |
| 13 | **Word: thẻ ngữ cảnh Bảng** | Gộp/tách ô, chia bảng, AutoFit, lặp hàng tiêu đề, căn 9 hướng, hướng chữ, công thức bảng, 7 kiểu bảng |
| 14 | **Word: lệnh P1** | Ô nhập thụt lề (cm) và giãn cách (pt), Bình luận Trước/Tiếp, Ngăn Kiểu, Tham chiếu chéo, Bộ kiểu tài liệu, Căn/Xoay/Nhóm đối tượng, Chú thích + Danh mục Hình/Bảng, 4 chế độ Theo dõi thay đổi |
| 15 | **Bảng tính lớn (> 6 MB) mở bằng giao diện Web** | Mở thẳng bằng giao diện Web thay vì engine Native (rất chậm với tệp lớn); tắt bằng cài đặt `largeSheetEngine` |
| 16 | **Tệp macro trong `Test Office Public`** | `Excel-10 Macro VBA tinh lai va ham tu dinh nghia.xlsm`, `Word-10 Macro VBA chen ngay va dem tu.docm`, `PowerPoint-08 Macro VBA tao slide tong ket.pptm` |
| 17 | **Tự kiểm tra (#selftest) mở rộng** | 77 mục (thêm 9 mục v0.2.0 và 12 mục Word) |

## 3. Lỗi đã sửa
1. Hàng/cột chỉ có mức nhóm (không có ô hoặc độ cao riêng) **bị mất nhóm khi lưu .xlsx**.
2. PowerPoint: v0.1.9 **đổi chỗ đối tượng** theo thứ tự hiệu ứng làm sai thứ tự lớp; tùy chọn "Bắt đầu" lưu chữ thay vì mã nên trình chiếu bỏ qua.
3. PowerPoint: **hình bo góc (`roundRect`) có chữ không tô nền** (bị đổi thành hộp văn bản); đọc thêm màu theo chủ đề `accent1–6`, `bg1`, `tx1`.
4. Biểu đồ không có tiêu đề **lấy nhầm tiêu đề trục** làm tiêu đề biểu đồ.
5. A.I chế độ Web: đoạn văn đang chọn không bao giờ được gửi kèm câu hỏi.
6. Bộ cài Windows (Setup.exe, .msi, gỡ cài đặt) **tự đóng ứng dụng, `soffice.bin` và WebView2** trước khi ghi/xóa tệp, tránh lỗi 1603.
7. `version.json` có mục cho bản **Universal** để tự cập nhật đúng bộ cài.
8. Kiểm thử máy thật: quay video bằng `adb screenrecord` từng đoạn rồi ghép, không còn ra tệp 0 MB.

## 4. Kiểm thử
### Android
| Thiết bị | Bộ cài | Kết quả |
|---|---|---|
| Samsung Galaxy Note 9 (Android 10, arm64, máy thật) + DeX + màn hình TV | Android10plus-arm64-v8a | **39/39**: mở 23/23 tệp thử, DeX desktop, màn hình phụ TV, không văng, video 1,2 MB |
| Note 9, thử lại với APK cuối (có mục 15) | Android10plus-arm64-v8a | Tự kiểm tra 77/77, mở 6/6 tệp; bảng tính .xlsm 15 MB mở bằng giao diện Web, hiển thị đúng (bài kiểm cũ chỉ chờ cửa sổ Native nên báo lỗi, đã sửa bài kiểm) |
| Emulator Android 6.0 (API 23) | Android6-7-x86_64 | **21/21**: tự kiểm tra 77/77, mở 8/8 tệp, không văng; thử lại với APK cuối **17/17** |
| Emulator Android 14 (API 34) + màn hình TV | Android10plus-x86_64 | **22/22**: tự kiểm tra 77/77, mở 6/6 tệp, màn hình phụ TV, không văng |

### Giao diện (Chromium 158, Chrome, Edge)
| Hạng mục | Kết quả |
|---|---|
| Tự kiểm tra `#selftest` | **77/77** |

### Windows
| Hạng mục | Kết quả |
|---|---|
| Đủ bộ cài | **25/25** tệp Windows (5 bản × Setup.exe/.msi/portable, Universal × 3, `.appxbundle`, `DevCert.cer`); ARM64 đúng `WebView2Loader` arm64 |
| Cài / chạy / gỡ Win7–8.1 x86, x64 và Win10–11 x86, x64 | **Đạt 20/20**: portable chạy đúng 0.2.0; `.msi` cài + gỡ (exit 0); Setup.exe `/S` cài, di trú khóa cũ, gỡ `--uninstall /S` sạch |
| Tự kiểm tra `#selftest` (Chrome headless, bản Windows) | **77/77** |
| Chuyển DOCX → PDF bằng LibreOffice, quét tệp Office trên máy, A.I web (WebView2 158) | Đạt |
| `.appxbundle` | Ký bằng chứng chỉ tự ký `CN=OfficeOpenSourceDev` (cài `DevCert.cer` trước) |

Bản ARM64 và Universal được kiểm tra đủ tệp và đúng kiến trúc; chưa cài thử tự động trong lượt này (máy kiểm thử là x64).

## 5. Hạn chế đã biết
- Sửa chung thời gian thực với Google Drive / OneDrive và tab "Được chia sẻ với tôi" cần OAuth Client ID riêng của chủ dự án.
- A.I chế độ không đăng nhập phụ thuộc giao diện trang chat; khi trang đổi giao diện, ứng dụng mở trang chat để dùng trực tiếp. Không hỗ trợ vượt captcha.
- WPS Office và MathType là phần mềm đóng nguồn: chỉ có tính năng tương đương bằng mã nguồn mở. AirDrop là giao thức riêng của Apple (dùng Quick Share / chia sẻ LAN).
- Gói `.appxbundle` ký bằng chứng chỉ tự ký: cài `DevCert.cer` trước. Windows 7 không chạy được `.appxbundle` và không có bản ARM.
- Bảng tính > 6 MB mở bằng giao diện Web; nếu chọn engine Native (`largeSheetEngine`), tệp vẫn mở chậm như v0.1.9.

## 6. Tải về
Xem bảng tải trong README hoặc mục **Assets** của Release này. Kiểm tra tính toàn vẹn bằng `SHA256_v0.2.0.md`.
