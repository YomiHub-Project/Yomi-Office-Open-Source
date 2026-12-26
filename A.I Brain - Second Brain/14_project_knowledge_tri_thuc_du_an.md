# 14 — Tri thức dự án

- **Mục tiêu:** bộ ứng dụng văn phòng mã nguồn mở, chạy ngoại tuyến, mở và lưu tệp Microsoft Office mà không làm hỏng tệp.
- **Hai engine:** Web (`src\src`, chỉnh sửa) và Native (LibreOffice: hiển thị đúng, chuyển đổi). Bảng tính trên 6 MB mở bằng Web.
- **Phiên bản nền thấp nhất là Android 6 (Chrome 44) và Windows 7**: không dùng cú pháp mới ngoài phần Babel chuyển được; không regex lookbehind.
- **Nguồn yêu cầu:** hai Google Sheet của chủ dự án (Project GitHub; Project - Office Open Source Project với 33 mục *Office Feature Check*), GitHub Issues, tài liệu này.
- **Quyết định đã chốt:** 9 APK (3 mức Android × 3 CPU); Windows 7–8.1 x86/x64, Windows 10–11 x86/x64/ARM64, Universal × Setup/.msi/portable; `.appxbundle` chỉ cho Windows 10 1809+; A.I web không vượt captcha; Free Claude Code chỉ nối qua HTTP (AGPL); không dùng repo bẻ khóa, khai thác, xóa watermark, thư viện thương mại.
- **Cần chủ dự án mới làm được:** sửa chung thời gian thực (OAuth Client ID riêng), chứng chỉ ký thương mại, chụp ảnh TV thật.
- **Riêng tư:** `Test Office` là tài liệu thật, chỉ dùng nội bộ. Bằng chứng công khai chỉ dùng `Test Office Public`. Không đưa số serial, đường dẫn người dùng, email, tên tài liệu lên repo.
