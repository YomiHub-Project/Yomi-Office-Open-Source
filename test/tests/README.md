# Kiểm thử Yomi-Office Open Source v0.1.8

Thư mục này lưu bằng chứng kiểm thử (ảnh chụp màn hình, video, nhật ký) của bản **v0.1.8**.
*English: test evidence (screenshots, videos, logs) for release v0.1.8. Personal data has been removed — see "Privacy" below.*

## Tóm tắt kết quả

| Nền tảng | Môi trường | Kết quả | Ghi chú |
|---|---|---|---|
| Android 6.0 (API 23) | Emulator x86_64 | 19/19 đạt | Có video (giữ nội bộ) |
| Android 14 (API 34) | Emulator x86_64 | 22/23 đạt | Lỗi còn lại: emulator không tạo được màn hình phụ (multidisplay), không phải lỗi ứng dụng |
| Android 10 – Galaxy Note 9 | Thiết bị thật arm64 | 37/39 đạt · selftest 49/49 · mở 23/23 tệp thử | 2 lỗi đều do kịch bản kiểm thử (dò TV và quay video bằng scrcpy) |
| Windows 7–8.1 / 10–11 (x64, x86, ARM64) | Máy Windows | 30 PASS / 9 FAIL | Phần lớn FAIL là bước chụp màn hình tự động qua trình duyệt headless; chi tiết ở `logs/windows_qa_report.md` |
| Website (GitHub Pages) | Edge headless 1366px & 390px | 8/8 trang hiển thị | `website/` |

Hạn chế đã biết: tệp Excel lớn mở bằng engine Native trên Note 9 mất hơn 35 giây (`android/device-note9/manual/manual_10_t18_xlsx_35s.png`).

## Cấu trúc

```
test/tests/
├── android/
│   ├── device-note9/          ảnh tự động trên Galaxy Note 9 (trang chủ, quét thiết bị, A.I, selftest, DeX, TV)
│   │   └── manual/            ảnh kiểm thử thủ công (Word, Excel, PowerPoint, PDF, MathType, CamScanner, cài đặt A.I, Free Claude Code, cập nhật, DeX, chia sẻ nhanh)
│   ├── emulator-android6/     ảnh trên emulator Android 6
│   ├── emulator-android14/    ảnh trên emulator Android 14 (gồm lần chạy TV)
│   ├── branding/              xem trước biểu tượng và logo mới
│   └── videos/                3 video kiểm thử thủ công trên Note 9
├── windows/screenshots/       bộ cài portable / msi / setup cho từng phiên bản Windows và các màn hình chính
├── website/                   8 trang VI/EN, bản desktop và mobile
└── logs/                      nhật ký kiểm thử đã làm sạch
```

## Quyền riêng tư (Privacy)

Các bước kiểm thử dùng tài liệu Office thật của người dùng. Trước khi đưa lên đây, các nội dung sau đã được loại bỏ:

- **Không đăng** ảnh chụp và ảnh so sánh (Yomi vs MS Office) của 23 tài liệu thử, vì chúng hiển thị nội dung tài liệu thật.
- **Không đăng** video quay toàn màn hình Windows và các video tự động mở tài liệu thử trên emulator/Note 9. Các tệp này được giữ nội bộ.
- Video thủ công: làm mờ các khung hình hiện ngăn kéo ứng dụng của điện thoại và vùng nội dung tài liệu.
- Ảnh `manual_09d_quick_share.png`: làm mờ phần đầu thư của tài liệu.
- Nhật ký: tên tài liệu đổi thành `test-doc-01` … `test-doc-23`; số serial thiết bị, tên người dùng/đường dẫn máy, tên máy, email, địa chỉ IP nội bộ và danh sách ứng dụng cài trên điện thoại đã bị xoá hoặc thay bằng `<…>`.

Nếu phát hiện dữ liệu cá nhân còn sót, vui lòng mở Issue để được gỡ.
