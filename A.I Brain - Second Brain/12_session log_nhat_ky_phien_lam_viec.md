# 12 — Nhật ký phiên làm việc

## 25/11/2026 — v0.1.8 (Claude + Google Antigravity /swarm)
- Chủ dự án chốt: repo `YomiHub-Project/Yomi-Office-Open-Source`; Android chia CPU × phiên bản (9 APK); Windows: Win7–8.1 (x64/x86) + Win10–11 (x64/x86/ARM64) × (exe, msi, portable) + appxbundle.
- Claude: đổi tên → Yomi-Office Open Source; Cập nhật phần mềm thêm GitHub Releases; Free Claude Code; quét tệp Office (#28, sửa lỗi chưa từng được nối); 9 APK; selftest v018; A.I Brain.
- Antigravity: robocopy v017→v018, tải logo, `ref-sync` (git), `win-dev` (Windows, MSI, appxbundle, A.I native, `/api/scan_office`).
- (Phiên ghi tiếp kết quả build/kiểm thử/phát hành bên dưới.)
- 16:47 phiên Claude mới tiếp quản (phiên trước dừng giữa chừng). Trạng thái 16:51: Android xong 9 APK + kiểm thử (emu A6 19/19, A14 16/16, Note 9 37/39 — 2 lỗi do script); GitHub đã đẩy mã nguồn `9945e17` + tạo Release v0.1.8, job 070 đang tải 17 tệp; Windows 9/16 tệp.
- 16:55 giao Antigravity mục 8 (`YEU_CAU_antigravity.md`): xong Win10-11 x64/ARM64 + appxbundle, đóng gói lại các bản có `licenses.txt` cũ, ghi `coord\WIN_DONE.txt`, kiểm thử Windows + so sánh 23 tệp với MS Office. Antigravity ước tính: build xong ~17:45–17:55, so sánh MS Office ~18:00–18:10, đóng gói lại thêm ~55 phút.
- Job `090_after_win_publish` (Claude) chờ `WIN_DONE.txt` + `070_publish.done` rồi tự chạy `make_manifest_v018.ps1` + `publish_v018.ps1` (đẩy GitHub đợt 2, bổ sung tệp còn thiếu, cập nhật README).
- Bài học: runner có lúc chạy trùng 1 job → sinh `.done` + log rỗng ngay lập tức trong khi tiến trình thật vẫn chạy; kiểm tra bằng `Win32_Process` CommandLine thay vì tin `.done`.
- 17:04 chủ dự án yêu cầu đẩy ngay phần đã xong: job 093 → commit `4ccaccb`, Release 20/20 tệp (2.96 GB). `publish_v018.ps1` thêm `-MinAgeSec`, cập nhật nội dung Release.
- 17:26 kiểm tra theo lịch: Windows build nhanh hơn dự kiến — đã có Win10-11 x64 (.msi), ARM64 (3 tệp), Universal (3 tệp); Antigravity đang đóng gói lại Win7-8.1 x86 (licenses) + appxbundle. Chưa có `WIN_DONE.txt`; chưa kiểm thử Windows; job 090 vẫn chờ.
- 18:42 Antigravity xong Windows (`WIN_DONE.txt`). 18:47 job 090 dừng vì trùng tên `.appxbundle`/`DevCert.cer` ở 2 thư mục → publish/manifest giờ bỏ bản trùng cùng dung lượng. 19:03 job 094 mất mạng; 19:07 job 095 push `255c666`, đang tải bộ cài (mạng ~0.34 MB/s). Bài học: cầu nối Claude ↔ máy và mạng GitHub cùng rớt khi mạng nhà chập chờn; curl không có `--max-time` nên job có thể treo — chạy lại an toàn (bỏ qua tệp đã đủ).
- 19:46 chủ dự án quyết định: sai khác hiển thị so với MS Office (mục 29) → v0.1.9; tạo `v018\coord\BACKLOG_v0.1.9.md`, báo Antigravity (YEU_CAU #11), cập nhật RELEASE_NOTES (hạn chế + kết quả Windows). Publish: `.appxbundle` 691 MB đang tải (~0.7 MB/s); job 098 chờ sau 095 để so SHA-256 (`digest`) và tải lại bản đóng gói lại cùng dung lượng.
- 20:15 Kiểm thử Windows lượt 2 (Antigravity): portable/.msi/Setup.exe 4/4 mỗi loại; 21/23 tệp mở cạnh MS Office; selftest Windows chưa xác nhận (script). Claude xem ảnh UI 05–09: PDF/MathType/CamScanner/A.I hiển thị đúng. Bài học: không tin nhãn PASS/FAIL của script — mở ảnh kiểm tra (md5 trùng nhau = chụp cùng 1 màn hình). Publish: 7/31 lúc 20:11, mạng ~0.2 MB/s.
- 20:33 **Release v0.1.8 hoàn tất**: 31 tệp (9 APK, 5 edition Windows + Universal × Setup/.msi/portable, .appxbundle, DevCert.cer, version.json, SHA256), SHA-256 khớp 28/28 (so trường `digest` GitHub). Bài học: so dung lượng không đủ — bản đóng gói lại có thể cùng dung lượng; luôn so `digest`.

## 27/11/2026 — Website Yomi-Office (Claude × Antigravity)
- Đặc tả `v018\coord\WEBSITE_SPEC.md`; repo clone tại `<gốc dự án>\website\Yomi-Website`, thư mục `yomi-office/` (vi) + `yomi-office/en/`; WordPress export bằng `tools/wp_inline_office.py`.
- Antigravity làm 7 trang + export trong ~5 phút; Claude rà soát, sửa câu "100% offline", push `770b6de`. Bài học: commit repo này bằng git của GitHub Desktop (autocrlf=true) và chỉ `git add` đúng đường dẫn — git trong máy ảo thấy hàng loạt tệp "M" chỉ vì CRLF.
- WordPress.com chặn trình duyệt của Antigravity bằng trang chống bot → cần chủ dự án qua bước kiểm tra/đăng nhập, hoặc dùng WordPress connector.
- 09:41 **8 trang WordPress xong** qua WordPress.com MCP (người dùng kết nối connector): nhập 1 tệp WXR thay vì gửi từng trang (mỗi trang 20–58 KB). Bài học: (1) ngày giờ `wp:post_date` trong WXR tính theo múi giờ site (UTC) — giờ VN sẽ thành "hẹn giờ" → đặt ngày trong quá khứ hoặc cập nhật status=publish sau khi nhập; (2) trình chuyển CSS→inline phải xử lý con trước khi xóa class; (3) máy ảo device_bash không ra được public-api.wordpress.com — tải lên qua runner Windows; (4) cập nhật về sau: sửa trang theo ID (9101–9104, 9111–9114), không nhập lại.

## 02/12/2026 (Claude)
- Kiểm tra repo GitHub: mã nguồn v018 khớp repo; thêm `test/tests/` (117 tệp đã làm sạch: ảnh Android/Windows/website, 3 video thủ công đã làm mờ, nhật ký); commit ff43f9a.
- Làm sạch TECHNICAL_UPDATE_NOTES (serial, tên tài liệu) và `test_compare_v018.ps1` (tự chọn .docx đầu tiên).
- Chuyển `v005\deps` → `v018\deps`, `v016\lo` → `v018\lo`; sửa build.gradle, build_v018_android/windows.ps1, build.js, Launcher.cs; build web + gradle mergeJniLibs chạy lại OK.
- Xóa phiên bản cũ (sau khi chủ dự án xác nhận): v005–v017, app Flutter, desktop_client, scripts, tools, logo, Screenshot, logs, .dmp, bat/release notes cũ, output v0.0.1–v0.1.7 … (~76 GB). Không đụng `D:\yh` (dùng chung nhiều dự án).
- 09:39 Chủ dự án giao Claude tự quyết: gỡ `test/tests/ADE_4.5_Installer.exe` (bộ cài Adobe, bên thứ ba) khỏi repo, commit ebd9c2a; KHÔNG viết lại lịch sử Git (serial cũ trong commit trước, rủi ro thấp); bộ tài liệu thử sạch ghi vào BACKLOG_v0.1.9.

## 26/12/2026 — v0.2.1 (Claude × Google Antigravity)
- Chủ dự án chốt: giữ cách chia bộ cài của v0.2.0; bỏ GitHub Copilot; `Test Office` là tài liệu thật, không đăng; xóa bản cũ chỉ khi GitHub đã đủ và danh sách được duyệt.
- Lỗi nặng nhất tìm thấy: v0.2.0 làm mất nội dung khi lưu từ giao diện Web. Cách sửa: cả ba ứng dụng lưu vào gói gốc, chỉ ghi lại phần đã đổi.
- Bản dựng 13:41 phải bỏ vì sau đó còn tìm ra lỗi lưu LET/LAMBDA và macro chèn hàng không dời công thức. Bài học: chạy bộ thử công thức và so với Office **trước** khi dựng bản chính thức.
- Lượt thử Note 9 đầu tiên ghi "34 đạt, 0 lỗi" nhưng cả 25 ảnh bị màn "Bảo vệ tránh chạm vô tình" che. Bài học ở tệp 05.
