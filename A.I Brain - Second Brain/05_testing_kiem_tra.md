# 05 — Kiểm thử

## Công cụ có sẵn trên máy
- `#selftest`: mở ứng dụng với hash `selftest` (Android: `am start -n com.officeopensource.office_open_source/.MainActivity --es hash selftest`), đọc logcat `OOSTEST PASS|FAIL … / OOSTEST DONE | x passed, y failed`.
- Route kiểm thử: `#tool=ai`, `#tool=scan`, `#tool=pdfedit`, `#tool=devscan` (v0.1.8), `#dex=tvhome`.
- Script: `vN\src\platform\test_android_vNNN.ps1 -Serial <adb serial> | -Avd <tên> [-Dex]` — tự chọn APK theo API + CPU, quay video (scrcpy `.mkv` → ffmpeg `.mp4`), chụp ảnh, mở từng tệp `Test Office`.
- Thiết bị thật: Samsung Galaxy Note 9 SM-N960N (Android 10, arm64, có DeX) serial `<adb-serial>`.
- Emulator (`%USERPROFILE%\.android\avd`): `OOS_Android6_API23`, `YH_Android10_API29`, `YomiHub_TV_API34` (TV — thử trình chiếu DeX), `YomiHub056_Phone_API34`.
- Công cụ: adb (`%LOCALAPPDATA%\Android\Sdk\platform-tools`), emulator, scrcpy `D:\yh\tools\scrcpy`, ffmpeg `D:\yh\tools\ffmpeg-9.0.2-essentials_build\bin`.
- Tệp mẫu: `<gốc>\Test Office` (24 tệp: 1 .doc, 4 .docx, 2 .xlsx, 4 .xlsm, 13 .pptx; có 1 tệp khóa `~$…` phải bỏ qua).

## Kiểm thử đơn vị nhanh trong máy ảo
`esbuild --bundle --platform=node` một entry nhỏ import trực tiếp `excel/model.js`, `excel/formula.js`, `core/update.js`… (đặt `NODE_PATH` tới `v005\deps\node_modules`); bỏ `import` UI bằng stub khi cần.

## Tiêu chí
- Mỗi mục sheet có ít nhất 1 bằng chứng: PASS selftest, ảnh, hoặc log.
- Không ghi "đạt" khi chỉ build được; ghi rõ chưa thử ở đâu.

## v0.2.0
- `v020\test\run_selftest.py <dist> <port> [ảnh.png]`: chạy `#selftest` trong Chromium headless (Playwright) trên máy ảo Claude — in dòng `OOSTEST`, chụp ảnh. Bản 07/12: 76/77.
- `v020\test\mk_macro.py`: tạo tệp macro công khai bằng chính ứng dụng.
- `test_android_v020.ps1`: máy thật quay video bằng `adb shell screenrecord` từng đoạn 175 s (sửa lỗi scrcpy 0 MB của v0.1.9).
- Tệp thử UI: `v020\test\files\v020_outline_entity.xlsx`, `v020_anim_roundrect.pptx` (mở bằng `#openurl=_t/<tệp>` qua `static_srv.js`).

## v0.2.1
- `bash test/build_and_test.sh` (trong `v021`): dựng web thử và chạy toàn bộ tự kiểm tra bằng Chrome không giao diện, khoảng 35 giây; `PARTS=shared,ppt` để chạy một phần. Không đọc `dist-t` cùng lúc.
- `#selftest=<phần>` chạy từng phần: core, word, excel, ppt, shared.
- Kiểm lưu tệp: mở, lưu không sửa, lưu có sửa, chèn hàng, hoàn tác; so từng phần trong gói; mở bằng Word/Excel/PowerPoint qua COM.
- Màn hình ngoài giả lập trên Android: `settings put global overlay_display_devices 1280x720/160`, xóa bằng `settings delete global overlay_display_devices`.

## v0.2.1 — nhãn PASS không thay được việc nhìn ảnh
- Script từng chấm "đạt" chỉ vì **có** tệp ảnh. Trên Samsung, khi cảm biến tiệm cận bị che, lớp "Bảo vệ tránh chạm vô tình" phủ toàn màn hình và mọi ảnh đều vô dụng. `test_android_v021.ps1` nay nhận ra lớp này (`Covered`) và chấm lỗi. Trước khi thử: đặt máy ngửa, không che đầu máy.
- Luôn mở xem vài ảnh rồi mới báo kết quả cho chủ dự án.
- Kiểm bộ tính Excel: tính lại toàn bộ sổ thật rồi so với `<v>` Excel đã lưu, gom sai lệch theo dạng công thức. Cách này tìm ra lỗi `ISNUMBER(lỗi)`, SUMIF với mã số có số 0 đầu, YEARFRAC mà bộ tự kiểm tra bỏ sót.
- Kiểm lưu công thức: mỗi công thức một sổ, mở từng sổ bằng Excel. Một công thức sai cú pháp tệp là Excel từ chối cả sổ.

## v0.2.1 — thử Windows
- Đọc phiên bản từ **bản đang chạy** trước khi thử. Một lượt 23 mục "đạt" hóa ra chạy bản 0.2.0 còn trong `%TEMP%`; thư mục tạm nay có số phiên bản và kịch bản dừng nếu sai.
- Nút "bấm được" chưa phải tính năng chạy được: dùng `test/pdf_tools_e2e.js` với tệp thật và đếm kết quả (số trang, số ảnh, chữ OCR).
- Quay video bằng `test/tour_video.js` (chỉ khung ứng dụng). Quay cả màn hình sẽ lộ cửa sổ khác của chủ máy.
- So với Microsoft Office: mở **bản sao**, chỉ đóng cửa sổ mang tên tệp thử, không tắt mọi tiến trình Word/Excel.
- Hộp chọn tệp trong Chrome cần `userGesture: true` khi gọi qua CDP.
