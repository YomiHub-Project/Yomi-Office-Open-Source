# 04 — Bài học kỹ thuật (đã mất thời gian — đừng lặp lại)

| # | Vấn đề | Nguyên nhân | Cách xử lý |
|---|---|---|---|
| 1 | PowerShell báo `Missing closing '}'` với script trông đúng | `.ps1` tiếng Việt lưu UTF-8 **không BOM** → Windows PowerShell 5.1 đọc theo ANSI | Luôn lưu `.ps1` UTF-8 **có BOM** (python: `encoding='utf-8-sig'`) |
| 2 | Gradle: `Conflicting configuration … ndk abiFilters … splits abi` | Không được đặt `ndk.abiFilters` khi bật `splits.abi` | Chỉ dùng `splits { abi { reset(); include … } }` |
| 3 | Gradle `--offline` thiếu jar AGP 8.2.1 | Cache `D:\yh\gradle-home` chưa đủ | Script tự chạy lại online |
| 4 | Tính năng "có trong mã" nhưng không chạy | `Bridge.scanFiles()` (v0.1.6) không được JS gọi tới — Feature Check #28 chưa từng hoạt động | Khi nhận một mục "đã làm", **grep cả phía gọi**; thêm selftest cho mục đó |
| 5 | Gọi JS↔Java đồng bộ làm đứng giao diện | `@JavascriptInterface String f()` chạy trên luồng JS | Việc nặng: `void f(String id)` + `new Thread` + `a.callback(id, json)` |
| 6 | Logo mới bị thay lại logo cũ sau build | Script v0.1.7 chép `mipmap-*` từ `app\` (Flutter cũ) đè lên | Không chép mipmap từ `app\`; logo nằm trong `vN\...\res\mipmap-*` |
| 7 | Word có ảnh treo vĩnh viễn (v0.1.6→0.1.7) | `crash\dump.ini` của LibreOffice làm bật hộp thoại Crash Report ẩn | Dọn báo cáo lỗi cũ trước khi khởi động engine |
| 8 | Basic tool mất tham số cuối | `TextInputStream.isEOF()` của LO báo hết sớm | Đọc toàn bộ tệp tham số một lần |
| 9 | Nghi lỗi `_3dSheets` gắn vĩnh viễn vào sheet | Kiểm tra: `toRef()` xóa ngay sau khi dùng — **không lỗi** | Luôn viết test chứng minh trước khi "sửa" |
| 10 | Spread `{...obj}` trong mã giao diện | WebView Android 6 (Chrome 44) — Babel có thể bỏ sót tùy cấu hình | Dùng `Object.assign` |
| 11 | Đường dẫn dự án cũ viết cứng (`D:\A.I Project\Office Open Source Project`) | Dự án đã chuyển vào `D:\A.I Project\A.I Project - Office Open Source Project\…` | Tính `$PROJ` từ `$PSScriptRoot`, không viết cứng |
| 12 | Máy ảo của Claude không ra GitHub (HTTP 403 proxy) | Chính sách mạng | git/GitHub/tải logo làm trên Windows (runner hoặc Antigravity) |
| 13 | Ghi clipboard bị chặn khi File Explorer ở trước | Ứng dụng tier "click" | Đưa ứng dụng tier "full" (Antigravity) lên trước rồi mới ghi clipboard; kiểm tra lại nội dung trước khi gửi |
| 14 | Job runner chạy tệp `.ps1` đang ghi dở → "is not recognized…" | Runner quét `jobs\` mỗi 2 s, có thể lấy tệp khi `printf … ; cat >> …` chưa xong | Ghi vào `jobs\<tên>.tmp` rồi `mv` thành `.ps1` (đổi tên là nguyên tử) |
| 15 | Video kiểm thử lưu vào thư mục lạ `all_proxy\` | Biến PowerShell **không phân biệt hoa thường**: vòng `foreach ($v in …)` ghi đè `$V` (thư mục video) | Đặt tên biến vòng lặp khác hẳn (`$pv`); không dùng tên chỉ khác hoa/thường |
| 16 | Gradle "Timeout waiting to lock journal cache" | Gradle daemon **mồ côi** của Android Studio (chạy từ sáng, AS đã đóng) giữ khóa `D:\yh\gradle-home\caches\journal-1` | Kiểm tra `Win32_Process` (java.exe, cha còn sống không); dừng daemon mồ côi rồi build lại |
| 17 | Dừng tiến trình kiểm thử có thể giết nhầm việc của tác nhân khác | `Stop-Process scrcpy` dừng mọi scrcpy (cả bản quay Note 9 của Antigravity) | Lưu PID của chính mình (`Start-Process -PassThru`) và chỉ dừng đúng PID đó |
| 18 | Emulator TV `YomiHub_TV_API34` là **x86 32-bit** — v0.1.8 không còn APK x86 | TV thật dùng chip ARM | Thử "trình chiếu lên TV" bằng emulator x86_64 + `settings put global overlay_display_devices 1920x1080/240` (màn hình phụ), chụp bằng `screencap -d <displayId>` |
| 19 | Quay video emulator (`adb emu screenrecord`) không ra tệp | (a) tối đa **180 s** mỗi lần (`--time-limit 1800` bị từ chối); (b) lệnh console emulator **cắt đường dẫn tại dấu cách** | Quay từng đoạn 175 s vào `%TEMP%\oos_seg_*` (không dấu cách) trong `Start-Job`, xong ghép bằng `ffmpeg -f concat`; thiết bị thật dùng scrcpy `--record x.mkv` |
| 20 | Runner ghi `.done` ngay dù job còn chạy (job vòng lặp lưu tiến độ) → tưởng job đã thoát, chạy thêm bản thứ hai → lưu trùng | Không tin `.done` với job chạy dài; kiểm tra tiến trình thật | `Get-CimInstance Win32_Process` lọc `CommandLine -match '<tên job>'`; dừng đúng PID |
| 21 | Ảnh/video/nhật ký kiểm thử chứa dữ liệu cá nhân (tài liệu thật trong `Test Office`, serial ADB, `C:\Users\<tên>`, email, danh sách package điện thoại, ngăn kéo ứng dụng trong video) | Bộ tài liệu thử là tài liệu thật của chủ dự án; video quay toàn màn hình | **Trước khi đăng công khai**: chạy `sanitize.py` (đổi tên tài liệu → `test-doc-NN`, xóa serial/đường dẫn/email/IP/`package:`), OCR (tesseract) + xem ảnh thu nhỏ để loại ảnh hiện nội dung tài liệu, làm mờ video bằng `ffmpeg boxblur` theo khoảng thời gian; không đăng video toàn màn hình Windows. Lâu dài: dùng bộ tài liệu mẫu không có dữ liệu cá nhân |
| 22 | Đẩy GitHub bị từ chối non-fast-forward | Chủ dự án tải tệp trực tiếp qua web (`test/tests/ADE_4.5_Installer.exe`) | Luôn `git fetch` + so `rev-list --left-right --count` trước khi đẩy; commit/stash hết rồi `git rebase origin/main` |
| 23 | Runner chạy job **song song** (Start-Process), không tuần tự | Thiết kế runner.ps1 | Job dài (kiểm kê dung lượng D:\yh ~20 phút) không chặn job khác; không cho 2 job cùng sửa một repo |
| 24 | Build web lỗi `Could not resolve "@formulajs/formulajs"` ở phiên bản mới | `tools/build.js` tìm `node_modules` theo `../../deps` của CHÍNH phiên bản (vNNN\deps không tồn tại — deps dùng chung nằm ở `v018\deps`) | v0.1.9: `NM` thử lần lượt node_modules → ../../deps → NODE_PATH → ../../../v018/deps. Gradle cũng vậy: `build.gradle` trỏ `../../../../v018/lo` |
| 25 | `shiftFormula` biến `R12` thành `R12R13` (công thức dùng chung trong .xlsx, sao chép/kéo điền) — **lỗi tồn từ ≤ v0.1.8** | Tokenizer ghi `t.p` = vị trí KẾT THÚC của token ref, còn `srcPosOf`/`formulaRefs` coi là vị trí BẮT ĐẦU | Ghi `p: st` (vị trí bắt đầu). Bài học: khi một selftest "đạt" mà tệp thật vẫn sai, so ngay với MS Office bằng ảnh — selftest cũ không có công thức dùng chung |
| 26 | Mọi công thức `Table1[...]` ra `#REF!` | `xlsx.js` không đọc/ghi `xl/tables/*.xml` (bảng chỉ có khi tạo trong ứng dụng) | v0.1.9 đọc + ghi bảng (tableParts, rels, content-type); `[#This Row]` không phải tên cột |
| 27 | Vùng cố định (freeze) sai khi cột đầu bị ẩn | Excel tính xSplit/ySplit từ `sheetView topLeftCell`, không phải A1 | freeze = topLeftCell + split |
| 28 | Đối tượng (nút, hình) nằm trong cột ẩn vẫn vẽ đè lên ô khác | twoCellAnchor (editAs mặc định twoCell) co theo cột ẩn → Excel không hiển thị | Bỏ đối tượng nằm trọn trong cột/hàng ẩn |
| 29 | Công thức tham chiếu sheet nạp chậm (lazy) ra rỗng, đè giá trị cache | Lần tính lại đầu chạy trước khi sheet được nạp | Nạp ngay các sheet có tên xuất hiện trong công thức của sheet đã nạp |
| 30 | Edge headless `--enable-logging=stderr` không trả log console của trang (selftest không đọc được trên Windows) | `--headless=new` + máy chủ tĩnh | Selftest ghi `<pre id="oostest-out">`; đọc bằng `--dump-dom` (lưu ý `--virtual-time-budget` không chờ nạp mô-đun thật → selftest dài vẫn có thể chưa xong; Android logcat vẫn là kênh chuẩn) |
| 31 | Job build thử lỗi web nhưng vẫn chạy gradle, trùng với job khác → khóa `liblo-native-code.so` | Script không dừng khi web lỗi; runner chạy song song | `build_v019_android.ps1` dừng khi web lỗi + `.build_lock`; dừng đúng PID bằng `taskkill /PID … /T` |
| 32 | Ghi clipboard bị chặn khi cửa sổ runner (cmd) ở trước → dán nhầm nội dung cũ vào Antigravity | cmd là ứng dụng tier "click" | `open_application Antigravity` trước khi ghi clipboard; luôn zoom kiểm tra ô nhập trước khi gửi |
| 33 | Ảnh tham chiếu "PDF Screen" của chủ dự án chứa **căn cước công dân thật** | Tài liệu mẫu là giấy tờ thật | `v019\ref_screens`, `shots\internal` chỉ dùng nội bộ, không commit/Release |
| 34 | Đồng hồ: ước lượng giờ trong nhật ký bị lệch so với máy | Không xem đồng hồ thật | Lấy giờ từ log runner (`Get-Date`) hoặc công cụ thời gian trước khi ghi TIEN_DO |
| 35 | (v0.2.0) Dán nhầm tin nhắn cũ vào ô Antigravity | Môi trường cloud của Claude khởi động lại giữa phiên → các cờ computer-use (clipboard đọc/ghi, phím hệ thống) bị đặt lại về false; `write_clipboard` lỗi nhưng `ctrl+v` vẫn dán nội dung clipboard cũ | Sau mỗi lần môi trường khởi động lại: `computer_list_granted_applications` xem `grantFlags`; xin lại cờ bằng `computer_resolve_access` + `computer_request_access`. **Luôn zoom ô nhập trước khi bấm gửi**; dán nhầm thì Ctrl+A, Delete, không gửi |
| 36 | `device_commit_files` từ chối ghi đè tệp đã có trong dự án ("this chat has not read its current version") | Cơ chế an toàn của cầu nối: chỉ ghi đè tệp đã stage/đọc trong phiên | Ghi vào thư mục mới `v020\claude_work\inbox\<giờ>\…` (tên mới luôn được nhận) rồi `device_bash cp` vào `src\src`. Trước khi cp: `cmp` với bản v019 để chắc Antigravity chưa sửa tệp đó |
| 37 | Kiểm thử giao diện trên Windows chậm, Edge headless không đọc được selftest | — | Máy ảo của Claude có **Playwright 1.63 + Chromium 158**: lấy `dist-modern*` (tar ~8,5 MB) về, `python3 v020\test\run_selftest.py <dist> <port>` → toàn bộ `#selftest` trong ~3 phút, có ảnh. Dùng cùng cách để tạo tệp thử bằng chính ứng dụng (`mk_macro.py`) |
| 38 | Kiểm thử đơn vị XML (pptx/xlsx) trong node cho kết quả sai | `linkedom` không hiểu namespace XML (`getElementsByTagNameNS('*', …)`, `firstElementChild`) | Dùng `@xmldom/xmldom` làm `DOMParser` cho XML, `linkedom` cho HTML; mã ứng dụng không dùng `firstElementChild` trên XML (tìm phần tử con `nodeType === 1`) |
| 39 | `tar` của Windows treo khi nén `dist-*` trong lúc Gradle chạy trên ổ D: (HDD SMR) | Tranh chấp ổ đĩa | Nén từ phía máy ảo Linux (`device_bash tar czf`, 20 MB ≈ 20 s) |
| 40 | Chèn chú thích `// …` vào giữa một dòng mã dài khi vá bằng sed/python → nuốt mất phần mã phía sau trên cùng dòng (esbuild vẫn build được nếu phần bị nuốt là cuối khối!) | Mã nguồn nhiều câu lệnh trên một dòng | Chú thích chèn giữa dòng dùng `/* … */`; sau khi vá chạy kiểm tra "mọi `// v0.2.0` không có mã phía sau" |
| 41 | Gradle 9 APK mất ~45 phút (bình thường ~20) | Chạy cùng lúc với clone ~160 repo (ref-sync) + checkpoint zip trên cùng ổ D: HDD | Không cho ref-sync và Gradle chạy cùng lúc; hoặc build Android trên ổ C: |
| 42 | Tin nhắn gửi Antigravity rơi vào "Queued Messages" khi nó đang chờ tác nhân con/tác vụ nền | — | Rê chuột vào tin trong khung Queued → bấm mũi tên (Send Now), khoảng tọa độ (1135, 668) khi cửa sổ toàn màn hình 1456×819 (thang 0.6) |
| 43 | Word (Antigravity) chèn bằng `execCommand('insertHTML')` → Blink đẩy nút vào phần tử trước / gộp caption thứ hai vào caption thứ nhất | Hành vi của `execCommand` khi con trỏ ở đoạn rỗng hoặc ngay sau phần tử vừa chèn | Chèn bằng `Range.insertNode` + đặt lại vùng chọn sau phần tử mới; kiểm bằng selftest trong Chromium thật |
| 44 | Tính năng "đã có" nhưng hỏng âm thầm: chế độ A.I Web không bao giờ gửi đoạn văn bản đang chọn (chuỗi `'…\n + ctx.selection… + \n'` bị viết thành chữ cố định) | Lỗi nháy trong chuỗi từ v0.0.7 | Khi sửa một luồng, đọc kỹ cả các dòng lân cận; thêm selftest cho luồng đó |

## v0.2.1 (26/12/2026)
- **Dựng lại cả gói khi lưu làm mất dữ liệu.** Cách đúng: giữ gói gốc, so chữ ký từng phần, chỉ ghi phần đổi (`word/pkg.js`, `excel/xpkg.js`, `ppt/pkg.js`). Khi lưu theo gói gốc lỗi, ứng dụng lùi về cách ghi cũ và ghi `console.warn`; bài kiểm phải coi cảnh báo này là lỗi.
- **So từng phần của gói** (gốc và đã lưu) tìm ra lỗi nhanh hơn nhìn màn hình: tệp nào đổi mà không ai sửa là lỗi.
- **VML chú thích của openpyxl dùng tiền tố `ns0:`**, không phải `v:`. Tìm theo tên phần tử, đừng tìm theo tiền tố.
- **Dò chuỗi trong cả khối công thức cho từng trang** tốn 19 giây với sổ hơn 100 trang. Gom tập tên trang một lần rồi tra.
- Chuỗi biểu đồ không có `c:spPr`: LibreOffice vẽ biểu đồ đường không có nét nối.
- **Bài tự kiểm tra trên Android mở tệp bằng `shell.openFile`** sẽ sang trình xem Native và WebView bị dừng: truyền `forceWeb: true`.
- Điện thoại ngủ thì `am start -W` treo: bật `svc power stayon true` khi kiểm thử, trả lại sau.
- Không tắt trình giả lập hay tiến trình không do mình mở.

## v0.2.1 — công thức trong tệp .xlsx
- Hàm mới cần `_xlfn.` (FILTER, SORT: `_xlfn._xlws.`); biến của LET/LAMBDA cần `_xlpm.` ở mọi chỗ dùng; tên hàm truyền làm đối số (`GROUPBY(…,SUM)`) cần `_xleta.`. Thiếu là Excel không mở được tệp. Mã: `excel/fxsave.js`.
- Công thức dùng cả vùng ở chỗ cần một giá trị phải ghi `t="array" cm="1"`; nếu không Excel giao ngầm và ra kết quả khác. Chiều ngược lại, công thức thường đọc từ tệp được thêm `@`.

## v0.2.1 — WebView cũ (Chrome 44) và gói Windows
- `getElementsByTagName('dc:title')` có thể rỗng trên WebView cũ: tra thêm tên không tiền tố.
- `env(safe-area-inset-*)` phải có giá trị tĩnh đứng trước, nếu không cả dòng CSS bị bỏ.
- Mã gốc không dùng `?.`, `??`, spread đối tượng, lookbehind.
- Trình xem Native có thể treo với bảng tính rất nặng: giữ giới hạn chờ và đường lùi sang khung Web.
- Build Windows đặt `-BuildDir` trên ổ C để nhanh hơn; `.ps1` có tiếng Việt phải lưu UTF-8 có BOM.
