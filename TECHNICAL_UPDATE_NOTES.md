# Office Open Source Project — Ghi chú kỹ thuật cập nhật

**BẮT BUỘC ĐỌC TRƯỚC MỖI LẦN CẬP NHẬT.**

Chủ dự án yêu cầu tạo và duy trì tài liệu này ngày 25/10/2026. Quy định được ghi thêm trong `AGENTS.md` ở gốc dự án. Mỗi người hoặc tác nhân tự động cập nhật ứng dụng phải đọc toàn bộ tài liệu, kiểm tra trạng thái và bổ sung kết quả sau khi làm việc.

---

## v0.2.1 — 26/12/2026 (Claude + Google Antigravity `/swarm`)

**Người thực hiện:** Claude (`src\src`: lưu tệp, Excel, phần dùng chung, trình chiếu, Android, tài liệu, phát hành) và Google Antigravity (đồng bộ repo tham chiếu, nhóm lệnh ribbon P1/P2 của Word/Excel/PowerPoint, Windows, so sánh với MS Office). Chủ dự án bỏ GitHub Copilot khỏi phiên này. Phân công: `v021\coord\PHAN_CONG_SWARM.md`; nhật ký: `TIEN_DO_claude.md`, `TIEN_DO_antigravity.md`.
**Quyết định đã chốt (26/12/2026):** giữ cách chia bộ cài của v0.2.0; `Test Office` là tài liệu thật, không đăng; chỉ xóa bản cũ sau khi GitHub đã đủ và chủ dự án duyệt danh sách.

### A. Nhật ký thay đổi
| Thời gian | Hạng mục | Lỗi / thay đổi | Tệp | Kiểm thử |
|---|---|---|---|---|
| 26/12 11:34 | Excel tính chậm | 123.860 công thức > 45 s → 2,7 s: bộ đệm cột, chỉ mục dò tìm, tính tăng dần theo đồ thị phụ thuộc, giữ giá trị đã lưu | `excel/formula.js`, `functions.js`, `calcgraph.js` (mới), `xlsx.js` | so tính tăng dần với tính lại toàn bộ 7/7 |
| 26/12 12:25 | Tính năng chỉ báo "thành công" mà không chạy (0.2.0): Solver, Lịch sử phiên bản, Thuộc tính tài liệu, Tự sửa lỗi | Viết lại | `core/solver.js`, `versions.js`, `docinfo.js`, `suites.js` | tự kiểm tra kiểm kết quả thật |
| 26/12 12:25 | SmartArt, Đọc to | Mới | `core/smartart.js`, `readaloud.js` | tự kiểm tra |
| 26/12 12:25 | Lệnh Excel P1/P2 (Antigravity A6) | Slicer, Timeline, 8 biểu đồ, hộp kiểm, Lọc nâng cao, Kịch bản, Bảng dữ liệu… | `excel/*`, `core/ui_layout.json` | 116/116 lúc ghép |
| 26/12 12:25 | **Mất dữ liệu khi lưu (có từ 0.2.0)** | Phương trình, biểu đồ, hình, ảnh blob, điều khiển biểu mẫu | `math/omml_out.js`, `core/chartpart.js`, `word/drawx.js`, `excel/drawsp.js`, `excel/keepparts.js` | mở bằng Office qua COM |
| 26/12 12:53 | **PowerPoint lưu vào gói gốc** | Mẫu trang, nền, ghi chú, chú thích, phương tiện, trang ẩn, khổ trang giữ nguyên | `ppt/pkg.js`, `ppt/cmd021.js` | PowerPoint COM |
| 26/12 12:53 | **Word lưu vào gói gốc**; kiểu và đánh số thật | — | `word/pkg.js`, `word/wstyle.js`, `word/mail021.js` | Word COM: 8 tệp × 3 cách lưu, giống bản gốc về số trang, đoạn, phần, bảng, ảnh, trường |
| 26/12 13:05 | Hình tự do, hợp nhất, sửa điểm, mực thành hình, Ngăn Chọn, Bảng tạm, chữ ký, kiểm tra tương thích | Mới | `core/geom.js`, `core/draw021.js`, `word/wink.js` | tự kiểm tra |
| 26/12 13:10 | Excel từ chối tệp có ảnh nền trang tính | Quan hệ ghi sai `Type` | `excel/keepparts.js` | Excel COM |
| 26/12 13:33 | **Excel lưu vào gói gốc** | Phần không sửa giữ nguyên từng byte; ảnh, biểu đồ, bảng, chú thích, vùng tên đi theo khi chèn/xóa hàng cột, đổi tên trang; hoàn tác không còn mất trang chưa mở | `excel/xpkg.js`, `excel/xlsx.js` | xem mục B |
| 26/12 13:33 | Mở sổ 15,8 MB: 46 s → 28 s | Dò lại cả khối công thức cho từng trang (19 s) → gom tên trang một lần | `excel/xlsx.js` | hồ sơ CPU trước/sau |
| 26/12 13:33 | Biểu đồ đường mất nét nối trong LibreOffice | Ghi màu từng chuỗi | `core/chartpart.js` | tự kiểm tra |
| 26/12 13:50 | **Diễn giả hai màn hình và bàn rê ảo trước đây chỉ là hình thức** | Viết lại; chiếu qua `android.app.Presentation` và cửa sổ trên màn hình phụ Windows; bỏ 1.590 dòng DeX cũ | `ppt/extshow.js`, `SecondScreen.java`, `Launcher.cs`, `core/dex.js` | tự kiểm tra; thiết bị: mục C |
| 26/12 13:50 | Phương trình: chữ dự phòng dễ đọc; ô giữ chỗ trống không hiện khi trình chiếu | — | `math/omml_out.js`, `ppt/cmds.js` | tự kiểm tra |
| 26/12 13:50 | **Macro Insert/Delete và "Chèn ô / Xóa ô" không dời công thức** | Dùng chung một đường xử lý; chỉ dời tham chiếu nằm trọn trong dải bị dịch | `excel/cmds.js`, `excel.js`, `formula.js`, `xpkg.js`, `vba/objects.js` | tự kiểm tra; 8 sổ mở bằng Excel |
| 26/12 13:58 | **Excel không mở được sổ có LET/LAMBDA do ứng dụng lưu**; công thức mảng ghi như công thức thường | Thêm tiền tố `_xlpm.`, `_xleta.`; ghi `t="array" cm="1"`; toán tử `@` và `A1#` | `excel/fxsave.js` (mới), `formula.js`, `xlsx.js` | 52 công thức mẫu mở bằng Excel: 51 mở được và cho giá trị bằng nhau; còn lại `MAXIFS({1,2};…)` vốn không hợp lệ trong Excel |
| 26/12 14:02 | `ISNUMBER(lỗi)` ra `#VALUE!`; SUMIF với mã số có số 0 đầu; YEARFRAC với ô trống, ngày dạng chữ | — | `excel/functions.js`, `formula.js` | tính lại 4 sổ nội bộ, xem mục B |
| 26/12 14:17 | Android 6 không hiện nút ☰, sai lề trang | WebView cũ (Chrome < 69) không hiểu `env()` nên bỏ cả khai báo; ghi thêm giá trị tĩnh phía trước cho profile legacy và universal | `tools/build.js` | xem mục E |
| 26/12 14:20 | Android 6: không đọc được thuộc tính tài liệu, không tự sửa lỗi khi gõ | Chrome 44 tìm thẻ XML theo tên không có tiền tố; đặt con trỏ trước dấu cách cuối dòng | `core/docinfo.js`, `word/cmds.js` | tự kiểm tra trên máy ảo Android 6, xem mục E |

### B. Kiểm thử lưu tệp (Claude, Microsoft Office 16 trên cùng máy)
| Nhóm tệp | Cách kiểm | Kết quả |
|---|---|---|
| Tự kiểm tra (Chrome không giao diện) | `v021\test\build_and_test.sh` | 133/133 |
| 8 sổ Excel công khai × 4 kiểu lưu (không sửa, có sửa, chèn hàng, hoàn tác) | mở bằng Excel | Đạt cả 8. `Excel-06` ban đầu không mở được ngay cả bản gốc vì `MAXIFS` dùng mảng hằng; đã sửa tệp thử |
| 8 sổ công khai lưu nguyên trạng | so từng ô công thức, chữ hiển thị, kiểu bằng Excel | Lệch 0 ở cả 8. Mỗi trang chỉ so khoảng 400 ô đầu, nên sổ 30.000 dòng mới được so một phần |
| 4 sổ nội bộ, 155.484 công thức | tính lại toàn bộ, so với giá trị Excel đã lưu trong tệp | Lệch 1.574 ô: 1.569 ô phụ thuộc `TODAY()`, 5 ô mà Excel cũng lưu là lỗi |
| 3 sổ macro khoảng 1 MB và 2 sổ 6,9 MB, 11 MB (nội bộ) × 4 kiểu lưu | mở bằng Excel | Đạt |
| Sổ 15,8 MB, 144 trang (nội bộ) × 4 kiểu lưu | mở bằng Excel; so danh sách phần trong gói | Đạt cả 4; đủ 144 trang, 175 tên; chỉ bỏ `calcChain.xml` (Excel tự tạo lại). Mở 28 s, lưu 47 s (đo lúc máy đang chạy việc khác) |
| 15 tệp Word/PowerPoint nội bộ | so nội dung trước và sau khi lưu | 15/15 khớp |

Các số đo 13:41 trở về trước dùng bản dựng cũ; bản phát hành dựng lại sau 14:05.

### C. Trạng thái từng mục — sheet *Office Feature Check* (v0.2.1)
"TKT" = bộ tự kiểm tra tích hợp 133 mục. Kết quả trên thiết bị nằm ở mục E.

| # | Yêu cầu | Trạng thái v0.2.1 | Bằng chứng / giới hạn |
|---|---|---|---|
| 1 | Sheet Office Apps Creat & Update | Xong phần làm được | Bảng D |
| 2 | Tên "Yomi-Office Open Source" | Đạt | aapt: nhãn trên 9 APK; TKT |
| 3 | Rà sheet Project GitHub | Một phần | Antigravity đồng bộ repo tham chiếu (`v021\coord\REF_DONE.txt`); không đọc hết từng dòng mã của mọi repo |
| 4 | App Feature Set ổn định, offline | Đạt | TKT chạy không cần mạng |
| 5 | Word, Excel, PowerPoint ổn định | Đạt, có sửa lớn | Lưu vào gói gốc; mục B |
| 6, 11 | Hàm Excel | Đạt | 535 hàm (đối chiếu ở v0.1.9); bản này sửa lưu LET/LAMBDA, công thức mảng, `@`, `A1#`; tính lại 155.484 công thức |
| 7, 16 | Bộ LibreOffice, OpenOffice, Google, OnlyOffice, WPS, Apache, Craft | Một phần | Engine Native là LibreOffice; WPS và Google đóng nguồn, chỉ có tính năng tương đương |
| 8 | MathType | Đạt | Phương trình ghi thành OMML mở được bằng Office; MathType đóng nguồn |
| 9 | So với Office trên máy, bổ sung thiếu | Xong nhóm lệnh P1/P2 | Còn thiếu: nhúng phông, chèn OLE, Ink to Math, quản lý Bổ trợ, 3D |
| 10 | Con trỏ chuột | Đạt | Giữ bản v0.1.7; bàn rê ảo viết lại |
| 12, 20, 31 | A.I, ba cách dùng, lưu khóa API | Đạt trong TKT | Chế độ không đăng nhập phụ thuộc trang A.I, không vượt captcha |
| 13 | Ảnh Office Screen | Dùng bản đối chiếu 90 ảnh của v0.1.9 | Bản này bổ sung lệnh còn thiếu theo Office 16 trên máy; không mở lại tài liệu ảnh |
| 14 | Đầy đủ và offline | Đạt, trừ các mục thiếu ở #9 | TKT |
| 15 | Undo/Redo, AutoSave, chọn nhiều ô | Đạt, có sửa | Hoàn tác cả sổ không còn mất trang chưa mở |
| 17 | OOXML, ODF, Craft | Đạt, có sửa | Mục B; khứ hồi .odt/.ods/.odp trong TKT |
| 18 | Tương thích Microsoft Office | Đạt phần đã kiểm | Mục B, Office 16; chưa thử các đời Office khác |
| 19 | VBA & Macro | Đạt, có sửa | Insert/Delete dời công thức; 3 sổ .xlsm nội bộ mở lại bằng Excel |
| 21 | Cập nhật phần mềm | Đạt trong TKT | Nguồn chính GitHub Releases |
| 22 | CamScanner | Đạt trong TKT | — |
| 23, 27 | PDF và giao diện trình đọc | Giữ nguyên, đạt trong TKT | Không mở lại tài liệu ảnh ở bản này |
| 24 | Giao diện | Đạt | Thêm công tắc Tự động lưu, thanh truy cập nhanh |
| 25 | Tách trang, chia trang, thước | Đạt trong TKT | Thêm ngắt phần, đầu/chân trang riêng, thước vẽ |
| 26 | Cloud và sửa chung | Một phần | Đồng bộ kiểm bằng máy chủ giả lập; sửa chung thời gian thực cần OAuth Client ID của chủ dự án |
| 28 | Quét tệp trên máy | Đạt | Note 9: 123 tệp |
| 29 | Test Office so với MS Office | Đạt, có khác biệt | Mở cạnh nhau với Microsoft Office 16: 22/23 tệp mở bằng trình xem Native, phần hiện trên màn hình khớp nội dung; so bằng mắt trang đầu, không so từng trang. Một bảng tính 6,9 MB trình xem Native không mở được (đã có từ 0.1.9), mở thường thì hiện đúng trong khung chỉnh sửa. Ảnh chỉ lưu nội bộ |
| 30 | Liên kết nhiều sheet, nhiều sổ | Đạt, có sửa | Tham chiếu tới trang chưa mở |
| 32 | AirDrop, QuickShare | Giới hạn | AirDrop là giao thức của Apple; dùng Quick Share, chia sẻ mạng nội bộ |
| 33 | DeX, chiếu TV | Đạt trên Note 9 với màn hình phụ mô phỏng 1920×1080: trang chiếu hiện trên màn phụ, máy hiện trang kế tiếp và ghi chú. "Màn hình chính TV" mở cùng màn DeX Desktop | Chưa chụp được TV thật (cần nối cáp) |

### D. Trạng thái — sheet *Office Apps Creat & Update* (v0.2.1)
| Yêu cầu | Trạng thái | Ghi chú |
|---|---|---|
| Tệp Microsoft Office chưa tương thích, hiển thị đúng | **Sửa lớn** | Lưu vào gói gốc cho cả ba ứng dụng |
| Lỗi con trỏ chuột Excel | Giữ bản sửa v0.1.7 | — |
| Đồng nhất WebView và Native | Giữ v0.1.7 | — |
| Menu dưới nút ☰ | Giữ v0.1.9 | — |
| Tích hợp mọi tính năng các bộ Office | Một phần | Xem #7, #9 |
| Bộ PowerPoint Animation | Có bổ sung | Sao chép hiệu ứng, thứ tự, độ trễ; phát từng bước khi trình chiếu hai màn hình |
| Logo Yomi, Free Claude Code, Cập nhật phần mềm | Giữ v0.1.8 | — |
| ReadMe, nút Download, Trang chủ, Chính sách | Cập nhật theo v0.2.1 | Phần phát hành |

### E. Thiết bị và Windows
| Thiết bị | Bộ cài | Kết quả | Ghi chú |
|---|---|---|---|
| Samsung Galaxy Note 9 (SM-N960N, Android 10, máy thật) | Android10plus-arm64-v8a | 35 đạt, 0 lỗi | Tự kiểm tra 133/133; quét 123 tệp; mở đủ bộ tệp công khai, đã xem từng ảnh; DeX, màn hình phụ; video 4,2 MB. Lượt đầu (13:49) bỏ kết quả vì ảnh bị màn "Bảo vệ tránh chạm vô tình" che |
| Máy ảo Android 6.0 (API 23, x86_64, WebView Chrome 44) | Android6-7-x86_64 (đóng gói 14:24) | 32 đạt, 0 lỗi | Tự kiểm tra 133/133 (trước khi sửa: 131/133); đã xem ảnh từng tệp; nút ☰ hiện lại; video 4,8 MB |
| Máy ảo Android 10 (API 29, x86_64) | Android10plus-x86_64 | 32 đạt, 0 lỗi | Tự kiểm tra 133/133; đã xem ảnh từng tệp; video 5,2 MB |
| Máy ảo Android 14 (API 34, x86_64) + màn hình phụ mô phỏng | Android10plus-x86_64 | 35 đạt, 0 lỗi | Tự kiểm tra 133/133; video 5,2 MB; đã xem ảnh từng tệp, chế độ Diễn giả và màn DeX Desktop |

### E2. Windows (máy thật Windows 11 x64)

| Bản | Cách thử | Kết quả |
|---|---|---|
| Win7-8.1 x64/x86, Win10-11 x64/x86, Universal | portable, .msi, Setup.exe: cài im lặng, chạy, đọc phiên bản qua API, gỡ | 25 đạt, 0 lỗi. ARM64 chỉ kiểm nội dung gói. Chưa chạy trên Windows 7 thật |
| Win7-8.1 x64 (tính năng) | tự kiểm tra trong bản cài, mở Word/Excel/PowerPoint, chụp ảnh, video | 133/133. Lượt đầu 15:16 bỏ kết quả vì dùng nhầm bản 0.2.0 còn trong thư mục tạm; đã sửa kịch bản để dừng nếu sai phiên bản |
| Công cụ PDF (`test/pdf_tools_e2e.js`) | bấm nút thật với tệp công khai | Ghép 2 tệp được 3 trang; PDF sang 3 ảnh; trích 11 ảnh; ảnh sang PDF; OCR tiếng Việt đọc đúng |
<!-- V021_WIN -->
Bản Android 6-9 đóng gói lại lúc 14:24 với ba sửa cho WebView cũ. Bản Android 10+ và Windows giữ mã 14:05: các sửa này chỉ có tác dụng trên WebView cũ. Trình xem Native (LibreOffice) không chạy hàm VBA tự định nghĩa nên ô đó hiện `#VALUE!`; mở bằng giao diện Chỉnh sửa thì tính được.

---

## v0.2.0 — 07/12/2026 (Claude + Google Antigravity `/swarm`)

**Người thực hiện:** Claude (giao diện dùng chung `src\src` trừ `word\**`, Excel, PowerPoint, A.I, Android, tài liệu, phát hành) và Google Antigravity (runner, đồng bộ 289 repo tham chiếu `v020_refs`, đối chiếu ribbon MS Office 16, phần Word `src\src\word\**`, Windows host + bộ cài, kiểm thử Windows). Phân công: `v020\coord\PHAN_CONG_SWARM.md`. Nhật ký chi tiết từng bước: `v020\coord\TIEN_DO_claude.md`, `TIEN_DO_antigravity.md`; lưu tự động 5 phút/lần: `TIEN_DO_HIEN_TAI.md`, `CHECKPOINT_LOG.md`, `v020\checkpoints\`.
**Quyết định đã chốt với chủ dự án (07/12/2026 14:46):** giữ 9 APK + bộ cài Windows như v0.1.9; **A.I "không đăng nhập" đổi sang tự gửi câu hỏi lên trang chat** (WebView ẩn, không vượt captcha, lỗi → mở trang chat); OAuth đồng bộ cloud chưa có; bỏ các repo khai thác/crack/xóa watermark/thương mại; lưu tiến độ 5 phút/lần.

### A. Nhật ký thay đổi (Claude)
| Thời gian | Hạng mục | Thay đổi | Tệp | Kiểm thử |
|---|---|---|---|---|
| 07/12 15:00 | C3 IF mảng khác kích thước | Kích thước lớn nhất, phần thiếu `#N/A`; hàm vô hướng lan trên mảng trả `#N/A` thay vì `undefined` | `excel/functions.js`, `excel/formula.js` | node 12/12 |
| 07/12 15:01 | C2 Nút nhóm outline | Mô-đun `excel/outline.js`; lề + nút cấp; đọc/ghi `collapsed`, `outlinePr`, `outlineLevelRow/Col`; **sửa lỗi mất nhóm của hàng/cột rỗng khi lưu** | `excel/outline.js`, `grid.js`, `xlsx.js`, `model.js`, `cmds.js` | 20/20 |
| 07/12 15:02 | C1 Phiên bản 0.2.0 | `core/util.js`, `build.gradle` (versionCode 20, flavor 20010–20040), script build/test v020 | — | — |
| 07/12 15:12 | C4 Hoạt hình PowerPoint 4 nhóm + tùy chọn chuyển trang | Mô-đun `ppt/anim.js`; đọc/ghi `<p:timing>` entr/emph/exit/path; bỏ việc đổi chỗ đối tượng; sửa "Bắt đầu" lưu chữ | `ppt/anim.js`, `pptx.js`, `cmds.js`, `ribbon.js` | 14/14 |
| 07/12 15:17 | C5 A.I tự gửi lên web | `static/ai_webask.js`, `ai_web_providers.json` (7 trang), `core/host.js`, `ai/ai.js`, Android `AiWebAsk.java` + `Bridge.aiWebAsk` | — | cú pháp OK; chạy thật ở kiểm thử thiết bị |
| 07/12 15:20 | C10 Entity Card + roundRect | `excel/entitycard.js` (Ctrl+Shift+F5); `pptx.js` giữ hình có chữ là shape, màu chủ đề | — | bundle OK |
| 07/12 15:31–15:36 | C11 P0 MS Office | Định dạng Ảnh (`core/picformat.js`), Thành phần Biểu đồ, Trang chiếu Cái (`ppt/master.js`), In nâng cao (`core/printopts.js`), Dán đặc biệt PowerPoint; hợp nhất `UI_LAYOUT_WORD.json` | — | 5/5, 7/7, 4/4, 6/6 |
| 07/12 15:48 | selftest | 77 mục; Chromium 158 headless (Playwright) | `core/selftest.js` | 77/77 sau bản sửa Word của Antigravity |
| 07/12 15:50 | C6 tệp macro | `Excel-10 .xlsm`, `Word-10 .docm`, `PowerPoint-08 .pptm` trong `Test Office Public` | `test/mk_macro.py` | đọc lại đủ module VBA |
| 07/12 16:04 | Video Note 9 0 MB (tồn đọng) | `test_android_v020.ps1` dùng `adb screenrecord` từng đoạn 175 s + ghép ffmpeg | — | Note 9: video 1,2 MB |
| 07/12 16:30 | C7 Bảng tính > 6 MB | Bỏ qua engine Native, mở bằng giao diện Web; cài đặt `largeSheetEngine: "native"` để tắt | `core/shell.js`, Android `Bridge.java` (`isLargeSheet`, `sizeOf`); Windows: YEU_CAU_antigravity #7 | build web thử `dist-modern-t` OK |

### B. Kiểm thử Android (Claude)
| Thiết bị | Kết quả |
|---|---|
| Note 9 (SM-N960N, Android 10) + DeX + TV, job 040 | **39/39**: mở 23/23 tệp, DeX, TV, không văng, video 1,2 MB |
| Emulator Android 6 / 14 + TV, job 041 | **21/21** và **22/22**, selftest 77/77 |

### C. Windows (Antigravity A2–A4 lượt 1; Claude tiếp quản 17:23 khi Antigravity hết hạn mức)
- Lượt 1 (script `build_v020_windows.ps1` do Antigravity chạy, 16:09–18:14): đủ 27 tệp. Lượt 2 (job 044, Claude, có C7, 18:25–22:31; máy ngủ ~2 giờ khi mất kết nối).
- Bài học: gọi `Start-Process powershell -File` với đường dẫn có dấu cách phải trích dẫn (job 043 lỗi); đếm tệp bộ cài phải `-Recurse` vì bộ cài nằm trong thư mục con `Windows 7-8.1`/`Windows 10-11` (job 044 báo FAIL giả).
- A5 phần 1 (job 046, `test_compare_v020.ps1 -SkipCompare`): **25/25 tệp**, cài/gỡ **20/20** (Win7–8.1 x86/x64, Win10–11 x86/x64 × portable/.msi/Setup.exe), selftest **77/77**, DOCX→PDF, quét Office, `/api/ai_web_status`, video `windows_v020_qa.mp4`.
- A5 phần 2 / B2 (Antigravity, sau khi hồi hạn mức): so sánh 23 tệp `Test Office` với MS Office 16, ảnh chỉ trong `shots\internal`, báo cáo `coord\ms_compare_report.md`.

### C0. Windows (Antigravity)
Xem `v020\coord\TIEN_DO_antigravity.md` và `windows_qa_report.md` (A2 API A.I web, A2b đóng tiến trình trước khi cài/gỡ, A3 script phát hành + Universal, A4 build, A5 kiểm thử).

---

## v0.1.9 — 04/12/2026 (Claude + Google Antigravity `/swarm`; ChatGPT Codex: chủ dự án bỏ khỏi phiên này)

**Người thực hiện:** Claude (giao diện dùng chung `src\src`, Excel, Android, tài liệu, phát hành) và Google Antigravity (runner, đồng bộ repo tham chiếu, danh sách hàm Excel, tải ảnh tham chiếu, Windows, kiểm thử Windows + so sánh MS Office). Phân công: `v019\coord\PHAN_CONG_SWARM.md`.
**Quyết định đã chốt với chủ dự án (04/12/2026 08:41):** repo `YomiHub-Project/Yomi-Office-Open-Source`; giữ cách chia 9 APK + Windows (Win7–8.1 x86/x64, Win10–11 x86/x64/ARM64, Universal × Setup.exe/.msi/portable) + `.appxbundle` (chỉ Win10 1809+, Win7 không chạy appx); A.I "không đăng nhập" = trang chat chính thức trong ứng dụng, không tự gửi câu hỏi lên website; bỏ các link mã khai thác/crack/xóa watermark/thư viện thương mại; lưu tiến độ 5 phút/lần (Claude + Antigravity).

### A. Nhật ký thay đổi (Claude)
| Thời gian | Hạng mục | Lỗi / thay đổi | Tệp & dòng lệnh | Công cụ | Kết quả kiểm thử |
|---|---|---|---|---|---|
| 04/12/2026 08:52 | Tạo `v019` (coord, jobs, runner.ps1, checkpoint_loop.ps1, RUN_v019_BUILD_RUNNER.bat) | Chép `src\src` qua máy ảo quá chậm (48 tệp/3 phút) → giao robocopy cho Antigravity | `sed v018→v019` (giữ BOM) | device_bash | Antigravity robocopy 572 tệp, runner + checkpoint 5 phút chạy |
| 04/12/2026 09:00 | Hàm Excel còn thiếu (Feature Check #6/#11) | So 525 hàm hiện có với Excel 365 → thiếu IMPORTTEXT, IMPORTCSV (Excel 2025) | Mới `excel/functions3.js`: đọc tệp không đồng bộ (`Host.readPath`/`fetch`), `#GETTING_DATA` khi đang tải rồi tự tính lại, tệp lỗi → `#CONNECT!`; tách CSV/TSV theo RFC 4180, tự nhận dấu phân cách, BOM, bỏ/lấy hàng âm | esbuild 0.24 + node 22 (máy ảo) | 14/14 |
| 04/12/2026 09:03 | Phiên bản 0.1.9 | — | `core/util.js` VERSION; `build.gradle` versionName 0.1.9, versionCode 19010/19020/19030 (+ABI); `build_v019_android.ps1` | python | — |
| 04/12/2026 09:03 | Đường dẫn LibreOffice Android | `build.gradle` trỏ `../../../lo` = `v019\lo` (không có; `lo` dùng chung ở `v018`) | `rootProject.file('../../../../v018/lo/...')` | — | gradle tìm thấy jniLibs |
| 04/12/2026 09:05 | Menu ứng dụng ẩn dưới nút ☰ góc trên bên trái (Office Apps Creat & Update) | Thanh menu luôn hiện bên trái | `core/shell.js` startView: lớp `rail-drawer`, nút `.start-menu-btn` (aria-expanded), nền mờ `.rail-scrim`, Esc/bấm mục tự đóng; `styles/99-v019.css` (có -webkit-, chế độ tối, màn hình hẹp) | — | selftest "v019 Menu ☰" |
| 04/12/2026 09:10 | So sánh `test-doc-03.xlsm` với MS Office (BACKLOG A, Feature Check #29) | (1) mất chữ tiêu đề cột O/P/Q và hàng đánh số: vùng cố định tính từ A1, bỏ qua `sheetView topLeftCell` (L1 + xSplit 3 → phải cố định L:N); (2) nút "Bộ Lọc" neo trong cột ẩn E:F vẫn vẽ đè M5:N6 | `excel/xlsx.js`: freeze = topLeftCell + xSplit/ySplit; bỏ đối tượng twoCellAnchor (editAs twoCell) nằm trọn trong cột/hàng ẩn | phân tích XML (python), Edge headless + `#openurl=` | Ảnh nội bộ: tiêu đề O/P/Q hiện, không còn nút đè |
| 04/12/2026 09:12 | Build web lỗi "Could not resolve @formulajs/formulajs" | `tools/build.js` tìm deps ở `v019\deps` | `NM` thử lần lượt: node_modules → ../../deps → NODE_PATH → ../../../v018/deps | job 011–012 | build ok 48 s |
| 04/12/2026 09:14 | Route kiểm thử hiển thị `#openurl=<đường dẫn tương đối>` + `test/static_srv.js` | Chưa có cách tự mở tệp trong Edge headless | `main.js` (chặn `:`, `\`, `//` — chỉ cùng nguồn) | node, msedge --headless=new --screenshot | ảnh `shots\internal\web_t03_xlsm*.png` (chỉ nội bộ) |
| 04/12/2026 09:18 | 11 hàm theo danh sách Antigravity (A2, 535 hàm): ENTITY, FORMATNUMBER, .SetFields, .RemoveFields, .SetEntityText, .GetFields, .GetFieldNames, .GetFieldValues, .HasField, .SetIcon, .SetNumberFormat (kiểu dữ liệu tự tạo Excel 365) | Chưa có kiểu thực thể và cú pháp dấu chấm | Mới `excel/entity.js` (lớp `Entity`, toString/toJSON = văn bản hiển thị); `formula.js`: token `dot` chỉ sau ref/`)`/sref/chuỗi, `x.Hàm(...)` → `.HÀM(x, ...)`, `x.Trường` → FIELDVALUE, tên LET có dấu chấm, `num/str/&` với thực thể; `grid.js`: hiển thị ▣ văn bản / biểu tượng, định dạng ưu tiên của FORMATNUMBER | tra support.microsoft.com; esbuild + node | 23/23; tokenizer cũ không đổi (Sheet1!A1, 'My.Sheet'!B2, Table1[Col], .5, NORM.S.INV) |
| 04/12/2026 09:21 | **Lỗi nặng tồn từ v0.1.8**: `shiftFormula` (công thức dùng chung trong .xlsx, sao chép/kéo điền công thức) | Token tham chiếu ghi vị trí KẾT THÚC nhưng `srcPosOf`/`formulaRefs` coi là vị trí BẮT ĐẦU → `R12` dịch thành `R12R13` → `#NAME?` (cột STT trong test-doc-03) | `formula.js` tokenizer: `const st = i` + `push('ref', …, { p: st })` (3 chỗ); `refText`: tên sheet có dấu chấm/giống địa chỉ ô đặt trong nháy | node | shiftFormula 7/7; v018 tái hiện cùng lỗi (đã xác nhận không do v0.1.9 gây ra) |
| 04/12/2026 09:23 | `Table1[[#This Row],[Cột]]` → `#REF!` | `structRef` coi "#This Row" là tên cột | chỉ lấy tên cột khi có tiền tố `@` | node | xem dòng bảng bên dưới |
| 04/12/2026 09:23 | Sheet nạp chậm (lazy) bị công thức tham chiếu | Lần tính lại đầu trả rỗng, đè giá trị đã lưu (hàng 5–6 "Dự án…" của test-doc-03 trống) | `xlsx.js` cuối `readXlsx`: nạp ngay sheet có tên xuất hiện trong công thức/tên định nghĩa của các sheet đã nạp (lặp tối đa 6 vòng) | Edge headless | Hàng 5–6 hiện đúng như Excel |
| 04/12/2026 09:24 | 2 gradle chạy song song (job 010 vẫn build Android dù build web lỗi + job 013) → khóa `liblo-native-code.so` | Runner chạy job song song; script không dừng khi web lỗi | Dừng đúng PID (`taskkill /T`, job 016); `build_v019_android.ps1`: dừng nếu web lỗi + khóa `.build_lock` (40 phút) | PowerShell | — |
| 04/12/2026 09:26 | **Bảng Excel (Table/ListObject) chưa từng được đọc/ghi .xlsx** → mọi `Table1[...]` ra `#REF!`; lưu lại làm mất bảng | — | `xlsx.js`: đọc `xl/tables/*.xml` (displayName, ref, headerRowCount, totalsRowCount, tableColumn, tableStyleInfo); ghi `tableN.xml` + rels + `tableParts` + content-type, bỏ autoFilter cấp sheet trùng bảng; `formula.js` structRef: bảng không tiêu đề, hàng tổng, `[#Totals]`, `[#All]`, tên cột theo định nghĩa bảng | esbuild + node (JSZip) | 10/10 (đọc/tính/ghi); selftest khứ hồi "v019 Excel: Bảng" |
| 04/12/2026 09:26 | Kết quả selftest trên Windows (A3) | Edge headless không đẩy console ra stderr | `core/selftest.js`: ghi kết quả vào `<pre id="oostest-out">` + `data-oostest` để `--dump-dom` đọc | — | (đo ở phần kiểm thử) |
| 04/12/2026 09:27 | Đối chiếu Office Screen (90 ảnh) + PDF Screen (40 ảnh) (Feature Check #13/#27) | Ribbon Excel/Word/PowerPoint khớp nhóm lệnh MS Office; màn hình bắt đầu thiếu tab "Được chia sẻ với tôi" (cần OAuth cloud của chủ dự án); hộp thoại In PDF đủ như Foxit (phạm vi, lẻ/chẵn, đảo, co giãn, nhiều trang/tờ, booklet — có từ v0.0.8) | `v019\ref_screens` (Antigravity A6) — **có ảnh CCCD thật: chỉ nội bộ, không đăng** | PIL (ghép ảnh) | Ghi nhận |
| 04/12/2026 09:29 | Build web chính thức (universal/modern/legacy) → `v019\coord\WEB_DONE.txt` | — | job 020 `build_v019_android.ps1` | node 24, esbuild, Babel | 3/3 build ok (2.1 MB app.js ES5); gradle 9 APK chạy tiếp |
| 04/12/2026 09:50 | Selftest web trên Windows qua Edge headless | `--dump-dom` + `--virtual-time-budget`/`--timeout` chỉ trả DOM màn hình chính; stderr không có log console | job 015, 025–027 | msedge --headless=new | Không dùng được → selftest chạy trên Android (logcat) |
| 04/12/2026 10:00 | BACKLOG B — bảng tính lớn mở bằng engine Native trên Android > 35 s, không có lối thoát | Dòng trạng thái tĩnh | `NativeDocActivity.java`: đếm giây; sau 8 s chạm để mở nhanh bằng giao diện Web (`openInWeb()`), cờ `loadDone` (dừng khi tải xong/lỗi). Windows: Antigravity A3 (tiến trình nền STA, đồng hồ giây, Hủy / Mở bằng Web) | — | Kiểm thử trên emulator/Note 9 với `test-doc-06`/`test-doc-18` |

| 04/12/2026 11:30 | Bộ tài liệu thử công khai `Test Office Public` (C7) | `Test Office` là tài liệu thật → ảnh/video không đăng công khai được | 25 tệp giả lập (Word 9, Excel 9, PowerPoint 7; gồm .doc/.xls/.ppt/.odt/.ods/.odp) tạo bằng python-docx/openpyxl/python-pptx + LibreOffice; `test/mk_public_testset.py` + README | LibreOffice tính lại Excel-06 | 31/34 (3 khác do LibreOffice cũ thiếu XLOOKUP) |
| 04/12/2026 11:33 | `publish_v019.ps1` | Lệnh gán `$STG` nằm sau dấu `#` → README/docs không được chép; tệp khóa `.~lock*` lọt vào repo | Tách dòng `$STG`; robocopy `/XF '.~lock*' '~$*'` + xóa tệp khóa trước `git add` + `.gitignore`; chép `Test Office Public` vào `test/` | DryRun (job 210) + Parser | 177 tệp đúng phạm vi; 0 lỗi cú pháp |
| 04/12/2026 11:53 | 4 lỗi do Antigravity tìm bằng Test Office Public (11:37) | (1) `IF` điều kiện mảng: nhánh mảng trả nguyên mảng vào từng phần tử → `SUM(IF({1,2,3,4}>2,{1,2,3,4}))`=0; (2) tên bảng trần `ROWS(Table1)` → `#NAME?`; (3) docx bỏ qua `<m:oMath>`; (4) pptx bỏ qua `<p:timing>`, ghi `transition` trước `clrMapOvr` (sai thứ tự schema) | (1) `functions.js` IF lấy phần tử cùng vị trí, lan 1 hàng/1 cột; (2) `formula.js` tên bảng trần = vùng dữ liệu; (3) `word/omml.js` OMML → LaTeX → KaTeX, ghi lại `<m:oMath>`; (4) `pptx.js` đọc presetClass="entr" → `o.anim`, ghi `<p:timing>`, thứ tự cSld → clrMapOvr → transition → timing; selftest +3 = 56 | esbuild+node; xmldom/linkedom; python-pptx + LibreOffice | 11/12 đơn vị; Word-06 2 phương trình; PowerPoint-04 khứ hồi đúng |
| 04/12/2026 11:55–12:14 | Build lại 9 APK từ `dist-b` (job 220) | Bản trước dùng giao diện chưa có 4 bản sửa | `build_v019_android.ps1 -Suffix -b` (không đụng `dist` của Windows) | aapt badging | 9/9 |
| 04/12/2026 13:38 | Build lại `dist`/`dist-modern`/`dist-legacy` (job 224) → `WEB_DONE.txt` mới | Bộ Windows job 030 dùng giao diện cũ; dừng job 030 bị hệ thống chặn (tiến trình của Antigravity) → chờ chạy hết | `-SkipAndroid` | `app.js` có `presetClass` | Đạt |
| 04/12/2026 14:59–16:42 | Build Windows cuối (Antigravity job 036/037) | D: là HDD SMR (hàng đợi 11–13) → Pack.exe ~0,2 MB/s | `-BuildDir %TEMP%\yomi_v019_build` trên NVMe C: → ~13 phút/bản | Antigravity: 27/27 tệp, ARM64, chữ ký appxbundle | `WIN_DONE.txt` 16:42 |

### B. Trạng thái từng mục — sheet *Office Feature Check* (v0.1.9)
| # | Yêu cầu | Trạng thái v0.1.9 | Bằng chứng / ghi chú |
|---|---|---|---|
| 1 | Thực hiện sheet Office Apps Creat & Update | Xong phần làm được | Bảng C |
| 2 | Tên "Yomi-Office Open Source" | Đạt | aapt: label đúng trên 9 APK; selftest "v019 Tên & phiên bản" |
| 3 | Rà project sheet Project GitHub | Một phần | Antigravity A1: 184 repo (XV/XVI/XVII/VIII), clone 143, bỏ 8 repo trong danh sách loại trừ, 41 lỗi (38 timeout, 3 không tồn tại) — `v019\coord\ref_sync_v019.log` |
| 4 | Ổn định + offline App Feature Set | Đạt | selftest 53/53 (Note 9, Android 6), 52/53 (Android 14 — lỗi thời gian chờ của bài kiểm thử, đã sửa) |
| 5 | Word/Excel/PowerPoint ổn định | Đạt | Note 9 mở 23/23 tệp thật không văng; Android 6 8/8; Android 14 6/6 |
| 6 | Hàm Excel theo các website Excel Functions | **Đạt** | So 535 hàm (Antigravity A2) → thêm 13 hàm: IMPORTTEXT, IMPORTCSV, ENTITY, FORMATNUMBER, .SetFields, .RemoveFields, .SetEntityText, .GetFields, .GetFieldNames, .GetFieldValues, .HasField, .SetIcon, .SetNumberFormat → 535/535 |
| 7 | Tích hợp LibreOffice/OpenOffice/Google/OnlyOffice/WPS | Giữ nguyên + sửa đọc/ghi .xlsx | Engine Native = LibreOffice; WPS đóng nguồn |
| 8 | MathType | Đạt | selftest KaTeX; video Note 9 |
| 9 | So với Word/Excel/PowerPoint trên máy | Đang (Antigravity A5) | Claude so test-doc-03 → sửa 6 lỗi (mục A) |
| 10 | Con trỏ chuột | Giữ bản sửa v0.1.7 | — |
| 11 | Bổ sung tất cả hàm Excel | **Đạt** | như #6 |
| 12 | Bộ tính năng A.I | Đạt | selftest v007/v018 A.I |
| 13 | Đối chiếu Office Screen | Đã đối chiếu | 90 ảnh: ribbon khớp; thiếu tab "Được chia sẻ với tôi" (cần OAuth) |
| 14 | Word/Excel/PowerPoint đầy đủ & offline | Đạt | #4, #5 |
| 15 | Undo/Redo, AutoSave, chọn nhiều ô | Đạt | selftest |
| 16 | LibreOffice…Craft offline | Giữ nguyên | — |
| 17 | OOXML/ODF/Craft | Đạt + **Bảng Excel đọc/ghi .xlsx** | selftest "v019 Excel: Bảng (Table)" |
| 18 | Tương thích MS Office có sẵn | Đang (A5) | Tệp .xlsx ghi ra có tableParts/rels/content-type chuẩn |
| 19 | VBA & Macro | Đạt | selftest v006/v007 |
| 20 | A.I web/đăng nhập/API | Đạt (giữ quyết định: không tự gửi câu hỏi lên web) | — |
| 21 | Cập nhật phần mềm | Đạt | selftest v018 (GitHub Releases + tên bộ cài) |
| 22 | CamScanner | Đạt | selftest v007; video Note 9 |
| 23 | PDF (mục I, V, VI, VIII, XIII) | Đạt | selftest v007/v008 |
| 24 | Giao diện Word/Excel/PowerPoint | Đạt + menu ☰ | ảnh `android_note9_05_menu_open.png` |
| 25 | Tách/chia trang, thước | Đạt | selftest v006/v008 |
| 26 | Đồng bộ cloud + sửa chung | Một phần | Cần OAuth Client ID của chủ dự án |
| 27 | Giao diện trình đọc PDF theo ảnh | Đạt | 40 ảnh Foxit/iLovePDF: hộp thoại In đủ tùy chọn (v0.0.8) |
| 28 | Quét tệp Office trên máy | Đạt | Note 9: 105 tệp |
| 29 | Test Office vs MS Office, ảnh | Claude: test-doc-03 (ảnh nội bộ) · Windows: Antigravity A5 | Ảnh chứa tài liệu thật → chỉ nội bộ |
| 30 | Hàm liên kết nhiều sheet/bảng tính | Đạt | selftest v018 6/6 |
| 31 | Lưu khóa API | Đạt | có từ v0.1.7 |
| 32 | AirDrop & QuickShare | Giới hạn | AirDrop là giao thức Apple |
| 33 | DeX + chiếu TV, ảnh | Đạt | Note 9: DeX desktop + màn hình phụ + TV home; Android 14 emulator: màn hình phụ |

### C. Trạng thái — sheet *Office Apps Creat & Update* (v0.1.9)
| Yêu cầu | Trạng thái | Ghi chú |
|---|---|---|
| Tệp MS Office chưa tương thích/hiển thị đúng | **Sửa nhiều lỗi** | shiftFormula, Bảng Excel, [#This Row], freeze topLeftCell, đối tượng trong cột ẩn, sheet nạp chậm |
| Lỗi con trỏ chuột khi mở Excel | Giữ bản sửa v0.1.7 | — |
| Đồng nhất WebView / Native | Giữ v0.1.7 | Native mở lâu → đếm giây + chuyển sang Web (Android, Windows) |
| Menu ẩn dưới nút ☰ góc trên trái | **Xong** | selftest + ảnh Note 9 |
| Tích hợp tất cả tính năng các bộ Office | Một phần | Thêm hàm, bảng; không thể trọn vẹn trong một bản |
| PowerPoint Animation | Giữ v0.1.7 | — |
| Logo Yomi | Giữ v0.1.8 | — |
| README theo mẫu + Download + Trang chủ/Chính sách | Cập nhật README v0.1.9 | Phần phát hành |
| Free Claude Code | Giữ v0.1.8 | — |
| Cập nhật phần mềm | Giữ v0.1.8 | — |

### E. Kiểm thử Android (Claude)
| Thiết bị | APK | Kết quả | Bằng chứng |
|---|---|---|---|
| Samsung Galaxy Note 9 SM-N960N, Android 10, arm64 (thiết bị thật) | Android10plus-arm64-v8a (19032) | **38/39** — selftest 53/53, mở 23/23 tệp, quét 105 tệp, DeX desktop, màn hình phụ TV + TV home, không văng; video scrcpy 0 MB → quay lại bằng adb screenrecord | `v019\shots\android\android_note9_*.png`, `v019\video\android\android_note9_v0.1.9.mp4` (14.9 MB) |
| Emulator Android 6.0 API 23 x86_64 | Android6-7-x86_64 (19013) | **21/21** — selftest 53/53, 8/8 tệp | `android_a6_*`, video 2.2 MB |
| Emulator Android 14 API 34 x86_64 + màn hình phụ | Android10plus-x86_64 (19033) | **21/22** — selftest 52/53 (thời gian chờ của bài kiểm thử menu ☰ — đã sửa), 6/6 tệp, TV | `android_a14_*`, video 2.5 MB |

---

| APK có 4 bản sửa (12:07) | Note 9 (máy thật) **35/36** selftest 56/56, mở 23/23 tệp, DeX (lỗi duy nhất: video scrcpy 0 MB); emulator Android 6 **21/21**, Android 14 + TV **22/22**, selftest 56/56 | job 222, 223 | `v019\shots\android\android_note9b_*`, `a6b_*`, `a14b_*` |

## v0.1.8 — 25/11/2026 (Claude + Google Antigravity `/swarm`)

**Người thực hiện:** Claude (giao diện dùng chung, Android, tài liệu, phát hành) và Google Antigravity (Windows, đồng bộ mã nguồn tham chiếu, so sánh với MS Office, kiểm thử Note 9). Phân công: `v018\coord\PHAN_CONG_SWARM.md`.
**Quyết định đã chốt với chủ dự án:** repo `YomiHub-Project/Yomi-Office-Open-Source`; Android 9 APK (Android 6-7 / 8-9 / 10+ × arm64-v8a / armeabi-v7a / x86_64); Windows Win7–8.1 (x64, x86) + Win10–11 (x64, x86, ARM64) × (Setup .exe, .msi, portable .zip) + .appxbundle.

### A. Nhật ký thay đổi (Claude)
| Thời gian | Hạng mục | Lỗi / thay đổi | Tệp & dòng lệnh | Công cụ | Kết quả kiểm thử |
|---|---|---|---|---|---|
| 25/11/2026 14:18 | Tạo `v018`, chép `src/src` từ v017 | — | `cp -r v017/src/src v018/src/src` | device_bash | 85 tệp, 2.5 MB |
| 25/11/2026 14:20 | Đổi tên ứng dụng (Office Apps Creat & Update, Feature Check #2) | Tên cũ "Office Open Source" ở 91 chỗ (hộp thoại, tiêu đề, metadata docx/xlsx/pptx/pdf/odf/rtf, macro mẫu) | `sed 's/Office Open Source/Yomi-Office Open Source/g'` trên 40 tệp; `core/util.js`: `VERSION='0.1.8'`, `APP_NAME='Yomi-Office Open Source'`; `core/unify.js` dự phòng 0.1.8 | sed, grep | 91/91 thay thế, không còn tên cũ hiển thị |
| 25/11/2026 14:24 | Cập nhật phần mềm (Feature Check #21, sheet Update App Link) | **Lỗi:** chỉ quét Drive + MediaFire, bỏ sót nguồn chính GitHub Releases; không nhận tên bộ cài mới, không nhận `.msi` | `core/update.js`: thêm `DEFAULT_SOURCES.github`, `parseGitHubRelease()`, `listGitHub()` (API `/releases/latest`), `srcName()`; `FILE_RE` nhận `Yomi-Office-Open-Source-*` và `.msi`; `myEdition()/pickFile()` nhận edition Android theo CPU (`Android10plus-arm64-v8a`…) và `ed.msi`; `core/bstage.js:283` ghi nguồn | node (kiểm thử đơn vị `t.mjs`) | 7/7 trường hợp chọn đúng bộ cài (2 Android, Setup, MSI, portable, Win7 x86, appxbundle). Lần chạy đầu MSI chọn nhầm .exe → đã sửa, chạy lại đạt |
| 25/11/2026 14:28 | Tích hợp Free Claude Code vào cài đặt A.I (Office Apps Creat & Update) | Chưa có | `ai/ai.js`: nhà cung cấp `freeclaude` (Anthropic Messages, `http://127.0.0.1:8082/v1/messages`, token tùy chọn gửi ở `x-api-key` + `Bearer`, địa chỉ sửa được); ô "Token proxy (không bắt buộc)" trong Cài đặt A.I; dòng trạng thái hiện địa chỉ proxy. Dùng `Object.assign` (không dùng spread) để giữ tương thích WebView Android 6 | node + máy chủ giả lập FCC cổng 8082 (`fcc.mjs`) | 2/2: không token → trả lời; có token `tok123` → header đúng, trả lời đúng |
| 25/11/2026 14:33 | Quét tệp Office trên máy khi mở ứng dụng (Feature Check #28) | **Thiếu tính năng:** trước đây chỉ có danh sách Gần đây/Đã ghim | Mới `core/devscan.js` (`scan`, `walkWindows`, `normalize`, `startupScan`; bỏ qua thư mục hệ thống, tệp khóa `~$`; giới hạn 6000 thư mục / độ sâu 7 / 45 s / 5000 tệp); `core/host.js`: `Host.scanOffice()` (Android `OOSNative.scanOffice`, Windows `/api/scan_office`, rỗng → tự duyệt); `core/shell.js`: tab **Trên thiết bị** + nút Quét lại + tiến trình; Tùy chọn → Chung: "Quét tệp … khi mở ứng dụng"; `main.js`: `startupScan()` sau 4 s | node + host giả lập đọc thư mục thật `Test Office` | 23/23 tệp thật (4 Word, 6 Excel, 13 PowerPoint); bỏ qua đúng `node_modules`, `AppData`, `~$*.docx` |
| 25/11/2026 14:42 | Android: bộ cài theo CPU × phiên bản Android | v0.1.7: 1 APK/flavor chứa thư viện LibreOffice của **4 CPU** (719 MB chưa nén, APK 315 MB) | `app/build.gradle`: versionName 0.1.8; flavor legacy/android8/modern có `BuildConfig.EDITION` (Android6-7/Android8-9/Android10plus), versionCode 18010/18020/18030 (+1/2/3 theo ABI qua `versionCodeOverride`); `splits.abi` arm64-v8a/armeabi-v7a/x86_64; bỏ x86 32-bit | Gradle 8.3 | Lần 1: lỗi "Conflicting configuration … ndk abiFilters … splits" → bỏ `ndk.abiFilters`; offline thiếu jar AGP 8.2.1 → script tự build online |
| 25/11/2026 14:42 | Android: Feature Check #28 (quét tệp) | **Lỗi tồn đọng từ v0.1.6:** `Bridge.scanFiles()` có nhưng JS không gọi; chạy đồng bộ (đứng giao diện); tự mở màn hình xin quyền mỗi lần | `Bridge.java`: `scanOffice(id)` chạy luồng nền + callback, `requestFilesAccess()`, `hasFullAccess()`, `doScan(ask)`; thêm `mtime`, `dir`; `info()` trả `edition` (= EDITION + CPU thật của APK qua `nativeLibraryDir`) | — | chờ kiểm thử trên Note 9 |
| 25/11/2026 14:42 | Android: tên + logo | Tên "Office Open Source", icon cũ; script v0.1.7 chép mipmap từ `app\` Flutter cũ đè lên | `res/values/strings.xml` app_name = Yomi-Office Open Source; `mipmap-*/ic_launcher.png` 48–192 px từ logo Yomi (PIL, lề 6%); `build_v018_android.ps1` bỏ bước chép mipmap cũ | python PIL | ảnh xem trước `v018/shots/android/icon_preview.png` đạt |
| 25/11/2026 14:43 | Script PowerShell | **Lỗi:** `.ps1` tiếng Việt lưu UTF-8 không BOM → PowerShell 5.1 đọc sai, báo "Missing closing '}'" | Lưu `.ps1` bằng UTF-8 **có BOM** (`utf-8-sig`) | python | chạy lại đạt |
| 25/11/2026 14:46 | Excel: liên kết nhiều sheet / nhiều bảng tính (Feature Check #30) | Nghi `_3dSheets` gắn vĩnh viễn vào sheet → kiểm tra: **không lỗi** (bị xóa ngay ở `formula.js:336`) | Thêm selftest v018 | esbuild + node (`xl_test.mjs`) | 9/9 đạt: 3D, Sheet!A1, VLOOKUP sheet khác, `[Book2.xlsx]Data!A1`, `'[Book2.xlsx]Data'!B1` (tiếng Việt) |
| 25/11/2026 14:47 | Tự kiểm tra (#selftest) | Thêm 5 mục v018: tên/phiên bản, liên kết nhiều sheet/bảng tính, Cập nhật GitHub, Free Claude Code, quét tệp; route `#tool=devscan`; log `OOSDEVSCAN` | `core/selftest.js`, `main.js`, `core/devscan.js` | node --check | cú pháp đạt; chạy trên thiết bị ở bước kiểm thử |
| 25/11/2026 15:11 | Build 9 APK (lần 1 thành công) | Gradle bị khóa bởi daemon mồ côi của Android Studio (PID 34428, chạy từ 7:13) — Antigravity dừng daemon | `build_v018_android.ps1` (job 012) | Gradle 8.3, aapt | 9/9 APK: 76.9–94.0 MB (v0.1.7: 315 MB → giảm ~72–75%); aapt: label "Yomi-Office Open Source", minSdk 23/26/29, native-code đúng 1 CPU, versionCode 18011–18033 |
| 25/11/2026 15:21 | Kiểm thử emulator Android 6.0 (API 23, x86_64) | Video scrcpy = 0 MB trên emulator (sẽ dùng `adb emu screenrecord`) | `test_android_v018.ps1 -Avd OOS_Android6_API23` | adb, emulator, scrcpy | **19/20**: cài đặt, phiên bản 0.1.8, quét tệp 6/6, Trợ lý A.I, **selftest 49/49**, mở 6/6 tệp .doc/.docx/.xlsm (Native) không văng |
| 25/11/2026 15:25 | Lỗi giao diện phát hiện khi kiểm thử | Logo cũ ở thanh bên/màn hình chờ/favicon/About; thẻ DeX ghi cứng "(v0.1.7)"; nhiều chuỗi "v0.1.6/0.1.3" | `static/assets/office-logo-icon.png`, `office-logo-full.png` (dựng bằng System.Drawing, Segoe UI), `favicon.png`, `app.ico`; `static/index.html` (title, splash); `shell.js:556`, `dex.js` (4 chỗ), `host.js:361`, `suites.js` (2 chỗ) → `VERSION` | PIL, PowerShell System.Drawing | build lại (job 040) |
| 25/11/2026 15:31 | Kiểm thử emulator Android 14 (API 34) | Script chọn APK arm64 (giả lập) thay vì x86_64 → emulator quá tải "System UI isn't responding" (không phải ứng dụng văng); màn hình phụ overlay không chụp được | Sửa chọn CPU theo thứ tự của thiết bị; TV dùng `adb emu multidisplay add` | adb | **20/22**: selftest 49/49, quét 4/4, mở 4/4 tệp; 2 FAIL thuộc công cụ kiểm thử → chạy lại sau build 040 |
| 25/11/2026 15:35 | Build lại web + 9 APK (job 040) | Logo mới + phiên bản động | `build_v018_android.ps1` | Gradle (tăng dần ~6 phút) | 9/9 APK, 78–93 MB |
| 25/11/2026 15:51 | Emulator Android 6 (lượt 3, APK cuối) | Video: `adb emu screenrecord` tối đa 180 s + console cắt đường dẫn có dấu cách | Quay từng đoạn 175 s vào `%TEMP%` (Start-Job) + `ffmpeg -f concat` | adb, ffmpeg | **21/23**: selftest 49/49, quét 8/8, mở 8/8 tệp (.doc/.docx/.xlsm/.pptx), DeX desktop hiển thị (thanh tác vụ tiếng Việt, dock ứng dụng); 2 FAIL = video (script cũ) |
| 25/11/2026 16:00 | Emulator Android 14 x86_64 + TV | CPU chọn đúng x86_64 (không còn "System UI isn't responding") | — | adb, ffmpeg | **22/23**: selftest 49/49, mở 6/6, Presenter Console "MÀN HÌNH NGOÀI: ĐANG CHIẾU", **video 2.4 MB (3 đoạn)**; FAIL: `adb emu multidisplay` chưa tạo màn hình phụ |
| 25/11/2026 16:01 | Chuỗi phiên bản cứng trong DeX | Ghi chú Presenter "v0.1.6", báo cáo mẫu "V0.1.6", slide mẫu, URL `office-open-source/office-v0.1.6`, tên tệp mẫu | `core/dex.js` (6 chỗ) → `VERSION` / repo YomiHub | sed/python, node --check | build riêng cho Android (`-Suffix -a`, job 049) để không đè `dist` đang dùng cho đóng gói Windows (DeX chỉ có trên Android) |
| 25/11/2026 16:05 | Note 9 thật (Antigravity) | — | `test_android_v018.ps1 -Serial <adb-serial> -Dex -Tv` | adb | **37/39**: selftest 49/49, mở **23/23** tệp Test Office không văng; FAIL 1: script đọc chuỗi tiếng Anh "Display" nhưng OneUI tiếng Việt in "Lớp phủ #1" — màn hình phụ 1920×1080 **đã tạo** (mDisplayId=6) → Claude sửa script đếm `mDisplayId`; FAIL 2: scrcpy 0 MB → Antigravity quay bằng `screenrecord` khi kiểm thử thủ công |
| 25/11/2026 16:24 | Emulator Android 6 lượt cuối (APK 16:15, có sửa dex.js) | — | job 049 | adb, ffmpeg | **19/19 đạt** + **video** `android_emu_android6_final_v0.1.8.mp4` (3 đoạn, 2.4 MB) |
| 25/11/2026 16:20 | `licenses.txt` (nút "Giấy phép mã nguồn mở") + dòng đầu `app.js` ghi cứng "Office Open Source v0.1.1/v0.1.6" | `tools/build.js` đọc `APP_NAME`/`VERSION` từ `core/util.js`; vá trực tiếp 6 thư mục dist | python, node --check | 6/6 dist đã đúng "Yomi-Office Open Source v0.1.8" |
| 25/11/2026 16:27 | **Lưu tiến độ tự động 5 phút/lần** (chủ dự án yêu cầu 16:20) | Lần chạy đầu thoát sau 1 vòng (chưa rõ nguyên nhân; bản thử 3 vòng chạy đúng) → chạy lại với nhật ký lý do thoát | `v018/checkpoint_loop.ps1` → job `001_checkpoint_loop`: `coord/TIEN_DO_HIEN_TAI.md`, `coord/CHECKPOINT_LOG.md`, `checkpoints/<giờ>/` (giữ 36 bản) | PowerShell, ZipFile | bản 16:21, 16:27 đã lưu |
| 25/11/2026 16:28 | Build 9 APK cuối (dist-a có licenses mới) | — | job 061 `-SkipWeb -Suffix -a` | Gradle | đang chạy |
| 25/11/2026 16:35 | Sửa theo kết quả kiểm thử Note 9 (Antigravity) | (1) Tab Tùy chọn → Cập nhật vẫn ghi "Nguồn: Google Drive và MediaFire"; (2) hộp Tùy chọn 740 px tràn ngang trên màn hình dọc; (3) thiếu ô cấu hình nguồn GitHub | `tools/settings_gen.py:95` + `core/ui_settings.json` (mô tả nguồn mới); `core/update.js optionsSection`: ô "Kho GitHub (nguồn chính)", input `maxWidth:100%`; `styles/zz-backstage.css`: `@media (max-width: 780px)` (hộp 96vw, danh mục thành hàng tab cuộn ngang, nhãn/ô xuống dòng); vá chuỗi trong `dist*/app.js` cho Windows | python, sed | build cuối job 064 |
| 25/11/2026 16:35 | Hạn chế đã biết (không sửa ở v0.1.8) | Note 9: `t06.xlsm` (15.8 MB) và `t18.xlsx` (6.8 MB) mở bằng engine Native > 35 s | — | — | ghi vào RELEASE_NOTES |
| 25/11/2026 16:39 | Build 9 APK CUỐI (job 064) | Có: CSS Tùy chọn màn hình hẹp, nguồn GitHub, ô "Kho GitHub", licenses v0.1.8, dex.js | `build_v018_android.ps1 -Suffix -a` | Gradle | 9/9 APK; dist-a kiểm tra đủ 5 thay đổi |
| 25/11/2026 16:44 | Kiểm thử khói APK cuối, emulator Android 14 (job 066) | — | `test_android_v018.ps1 -Avd YomiHub056_Phone_API34 -MaxFiles 3` | adb | cài đặt, phiên bản 0.1.8 (18033, x86_64), quét tệp, A.I: PASS (selftest đang chạy) |
| 25/11/2026 16:42 | `version.json` + `SHA256_v0.1.8.md` | Khóa Windows `-exe/-msi/-zip` để update.js chọn theo tên tệp (MSI đúng) | `v018/publish/make_manifest_v018.ps1` | node (5/5 đúng) | chạy khi Windows xong |
| 25/11/2026 16:44 | **Đẩy lên GitHub — đợt 1** (job 070) | Mã nguồn + README + docs + Release v0.1.8 + 17 tệp đã có (9 APK + 8 bộ cài Windows), 2.35 GB | `v018/publish/publish_v018.ps1` | git (GitHub Desktop, GCM), curl, GitHub REST | ĐANG CHẠY — chạy lại sau khi Windows xong để bổ sung tệp còn thiếu |
| 25/11/2026 16:44 | Phối hợp | Đã gửi `/swarm` nhờ Antigravity kiểm lại hộp Tùy chọn trên Note 9 bằng APK cuối + báo thời gian xong Windows | — | computer-use | chờ |

### B. Trạng thái từng mục — sheet *Office Feature Check*
| # | Yêu cầu | Trạng thái | Bằng chứng / ghi chú |
|---|---|---|---|
| 1 | Thực hiện sheet Office Apps Creat & Update | Đang làm | Xem bảng B bên dưới (8 mục). |
| 2 | Tên ứng dụng "Yomi-Office Open Source" (cả tên sau khi cài) | Xong (Android) · Windows: Antigravity | 91 chuỗi giao diện + `APP_NAME`; Android `app_name`; aapt xác nhận label trên 9 APK; tiêu đề trang, màn hình chờ, logo mới. |
| 3 | Rà các project trong sheet Project GitHub, tối ưu & cập nhật | Một phần | Antigravity đồng bộ: 179 clone mới, 52 cập nhật, 217 đã mới nhất, 71 lỗi (58 timeout đang thử lại clone nông, 11 repo không còn tồn tại/riêng tư, 2 đường dẫn không hợp lệ trên Windows). Tích hợp mới ở bản này: Free Claude Code. |
| 4 | Ổn định & hoạt động offline của App Feature Set | Đạt trên emulator | selftest 49/49 trên Android 6 & 14: Word, Excel, PowerPoint, PDF (tạo/mở/trích chữ/DOCX/mật khẩu/nén), OCR vie+eng offline, CamScanner, MathType (KaTeX) — các mục này chạy không cần mạng. |
| 5 | Tính năng, độ ổn định Word/Excel/PowerPoint | Đạt trên emulator | Mở 6/6 (Android 6) và 4/4 (Android 14) tệp thật bằng engine Native, không văng; selftest Word/Excel/PPT khứ hồi DOCX/XLSX/PPTX đạt. |
| 6 | Cập nhật hàm Excel từ các website Excel Functions | Chưa làm ở bản này | Không thêm hàm mới ở v0.1.8. Bộ hàm hiện có từ v0.0.5–v0.0.6 vẫn đạt selftest. |
| 7 | Tích hợp LibreOffice/OpenOffice/Google/OnlyOffice/WPS | Giữ nguyên v0.1.7 | Engine Native = LibreOffice (Android 26.2, Windows 24.8/26.x). WPS là phần mềm đóng nguồn: chỉ có tương đương (JSA macro). Không bổ sung mới ở bản này. |
| 8 | MathType | Đạt selftest | `mathtype: KaTeX render` PASS. MathType gốc đóng nguồn: dùng KaTeX/LaTeX/MathML. |
| 9 | So với Word/Excel/PowerPoint trên máy, bổ sung tính năng thiếu | Antigravity (mục 29) | So sánh bằng `test_compare_v018.ps1` trên Windows. |
| 10 | Tính năng con trỏ chuột Word/Excel/PowerPoint | Giữ nguyên v0.1.7 | Sửa con trỏ Excel ở v0.1.7; bản này không đổi. |
| 11 | Bổ sung tất cả hàm Excel | Chưa làm ở bản này | Như mục 6. |
| 12 | Bộ tính năng A.I | Đạt | selftest A.I offline + Web + API; thêm Free Claude Code (thử proxy giả lập 2/2, selftest đạt). |
| 13 | Đối chiếu ảnh Office Screen, bổ sung tính năng | Chưa làm ở bản này | Không mở lại tài liệu Office Screen trong phiên này. |
| 14 | Word/Excel/PowerPoint đầy đủ & offline | Đạt (phần đã kiểm) | Xem mục 4–5. |
| 15 | Undo/Redo, AutoSave, chọn nhiều ô Excel | Đạt selftest | `excel: undo/redo` PASS; chọn nhiều ô & AutoSave giữ nguyên từ v0.1.7, Antigravity kiểm thủ công trên Note 9. |
| 16 | Tối ưu tích hợp LibreOffice…Craft offline | Giữ nguyên v0.1.7 | — |
| 17 | OOXML, ODF, Craft trong Word/Excel/PowerPoint | Đạt selftest | DOCX/XLSX/PPTX khứ hồi, `.ods/.odt/.odp` khứ hồi, RTF, XML 2003/SYLK/DIF/MHT PASS. |
| 18 | Tương thích Microsoft Office có sẵn | Antigravity (mục 29) | — |
| 19 | VBA & Macro | Đạt selftest | VBA Excel (.xlsm khứ hồi, class module), Word VBA (.docm), PowerPoint VBA (.pptm), JSA PASS. |
| 20 | A.I: web không đăng nhập / đăng nhập / khóa API | Đạt | Có từ v0.1.7; selftest v007 A.I PASS. |
| 21 | Cập nhật phần mềm trong Tùy chọn | **Đã sửa** | Thiếu nguồn chính GitHub Releases → đã thêm; nhận tên bộ cài mới + .msi; 7/7 kiểm thử đơn vị + selftest v018 PASS. |
| 22 | CamScanner | Đạt selftest | Nhận mép, nắn phối cảnh, lọc, xuất PDF PASS. |
| 23 | PDF: tích hợp mục I, V, VI, VIII, XIII | Giữ nguyên + đạt selftest | — |
| 24 | Giao diện Word/Excel/PowerPoint | Đạt (ảnh) | Ảnh chụp màn hình Android 6/14, Note 9. |
| 25 | Tách trang, chia trang, thước Word & Excel | Đạt selftest | `v008 Word phân trang`, `v008 Excel ngắt trang`, `Word thước kẻ` PASS. |
| 26 | Đồng bộ Google Drive/OneDrive/Dropbox/MediaFire + sửa chung | Một phần | Selftest đám mây (máy chủ giả lập) PASS. Sửa chung thời gian thực cần OAuth Client ID của chủ dự án — chưa có. |
| 27 | Giao diện trình đọc PDF theo tài liệu ảnh | Giữ nguyên v0.0.8 | — |
| 28 | Quét toàn bộ tệp trên máy, lọc Word/Excel/PowerPoint | **Đã sửa (lỗi tồn từ v0.1.6)** | Hàm Android có nhưng chưa từng được gọi → nối giao diện, quét nền, tab "Trên thiết bị", Windows `/api/scan_office`. Android 6: 6/6, Android 14: 4/4, máy ảo: 23/23. |
| 29 | Chạy Test Office so với MS Office gốc, ảnh chụp | Antigravity | — |
| 30 | Hàm liên kết nhiều sheet / nhiều bảng tính | Đạt | 9/9 (node) + selftest 6/6 trên Android 6 & 14. Nghi lỗi `_3dSheets` → kiểm tra: không lỗi. |
| 31 | Lưu khóa API trên máy | Đạt | Có từ v0.1.7 (localStorage + Host.saveConfig; Windows DPAPI). |
| 32 | AirDrop & QuickShare | Giới hạn | AirDrop là giao thức riêng của Apple — dùng Quick Share/chia sẻ Android + LAN Share. |
| 33 | Android DeX, trình chiếu lên TV, ảnh chụp | Đang kiểm | Emulator màn hình phụ 1920×1080 + Note 9 (Antigravity). DeX thật cần cáp HDMI/TV. |

### C. Trạng thái — sheet *Office Apps Creat & Update*
| Yêu cầu | Trạng thái | Ghi chú |
|---|---|---|
| Tương thích & hiển thị tệp MS Office | Đạt phần đã kiểm | Mở tệp thật bằng engine Native không văng; so sánh chi tiết với MS Office: Antigravity (mục 29). |
| Lỗi con trỏ chuột khi mở Excel | Giữ bản sửa v0.1.7 | — |
| Đồng nhất giao diện WebView & Native | Giữ bản v0.1.7 | — |
| Tích hợp tất cả tính năng các bộ Office (bắt buộc) | Một phần | Không thể làm trọn trong một bản; xem mục 3, 7, 16. |
| PowerPoint Animation | Giữ bản v0.1.7 | 12 hiệu ứng + ghi vào .pptx; trình chiếu chưa phát hoạt hình từng đối tượng (hạn chế cũ). |
| Đổi logo sang Yomi-Logo | **Xong** | Android mipmap 48–192 px, logo trong giao diện, favicon, app.ico; Windows: Antigravity. |
| README theo mẫu + nút Download + Trang chủ/Chính sách | Đang làm | Phần phát hành. |
| Tích hợp Free Claude Code vào cài đặt A.I | **Xong** | Proxy `http://127.0.0.1:8082/v1/messages`, token tùy chọn, địa chỉ sửa được (AGPL: chỉ kết nối, không nhúng mã). |

### D. Windows (Antigravity)
- Host Windows (`v018\src\platform\windows\*.cs`, 9 tệp C#): đổi tên/logo, `/api/info` trả `"msi"`, cập nhật qua `msiexec /i … /passive`, `POST /api/scan_office`, Free Claude Code, `ListGitHub`; biên dịch Roslyn `csc.exe` 0 lỗi.
- `build_v018_windows.ps1` (UTF-8 BOM, `$PROJ` động): sửa WiX `CNDL0230` (GUID MD5 cho KeyPath HKCU), `CNDL0117`, `-sice:ICE60`; loader ARM64; thêm bản Universal (All-AnyCPU → `Yomi-Office-Open-Source-0.1.8-Setup.exe/.msi/-portable.zip`, không ghi edition, giống quy ước bản phổ thông v0.1.7).
- **18:42 Antigravity ghi `WIN_DONE.txt`**: đủ Win7-8.1 x86/x64, Win10-11 x86/x64/ARM64, Universal (Setup + .msi + portable), `.appx` từng kiến trúc, `Yomi-Office-Open-Source-0.1.8.appxbundle` (691 MB), `DevCert.cer`; các bản có `licenses.txt` cũ đã đóng gói lại. Kiểm thử cài đặt (`build\qa_win`) đang chạy; ảnh `02_msi_Win7-8.1-*` chụp quá sớm (màn hình chờ), `04_yomi_home_screen` trắng → yêu cầu chụp lại (`YEU_CAU_antigravity.md` #9).
- (cũ) Tiến độ lúc 17:26: đã có Win7-8.1 x86/x64, Win10-11 x86/x64/ARM64, Universal (Setup + .msi + portable); đang đóng gói lại các bản build trước 16:20 (`licenses.txt` cũ) và `.appxbundle`. Kiểm thử cài đặt + so sánh 23 tệp với MS Office: chờ (`test_compare_v018.ps1`).
#### Kiểm thử Windows (Antigravity, `test_compare_v018.ps1`, 18:45–19:37; máy Windows x64 + Microsoft Office 16)
Báo cáo: `v018\coord\windows_qa_report.md` (lượt 1: 41/10; lượt 2 sau khi sửa script: 30/9) · ảnh `v018\shots\windows` · video `v018\video\windows\windows_v018_qa.mp4`.

| Hạng mục | Kết quả | Ghi chú |
|---|---|---|
| Đủ bộ cài đầu ra | Đạt | 27 tệp (5 edition + Universal × Setup/.msi/portable, 3 `.appx`, `.appxbundle`, `DevCert.cer`) |
| ARM64 (kiểm tra gói trên máy x64) | Đạt | `WebView2Loader.dll` arm64 đúng SHA-256, `edition.txt = Win10-11-ARM64` |
| `.appx`/`.appxbundle` | Có chữ ký, **chưa tin cậy** | `CN=OfficeOpenSourceDev` tự ký → `UnknownError`; phải cài `DevCert.cer` trước |
| portable.zip ×4 (Win7-8.1 x86/x64, Win10-11 x86/x64) | **4/4** | `/api/info` 0.1.8, `portable=true`; `/api/scan_office` 929–2853 tệp |
| .msi ×4 | **4/4** cài + gỡ | `msiexec /qn` exit 0, `msi=true` |
| Setup.exe /S ×4 | **4/4** (lượt 2) | Lượt 1 FAIL do script tìm sai khóa; khóa Uninstall thực tế `OfficeOpenSource` (DisplayName "Yomi-Office Open Source", 0.1.8) |
| LOK `--convert` DOCX→PDF, `/api/scan_office` | Đạt | PDF 112 KB; quét 4743–5000 tệp |
| Giao diện: Công cụ PDF, MathType, CamScanner, Trợ lý A.I | Hiển thị đúng (Claude xem ảnh `06–09_ui_*.png`) | Script vẫn đánh FAIL vì so khớp chuỗi; `05_ui_devscan` chỉ hiện Trang chủ, chưa thấy tab "Trên thiết bị" |
| `#selftest` trên Windows (Chrome headless) | **Chưa xác nhận** | `matched=False` (không đọc được dòng kết quả); cùng bundle web đạt 49/49 trên Android |
| Mở 23 tệp Test Office cạnh MS Office 16 | **21/23** hiển thị; 2 bảng tính lớn (15.8 MB `.xlsm`, 6.8 MB `.xlsx`) quá 25 s vẫn "Đang mở…" | Không văng. Sai khác hiển thị (vd `test-doc-03.xlsm`) → `BACKLOG_v0.1.9.md` |

### E. Kiểm thử thiết bị thật Samsung Galaxy Note 9 (Antigravity)
Thiết bị: SM-N960N, Android 10 (API 29), arm64-v8a, serial `<adb-serial>`. Nguồn: `v018\coord\TIEN_DO_antigravity.md`.

| Hạng mục | Kết quả | Ghi chú / bằng chứng |
|---|---|---|
| Script `test_android_v018.ps1 -Serial <adb-serial> -Dex -Tv` (15:45–15:59, APK job 040) | **37 đạt / 2 lỗi** | 2 lỗi đều do script kiểm thử: regex đếm màn hình phụ không khớp chuỗi OneUI tiếng Việt ("Lớp phủ #1", màn hình 1920×1080 thực tế đã tạo); scrcpy cho video 0 MB |
| Cài đặt, định danh gói | Đạt | versionName 0.1.8-android10, versionCode 18032, arm64-v8a |
| `#selftest` | **49/49** | gồm 5 mục mới v0.1.8 |
| Tab "Trên thiết bị" | Đạt | quét 105 tệp (Word 74, Excel 18, PowerPoint 13) |
| Mở 23 tệp Test Office | **23/23 không văng** | 21 hiển thị nhanh; `t06.xlsm` (15.8 MB) và `t18.xlsx` (6.8 MB) > 35 s bằng engine Native → hạn chế đã biết |
| Word / Excel / PowerPoint, PDF, MathType, CamScanner | Đạt (thủ công) | ảnh `manual_01b…06` trong `v018\shots\android` |
| Trợ lý A.I 3 chế độ + Free Claude Code | Đạt | `manual_07c_free_claude_code.png` |
| Quick Share | Đạt | Share Sheet có "Chia sẻ nhanh" |
| DeX desktop / trackpad / TV home | Đạt | `android_device_40_dex_desktop.png`, `android_device_52_tv_home.png` |
| Video toàn phiên | Đạt (quay bù `adb shell screenrecord` + ffmpeg) | `v018\video\android\android_device_v0.1.8.mp4` (14.1 MB) |
| Tùy chọn trên màn hình dọc + mô tả nguồn cập nhật | Lỗi lúc 16:11 → **đã sửa** (build 16:38), Antigravity xác minh lại: Đạt | `note9_final_options_chung.png`, `note9_final_options_capnhat.png` |


### F. Phát hành GitHub
| Lúc | Đợt | Kết quả |
|---|---|---|
| 16:47 | Đợt 1 (job 070) | Đẩy mã nguồn `9945e17` (257 tệp); tạo Release v0.1.8 (id 457911185); 17/17 tệp (9 APK + 8 bộ cài Windows); `releases/latest` = v0.1.8 |
| 17:04 | Đợt 1b (job 093, chủ dự án yêu cầu) | Commit `4ccaccb` (README, ghi chú phát hành + kỹ thuật); cập nhật nội dung Release; thêm Win10-11-x64 Setup/portable, Win10-11-x86.msi → **20/20 tệp, 2.96 GB**; GitHub Pages bật (`main /docs`) |
| 18:47 | Đợt 2 lần 1 (job 090) | `version.json` (25 mục) + `SHA256_v0.1.8.md` tạo xong; publish **DỪNG**: `.appxbundle` và `DevCert.cer` có 2 bản giống hệt ở `Windows\` và `Windows\Windows 10-11\` → sửa `publish_v018.ps1` / `make_manifest_v018.ps1`: cùng tên + cùng dung lượng thì giữ 1 bản, khác dung lượng thì vẫn dừng |
| 19:03 | Đợt 2 lần 2 (job 094) | commit `255c666` tạo trên máy, push lỗi: máy mất mạng (`Could not connect to server`) |
| 19:07–20:29 | Đợt 2 lần 3 (job 095) | push `4ccaccb..255c666`; tải `version.json`, `SHA256_v0.1.8.md`, `.appxbundle`, Universal, ARM64, các bản đóng gói lại (mạng 0.2–0.7 MB/s đến 20:25, sau đó ~10 MB/s); 1 lỗi `Win10-11-x64.msi` (curl 55, GitHub "Upload body timed out") |
| 20:29–20:33 | Kiểm SHA-256 (job 098, `-SkipSource`) | `publish_v018.ps1` so `digest` của GitHub với SHA-256 tệp máy → tải lại `Win10-11-x64.msi` + 5 bộ cài đóng gói lại cùng dung lượng (Win7-8.1 x86/x64 .msi, Win7-8.1 x86 Setup, Win10-11 x86 Setup…) |
| 20:34 | **Xác minh độc lập (Claude)** | Release v0.1.8: **31 tệp, 4.99 GB**; SHA-256 khớp **28/28** bộ cài với `SHA256_v0.1.8.md` (+ `version.json`, `SHA256_v0.1.8.md`, `DevCert.cer`); `releases/latest` = v0.1.8 |

`publish_v018.ps1` mới: `-MinAgeSec` bỏ qua tệp vừa ghi (tránh tải tệp đang build); khi Release đã có thì cập nhật nội dung theo `RELEASE_NOTES_v0.1.8.md`; tải lại tệp khi kích thước khác.

## G. 02/12/2026 — Kiểm tra GitHub, tải bằng chứng kiểm thử, dọn phiên bản cũ (Claude)

| Hạng mục | Kết quả | Lệnh/công cụ |
|---|---|---|
| So sánh mã nguồn cục bộ với GitHub | `src, static, styles, tools, test, tessdata, vendor_extra` khớp 100%; `platform/` chỉ khác các script cũ và tệp sinh ra (chủ ý không đăng) | `diff -rq`, `git fetch`, `git rev-list --left-right --count` |
| Tải bằng chứng kiểm thử | 117 tệp vào `test/tests/` (commit `ff43f9a`) gồm ảnh Android (Note 9, emulator 6/14), Windows và website, 3 video thủ công, 7 nhật ký | job 110–112 (git của GitHub Desktop) |
| Loại bỏ nội dung nhạy cảm | Không đăng ảnh và ảnh so sánh của 23 tài liệu thật, video toàn màn hình Windows hay video mở tài liệu. Đã làm mờ ngăn kéo ứng dụng và vùng tài liệu trong video, đổi tên tài liệu thành `test-doc-NN`, xóa serial ADB, đường dẫn người dùng, email, IP và danh sách package | `v018\publish\sanitize_tests.py`, tesseract OCR, ffmpeg `boxblur` |
| Bug tìm thấy | Đẩy lần đầu bị từ chối do non-fast-forward (có commit tải tệp qua web), đã sửa bằng `git rebase origin/main` | — |
| Chuyển phụ thuộc build | `v005\deps` → `v018\deps`, `v016\lo` → `v018\lo`; sửa `build.gradle`, `build_v018_android.ps1`, `build_v018_windows.ps1`, `tools/build.js`, `Launcher.cs` | job 114; kiểm tra lại bằng job 115–116: build web OK, gradle `mergeModernReleaseJniLibFolders` OK (224 .so) |
| Dọn phiên bản cũ | Sau khi người dùng xác nhận, xóa 119 mục (~76 GB): v005–v017, app Flutter, desktop_client, scripts, tools, logo, Screenshot, logs, .dmp, .bat/RELEASE_NOTES cũ; output v0.0.1–v0.1.7, Release_v0.1.6, bản portable 0.0.x; 32 script cũ trong `v018\src\platform`. Không đụng `D:\yh` (dùng chung nhiều dự án) | job 117 (cách ly) → 121 (`rd /s /q`) |
