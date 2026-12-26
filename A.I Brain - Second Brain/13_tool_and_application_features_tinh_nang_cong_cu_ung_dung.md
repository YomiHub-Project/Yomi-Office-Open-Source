# 13 — Tính năng công cụ và ứng dụng

Tra nhanh "tính năng này nằm ở tệp nào, thử bằng gì". Đường dẫn tính từ `vNNN\src\src`.

## Dùng chung
| Tính năng | Tệp | Thử bằng |
|---|---|---|
| Khung ứng dụng, mở/lưu, tự lưu | `core/shell.js`, `core/store.js` | `#selftest=core` |
| Cầu nối Android/Windows/trình duyệt | `core/host.js` | thiết bị thật |
| Lịch sử phiên bản, thuộc tính, xóa thông tin cá nhân | `core/versions.js`, `core/docinfo.js` | `#selftest=shared` |
| SmartArt, Đọc to | `core/smartart.js`, `core/readaloud.js` | `#selftest=shared` |
| Hình: 36 kiểu, hợp nhất, sửa điểm, mực thành hình | `core/shapes.js`, `core/geom.js`, `core/draw021.js` | `#selftest=shared` |
| Biểu đồ trong Word/PowerPoint | `core/chartpart.js` | lưu rồi mở bằng Office |
| Phương trình LaTeX ↔ OMML | `math/omml_out.js`, `math/math.js` | `#selftest=shared` |
| Cập nhật phần mềm | `core/update.js` (tên bộ cài là hợp đồng, không đổi) | `#selftest=core` |
| Trợ lý A.I | `ai/ai.js`, `static/ai_webask.js` | `#tool=ai` |
| DeX, TV, bàn rê ảo | `core/dex16.js`, `core/dex.js` | `#dex=tvhome`, `#dex=trackpad` |

## Word, Excel, PowerPoint
| Tính năng | Tệp |
|---|---|
| Lưu vào gói gốc (giữ phần chưa hiểu) | `word/pkg.js`, `excel/xpkg.js`, `ppt/pkg.js` |
| Kiểu và đánh số thật của Word | `word/wstyle.js` |
| Phong bì, nhãn, trộn thư điện tử | `word/mail021.js` |
| Công thức, tính lại từng phần, Solver | `excel/formula.js`, `excel/calcgraph.js`, `core/solver.js` |
| Hoạt hình | `ppt/anim.js` |
| Diễn giả hai màn hình | `ppt/extshow.js`, Android `SecondScreen.java`, Windows `Launcher.cs` (`extshow`) |

## Thêm một lệnh vào Ribbon
1. Viết lệnh trong `{word,excel,ppt}/…`, nối ở `{word,excel,ppt}/ribbon.js`.
2. Lệnh trên tab thường phải có thêm trong `core/ui_layout.json`; tab ngữ cảnh lấy thẳng từ `ribbon.js`.
3. Biểu tượng phải có trong `tools/lucide.json`.
4. Thêm bài tự kiểm tra **gọi đúng lệnh và kiểm kết quả**, không chỉ kiểm "nút có tồn tại".
