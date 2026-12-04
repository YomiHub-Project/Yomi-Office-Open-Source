# 10 — Cấu trúc thư mục (đường dẫn thật, 25/11/2026)

```
D:\A.I Project\A.I Project - Office Open Source Project\
├─ output\                       ← bộ cài các phiên bản: v0.0.1 … v0.1.7, v0.1.8\{Android,Windows}, version.json
└─ Office Open Source Project\    ← GỐC DỰ ÁN ($PROJ)
   ├─ A.I Brain - Second Brain\  ← thư mục này
   ├─ TECHNICAL_UPDATE_NOTES.md   ← nhật ký kỹ thuật bắt buộc
   ├─ RELEASE_NOTES_vX.Y.Z.md
   ├─ RUN_vNNN_BUILD_RUNNER.bat   ← chạy runner job của phiên bản
   ├─ Test Office\               ← 24 tệp Word/Excel/PowerPoint để so sánh với MS Office
   ├─ logo\                      ← logo (Yomi-Office Open Source.png)
   ├─ v018\deps\node_modules     ← phụ thuộc build giao diện (chuyển từ v005 ngày 02/12/2026)
   ├─ v018\lo\                   ← LibreOffice (Android jniLibs/assets, Windows; chuyển từ v016 ngày 02/12/2026)
   ├─ v017\, v018\               ← mỗi phiên bản: src\src (giao diện), src\platform\{android,windows}, build\, jobs\, joblogs\, coord\, shots\, video\, test\
   ├─ app\                       ← Flutter cũ (v0.0.x) — KHÔNG dùng
   └─ desktop_client\            ← launcher C# cũ + assets
D:\yh\tools\                     ← jdk, android-sdk, git, wix314, scrcpy, ffmpeg, flutter…
D:\A.I Project\GitHub\          ← một số repo tham chiếu đã tải
```

## Cập nhật 04/12/2026 (v0.1.9)
- `v019\` là phiên bản đang làm: `src\src`, `src\platform`, `coord\`, `jobs\`, `joblogs\`, `shots\{android,windows,internal}`, `video\`, `publish\`, `ref_screens\` (ảnh tham chiếu — **nội bộ, có dữ liệu cá nhân**), `test\static_srv.js`.
- Phụ thuộc dùng chung VẪN ở `v018\deps\node_modules` và `v018\lo` — không xóa `v018` khi dọn phiên bản cũ (hoặc chuyển chúng ra thư mục `shared\` và sửa build.js/build.gradle/Launcher.cs).
- Repo tham chiếu đồng bộ cho v0.1.9: `D:\A.I Project\GitHub\v019_refs` (Antigravity A1).
- Bản clone repo phát hành dùng chung: `v018\publish\Yomi-Office-Open-Source` (publish_v019.ps1 tự dùng lại).
