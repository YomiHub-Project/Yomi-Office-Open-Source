# 17 — Cách viết README

- Bản gốc của README nằm ở `vNNN\publish\staging\README.md`; script phát hành điền bảng tải Windows vào chỗ `<!-- WINDOWS_TABLE -->`. Không sửa README trực tiếp trên GitHub vì lần phát hành sau sẽ ghi đè.
- Thứ tự: logo và huy hiệu, nút Tải về (`/releases/latest`), một câu giới thiệu, Mục lục, Có gì mới, Tính năng, Cài đặt (bảng tải), Sử dụng, Website, Kiểm thử, Công nghệ, Tác giả, Ghi nhận.
- "Có gì mới" viết theo lợi ích của người dùng, tối đa khoảng 15 dòng; chi tiết để trong `RELEASE_NOTES_vX.Y.Z.md`.
- Mỗi liên kết tải trỏ đúng tệp của phiên bản đang phát hành; kiểm mã trả về 200/302 sau khi đẩy.
- Không hứa quá: tính năng chưa thử thì không ghi; hạn chế phải nêu.
- Số liệu (dung lượng, số bài tự kiểm tra, tốc độ) phải lấy từ lần đo của chính bản đó.
- Không đưa ảnh có tài liệu thật, tên người, email, số serial.
