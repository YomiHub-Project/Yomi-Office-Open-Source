# 15 — Quy tắc văn phòng (Office rules)

## Lưu tệp
1. **Lưu vào gói gốc.** Mở tệp thì giữ nguyên các byte gốc; khi lưu chỉ thay phần người dùng đã sửa. Không dựng lại cả gói từ mô hình trong bộ nhớ: phần ứng dụng chưa hiểu sẽ mất.
2. Tệp mở ra rồi lưu ngay, không sửa gì, phải giống bản gốc (trừ `docProps`).
3. Thử bằng **Microsoft Office thật** qua COM, không chỉ mở lại bằng chính ứng dụng.
4. Mỗi quan hệ (`.rels`) phải đúng `Type`; mỗi phần mới phải có trong `[Content_Types].xml`. Sai một chỗ là Office báo tệp hỏng.

## Excel
- Thứ tự phần tử trong `worksheet` là cố định (sheetPr, dimension, sheetViews, …, tableParts, extLst).
- Trang trong sổ có macro có thể không có tệp nội dung (`r:id=""`): giữ nguyên.
- Đổi công thức thì bỏ `calcChain.xml`. Giữ giá trị đã lưu khi chưa tính lại.
- Chèn/xóa hàng cột, đổi tên trang: sửa cả công thức trang khác, vùng tên, biểu đồ, định dạng có điều kiện, bảng, chú thích, neo của ảnh.

## Word
- Đánh số, kiểu, phần (section) lấy từ `numbering.xml`, `styles.xml`, `sectPr`; không suy từ hình thức.

## PowerPoint
- Phương trình nằm trong `mc:AlternateContent`; `mc:Fallback` phải là chữ đọc được.
- Biểu đồ phải ghi màu từng chuỗi: LibreOffice không tự suy ra.
