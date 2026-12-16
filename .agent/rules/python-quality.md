# Quy chuẩn chất lượng mã nguồn Python — `iuh-word-formatter`

Khi chỉnh sửa hoặc viết mới mã nguồn Python trong dự án này, bắt buộc tuân thủ các nguyên tắc sau:

1. **Cấm điều kiện thừa (tautology / dead code):**
   - Không viết các biểu thức điều kiện luôn đúng hoặc luôn sai trong các khối `if` / `elif` lồng nhau (ví dụ kiểm tra lại biến đã chắc chắn đúng ở nhánh ngoài).
   - Loại bỏ các nhánh dead code không bao giờ đạt tới.

2. **An toàn thao tác XML inline trong `python-docx`:**
   - **Không** gán trực tiếp `run.text = ...` lên các `Run` hiện có nếu có nguy cơ xóa mất thẻ XML inline (`w:tab`, `w:br`, `w:footnoteReference`, `w:drawing`, `w:fldChar`, ...).
   - Luôn cập nhật văn bản trực tiếp trên từng phần tử con `w:t` của `run._r` thông qua hàm helper an toàn.

3. **Bảo vệ tuyệt đối dữ liệu người dùng:**
   - **Không bao giờ** ghi đè lên file gốc (`.docx` đầu vào) của người dùng; luôn xuất ra đường dẫn file mới và thông báo lỗi tiếng Việt rõ ràng nếu file đích đang bị khóa (ví dụ đang mở trong Microsoft Word).

4. **Kiểm tra tĩnh bắt buộc trước khi hoàn tất:**
   - Trước khi báo hoàn tất bất kỳ tác vụ chỉnh sửa mã Python nào, bắt buộc chạy:
     ```powershell
     .venv\Scripts\ruff.exe check .
     ```
   - Xử lý sạch 100% cảnh báo và lỗi trước khi kết thúc.
