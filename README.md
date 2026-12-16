<div align="center">
  <img src="assets/app_icon.png" alt="IUH Word Formatter Icon" width="96" />
  <h1>IUH Word Formatter</h1>
  <p>
    <strong>Phần mềm miễn phí hỗ trợ sinh viên IUH kiểm tra lỗi, chuẩn hóa định dạng Word (.docx) &amp; tạo Trang bìa chuẩn cho bài thuyết minh đồ án, tiểu luận, khóa luận tốt nghiệp.</strong>
  </p>
  <p>
    <img src="https://img.shields.io/badge/Version-v1.1-153898?style=flat-square" alt="Version v1.1" />
    <img src="https://img.shields.io/badge/Platform-Windows%2010%2F11-0078D6?style=flat-square" alt="Windows" />
    <img src="https://img.shields.io/badge/Python-3.12-3776AB?style=flat-square" alt="Python 3.12" />
    <img src="https://img.shields.io/badge/License-MIT%20(Free)-16a34a?style=flat-square" alt="License MIT" />
    <img src="https://img.shields.io/badge/Author-Trai%20khoa%20X-f59e0b?style=flat-square" alt="Author Trai khoa X" />
  </p>
</div>

---

## Vì sao làm công cụ này?

Mùa đồ án, tiểu luận hay khóa luận tốt nghiệp, nỗi ám ảnh lớn nhất của sinh viên không chỉ là làm nội dung mà còn là **ngồi chỉnh Word đến 2 giờ sáng**: sai lề đóng gáy, lẫn font chữ, gõ tay chương mục nên không nhảy Mục lục tự động, đánh số trang La Mã / Ả Rập bị dính nhau, hay chèn bảng nhiều cột bị gãy chữ xấu.

**IUH Word Formatter** được viết bởi **Trai khoa X** để chia sẻ **miễn phí 100%** cho sinh viên Trường Đại học Công nghiệp TP.HCM (IUH) — chạy **hoàn toàn offline trên máy tính Windows**, bảo mật tuyệt đối (không upload bài làm lên mạng) và **không bao giờ sửa đè file gốc**.

---

## Có gì mới ở phiên bản v1.1?

Cảm ơn các bạn sinh viên đã trải nghiệm v1.0 và gửi góp ý chi tiết! Bản **v1.1** tập trung nâng độ chính xác khi phân tích cấu trúc bài làm và độ an toàn khi xử lý XML Word:

- **Nhận diện tiêu đề chính 2 tầng thông minh:**
  - **Tầng 1 (ưu tiên):** `CHƯƠNG`, `CHAPTER` (`Chương 1`, `Chương I`, `Chapter 1`...). Khi bài đã có Chương/Chapter, phần mềm sẽ không nâng nhầm các mục `Phần 1...` hay `Mục 1...` nằm bên trong chương lên Heading 1.
  - **Tầng 2 (dự phòng cho tiểu luận / báo cáo không chia Chương):** Tự động chuyển sang nhận diện `PHẦN`, `CHỦ ĐỀ`, `MỤC` (`Phần 1`, `Phần I`, `Chủ đề 1`, `Mục 1`...); nếu vẫn không có sẽ fallback sang đoạn đầu tiên mang style `Heading 1` ngoài phần mở đầu.
- **Chặn nhận nhầm câu văn & Mục lục gõ tay:**
  - Không nhận nhầm câu văn nhắc tên chương trong Lời mở đầu (VD: *"Chương 1 trình bày tổng quan về đề tài."*) thành tiêu đề Chương.
  - Mở rộng nhận diện Mục lục gõ tay dùng từ 3 dấu chấm (`...`) hoặc nhiều khoảng trắng trước số trang; bỏ kiểm tra font đối với đoạn công thức toán và Mục lục.
- **Nâng cấp độ an toàn XML & bố cục Word:**
  - Giữ nguyên thẻ XML inline (`w:tab`, `w:br`, `w:footnoteReference`, `w:drawing`) khi in hoa tiêu đề và dọn khoảng trắng thừa.
  - Khi xóa dòng Enter trống thừa, tự động giữ lại đoạn chứa ngắt section (`w:sectPr`), ngắt trang cứng (`Page Break`) và thẻ trường (`w:fldChar`).
  - Tránh chèn trùng Section Break gây trang trắng thừa; hỗ trợ xử lý chuẩn bảng có ô gộp (merged cells).
  - Bọc an toàn từng nhóm cập nhật Mục lục/Danh mục/Header/Footer qua Word COM; hiển thị thông báo tiếng Việt rõ ràng nếu file đích đang bị khóa mở trong Microsoft Word.
- **Trang bìa & Tự học chuẩn từ file Mẫu chính xác hơn:**
  - Cô lập khung viền Trang bìa sang riêng Section đầu ngay cả với tiểu luận ngắn không có Lời mở đầu/Chương (và không gắn nhầm Header/số trang lên Trang bìa).
  - Nhận diện Khoa/Viện 2 lượt để tránh từ tiếng Anh (`fit`, `feet`...) nhận nhầm Khoa CNTT/Điện; ưu tiên trang khổ đứng (Portrait) để tránh học nhầm Phụ lục bản vẽ khổ ngang; đồng bộ đầy đủ tên *Viện Khoa học Công nghệ và Quản lý Môi trường (IESEM)*.
  - Tự động lọc ký tự cấm tên file Windows khi xuất Trang bìa độc lập và luôn dọn sạch file tạm sau khi tạo mẫu.

---

## Tính năng nổi bật

### 1. Quét kiểm tra lỗi (Word Linter) & Tự động chuẩn hóa 1 chạm
- Tự quét và liệt kê rõ các lỗi định dạng phổ biến: sai khổ giấy A4, sai lề, trộn font lạ (Calibri/Arial/Cambria...), sai cỡ chữ, giãn dòng, chưa căn đều Justify, dòng Enter trống thừa, ảnh tràn lề, tiêu đề chưa gắn Heading Style, bảng thiếu lặp dòng tiêu đề.
- Tự động sửa an toàn và xuất ra file mới `*_DaDinhDang.docx` (giữ nguyên vẹn file gốc, bảo vệ trang bìa và công thức toán).
- Tự chia **3 Section** thông minh: **Trang bìa** (không số, không Header) → **Phần mở đầu** (đánh số La Mã `I, II, III` hoặc `i, ii, iii`) → **Chương 1 trở đi** (số Ả Rập reset từ `1`).
- Tự tối ưu bảng biểu nhiều cột (`>= 6` cột giảm cỡ chữ gọn gàng chống gãy chữ, bật lặp tiêu đề khi sang trang mới, cấm cắt ngang dòng).
- Tự gọi Microsoft Word (chạy ngầm) để cập nhật lại **Mục lục tự động** và **Số trang**.

<p align="center">
  <img src="docs/screenshots/01_dinh_dang_va_quet_loi.png" alt="Định dạng và kiểm tra lỗi bài thuyết minh Word" width="90%" />
</p>

---

### 2. Tạo Trang Bìa chuẩn IUH (Đủ 19 Khoa / Viện & Logo mới HD)
- Hỗ trợ sẵn danh sách đủ **15 Khoa + 4 Viện** trực thuộc IUH, kèm **Logo IUH nhận diện mới bản HD sắc nét** (có nút đổi logo Khoa riêng nếu cần) và khung viền xanh dương đậm chuẩn bìa.
- **Nhập tên GVHD 1 lần — tự đồng bộ lên cả Trang bìa lẫn Header đầu trang** của toàn bộ báo cáo.
- **Nhập nhanh nhóm sinh viên gom theo lớp** không cần gõ lặp lớp nhiều lần, có bảng xem trước trực tiếp:
  ```text
  DHCK19A (Nguyễn Văn A - 23000001, Trần Thị B - 23000002, Lê Văn C - 23000003)
  DHCK19B (Phạm Thị D - 23000004)
  ```
- Hỗ trợ xuất file Trang bìa riêng (`.docx`) hoặc gắn trực tiếp lên đầu bài thuyết minh khi định dạng (có cảnh báo nếu chọn lệch Khoa giữa Trang bìa và Quy chuẩn).

<p align="center">
  <img src="docs/screenshots/02_tao_trang_bia_iuh.png" alt="Tạo Trang Bìa chuẩn IUH và nhập sinh viên gom theo lớp" width="90%" />
</p>

<details>
  <summary><strong>Xem ảnh Trang bìa thực tế xuất ra từ phần mềm</strong></summary>
  <br />
  <p align="center">
    <img src="docs/screenshots/04_trang_bia_word_mau.png" alt="Trang bìa Word thành phẩm" width="52%" />
  </p>
</details>

---

### 3. Kho Quy chuẩn & Tự học thông số từ file Mẫu (`.docx`) của mọi Khoa
Mỗi Khoa/Viện tại IUH có thể quy định khác nhau một chút về lề, giãn dòng, cỡ tiêu đề hay kiểu đánh số trang. Thay vì chỉnh tay từng thông số, bạn chỉ cần tải file `.docx` mẫu chính thức của Khoa mình rồi nạp vào tab **Quy chuẩn & Học từ Mẫu**:
- Phần mềm tự đọc chính xác Lề trang, Font, Cỡ chữ, Giãn dòng, Thụt đầu dòng, Tiêu đề, Header/Footer và **tự nhận diện tên Khoa/Viện**.
- Lưu thành bộ **Preset (`.json`)** để dùng lâu dài hoặc chia sẻ cho bạn cùng lớp/khoa.

<p align="center">
  <img src="docs/screenshots/03_quy_chuan_va_hoc_tu_mau.png" alt="Kho quy chuẩn và tự học từ file mẫu .docx" width="90%" />
</p>

---

## Presets có sẵn

Thư mục `presets/` gồm các preset tham khảo cho Khoa Công nghệ Điện tử:
- `presets/iuh_fet_tieu_luan.json` — trích từ mẫu tiểu luận môn Cơ sở Viễn thông (2021); khổ Letter.
- `presets/iuh_fet_kltn.json` — trích thông số hiển thị trong mẫu KLTN được cung cấp; khổ A4.

Hai preset đặt `verified: false` vì tài liệu mẫu không xác nhận đây là quy định hiện hành áp dụng toàn Khoa. Đối chiếu yêu cầu môn học/Khoa trước khi nộp.

## Hướng dẫn tải và sử dụng

### Cách 1: Tải bản `.exe` chạy ngay (Khuyên dùng — không cần cài Python)
1. Vào mục **[Releases](../../releases)** ở cột bên phải và tải về file **`IUH_Word_Formatter.exe`**.
2. Nhấn đúp mở file để sử dụng ngay trên Windows 10/11 (nếu máy có sẵn Microsoft Word thì phần mềm sẽ tự cập nhật luôn Mục lục).
   > **Lưu ý Windows SmartScreen:** Vì phần mềm chia sẻ miễn phí chưa mua chứng chỉ ký số thương mại, lần đầu mở Windows có thể hiện bảng cảnh báo xanh — chọn **`More info`** → **`Run anyway`** là chạy bình thường.

### Cách 2: Chạy từ mã nguồn (dành cho các bạn muốn vọc code / đóng góp)
```bash
git clone https://github.com/TraiKhoaX/iuh-word-formatter.git
cd iuh-word-formatter
uv venv .venv --python 3.12
uv pip install --python .venv/Scripts/python.exe python-docx customtkinter pywin32 pillow
.venv/Scripts/python.exe main.py
```

---

## Lưu ý quan trọng trước khi nộp bài

> **Hãy luôn tự mở Word kiểm tra lại toàn bộ bài bằng tay sau khi xuất file!**
>
> Phần mềm chỉ đóng vai trò công cụ hỗ trợ định dạng nhanh các lỗi phổ biến, không thể thay thế 100% việc rà soát thủ công (đặc biệt với công thức toán, hình vẽ phức tạp, bảng ghép ô hoặc yêu cầu riêng của từng Giảng viên). Trước khi in/nộp, nhớ kiểm tra lại:
> - [ ] Trang bìa (Tên Khoa/Viện, tên đề tài, GVHD, danh sách SV/MSSV/Lớp, khung viền)
> - [ ] Mục lục, Danh mục Hình/Bảng (nếu lệch số trang: bấm `Ctrl + A` → nhấn `F9`)
> - [ ] Số trang từng phần (Bìa không số → La Mã → Ả Rập từ Chương 1)
> - [ ] Công thức toán, bảng biểu dài, bố cục hình ảnh và tài liệu tham khảo

---

## Đóng góp & Tác giả

- **Tác giả:** **Trai khoa X** *(Trường Đại học Công nghiệp TP.HCM — IUH)*
- Rất hoan nghênh các bạn sinh viên các Khoa/Viện khác đóng góp thêm bộ file Preset `.json` chuẩn của Khoa mình qua Pull Request hoặc gửi góp ý trong mục **Issues** để công cụ ngày càng hoàn thiện hơn cho sinh viên IUH!
- **Giấy phép:** MIT — Chia sẻ miễn phí cho cộng đồng sinh viên.
