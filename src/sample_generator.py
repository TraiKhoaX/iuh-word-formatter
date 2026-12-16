"""Tạo file Word mẫu bị lỗi (để test app ngay) và file Mẫu chuẩn FME (để test tự học Preset)."""

from __future__ import annotations

import io
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from PIL import Image, ImageDraw

from src.doc_formatter import format_document
from src.models import FormatOptions, FormattingPreset


def _create_demo_diagram_bytes() -> io.BytesIO:
    """Vẽ một sơ đồ cơ khí đơn giản bằng Pillow để chèn vào file mẫu test."""
    img = Image.new("RGB", (1100, 460), color=(248, 250, 252))
    draw = ImageDraw.Draw(img)
    draw.rectangle([16, 16, 1084, 444], outline=(30, 64, 175), width=4)
    draw.rectangle([90, 150, 290, 310], fill=(219, 234, 254), outline=(30, 58, 138), width=3)
    draw.text((135, 220), "AC SERVO 750W", fill=(15, 23, 42))
    draw.line([(290, 230), (470, 230)], fill=(15, 23, 42), width=6)
    draw.ellipse([470, 130, 670, 330], fill=(224, 242, 254), outline=(2, 132, 199), width=4)
    draw.text((518, 220), "BANH LAN D108", fill=(15, 23, 42))
    draw.line([(670, 230), (800, 230)], fill=(220, 38, 38), width=5)
    draw.ellipse([800, 165, 930, 295], fill=(254, 226, 226), outline=(185, 28, 28), width=4)
    draw.text((818, 222), "CON LAN D60", fill=(15, 23, 42))
    draw.text((310, 45), "SO DO NGUYEN LY CO CAU PHONG CAU LONG (DEMO TEST)", fill=(30, 58, 138))

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf


def _add_toc_field(paragraph) -> None:
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    run._r.append(fld_begin)

    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = ' TOC \\o "1-3" \\h \\z \\u '
    run._r.append(instr)

    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    run._r.append(fld_sep)

    placeholder = paragraph.add_run("(Mục lục tự động sẽ được Word cập nhật tại đây)")
    placeholder.italic = True

    run_end = paragraph.add_run()
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run_end._r.append(fld_end)


def generate_messy_sample_docx(output_path: str | Path) -> Path:
    """
    Tạo một file thuyết minh đồ án cơ khí cố tình chứa các lỗi phổ biến của sinh viên:
    - Khổ Letter / lề mặc định 2.54 cm
    - Trộn lẫn font Calibri, Arial, Times New Roman; cỡ chữ 11, 12, 14
    - Không dùng Heading Style cho Chương / 1.1 / 1.1.1
    - Bấm nhiều dòng Enter trống thừa
    - Hình ảnh căn trái và rộng tràn lề trang
    - Tên bảng bị in nghiêng lệch chuẩn, bảng 8 cột chữ 13pt dễ vỡ chữ, thiếu Repeat Header Row
    - Chưa chia Section / chưa có Header kẻ đôi / chưa đánh số trang La Mã & Ả Rập
    """
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    doc = Document()

    # Cố tình đặt lề mặc định sai chuẩn IUH (2.54 cm tất cả)
    sec = doc.sections[0]
    sec.page_width = Cm(21.59)  # Letter width (sai chuẩn A4!)
    sec.page_height = Cm(27.94)
    sec.top_margin = Cm(2.54)
    sec.bottom_margin = Cm(2.54)
    sec.left_margin = Cm(2.54)
    sec.right_margin = Cm(2.54)

    # --- TRANG BÌA ---
    for text, size, bold in [
        ("BỘ CÔNG THƯƠNG", 14, True),
        ("TRƯỜNG ĐẠI HỌC CÔNG NGHIỆP TP. HỒ CHÍ MINH", 14, True),
        ("KHOA CÔNG NGHỆ CƠ KHÍ", 14, True),
        ("", 13, False),
        ("ĐỒ ÁN THIẾT KẾ CƠ KHÍ 2", 20, True),
        ("ĐỀ TÀI: TÍNH TOÁN VÀ THIẾT KẾ MÁY BẮN CẦU LÔNG", 15, True),
    ]:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(text)
        r.font.name = "Arial"  # Cố tình sai font
        r.font.size = Pt(size)
        r.bold = bold

    p_gvhd = doc.add_paragraph()
    r = p_gvhd.add_run("Giảng viên hướng dẫn: TS. NGUYỄN VĂN A\nSinh viên thực hiện: Nhóm 1 – Ca 1")
    r.font.name = "Calibri"
    r.font.size = Pt(12)
    r.bold = True

    cover_tbl = doc.add_table(rows=4, cols=4)
    cover_tbl.style = "Table Grid"
    cover_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    headers = ["Họ và tên", "MSSV", "Lớp", "Ký tên"]
    rows_data = [
        ["NGUYỄN VĂN A", "23000001", "DHCK19A", ""],
        ["TRẦN THỊ B", "23000002", "DHCK19A", ""],
        ["LÊ VĂN C", "23000003", "DHCK19A", ""],
    ]
    for c_idx, text in enumerate(headers):
        cover_tbl.rows[0].cells[c_idx].text = text
    for r_idx, row_vals in enumerate(rows_data, start=1):
        for c_idx, val in enumerate(row_vals):
            cover_tbl.rows[r_idx].cells[c_idx].text = val

    p_date = doc.add_paragraph()
    p_date.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p_date.add_run("Tp. Hồ Chí Minh, ngày 24 tháng 8 năm 2026")
    r.italic = True

    # Cố tình chèn nhiều Enter trống (lỗi sinh viên hay đẩy trang bằng tay)
    for _ in range(4):
        doc.add_paragraph("")

    # --- PHẦN MỞ ĐẦU (sẽ được tự tách sang Section La Mã I, II, III...) ---
    p = doc.add_paragraph()
    r = p.add_run("Lời mở đầu")  # Cố tình viết thường, chưa gắn Heading 1
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.bold = True

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT  # Cố tình chưa Justify
    p.paragraph_format.line_spacing = 1.0  # Cố tình giãn dòng 1.0
    r = p.add_run(
        "Trong những năm gần đây, phong trào thể dục thể thao ngày càng phát triển, "
        "trong đó cầu lông là một trong những môn thể thao được đông đảo người dân lựa chọn "
        "nhờ tính phổ biến và khả năng rèn luyện sức khỏe. Môn học Đồ án Thiết kế Cơ khí "
        "được thực hiện với mục tiêu nghiên cứu, tính toán và thiết kế một máy bắn cầu lông "
        "có khả năng vận hành ổn định, đáp ứng các yêu cầu kỹ thuật thực tế."
    )
    r.font.name = "Calibri"
    r.font.size = Pt(11)

    for _ in range(3):
        doc.add_paragraph("")

    p = doc.add_paragraph()
    r = p.add_run("Mục lục")
    r.font.name = "Arial"
    r.font.size = Pt(14)
    r.bold = True

    p_toc = doc.add_paragraph()
    _add_toc_field(p_toc)

    for _ in range(3):
        doc.add_paragraph("")

    # --- NỘI DUNG CHÍNH (sẽ tự tách sang Section Ả Rập 1, 2, 3...) ---
    p = doc.add_paragraph()
    r = p.add_run("Chương 1: Giới thiệu, tổng quan")  # Chưa in hoa, chưa Heading 1
    r.font.name = "Arial"
    r.font.size = Pt(15)
    r.bold = True

    p = doc.add_paragraph()
    r = p.add_run("1.1. Giới thiệu về môn thể thao Cầu Lông")  # Chưa Heading 2
    r.font.name = "Calibri"
    r.font.size = Pt(12)
    r.bold = True

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing = 1.15
    r = p.add_run(
        "Cầu lông là một môn thể thao dùng vợt phổ biến trên toàn thế giới, trong đó hai "
        "người chơi đối kháng hoặc hai cặp người chơi đối kháng thi đấu trên một sân hình chữ nhật. "
        "Quả cầu lông chuẩn BWF có khối lượng từ 4,74 gram đến 5,50 gram, tốc độ đập cầu có thể "
        "đạt tới 160 km/h trong các bài tập cường độ cao."
    )
    r.font.name = "Arial"
    r.font.size = Pt(12)

    p = doc.add_paragraph()
    r = p.add_run("1.1.1. Sơ đồ nguyên lý cơ cấu phóng cầu lông")  # Chưa Heading 3 (đậm + nghiêng)
    r.font.name = "Calibri"
    r.font.size = Pt(12)

    # Chèn ảnh cố tình căn trái & rộng 19 cm (tràn khỏi vùng in A4 15.5 cm!)
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_img.add_run().add_picture(_create_demo_diagram_bytes(), width=Cm(18.5))

    p_fig_cap = doc.add_paragraph()
    p_fig_cap.alignment = WD_ALIGN_PARAGRAPH.LEFT  # Cố tình căn trái sai chuẩn
    r = p_fig_cap.add_run("Hình 1.1: Sơ đồ nguyên lý cơ cấu phóng cầu lông (bánh lăn D108 và con lăn D60)")
    r.font.name = "Arial"
    r.font.size = Pt(11)
    r.italic = True

    doc.add_paragraph("")
    doc.add_paragraph("")

    # --- CHƯƠNG 2 & BẢNG NHIỀU CỘT ---
    p = doc.add_paragraph()
    r = p.add_run("Chương 2: Tính toán độ bền trục và chọn ổ lăn")
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.bold = True

    p = doc.add_paragraph()
    r = p.add_run("2.1. Kết quả kiểm nghiệm độ bền mỏi và độ bền tĩnh")
    r.font.name = "Calibri"
    r.font.size = Pt(12)
    r.bold = True

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run(
        "Sau khi lập sơ đồ lực, vẽ biểu đồ mômen uốn và mômen xoắn trên hai mặt phẳng vuông góc yOz và xOz, "
        "nhóm tiến hành kiểm nghiệm hệ số an toàn bền mỏi và ứng suất tương đương tại toàn bộ các tiết diện "
        "nguy hiểm của Trục I và Trục II. Kết quả tổng hợp được trình bày ở Bảng 2.1 bên dưới."
    )
    r.font.name = "Times New Roman"
    r.font.size = Pt(14)  # Cố tình sai cỡ chữ 14

    # Tên bảng cố tình in nghiêng lệch chuẩn (như lỗi Bảng 2.10 trong bài thật!)
    p_tbl_cap = doc.add_paragraph()
    p_tbl_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p_tbl_cap.add_run("Bảng 2.1: Kết quả kiểm nghiệm độ bền mỏi và độ bền tĩnh các tiết diện Trục I và Trục II")
    r.font.name = "Arial"
    r.font.size = Pt(12)
    r.italic = True

    # Bảng 8 cột nhiều dòng, cố tình cỡ chữ 13pt và thiếu Repeat Header Row
    tbl = doc.add_table(rows=7, cols=8)
    tbl.style = "Table Grid"
    tbl_headers = ["STT", "Tiết diện", "d (mm)", "Kiểu lắp", "Wj (mm3)", "σa (MPa)", "Hệ số s", "σtđ (MPa)"]
    tbl_rows = [
        ["1", "I - K (Khớp nối)", "19", "Rãnh then", "540,6", "0,00", "12,81", "18,52"],
        ["2", "I - A (Ổ lăn trái)", "20", "Lắp k6", "785,4", "6,19", "13,80", "17,00"],
        ["3", "I - P1 (Puly z1=54)", "22", "Rãnh then", "882,0", "6,90", "13,64", "13,23"],
        ["4", "I - B (Ổ lăn phải)", "20", "Lắp k6", "785,4", "6,06", "17,97", "9,92"],
        ["5", "II - P2 (Puly z2=30)", "15", "Lắp k6", "331,3", "14,69", "8,07", "17,81"],
        ["6", "II - C (Con lăn D60)", "15", "Lắp k6", "331,3", "0,00", "29,03", "10,45"],
    ]
    for c_idx, val in enumerate(tbl_headers):
        p_cell = tbl.rows[0].cells[c_idx].paragraphs[0]
        r_cell = p_cell.add_run(val)
        r_cell.font.name = "Arial"
        r_cell.font.size = Pt(13)
    for r_idx, row_vals in enumerate(tbl_rows, start=1):
        for c_idx, val in enumerate(row_vals):
            p_cell = tbl.rows[r_idx].cells[c_idx].paragraphs[0]
            r_cell = p_cell.add_run(val)
            r_cell.font.name = "Calibri"
            r_cell.font.size = Pt(13)

    # --- TÀI LIỆU THAM KHẢO ---
    p = doc.add_paragraph()
    r = p.add_run("Danh mục tài liệu tham khảo")
    r.font.name = "Arial"
    r.font.size = Pt(14)
    r.bold = True

    refs = [
        "[1] Trịnh Chất, Lê Văn Uyển, Tính toán thiết kế hệ dẫn động cơ khí (Tập 1, tái bản lần thứ 6), NXB Giáo dục, 2006.",
        "[2] Nguyễn Hữu Lộc, Cơ sở thiết kế máy (tái bản lần thứ 6), NXB Đại học Quốc gia TP. Hồ Chí Minh, 2013.",
        "[3] Ninh Đức Tốn, Nguyễn Thị Xuân Bảy, Giáo trình Dung sai lắp ghép và kỹ thuật đo lường, NXB Giáo dục, 2006.",
    ]
    for ref in refs:
        p_ref = doc.add_paragraph()
        r_ref = p_ref.add_run(ref)
        r_ref.font.name = "Calibri"
        r_ref.font.size = Pt(12)

    doc.save(str(out))
    return out


def generate_clean_fme_template(output_path: str | Path, preset: FormattingPreset) -> Path:
    """Tạo sẵn một file mẫu chuẩn FME (dùng để test tính năng 'Tự học chuẩn từ file Mẫu')."""
    temp_messy = Path(output_path).with_name("_tmp_seed.docx")
    try:
        generate_messy_sample_docx(temp_messy)
        opts = FormatOptions(update_fields_with_word=False)
        format_document(temp_messy, output_path, preset, opts)
    finally:
        temp_messy.unlink(missing_ok=True)
    return Path(output_path)
