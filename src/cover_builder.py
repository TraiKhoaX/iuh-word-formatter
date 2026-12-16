"""Bộ tách nhanh danh sách sinh viên theo lớp & Trình tạo Trang bìa chuẩn IUH (19 Khoa/Viện)."""

from __future__ import annotations

import copy
import datetime
import re
from dataclasses import dataclass, field
from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from src.models import FormattingPreset
from src.paths import get_assets_dir

ASSETS_DIR = get_assets_dir()
DEFAULT_IUH_LOGO = ASSETS_DIR / "iuh_logo_hd.png"

# Đầy đủ 15 Khoa + 4 Viện trực thuộc Trường Đại học Công nghiệp TP.HCM (IUH)
IUH_FACULTIES: list[str] = [
    "KHOA CÔNG NGHỆ CƠ KHÍ",
    "KHOA CÔNG NGHỆ THÔNG TIN",
    "KHOA CÔNG NGHỆ ĐIỆN",
    "KHOA CÔNG NGHỆ ĐIỆN TỬ",
    "KHOA CÔNG NGHỆ ĐỘNG LỰC",
    "KHOA CÔNG NGHỆ NHIỆT - LẠNH",
    "KHOA CÔNG NGHỆ HÓA HỌC",
    "KHOA CÔNG NGHỆ MAY - THỜI TRANG",
    "KHOA KỸ THUẬT XÂY DỰNG",
    "KHOA QUẢN TRỊ KINH DOANH",
    "KHOA THƯƠNG MẠI - DU LỊCH",
    "KHOA NGOẠI NGỮ",
    "KHOA LUẬT VÀ KHOA HỌC CHÍNH TRỊ",
    "KHOA KHOA HỌC CƠ BẢN",
    "KHOA KHOA HỌC SỨC KHỎE",
    "VIỆN CÔNG NGHỆ SINH HỌC VÀ THỰC PHẨM",
    "VIỆN TÀI CHÍNH - KẾ TOÁN",
    "VIỆN KHOA HỌC CÔNG NGHỆ VÀ QUẢN LÝ MÔI TRƯỜNG",
    "VIỆN ĐÀO TẠO QUỐC TẾ VÀ SAU ĐẠI HỌC",
]

IUH_REPORT_TYPES: list[str] = [
    "ĐỒ ÁN THIẾT KẾ CƠ KHÍ",
    "ĐỒ ÁN THIẾT KẾ CƠ KHÍ 2",
    "ĐỒ ÁN MÔN HỌC",
    "ĐỒ ÁN CHUYÊN NGÀNH",
    "ĐỒ ÁN TỐT NGHIỆP",
    "KHÓA LUẬN TỐT NGHIỆP",
    "TIỂU LUẬN MÔN HỌC",
    "BÁO CÁO THỰC TẬP DOANH NGHIỆP",
]

BORDER_STYLE_OPTIONS: dict[str, str] = {
    "double_navy": "Khung đôi xanh dương đậm (chuẩn bìa IUH)",
    "thick_thin_navy": "Khung dày-mảnh xanh dương đậm",
    "none": "Không đóng khung viền",
}


@dataclass
class StudentEntry:
    full_name: str
    student_id: str = ""
    class_name: str = ""


@dataclass
class CoverConfig:
    ministry: str = "BỘ CÔNG THƯƠNG"
    university: str = "TRƯỜNG ĐẠI HỌC CÔNG NGHIỆP TP. HỒ CHÍ MINH"
    faculty: str = "KHOA CÔNG NGHỆ CƠ KHÍ"
    report_type: str = "ĐỒ ÁN MÔN HỌC"
    topic_title: str = "TÊN ĐỀ TÀI ĐỒ ÁN / TIỂU LUẬN / KHÓA LUẬN"
    advisor: str = "TS. NGUYỄN VĂN A"
    group_label: str = "Nhóm 1 – Ca 1"
    students_raw: str = (
        "DHCK19A (Nguyễn Văn A - 23000001, Trần Thị B - 23000002, Lê Văn C - 23000003)\n"
        "DHCK19B (Phạm Thị D - 23000004)"
    )
    uppercase_student_names: bool = True
    layout_mode: str = "table"  # "table" (bảng nhóm 4 cột) | "individual" (cá nhân)
    show_signature_col: bool = True
    include_inner_cover: bool = False
    location_date: str = field(
        default_factory=lambda: (
            f"Tp. Hồ Chí Minh, ngày {datetime.date.today().day} "
            f"tháng {datetime.date.today().month} năm {datetime.date.today().year}"
        )
    )
    border_style: str = "double_navy"  # "double_navy" | "thick_thin_navy" | "none"
    logo_path: str = str(DEFAULT_IUH_LOGO)
    sync_header_with_cover: bool = True


# =============================================================================
# BỘ PHÂN TÍCH NHẬP NHANH SINH VIÊN GOM THEO LỚP
# =============================================================================
RE_STUDENT_ID = re.compile(r"\b(\d{6,12})\b")
RE_GROUPED_BLOCK = re.compile(r"([A-Za-z0-9_\-\.]{2,20})\s*\(([^()]+)\)", re.MULTILINE)
RE_CLASS_HEADER_LINE = re.compile(r"^(?:Lớp\s+)?([A-Za-z]{2,8}\d{1,3}[A-Za-z0-9\-]{0,6})\s*[:\-]\s*$", re.IGNORECASE)
RE_CLASS_TOKEN = re.compile(r"\b([A-Za-z]{2,8}\d{1,3}[A-Za-z0-9\-]{0,5})\b")


def _parse_single_member(chunk: str, default_class: str, uppercase_names: bool) -> StudentEntry | None:
    text = chunk.strip().strip(";,.-•*")
    if not text:
        return None

    # 1. Tách MSSV (chuỗi số 6–12 chữ số ở bất kỳ vị trí nào)
    sid = ""
    m_id = RE_STUDENT_ID.search(text)
    if m_id:
        sid = m_id.group(1)
        text = (text[: m_id.start()] + " " + text[m_id.end() :]).strip()

    # 2. Nếu chưa có default_class, thử tách mã lớp dạng DHCK19A / DHKTPM18B ở cuối/đầu
    cls_name = default_class.strip().upper()
    if not cls_name:
        tokens = [t.strip() for t in re.split(r"[\-|:]", text) if t.strip()]
        if len(tokens) >= 2:
            for tok in list(tokens):
                if RE_CLASS_TOKEN.fullmatch(tok) and any(ch.isdigit() for ch in tok):
                    cls_name = tok.upper()
                    tokens.remove(tok)
                    break
            text = " ".join(tokens)
        else:
            m_cls = RE_CLASS_TOKEN.search(text)
            if m_cls and any(ch.isdigit() for ch in m_cls.group(1)):
                cls_name = m_cls.group(1).upper()
                text = (text[: m_cls.start()] + " " + text[m_cls.end() :]).strip()

    # Dọn ký tự phân cách thừa quanh họ tên
    name = re.sub(r"[\-–—|:]+", " ", text)
    name = re.sub(r"\s+", " ", name).strip()
    if not name and not sid:
        return None
    if uppercase_names:
        name = name.upper()

    return StudentEntry(full_name=name, student_id=sid, class_name=cls_name)


def parse_grouped_students(raw_text: str, uppercase_names: bool = True) -> list[StudentEntry]:
    """
    Phân tích chuỗi nhập nhanh sinh viên theo nhiều cú pháp tự nhiên:
      - DHCK19A (Nguyễn Văn A - 23000001, Trần Thị B - 23000002)
      - DHCK19A (Nguyễn Văn A, Trần Thị B)
      - DHCK19A:
          Nguyễn Văn A - 23000001
          Trần Thị B - 23000002
      - Nguyễn Văn A - 23000001 - DHCK19A
    """
    students: list[StudentEntry] = []
    if not raw_text or not raw_text.strip():
        return students

    # Bước 1: Quét các khối có ngoặc: CLASS (member1, member2, ...)
    # Thay từng khối đã xử lý bằng dòng trống để giữ đúng thứ tự các dòng còn lại
    consumed_spans: list[tuple[int, int, str, str]] = []
    for m in RE_GROUPED_BLOCK.finditer(raw_text):
        cls_code = m.group(1).strip().upper()
        # Loại trừ trường hợp ngoặc không phải tên lớp (ví dụ chỉ ghi chú)
        if not any(ch.isalpha() for ch in cls_code):
            continue
        consumed_spans.append((m.start(), m.end(), cls_code, m.group(2)))

    # Duyệt toàn văn bản theo đúng thứ tự xuất hiện
    pos = 0
    current_block_class = ""

    def parse_plain_segment(segment: str) -> None:
        nonlocal current_block_class
        for line in segment.splitlines():
            stripped = line.strip()
            if not stripped:
                continue
            m_hdr = RE_CLASS_HEADER_LINE.match(stripped)
            if m_hdr:
                current_block_class = m_hdr.group(1).strip().upper()
                continue
            # Cho phép nhiều thành viên cách nhau bằng dấu phẩy / chấm phẩy trên cùng 1 dòng sau tiêu đề lớp
            sub_chunks = (
                re.split(r"[,;]+", stripped)
                if current_block_class and ("," in stripped or ";" in stripped)
                else [stripped]
            )
            for chunk in sub_chunks:
                entry = _parse_single_member(chunk, current_block_class, uppercase_names)
                if entry:
                    students.append(entry)

    for start, end, cls_code, inner in consumed_spans:
        if start > pos:
            parse_plain_segment(raw_text[pos:start])
        # Tách các thành viên bên trong ngoặc theo dấu phẩy, chấm phẩy hoặc xuống dòng
        for chunk in re.split(r"[,;\n]+", inner):
            entry = _parse_single_member(chunk, cls_code, uppercase_names)
            if entry:
                students.append(entry)
        pos = end

    if pos < len(raw_text):
        parse_plain_segment(raw_text[pos:])

    return students


# =============================================================================
# CẤU HÌNH XML CHO VIỀN TRANG BÌA & FONT TIẾNG VIỆT
# =============================================================================
def _set_run_font(run, font_name: str, size_pt: float, bold: bool = False, italic: bool = False) -> None:
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor(0, 0, 0)
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        r_fonts.set(qn(attr), font_name)


def apply_cover_page_border(sect_pr, border_style: str) -> None:
    """Gắn khung viền trang bìa xanh dương đậm (chỉ áp dụng cho Section trang bìa)."""
    existing = sect_pr.find(qn("w:pgBorders"))
    if existing is not None:
        sect_pr.remove(existing)

    if border_style == "none":
        return

    pg_borders = OxmlElement("w:pgBorders")
    pg_borders.set(qn("w:offsetFrom"), "page")

    val = "double" if border_style == "double_navy" else "thickThinSmallGap"
    sz = "18" if border_style == "double_navy" else "24"
    color = "001871"  # Xanh dương đậm chuẩn thương hiệu IUH

    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), val)
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "24")
        el.set(qn("w:color"), color)
        pg_borders.append(el)

    sect_pr.append(pg_borders)


def remove_page_border(sect_pr) -> None:
    existing = sect_pr.find(qn("w:pgBorders"))
    if existing is not None:
        sect_pr.remove(existing)


def _set_cell_margins(cell, top_dxa: int = 80, bottom_dxa: int = 80, left_dxa: int = 120, right_dxa: int = 120) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    existing = tc_pr.find(qn("w:tcMar"))
    if existing is not None:
        tc_pr.remove(existing)
    tc_mar = OxmlElement("w:tcMar")
    for side, val in (("top", top_dxa), ("bottom", bottom_dxa), ("left", left_dxa), ("right", right_dxa)):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        tc_mar.append(el)
    tc_pr.append(tc_mar)


def _set_table_borders_thin(table) -> None:
    tbl_pr = table._tbl.tblPr
    existing = tbl_pr.find(qn("w:tblBorders"))
    if existing is not None:
        tbl_pr.remove(existing)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "6")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    tbl_pr.append(borders)


def _set_row_height(row, height_cm: float) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    existing = tr_pr.find(qn("w:trHeight"))
    if existing is not None:
        tr_pr.remove(existing)
    tr_h = OxmlElement("w:trHeight")
    tr_h.set(qn("w:val"), str(int(height_cm * 567)))
    tr_h.set(qn("w:hRule"), "atLeast")
    tr_pr.append(tr_h)


def _append_single_cover_page(
    doc: Document,
    config: CoverConfig,
    preset: FormattingPreset,
    *,
    is_inner_cover: bool = False,
) -> list:
    """Thêm toàn bộ phần tử của 1 trang bìa vào cuối `doc` và trả về danh sách XML elements vừa tạo."""
    font_name = preset.font_name or "Times New Roman"
    printable_width_cm = preset.page_width_cm - preset.margin_left_cm - preset.margin_right_cm
    created_elements: list = []

    def add_p(
        text: str = "",
        *,
        size_pt: float = 13.0,
        bold: bool = False,
        italic: bool = False,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        space_before: float = 0.0,
        space_after: float = 4.0,
        line_spacing: float = 1.15,
        page_break_before: bool = False,
    ):
        p = doc.add_paragraph()
        p.alignment = align
        pf = p.paragraph_format
        pf.left_indent = Cm(0)
        pf.right_indent = Cm(0)
        pf.first_line_indent = Cm(0)
        pf.space_before = Pt(space_before)
        pf.space_after = Pt(space_after)
        pf.line_spacing = line_spacing
        pf.page_break_before = page_break_before
        if text:
            r = p.add_run(text)
            _set_run_font(r, font_name, size_pt, bold=bold, italic=italic)
        created_elements.append(p._p)
        return p

    # 1. Cơ quan chủ quản - Trường - Khoa
    first_break = is_inner_cover
    if config.ministry.strip():
        add_p(
            config.ministry.strip().upper(),
            size_pt=14,
            bold=True,
            space_before=8,
            space_after=2,
            page_break_before=first_break,
        )
        first_break = False

    add_p(
        config.university.strip().upper(),
        size_pt=14,
        bold=True,
        space_before=0 if config.ministry.strip() else 8,
        space_after=2,
        page_break_before=first_break,
    )
    add_p(
        config.faculty.strip().upper(),
        size_pt=14,
        bold=True,
        space_before=0,
        space_after=4,
    )

    # Đường gạch ngang trang trí giữa dưới tên Khoa (giống ảnh mẫu)
    add_p(
        "_________________________",
        size_pt=12,
        bold=True,
        space_before=0,
        space_after=10,
    )

    # 2. Logo mới HD của Trường ĐH Công nghiệp TP.HCM (IUH)
    logo_file = Path(config.logo_path) if config.logo_path else DEFAULT_IUH_LOGO
    if not logo_file.exists():
        logo_file = DEFAULT_IUH_LOGO

    if logo_file.exists():
        p_logo = add_p("", space_before=2, space_after=12)
        p_logo.add_run().add_picture(str(logo_file), width=Cm(7.6))

    # 3. Loại đồ án / Khóa luận & Tên đề tài
    add_p(
        config.report_type.strip().upper(),
        size_pt=20,
        bold=True,
        space_before=6,
        space_after=18,
    )

    topic = config.topic_title.strip()
    if topic and not topic.upper().startswith("ĐỀ TÀI"):
        topic_display = f"ĐỀ TÀI: {topic.upper()}"
    else:
        topic_display = topic.upper()

    add_p(
        topic_display,
        size_pt=15,
        bold=True,
        space_before=4,
        space_after=22,
        line_spacing=1.35,
    )

    # 4. Giảng viên hướng dẫn & Danh sách sinh viên
    students = parse_grouped_students(config.students_raw, uppercase_names=config.uppercase_student_names)
    advisor_txt = config.advisor.strip() or "..."

    if config.layout_mode == "individual" and len(students) <= 1:
        st = students[0] if students else StudentEntry(full_name="...", student_id="...", class_name="...")
        info_lines = [
            ("Giảng viên hướng dẫn:", advisor_txt),
            ("Sinh viên thực hiện:", st.full_name or "..."),
            ("Mã số sinh viên:", st.student_id or "..."),
            ("Lớp:", st.class_name or "..."),
        ]
        info_tbl = doc.add_table(rows=len(info_lines), cols=2)
        info_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        col_widths = [Cm(5.2), Cm(max(6.0, printable_width_cm - 5.2))]
        for r_idx, (lbl, val) in enumerate(info_lines):
            _set_row_height(info_tbl.rows[r_idx], 0.85)
            for c_idx, txt in enumerate((lbl, val)):
                cell = info_tbl.rows[r_idx].cells[c_idx]
                cell.width = col_widths[c_idx]
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                p_c = cell.paragraphs[0]
                p_c.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p_c.paragraph_format.space_before = Pt(2)
                p_c.paragraph_format.space_after = Pt(2)
                r_c = p_c.add_run(txt)
                _set_run_font(r_c, font_name, 13.5, bold=(c_idx == 0 or r_idx <= 1))
        created_elements.append(info_tbl._tbl)
    else:
        # Chế độ bảng chuẩn FME (y như ảnh mẫu người dùng gửi!)
        add_p(
            f"Giảng viên hướng dẫn: {advisor_txt}",
            size_pt=13,
            bold=True,
            align=WD_ALIGN_PARAGRAPH.LEFT,
            space_before=4,
            space_after=4,
        )
        group_suffix = f" {config.group_label.strip()}" if config.group_label.strip() else ""
        add_p(
            f"Sinh viên thực hiện:{group_suffix}",
            size_pt=13,
            bold=True,
            align=WD_ALIGN_PARAGRAPH.LEFT,
            space_before=0,
            space_after=8,
        )

        if not students:
            students = [StudentEntry(full_name="", student_id="", class_name="")]

        headers = ["Họ và tên", "MSSV", "Lớp", "Ký tên"] if config.show_signature_col else ["Họ và tên", "MSSV", "Lớp"]
        col_ratios = [0.38, 0.21, 0.21, 0.20] if config.show_signature_col else [0.48, 0.26, 0.26]

        tbl = doc.add_table(rows=len(students) + 1, cols=len(headers))
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        _set_table_borders_thin(tbl)

        # Đặt tổng chiều rộng bảng = printable_width_cm
        tbl_pr = tbl._tbl.tblPr
        tbl_w = OxmlElement("w:tblW")
        tbl_w.set(qn("w:w"), str(int(printable_width_cm * 567)))
        tbl_w.set(qn("w:type"), "dxa")
        tbl_pr.append(tbl_w)

        _set_row_height(tbl.rows[0], 0.85)
        for c_idx, h_text in enumerate(headers):
            cell = tbl.rows[0].cells[c_idx]
            cell.width = Cm(printable_width_cm * col_ratios[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _set_cell_margins(cell, 70, 70, 110, 110)
            p_c = cell.paragraphs[0]
            p_c.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_c.paragraph_format.space_before = Pt(0)
            p_c.paragraph_format.space_after = Pt(0)
            r_c = p_c.add_run(h_text)
            _set_run_font(r_c, font_name, 13, bold=True)

        row_h = 0.78 if len(students) <= 6 else 0.65
        for r_idx, st in enumerate(students, start=1):
            _set_row_height(tbl.rows[r_idx], row_h)
            vals = (
                [st.full_name, st.student_id, st.class_name, ""]
                if config.show_signature_col
                else [st.full_name, st.student_id, st.class_name]
            )
            for c_idx, val in enumerate(vals):
                cell = tbl.rows[r_idx].cells[c_idx]
                cell.width = Cm(printable_width_cm * col_ratios[c_idx])
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                _set_cell_margins(cell, 55, 55, 110, 110)
                p_c = cell.paragraphs[0]
                p_c.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.CENTER
                p_c.paragraph_format.space_before = Pt(0)
                p_c.paragraph_format.space_after = Pt(0)
                r_c = p_c.add_run(val)
                _set_run_font(r_c, font_name, 12.5, bold=False)

        created_elements.append(tbl._tbl)

    # 5. Ngày tháng cuối trang (tính khoảng đẩy vừa khít 1 trang A4 tùy số lượng sinh viên)
    spacer_pt = max(24, 130 - len(students) * 14) if config.layout_mode == "table" else 140
    add_p(
        config.location_date.strip(),
        size_pt=13,
        italic=True,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        space_before=spacer_pt,
        space_after=0,
    )

    return created_elements


def build_cover_docx(config: CoverConfig, preset: FormattingPreset, output_path: str | Path) -> Path:
    """Xuất ra một file Word Trang bìa độc lập (.docx) chuẩn đẹp với logo mới & khung xanh IUH."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    doc = Document()

    sec = doc.sections[0]
    sec.page_width = Cm(preset.page_width_cm)
    sec.page_height = Cm(preset.page_height_cm)
    sec.top_margin = Cm(preset.margin_top_cm)
    sec.bottom_margin = Cm(preset.margin_bottom_cm)
    sec.left_margin = Cm(preset.margin_left_cm)
    sec.right_margin = Cm(preset.margin_right_cm)
    apply_cover_page_border(sec._sectPr, config.border_style)

    _append_single_cover_page(doc, config, preset, is_inner_cover=False)
    if config.include_inner_cover:
        _append_single_cover_page(doc, config, preset, is_inner_cover=True)

    doc.save(str(out))
    return out


def inject_cover_into_document(
    doc: Document,
    config: CoverConfig,
    preset: FormattingPreset,
    first_content_elem=None,
) -> None:
    """
    Chèn (hoặc thay thế) Trang bìa chuẩn IUH vào ngay ĐẦU `doc` một cách an toàn
    (giữ trọn rId logo trong cùng package Word, không làm hỏng ảnh/bảng phía sau).
    """
    body = doc.element.body

    # Nếu có nội dung phía sau và đang có bìa cũ trước `first_content_elem`, dọn bìa cũ trước khi gắn bìa mới
    if first_content_elem is not None and first_content_elem in list(body):
        cut_idx = list(body).index(first_content_elem)
        for elem in list(body)[:cut_idx]:
            if elem.tag != qn("w:sectPr"):
                body.remove(elem)

    # Kiểm tra xem body có còn nội dung sẵn không (kể cả khi first_content_elem is None)
    has_existing_body_content = any(
        elem.tag != qn("w:sectPr")
        and (
            elem.tag != qn("w:p")
            or bool("".join(elem.itertext()).strip())
            or elem.find(".//" + qn("w:drawing")) is not None
            or elem.find(".//" + qn("a:blip")) is not None
            or elem.find(".//" + qn("w:pict")) is not None
        )
        for elem in body
    )

    # Tạo các phần tử bìa ở cuối doc (để python-docx đăng ký đúng quan hệ ảnh Logo), rồi chuyển lên đầu body
    new_elems = _append_single_cover_page(doc, config, preset, is_inner_cover=False)
    if config.include_inner_cover:
        new_elems.extend(_append_single_cover_page(doc, config, preset, is_inner_cover=True))

    # Gắn Next-Page Section Break mang khung viền bìa vào ngay đoạn cuối cùng của Trang bìa
    # (kể cả khi first_content_elem is None nhưng body đã có sẵn nội dung, để viền bìa không lan sang phần sau)
    if new_elems and (first_content_elem is not None or has_existing_body_content):
        last_cover_p = new_elems[-1]
        if last_cover_p.tag == qn("w:p"):
            p_pr = last_cover_p.find(qn("w:pPr"))
            if p_pr is None:
                p_pr = OxmlElement("w:pPr")
                last_cover_p.insert(0, p_pr)
            existing_sect = p_pr.find(qn("w:sectPr"))
            if existing_sect is not None:
                p_pr.remove(existing_sect)
            base_sect = doc.sections[-1]._sectPr
            cover_sect = OxmlElement("w:sectPr")
            sec_type = OxmlElement("w:type")
            sec_type.set(qn("w:val"), "nextPage")
            cover_sect.append(sec_type)
            for tag in ("w:pgSz", "w:pgMar"):
                child = base_sect.find(qn(tag))
                if child is not None:
                    cover_sect.append(copy.deepcopy(child))
            apply_cover_page_border(cover_sect, config.border_style)
            p_pr.append(cover_sect)

    # Di chuyển toàn bộ phần tử bìa lên đầu <w:body> đúng thứ tự
    for offset, elem in enumerate(new_elems):
        body.remove(elem)
        body.insert(offset, elem)
