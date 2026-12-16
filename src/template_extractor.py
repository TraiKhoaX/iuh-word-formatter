"""Tự động đọc thông số chuẩn (Margins, Font, Size, Heading, Header/Footer) từ file .docx Mẫu."""

from __future__ import annotations

import re
from collections import Counter
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

from src.doc_analyzer import (
    RE_FIG_CAPTION,
    RE_H2,
    RE_H3,
    RE_TABLE_CAPTION,
    emu_to_cm,
    get_effective_run_font,
    get_effective_run_size_pt,
    has_primary_chapter_headings,
    is_chapter_heading,
    paragraph_is_toc_field_or_style,
)
from src.models import FormattingPreset

# Bảng nhận diện nhanh 19 Khoa / Viện IUH từ nội dung, header hoặc tên file mẫu
FACULTY_SIGNATURES: list[tuple[str, str, tuple[str, ...]]] = [
    ("Khoa Công nghệ Cơ khí (FME)", "IUH - Khoa CN Cơ khí", ("công nghệ cơ khí", "co khi", "fme")),
    ("Khoa Công nghệ Thông tin (FIT)", "IUH - Khoa CNTT", ("công nghệ thông tin", "cong nghe thong tin", "fit")),
    ("Khoa Công nghệ Điện tử (FET)", "IUH - Khoa CN Điện tử", ("công nghệ điện tử", "dien tu", "fet")),
    ("Khoa Công nghệ Điện (FEET)", "IUH - Khoa CN Điện", ("công nghệ điện", "cong nghe dien", "feet")),
    ("Khoa Công nghệ Động lực (FAET)", "IUH - Khoa CN Động lực", ("công nghệ động lực", "dong luc", "faet")),
    ("Khoa Công nghệ Nhiệt - Lạnh (FHRE)", "IUH - Khoa CN Nhiệt - Lạnh", ("nhiệt - lạnh", "nhiệt lạnh", "nhiet lanh", "nhiet-lanh", "fhre")),
    ("Khoa Công nghệ Hóa học (FCE)", "IUH - Khoa CN Hóa học", ("công nghệ hóa học", "hoa hoc", "hoahoc", "fce")),
    ("Khoa Công nghệ May - Thời trang (FGD)", "IUH - Khoa CN May - Thời trang", ("may - thời trang", "may thoi trang", "thời trang", "fgd")),
    ("Khoa Kỹ thuật Xây dựng", "IUH - Khoa KT Xây dựng", ("kỹ thuật xây dựng", "xay dung")),
    ("Khoa Quản trị Kinh doanh (FBA)", "IUH - Khoa QTKD", ("quản trị kinh doanh", "quan tri kinh doanh", "fba")),
    ("Khoa Thương mại - Du lịch (FCT)", "IUH - Khoa Thương mại - Du lịch", ("thương mại - du lịch", "thuong mai", "du lich", "fct")),
    ("Khoa Ngoại ngữ (FFL)", "IUH - Khoa Ngoại ngữ", ("khoa ngoại ngữ", "ngoai ngu", "ffl")),
    ("Khoa Luật và Khoa học chính trị", "IUH - Khoa Luật & KHCT", ("khoa luật", "luật và khoa học chính trị")),
    ("Khoa Khoa học Cơ bản", "IUH - Khoa KH Cơ bản", ("khoa học cơ bản",)),
    ("Khoa Khoa học Sức khỏe", "IUH - Khoa KH Sức khỏe", ("khoa học sức khỏe", "dược học")),
    ("Viện Công nghệ Sinh học và Thực phẩm (IBF)", "IUH - Viện CNSH & Thực phẩm", ("sinh học và thực phẩm", "công nghệ thực phẩm", "cnshtp", "ibf", "bfbt")),
    ("Viện Tài chính - Kế toán (FAA)", "IUH - Viện Tài chính - Kế toán", ("tài chính - kế toán", "kế toán - kiểm toán", "tai chinh ke toan", "faa", "fbf")),
    (
        "Viện Khoa học Công nghệ và Quản lý Môi trường (IESEM)",
        "IUH - Viện Môi trường",
        ("khoa học công nghệ và quản lý môi trường", "quản lý môi trường", "môi trường", "iesem"),
    ),
    ("Viện Đào tạo Quốc tế và Sau đại học (IPE)", "IUH - Viện ĐT Quốc tế & SĐH", ("đào tạo quốc tế", "sau đại học", "ipe")),
]


def _detect_faculty_from_doc(doc: Document, filename: str) -> tuple[str, str]:
    """
    Tự động phát hiện (Tên Khoa/Viện đầy đủ, Tên Preset ngắn gọn) từ:
    1. 45 đoạn đầu tiên của văn bản + Header của các Section
    2. Tên file .docx
    """
    sample_texts: list[str] = []
    for p in doc.paragraphs[:45]:
        t = p.text.strip()
        if t:
            sample_texts.append(t)
    for sec in doc.sections:
        for p in sec.header.paragraphs:
            t = p.text.strip()
            if t:
                sample_texts.append(t)

    combined_doc_text = "\n".join(sample_texts)
    combined_lower = combined_doc_text.lower()
    fname_lower = filename.lower()

    # Lượt 1: Chỉ so khớp các từ khóa dài (> 4 ký tự, tên tiếng Việt đầy đủ) trên toàn bộ 19 Khoa/Viện.
    # Ưu tiên các dòng tiêu đề "KHOA ..." / "VIỆN ..." trên bìa/Header trước, để từ khóa chung chung
    # trong nội dung (VD: "môi trường làm việc", "thời trang") không lấn át tên Khoa thật.
    faculty_lines_lower = "\n".join(
        t.lower() for t in sample_texts if re.match(r"^(KHOA|VIỆN)\s", t.strip(), re.IGNORECASE)
    )
    for search_space in (faculty_lines_lower, combined_lower, fname_lower):
        for full_faculty, short_prefix, keywords in FACULTY_SIGNATURES:
            for kw in keywords:
                if len(kw) > 4 and kw in search_space:
                    return full_faculty, short_prefix

    # Lượt 2: Kiểm tra mã viết tắt 3–4 ký tự (FME, FIT, FET...) — yêu cầu khớp chữ IN HOA
    # trong nội dung gốc hoặc trong tên file để tránh từ tiếng Anh ("fit", "feet"...) gây nhận nhầm
    for search_space in (combined_doc_text, filename):
        for full_faculty, short_prefix, keywords in FACULTY_SIGNATURES:
            for kw in keywords:
                if len(kw) <= 4:
                    code = kw.upper()
                    if re.search(rf"(?<![A-Za-z0-9]){re.escape(code)}(?![A-Za-z0-9])", search_space):
                        return full_faculty, short_prefix

    # Nếu là Khoa/Viện ngoài danh sách trên nhưng trong trang bìa có dòng "KHOA ..." hoặc "VIỆN ..."
    for line in sample_texts:
        m = re.match(r"^((?:KHOA|VIỆN)\s+[A-ZÀ-Ỹa-zà-ỹ0-9\s\-&]{3,65})$", line.strip(), re.IGNORECASE)
        if m:
            raw_fac = re.sub(r"\s+", " ", m.group(1)).strip()
            if raw_fac.isupper():
                raw_fac = raw_fac.title()
            return raw_fac, raw_fac

    return f"Học từ mẫu: {Path(filename).stem}", f"Mẫu - {Path(filename).stem}"


def _align_to_str(alignment) -> str | None:
    if alignment == WD_ALIGN_PARAGRAPH.CENTER:
        return "center"
    if alignment == WD_ALIGN_PARAGRAPH.RIGHT:
        return "right"
    if alignment == WD_ALIGN_PARAGRAPH.LEFT:
        return "left"
    if alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
        return "justify"
    return None


def extract_preset_from_docx(
    docx_path: str | Path,
    preset_name: str | None = None,
    faculty: str | None = None,
) -> tuple[FormattingPreset, list[str]]:
    """
    Quét một file .docx mẫu chuẩn của Khoa/Giảng viên và trích xuất ra FormattingPreset.
    Trả về (preset, danh_sach_ghi_chu_da_doc_duoc).
    """
    path = Path(docx_path)
    doc = Document(str(path))
    notes: list[str] = []

    detected_faculty, short_prefix = _detect_faculty_from_doc(doc, path.name)
    resolved_faculty = faculty or detected_faculty
    base_name = preset_name or f"{short_prefix} (học từ {path.stem[:26]})"
    safe_id = re.sub(r"[^a-zA-Z0-9_-]+", "_", path.stem.lower()).strip("_") or "imported_template"

    notes.append(f"Nhận diện Khoa/Viện: {resolved_faculty}")

    preset = FormattingPreset(
        id=f"tpl_{safe_id}",
        name=base_name,
        faculty=resolved_faculty,
        doc_type="Học từ file Mẫu (.docx)",
        source_note=f"Học từ file: {path.name}",
        verified=True,
    )

    # 1. Đọc Khổ giấy & Lề trang (ưu tiên Section khổ đứng Portrait gần cuối nhất, tránh học nhầm Phụ lục khổ ngang)
    main_sec = None
    if doc.sections:
        portrait_sections = [
            s
            for s in doc.sections
            if s.page_height is not None
            and s.page_width is not None
            and s.page_height > s.page_width
        ]
        main_sec = portrait_sections[-1] if portrait_sections else doc.sections[-1]
        pw = emu_to_cm(main_sec.page_width)
        ph = emu_to_cm(main_sec.page_height)
        mt = emu_to_cm(main_sec.top_margin)
        mb = emu_to_cm(main_sec.bottom_margin)
        ml = emu_to_cm(main_sec.left_margin)
        mr = emu_to_cm(main_sec.right_margin)
        if pw and ph:
            preset.page_width_cm, preset.page_height_cm = pw, ph
        if mt is not None:
            preset.margin_top_cm = mt
        if mb is not None:
            preset.margin_bottom_cm = mb
        if ml is not None:
            preset.margin_left_cm = ml
        if mr is not None:
            preset.margin_right_cm = mr
        notes.append(
            f"Khổ giấy {preset.page_width_cm}×{preset.page_height_cm} cm | "
            f"Lề Trái {preset.margin_left_cm} - Phải {preset.margin_right_cm} - "
            f"Trên {preset.margin_top_cm} - Dưới {preset.margin_bottom_cm} cm"
        )

    # 2. Đọc Font & Body text phổ biến nhất trong văn bản nội dung
    font_counter: Counter[str] = Counter()
    body_size_counter: Counter[float] = Counter()
    line_spacing_counter: Counter[float] = Counter()
    indent_counter: Counter[float] = Counter()
    space_after_counter: Counter[float] = Counter()
    justify_votes = 0
    body_total = 0

    # Đọc mặc định từ Style Normal trước
    try:
        normal_style = doc.styles["Normal"]
        if normal_style.font.name:
            font_counter[normal_style.font.name] += 3
        if normal_style.font.size:
            body_size_counter[round(normal_style.font.size.pt, 1)] += 3
        if isinstance(normal_style.paragraph_format.line_spacing, (int, float)):
            line_spacing_counter[round(float(normal_style.paragraph_format.line_spacing), 2)] += 2
    except KeyError:
        pass

    h1_sizes: Counter[float] = Counter()
    h1_aligns: Counter[str] = Counter()
    h2_sizes: Counter[float] = Counter()
    h3_sizes: Counter[float] = Counter()
    h3_italic_votes = 0
    h3_total = 0
    fig_aligns: Counter[str] = Counter()
    tbl_aligns: Counter[str] = Counter()

    allow_tier2 = not has_primary_chapter_headings(doc)

    for p in doc.paragraphs:
        text = p.text.strip()
        if not text or paragraph_is_toc_field_or_style(p):
            continue
        style_name = (p.style.name or "").lower() if p.style else ""

        # Heading 1 (áp dụng đúng cơ chế 2 tầng: Tầng 1 CHƯƠNG/CHAPTER; dự phòng Tầng 2 PHẦN/CHỦ ĐỀ/MỤC)
        if style_name == "heading 1" or is_chapter_heading(
            p, text, max_len=150, allow_tier2=allow_tier2
        ):
            for r in p.runs:
                if r.text.strip():
                    sz = get_effective_run_size_pt(r, p)
                    if sz:
                        h1_sizes[sz] += 1
            al = _align_to_str(p.alignment)
            if al in ("center", "left"):
                h1_aligns[al] += 1
            continue

        # Heading 3
        if style_name == "heading 3" or (RE_H3.match(text) and len(text) <= 150):
            h3_total += 1
            if any(r.italic for r in p.runs if r.text.strip()):
                h3_italic_votes += 1
            for r in p.runs:
                if r.text.strip():
                    sz = get_effective_run_size_pt(r, p)
                    if sz:
                        h3_sizes[sz] += 1
            continue

        # Heading 2
        if style_name == "heading 2" or (RE_H2.match(text) and len(text) <= 150):
            for r in p.runs:
                if r.text.strip():
                    sz = get_effective_run_size_pt(r, p)
                    if sz:
                        h2_sizes[sz] += 1
            continue

        # Captions
        if RE_FIG_CAPTION.match(text):
            al = _align_to_str(p.alignment)
            if al in ("center", "left"):
                fig_aligns[al] += 1
            continue
        if RE_TABLE_CAPTION.match(text):
            al = _align_to_str(p.alignment)
            if al in ("center", "left"):
                tbl_aligns[al] += 1
            continue

        # Body paragraph (đoạn đủ dài)
        if len(text) >= 60:
            body_total += 1
            if p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
                justify_votes += 1
            pf = p.paragraph_format
            if isinstance(pf.line_spacing, (int, float)) and 0.9 <= float(pf.line_spacing) <= 2.5:
                line_spacing_counter[round(float(pf.line_spacing), 2)] += 1
            if pf.first_line_indent is not None:
                ind_cm = emu_to_cm(pf.first_line_indent)
                if ind_cm is not None and 0.0 <= ind_cm <= 2.5:
                    indent_counter[ind_cm] += 1
            if pf.space_after is not None:
                space_after_counter[round(pf.space_after.pt, 1)] += 1
            for r in p.runs:
                if r.text.strip():
                    fn = get_effective_run_font(r, p)
                    if fn:
                        font_counter[fn] += 1
                    sz = get_effective_run_size_pt(r, p)
                    if sz and 9.0 <= sz <= 18.0:
                        body_size_counter[sz] += 1

    if font_counter:
        preset.font_name = font_counter.most_common(1)[0][0]
    if body_size_counter:
        preset.body_font_size_pt = body_size_counter.most_common(1)[0][0]
    if line_spacing_counter:
        preset.body_line_spacing = line_spacing_counter.most_common(1)[0][0]
    if indent_counter:
        preset.body_first_line_indent_cm = indent_counter.most_common(1)[0][0]
    if space_after_counter:
        preset.body_space_after_pt = space_after_counter.most_common(1)[0][0]
    if body_total > 0:
        preset.body_justify = (justify_votes / body_total) >= 0.4

    if h1_sizes:
        preset.h1_font_size_pt = h1_sizes.most_common(1)[0][0]
    if h1_aligns:
        preset.h1_align = h1_aligns.most_common(1)[0][0]
    if h2_sizes:
        preset.h2_font_size_pt = h2_sizes.most_common(1)[0][0]
    if h3_sizes:
        preset.h3_font_size_pt = h3_sizes.most_common(1)[0][0]
    if h3_total > 0:
        preset.h3_italic = (h3_italic_votes / h3_total) >= 0.5
    if fig_aligns:
        preset.figure_caption_align = fig_aligns.most_common(1)[0][0]
    if tbl_aligns:
        preset.table_caption_align = tbl_aligns.most_common(1)[0][0]

    notes.append(
        f"Nội dung: {preset.font_name} {preset.body_font_size_pt:g} pt | "
        f"Giãn dòng {preset.body_line_spacing:g} | Thụt đầu dòng {preset.body_first_line_indent_cm:g} cm"
    )
    notes.append(
        f"Tiêu đề: H1 {preset.h1_font_size_pt:g} pt ({preset.h1_align}) | "
        f"H2 {preset.h2_font_size_pt:g} pt | H3 {preset.h3_font_size_pt:g} pt "
        f"({'nghiêng' if preset.h3_italic else 'đứng'})"
    )

    # 3. Đọc thông tin Header & Footer / kiểu đánh số trang
    if main_sec is not None:
        hdr_texts = [p.text.strip() for p in main_sec.header.paragraphs if p.text.strip()]
        if hdr_texts:
            preset.enable_header = True
            parts = [t.strip() for t in re.split(r"\t+|\s{3,}", hdr_texts[0]) if t.strip()]
            preset.header_left_text = parts[0] if parts else hdr_texts[0]
            preset.header_right_text = parts[1] if len(parts) > 1 else ""
            # Kiểm tra đường kẻ dưới Header
            has_bdr = any(
                p._p.find(".//" + qn("w:pBdr")) is not None for p in main_sec.header.paragraphs
            )
            preset.header_double_border = has_bdr
            notes.append(f"Header: '{preset.header_left_text}' | '{preset.header_right_text}'")
        else:
            preset.enable_header = False

        # Đọc vị trí căn lề Footer
        for p in main_sec.footer.paragraphs:
            al = _align_to_str(p.alignment)
            if al in ("right", "center"):
                preset.page_num_align = al
                break

        # Đọc kiểu số La Mã ở Section mở đầu nếu có
        for sec in doc.sections:
            pg_num = sec._sectPr.find(qn("w:pgNumType"))
            if pg_num is not None:
                fmt = pg_num.get(qn("w:fmt"))
                if fmt in ("upperRoman", "lowerRoman"):
                    preset.front_page_num_format = fmt
                    notes.append(f"Số trang phần mở đầu: {fmt}")

    return preset, notes
