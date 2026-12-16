"""Phân loại cấu trúc văn bản và quét lỗi định dạng (Word Linter) cho file .docx."""

from __future__ import annotations

import re
from collections import Counter
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

from src.models import DocumentReport, FormattingPreset, LintIssue

# Nhận diện các tiêu đề mục lớn (tương đương Heading 1) trong thuyết minh IUH
FRONT_MATTER_HEADINGS = (
    "LỜI MỞ ĐẦU",
    "LỜI NÓI ĐẦU",
    "LỜI CẢM ƠN",
    "LỜI CAM ĐOAN",
    "LỜI CAM KẾT",
    "NHẬN XÉT CỦA GIẢNG VIÊN HƯỚNG DẪN",
    "NHẬN XÉT CỦA GIẢNG VIÊN PHẢN BIỆN",
    "TÓM TẮT",
    "TÓM TẮT ĐỒ ÁN",
    "TÓM TẮT KHÓA LUẬN",
    "ABSTRACT",
    "MỤC LỤC",
    "DANH MỤC HÌNH ẢNH",
    "DANH MỤC HÌNH VẼ",
    "DANH MỤC BẢNG BIỂU",
    "DANH MỤC BẢNG",
    "DANH MỤC CÁC KÝ HIỆU SỬ DỤNG",
    "DANH MỤC KÝ HIỆU",
    "DANH MỤC TỪ VIẾT TẮT",
    "DANH MỤC CÁC TỪ VIẾT TẮT",
)

BACK_MATTER_HEADINGS = (
    "KẾT LUẬN",
    "KẾT LUẬN VÀ KIẾN NGHỊ",
    "KẾT LUẬN VÀ HƯỚNG PHÁT TRIỂN",
    "TÀI LIỆU THAM KHẢO",
    "DANH MỤC TÀI LIỆU THAM KHẢO",
    "PHỤ LỤC",
)

_TIER1_PREFIX = r"(?i:CHƯƠNG|CHAPTER)"
_TIER2_PREFIX = r"(?i:PHẦN|CHỦ\s+ĐỀ|MỤC)"

# Tầng 1 (ưu tiên): CHƯƠNG, CHAPTER (VD: Chương 1, Chương I, Chapter 1)
RE_CHAPTER_TIER1 = re.compile(
    rf"^{_TIER1_PREFIX}\s+(\d+|[IVX]+)\b(?:\s*(?:[:\-–—]|\.(?!\d))\s*.*|\s+.*)?$"
)
RE_CHAPTER_TIER1_ONLY = re.compile(rf"^{_TIER1_PREFIX}\s+(\d+|[IVX]+)\s*$")
RE_CHAPTER_TIER1_COLON = re.compile(rf"^{_TIER1_PREFIX}\s+(\d+|[IVX]+)\s*:")
RE_CHAPTER_TIER1_FIRST = re.compile(rf"^{_TIER1_PREFIX}\s+(1|I)\b")

# Tầng 2 (dự phòng khi tài liệu không có Tầng 1): PHẦN, CHỦ ĐỀ, MỤC (VD: Phần 1, Phần I, Chủ đề 1, Mục 1)
RE_CHAPTER_TIER2 = re.compile(
    rf"^{_TIER2_PREFIX}\s+(\d+|[IVX]+)\b(?:\s*(?:[:\-–—]|\.(?!\d))\s*.*|\s+.*)?$"
)
RE_CHAPTER_TIER2_ONLY = re.compile(rf"^{_TIER2_PREFIX}\s+(\d+|[IVX]+)\s*$")
RE_CHAPTER_TIER2_COLON = re.compile(rf"^{_TIER2_PREFIX}\s+(\d+|[IVX]+)\s*:")
RE_CHAPTER_TIER2_FIRST = re.compile(rf"^{_TIER2_PREFIX}\s+(1|I)\b")

# Giữ bí danh RE_CHAPTER (Tầng 1) để tương thích ngược
RE_CHAPTER = RE_CHAPTER_TIER1
RE_H3 = re.compile(r"^\d+\.\d+\.\d+\.?\s+\S+")
RE_H2 = re.compile(r"^\d+\.\d+\.?\s+\S+")
RE_FIG_CAPTION = re.compile(r"^Hình\s+\d+[.\-]\d+\s*[:.\-]?\s*\S*", re.IGNORECASE)
RE_TABLE_CAPTION = re.compile(r"^Bảng\s+\d+[.\-]\d+\s*[:.\-]?\s*\S*", re.IGNORECASE)
RE_REFERENCE = re.compile(r"^\[\d+\]\s+\S+")
RE_TOC_LINE = re.compile(r"(?:(?P<leader>\.{3,}|\t)\s*|\s{3,})([IVX]+|\d+)\s*$")
RE_EQ_NUMBER_ONLY = re.compile(r"^\(\d+\.\d+[a-z]?\)$", re.IGNORECASE)


def emu_to_cm(emu: int | None) -> float | None:
    if emu is None:
        return None
    return round(emu / 360000.0, 2)


def paragraph_has_image(paragraph) -> bool:
    xml = paragraph._p
    return bool(
        xml.findall(".//" + qn("a:blip"))
        or xml.findall(".//" + qn("w:drawing"))
        or xml.findall(".//" + qn("w:pict"))
    )


def paragraph_has_equation(paragraph) -> bool:
    xml = paragraph._p
    return bool(
        xml.findall(".//{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath")
        or xml.findall(".//{http://schemas.openxmlformats.org/officeDocument/2006/math}oMathPara")
    )


def paragraph_is_toc_field_or_style(paragraph) -> bool:
    style_name = (paragraph.style.name or "").lower() if paragraph.style else ""
    if style_name.startswith("toc") or "table of" in style_name:
        return True
    xml = paragraph._p
    for instr in xml.findall(".//" + qn("w:instrText")):
        text = (instr.text or "").upper()
        if any(k in text for k in ("TOC", "HYPERLINK", "PAGEREF")):
            return True
    return _is_manual_toc_line(paragraph.text.strip())


def _is_manual_toc_line(text: str) -> bool:
    """Nhận diện dòng mục lục gõ tay (dấu chấm dẫn / tab / nhiều khoảng trắng trước số trang)."""
    m = RE_TOC_LINE.search(text)
    if m is None:
        return False
    if m.group("leader"):
        return True
    # Biến thể chỉ dùng nhiều khoảng trắng: phần trước số trang phải trông như một mục tiêu đề,
    # tránh nhận nhầm câu văn gõ thừa dấu cách (VD: "Kết quả đo được là   12") hoặc "CHƯƠNG   1"
    entry = text[: m.start()].strip()
    key = normalize_heading_key(entry)
    return bool(
        RE_CHAPTER_TIER1.match(entry)
        or RE_CHAPTER_TIER2.match(entry)
        or RE_H3.match(entry)
        or RE_H2.match(entry)
        or RE_FIG_CAPTION.match(entry)
        or RE_TABLE_CAPTION.match(entry)
        or key in FRONT_MATTER_HEADINGS
        or key in BACK_MATTER_HEADINGS
    )


def normalize_heading_key(text: str) -> str:
    return re.sub(r"\s+", " ", text.strip()).upper().rstrip(":.")


def _matches_heading_tier(
    paragraph,
    raw: str,
    *,
    re_full: re.Pattern[str],
    re_only: re.Pattern[str],
    re_colon: re.Pattern[str],
    max_len: int = 150,
) -> bool:
    """Kiểm tra đoạn văn có thực sự là tiêu đề chính thuộc một tầng (tránh câu prose nhắc tên chương/phần)."""
    if not raw or len(raw) > max_len or not re_full.match(raw):
        return False

    style_name = (paragraph.style.name or "").lower() if paragraph.style else ""
    is_h1_style = style_name == "heading 1"

    # Chặn câu văn kết thúc bằng dấu chấm (VD: "Chương 1 trình bày tổng quan về đề tài.")
    # trừ khi đoạn đã gắn style Heading 1 hoặc viết IN HOA toàn bộ (VD: "CHƯƠNG 1. TỔNG QUAN.")
    if raw.endswith(".") and not (is_h1_style or raw.isupper()):
        return False

    if is_h1_style or re_only.match(raw):
        return True

    if raw.isupper() or re_colon.match(raw):
        return True

    # Tiêu đề gõ tay ngắn gọn không có dấu câu của câu văn (VD: "Chương 1 Tổng quan", "Phần 1 Mở đầu")
    if len(raw.split()) <= 8 and not re.search(r"[,;.!?]", raw):
        return True

    non_empty_runs = [r for r in paragraph.runs if r.text.strip()]
    style_bold = bool(paragraph.style and paragraph.style.font and paragraph.style.font.bold)
    is_bold = bool(non_empty_runs) and all(
        r.bold is True or (r.bold is None and style_bold) for r in non_empty_runs
    )
    return is_bold


def is_chapter_heading(
    paragraph,
    text: str | None = None,
    max_len: int = 150,
    *,
    allow_tier2: bool = False,
) -> bool:
    """
    Kiểm tra đoạn văn có thực sự là tiêu đề chính (tránh nhận nhầm câu văn prose).
    - Mặc định (`allow_tier2=False`): chỉ nhận Tầng 1 (CHƯƠNG / CHAPTER).
    - Khi `allow_tier2=True`: nhận thêm Tầng 2 (PHẦN / CHỦ ĐỀ / MỤC).
    """
    raw = (paragraph.text if text is None else text).strip()
    if _matches_heading_tier(
        paragraph,
        raw,
        re_full=RE_CHAPTER_TIER1,
        re_only=RE_CHAPTER_TIER1_ONLY,
        re_colon=RE_CHAPTER_TIER1_COLON,
        max_len=max_len,
    ):
        return True
    if allow_tier2:
        return _matches_heading_tier(
            paragraph,
            raw,
            re_full=RE_CHAPTER_TIER2,
            re_only=RE_CHAPTER_TIER2_ONLY,
            re_colon=RE_CHAPTER_TIER2_COLON,
            max_len=max_len,
        )
    return False


def has_primary_chapter_headings(doc: Document) -> bool:
    """Kiểm tra toàn tài liệu có ít nhất một tiêu đề hợp lệ thuộc Tầng 1 (CHƯƠNG / CHAPTER) không."""
    for p in doc.paragraphs:
        raw = p.text.strip()
        if not raw or paragraph_is_toc_field_or_style(p):
            continue
        if is_chapter_heading(p, raw, max_len=150, allow_tier2=False):
            return True
    return False


def detect_document_zones(
    doc: Document,
    *,
    has_primary_headings: bool | None = None,
) -> tuple[int, int]:
    """
    Xác định chỉ số đoạn (paragraph index) bắt đầu:
    - front_start_idx: Bắt đầu phần Mở đầu (LỜI MỞ ĐẦU / LỜI CẢM ƠN / MỤC LỤC...)
    - main_start_idx: Bắt đầu phần Nội dung chính theo cơ chế 2 tầng:
      * Nếu có tiêu đề Tầng 1 (CHƯƠNG / CHAPTER): chỉ dùng Tầng 1 (ưu tiên số 1/I).
      * Nếu không có Tầng 1: dùng Tầng 2 (PHẦN / CHỦ ĐỀ / MỤC, ưu tiên số 1/I).
      * Nếu vẫn không có: fallback sang đoạn đầu tiên mang style Heading 1 không thuộc FRONT_MATTER_HEADINGS.
    Trả về -1 nếu không tìm thấy.
    """
    has_primary = (
        has_primary_chapter_headings(doc)
        if has_primary_headings is None
        else has_primary_headings
    )
    use_tier2 = not has_primary

    front_start_idx = -1
    main_start_idx = -1
    first_candidate_idx = -1
    first_h1_style_idx = -1

    re_first = RE_CHAPTER_TIER2_FIRST if use_tier2 else RE_CHAPTER_TIER1_FIRST

    for idx, p in enumerate(doc.paragraphs):
        raw = p.text.strip()
        if not raw or paragraph_is_toc_field_or_style(p):
            continue
        key = normalize_heading_key(raw)
        if key in FRONT_MATTER_HEADINGS:
            if front_start_idx == -1:
                front_start_idx = idx
            continue

        is_tier_match = (
            _matches_heading_tier(
                p,
                raw,
                re_full=RE_CHAPTER_TIER2,
                re_only=RE_CHAPTER_TIER2_ONLY,
                re_colon=RE_CHAPTER_TIER2_COLON,
                max_len=150,
            )
            if use_tier2
            else is_chapter_heading(p, raw, max_len=150, allow_tier2=False)
        )
        if is_tier_match:
            if first_candidate_idx == -1:
                first_candidate_idx = idx
            # Ưu tiên đúng mốc số 1 / I thực sự; nếu không có sẽ fallback sang mục đầu tiên cùng tầng
            if re_first.match(raw):
                main_start_idx = idx
                break

        if use_tier2 and first_h1_style_idx == -1:
            style_name = (p.style.name or "").lower() if p.style else ""
            if style_name == "heading 1":
                first_h1_style_idx = idx

    if main_start_idx == -1:
        main_start_idx = first_candidate_idx
    if main_start_idx == -1 and use_tier2:
        main_start_idx = first_h1_style_idx

    return front_start_idx, main_start_idx


def classify_paragraph(
    paragraph,
    idx: int,
    front_start_idx: int,
    main_start_idx: int,
    in_references: bool,
    allow_tier2_headings: bool = False,
) -> str:
    """
    Phân loại vai trò của một đoạn văn trong file thuyết minh:
    'cover', 'empty', 'toc', 'image', 'equation', 'h1_chapter', 'h1_major',
    'h2', 'h3', 'fig_caption', 'table_caption', 'reference', 'body'.
    """
    text = paragraph.text.strip()
    has_img = paragraph_has_image(paragraph)
    has_eq = paragraph_has_equation(paragraph)

    # Bảo vệ vùng trang bìa / phiếu giao nhiệm vụ (trước phần Mở đầu và trước Chương 1)
    first_content_idx = (
        front_start_idx
        if front_start_idx != -1
        else (main_start_idx if main_start_idx != -1 else -1)
    )
    if first_content_idx > 0 and idx < first_content_idx:
        return "cover"

    if has_img and not text:
        return "image"
    if not text:
        return "empty"
    if paragraph_is_toc_field_or_style(paragraph):
        return "toc"
    # Đoạn chứa công thức độc lập (ngắn hoặc thuần công thức) thì bảo vệ
    if has_eq and (len(text) < 40 or RE_EQ_NUMBER_ONLY.match(text)):
        return "equation"

    key = normalize_heading_key(text)
    if key in FRONT_MATTER_HEADINGS or key in BACK_MATTER_HEADINGS:
        return "h1_major"

    if is_chapter_heading(paragraph, text, max_len=150, allow_tier2=allow_tier2_headings):
        return "h1_chapter"

    if RE_FIG_CAPTION.match(text) and len(text) <= 220:
        return "fig_caption"

    if RE_TABLE_CAPTION.match(text) and len(text) <= 220:
        return "table_caption"

    if in_references and RE_REFERENCE.match(text):
        return "reference"

    if RE_H3.match(text) and len(text) <= 160 and not text.endswith("."):
        return "h3"
    if RE_H2.match(text) and len(text) <= 160 and not text.endswith("."):
        return "h2"

    # Trường hợp đoạn đã được gắn sẵn Heading Style trong Word
    style_name = (paragraph.style.name or "").lower() if paragraph.style else ""
    if style_name == "heading 1":
        return "h1_chapter"
    if style_name == "heading 2":
        return "h2"
    if style_name == "heading 3":
        return "h3"

    if has_img:
        return "image"

    return "body"


def get_effective_run_font(run, paragraph) -> str | None:
    if run.font and run.font.name:
        return run.font.name
    if paragraph.style and paragraph.style.font and paragraph.style.font.name:
        return paragraph.style.font.name
    return None


def get_effective_run_size_pt(run, paragraph) -> float | None:
    if run.font and run.font.size:
        return round(run.font.size.pt, 1)
    if paragraph.style and paragraph.style.font and paragraph.style.font.size:
        return round(paragraph.style.font.size.pt, 1)
    return None


def analyze_document(file_path: str | Path, preset: FormattingPreset) -> DocumentReport:
    """Quét toàn bộ file .docx và đối chiếu với bộ quy chuẩn Preset."""
    path = Path(file_path)
    doc = Document(str(path))
    report = DocumentReport(
        file_path=str(path),
        paragraph_count=len(doc.paragraphs),
        table_count=len(doc.tables),
        section_count=len(doc.sections),
    )

    # 1. Kiểm tra Khổ giấy & Lề trang
    for s_idx, sec in enumerate(doc.sections, start=1):
        w_cm = emu_to_cm(sec.page_width) or 0.0
        h_cm = emu_to_cm(sec.page_height) or 0.0
        if abs(w_cm - preset.page_width_cm) > 0.3 or abs(h_cm - preset.page_height_cm) > 0.3:
            report.issues.append(
                LintIssue(
                    severity="error",
                    category="Khổ giấy",
                    message=(
                        f"Section {s_idx} đang là {w_cm} × {h_cm} cm "
                        f"(chuẩn {preset.page_width_cm} × {preset.page_height_cm} cm - A4)."
                    ),
                    location=f"Section {s_idx}",
                )
            )

        margins = [
            ("Lề trái", emu_to_cm(sec.left_margin), preset.margin_left_cm),
            ("Lề phải", emu_to_cm(sec.right_margin), preset.margin_right_cm),
            ("Lề trên", emu_to_cm(sec.top_margin), preset.margin_top_cm),
            ("Lề dưới", emu_to_cm(sec.bottom_margin), preset.margin_bottom_cm),
        ]
        bad_margins = [
            f"{label}: {actual} cm (chuẩn {expected} cm)"
            for label, actual, expected in margins
            if actual is not None and abs(actual - expected) > 0.15
        ]
        if bad_margins:
            report.issues.append(
                LintIssue(
                    severity="error",
                    category="Căn lề trang",
                    message=f"Section {s_idx} sai lề: " + "; ".join(bad_margins),
                    location=f"Section {s_idx}",
                )
            )

    # 2. Quét cấu trúc & lỗi từng đoạn văn
    has_primary = has_primary_chapter_headings(doc)
    allow_tier2 = not has_primary
    front_start_idx, main_start_idx = detect_document_zones(
        doc, has_primary_headings=has_primary
    )
    in_references = False

    wrong_fonts: Counter[str] = Counter()
    wrong_body_size_count = 0
    wrong_spacing_count = 0
    unjustified_body_count = 0
    empty_para_count = 0
    consecutive_empty_groups = 0
    empty_streak = 0
    untagged_headings = 0
    bad_table_captions = 0
    uncentered_images = 0
    oversized_images = 0

    printable_width_emu = int(
        (preset.page_width_cm - preset.margin_left_cm - preset.margin_right_cm) * 360000
    )

    for idx, p in enumerate(doc.paragraphs):
        raw = p.text.strip()
        key = normalize_heading_key(raw)
        if key in ("TÀI LIỆU THAM KHẢO", "DANH MỤC TÀI LIỆU THAM KHẢO"):
            in_references = True

        kind = classify_paragraph(
            p,
            idx,
            front_start_idx,
            main_start_idx,
            in_references,
            allow_tier2_headings=allow_tier2,
        )

        if kind == "empty":
            empty_para_count += 1
            empty_streak += 1
            if empty_streak == 2:
                consecutive_empty_groups += 1
            continue
        else:
            empty_streak = 0

        if kind == "cover":
            continue

        if kind == "image":
            report.image_count += 1
            if p.alignment != WD_ALIGN_PARAGRAPH.CENTER:
                uncentered_images += 1
            for extent in p._p.findall(".//" + qn("wp:extent")):
                cx = extent.get("cx")
                if cx and int(cx) > printable_width_emu + 36000:
                    oversized_images += 1
            continue

        if kind == "h1_chapter":
            report.detected_chapters.append(raw[:70])
            style_name = (p.style.name or "").lower() if p.style else ""
            if style_name != "heading 1":
                untagged_headings += 1
        elif kind == "h2":
            report.detected_h2_count += 1
            style_name = (p.style.name or "").lower() if p.style else ""
            if style_name != "heading 2":
                untagged_headings += 1
        elif kind == "h3":
            report.detected_h3_count += 1
            style_name = (p.style.name or "").lower() if p.style else ""
            if style_name != "heading 3":
                untagged_headings += 1
        elif kind == "fig_caption":
            report.detected_fig_captions += 1
        elif kind == "table_caption":
            report.detected_table_captions += 1
            # Kiểm tra caption bảng bị in nghiêng lệch chuẩn hoặc chưa keep_with_next
            has_italic = any(r.italic for r in p.runs if r.text.strip())
            if (has_italic and not preset.table_caption_italic) or (
                not p.paragraph_format.keep_with_next
            ):
                bad_table_captions += 1
        elif kind == "reference":
            report.detected_references += 1

        # Kiểm tra font chữ trên các run có text (bỏ qua công thức toán và mục lục)
        if kind not in ("equation", "toc"):
            for run in p.runs:
                if not run.text.strip():
                    continue
                fname = get_effective_run_font(run, p)
                if fname and fname.lower() != preset.font_name.lower():
                    wrong_fonts[fname] += 1

        # Kiểm tra các lỗi đoạn văn nội dung (body)
        if kind == "body" and len(raw) >= 40:
            sizes = [
                get_effective_run_size_pt(r, p) for r in p.runs if r.text.strip()
            ]
            sizes = [s for s in sizes if s is not None]
            if sizes and any(abs(s - preset.body_font_size_pt) > 0.5 for s in sizes):
                wrong_body_size_count += 1

            ls = p.paragraph_format.line_spacing
            if (
                isinstance(ls, (int, float))
                and abs(float(ls) - preset.body_line_spacing) > 0.12
            ):
                wrong_spacing_count += 1

            if preset.body_justify and p.alignment not in (WD_ALIGN_PARAGRAPH.JUSTIFY, None):
                unjustified_body_count += 1

    # 3. Quét lỗi Bảng biểu (bỏ qua bảng trên trang bìa)
    tables_missing_repeat = 0
    dense_tables_big_font = 0

    body_children = list(doc.element.body)
    first_content_idx = (
        front_start_idx
        if front_start_idx != -1
        else (main_start_idx if main_start_idx != -1 else -1)
    )
    first_content_pos = (
        body_children.index(doc.paragraphs[first_content_idx]._p)
        if first_content_idx > 0 and doc.paragraphs[first_content_idx]._p in body_children
        else -1
    )

    for tbl in doc.tables:
        tbl_pos = body_children.index(tbl._tbl) if tbl._tbl in body_children else 999999
        if first_content_pos > 0 and tbl_pos < first_content_pos:
            continue

        col_count = len(tbl.columns)
        row_count = len(tbl.rows)
        if row_count >= 5:
            tr_pr = tbl.rows[0]._tr.find(qn("w:trPr"))
            has_repeat = tr_pr is not None and tr_pr.find(qn("w:tblHeader")) is not None
            if not has_repeat:
                tables_missing_repeat += 1

        if col_count >= preset.table_dense_cols_threshold:
            # Kiểm tra xem bảng nhiều cột có đang dùng cỡ chữ quá to gây gãy chữ không
            big_found = False
            for row in tbl.rows[:3]:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        for r in p.runs:
                            if r.text.strip():
                                sz = get_effective_run_size_pt(r, p)
                                if sz is not None and sz > preset.table_dense_font_size_pt + 1.0:
                                    big_found = True
                                    break
                        if big_found:
                            break
                    if big_found:
                        break
                if big_found:
                    break
            if big_found:
                dense_tables_big_font += 1

    # Tổng hợp danh sách lỗi rõ ràng
    if wrong_fonts:
        top_fonts = ", ".join(f"{name} ({cnt})" for name, cnt in wrong_fonts.most_common(5))
        report.issues.append(
            LintIssue(
                severity="error",
                category="Font chữ",
                message=f"Phát hiện chữ không phải {preset.font_name}: {top_fonts}.",
            )
        )

    if wrong_body_size_count > 0:
        report.issues.append(
            LintIssue(
                severity="error",
                category="Cỡ chữ nội dung",
                message=(
                    f"Có {wrong_body_size_count} đoạn nội dung sai cỡ chữ "
                    f"(chuẩn {preset.body_font_size_pt:g} pt)."
                ),
            )
        )

    if wrong_spacing_count > 0:
        report.issues.append(
            LintIssue(
                severity="warning",
                category="Giãn dòng",
                message=(
                    f"Có {wrong_spacing_count} đoạn chưa đúng giãn dòng "
                    f"{preset.body_line_spacing:g} lines."
                ),
            )
        )

    if unjustified_body_count > 0:
        report.issues.append(
            LintIssue(
                severity="warning",
                category="Căn đều 2 bên",
                message=f"Có {unjustified_body_count} đoạn văn chưa căn đều hai bên (Justify).",
            )
        )

    if untagged_headings > 0:
        report.issues.append(
            LintIssue(
                severity="error",
                category="Heading & Mục lục",
                message=(
                    f"Có {untagged_headings} tiêu đề Chương/Mục gõ tay nhưng chưa gắn "
                    "Word Heading Style (sẽ không tự cập nhật được vào Mục lục)."
                ),
            )
        )

    if empty_para_count >= 3:
        report.issues.append(
            LintIssue(
                severity="warning",
                category="Dòng trống thừa",
                message=(
                    f"Phát hiện {empty_para_count} dòng Enter trống thừa"
                    + (
                        f" ({consecutive_empty_groups} cụm bấm Enter liên tiếp để đẩy trang)."
                        if consecutive_empty_groups
                        else "."
                    )
                ),
            )
        )

    if uncentered_images > 0 or oversized_images > 0:
        parts = []
        if uncentered_images:
            parts.append(f"{uncentered_images} hình chưa căn giữa")
        if oversized_images:
            parts.append(f"{oversized_images} hình rộng vượt lề trang")
        report.issues.append(
            LintIssue(
                severity="warning",
                category="Hình ảnh",
                message="Phát hiện " + " và ".join(parts) + ".",
            )
        )

    if bad_table_captions > 0:
        report.issues.append(
            LintIssue(
                severity="warning",
                category="Chú thích Bảng",
                message=(
                    f"Có {bad_table_captions} tiêu đề bảng sai định dạng in nghiêng "
                    "hoặc chưa khóa dính với bảng (keep_with_next)."
                ),
            )
        )

    if tables_missing_repeat > 0:
        report.issues.append(
            LintIssue(
                severity="warning",
                category="Bảng biểu",
                message=(
                    f"Có {tables_missing_repeat} bảng dài chưa bật lặp lại dòng tiêu đề "
                    "(Repeat Header Row) khi sang trang mới."
                ),
            )
        )

    if dense_tables_big_font > 0:
        report.issues.append(
            LintIssue(
                severity="warning",
                category="Bảng nhiều cột",
                message=(
                    f"Có {dense_tables_big_font} bảng nhiều cột (>= {preset.table_dense_cols_threshold} cột) "
                    f"đang để cỡ chữ lớn dễ bị gãy chữ xấu (gợi ý tối ưu xuống {preset.table_dense_font_size_pt:g} pt)."
                ),
            )
        )

    if main_start_idx != -1 and report.section_count < 2:
        report.issues.append(
            LintIssue(
                severity="warning",
                category="Chia Section & Số trang",
                message=(
                    f"Tài liệu mới có {report.section_count} Section — chưa tách riêng Section "
                    "cho Bìa (không số), Phần mở đầu (La Mã) và Chương 1 (Ả Rập)."
                ),
            )
        )

    if not report.issues:
        report.issues.append(
            LintIssue(
                severity="info",
                category="Tổng quan",
                message="Tuyệt vời! Không phát hiện lỗi định dạng lớn nào so với bộ quy chuẩn đã chọn.",
            )
        )

    return report
