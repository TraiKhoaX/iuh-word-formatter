"""Lõi tự động chuẩn hóa & định dạng file Word (.docx) an toàn (không sửa file gốc)."""

from __future__ import annotations

import copy
import io
import re
from collections.abc import Callable
from contextlib import suppress
from dataclasses import replace
from pathlib import Path
from typing import TYPE_CHECKING

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from src.cover_builder import (
    apply_cover_page_border,
    inject_cover_into_document,
    remove_page_border,
)
from src.doc_analyzer import (
    classify_paragraph,
    detect_document_zones,
    has_primary_chapter_headings,
    normalize_heading_key,
)
from src.models import FormatOptions, FormatSummary, FormattingPreset

if TYPE_CHECKING:
    from src.cover_builder import CoverConfig

ProgressCallback = Callable[[float, str], None]


def _set_run_font_all_scripts(run, font_name: str, size_pt: float | None = None) -> None:
    """Gắn font đầy đủ cho cả ASCII, hAnsi, CS, EastAsia để tiếng Việt không bị nhảy font."""
    run.font.name = font_name
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        r_fonts.set(qn(attr), font_name)


def _set_style_font_all_scripts(style, font_name: str, size_pt: float) -> None:
    style.font.name = font_name
    style.font.size = Pt(size_pt)
    style.font.color.rgb = RGBColor(0, 0, 0)
    r_pr = style.element.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        r_fonts.set(qn(attr), font_name)


def _transform_run_text_preserve_xml(run, transform: Callable[[str], str]) -> None:
    """Sửa text trực tiếp trên từng node <w:t> của run, giữ nguyên w:tab, w:br, w:footnoteReference, w:drawing."""
    for t_elem in run._r.findall(qn("w:t")):
        if t_elem.text:
            new_text = transform(t_elem.text)
            if new_text != t_elem.text:
                t_elem.text = new_text
                if new_text != new_text.strip():
                    t_elem.set(qn("xml:space"), "preserve")


def _remove_paragraph(paragraph) -> None:
    p_elem = paragraph._element
    parent = p_elem.getparent()
    if parent is not None:
        parent.remove(p_elem)


def _clear_element_children(elem) -> None:
    for child in list(elem):
        elem.remove(child)


def _add_page_number_field(paragraph, font_name: str, font_size_pt: float) -> None:
    """Chèn trường PAGE tự động của Microsoft Word vào đoạn Footer."""
    run_begin = paragraph.add_run()
    _set_run_font_all_scripts(run_begin, font_name, font_size_pt)
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    run_begin._r.append(fld_begin)

    run_instr = paragraph.add_run()
    _set_run_font_all_scripts(run_instr, font_name, font_size_pt)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    run_instr._r.append(instr)

    run_sep = paragraph.add_run()
    _set_run_font_all_scripts(run_sep, font_name, font_size_pt)
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    run_sep._r.append(fld_sep)

    run_val = paragraph.add_run("1")
    _set_run_font_all_scripts(run_val, font_name, font_size_pt)

    run_end = paragraph.add_run()
    _set_run_font_all_scripts(run_end, font_name, font_size_pt)
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run_end._r.append(fld_end)


def _set_paragraph_bottom_border(paragraph, double_thick_thin: bool = True) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    existing = p_pr.find(qn("w:pBdr"))
    if existing is not None:
        p_pr.remove(existing)
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "thickThinSmallGap" if double_thick_thin else "single")
    bottom.set(qn("w:sz"), "18" if double_thick_thin else "6")
    bottom.set(qn("w:space"), "3")
    bottom.set(qn("w:color"), "333333")
    p_bdr.append(bottom)
    p_pr.append(p_bdr)


def _set_section_pg_num_type(section, fmt: str, start: int | None = None) -> None:
    sect_pr = section._sectPr
    existing = sect_pr.find(qn("w:pgNumType"))
    if existing is not None:
        sect_pr.remove(existing)
    pg_num = OxmlElement("w:pgNumType")
    pg_num.set(qn("w:fmt"), fmt)
    if start is not None:
        pg_num.set(qn("w:start"), str(start))
    sect_pr.append(pg_num)


def _insert_section_break_before(paragraph, base_sect_pr) -> None:
    """Chèn Next-Page Section Break ngay trước đoạn `paragraph` bằng XML chuẩn OOXML."""
    p_elem = paragraph._p
    parent = p_elem.getparent()
    if parent is None:
        return

    sect_pr = OxmlElement("w:sectPr")
    for tag in ("w:pgSz", "w:pgMar"):
        child = base_sect_pr.find(qn(tag))
        if child is not None:
            sect_pr.append(copy.deepcopy(child))
    sec_type = OxmlElement("w:type")
    sec_type.set(qn("w:val"), "nextPage")
    sect_pr.append(sec_type)

    children = list(parent)
    idx_in_parent = children.index(p_elem)

    # Nếu phần tử liền trước đã là một <w:p>:
    # - Nếu đã có sẵn w:sectPr thì return ngay để tránh chèn thêm đoạn ngắt section trùng lặp gây trang trắng thừa
    # - Nếu chưa có thì gắn trực tiếp vào đoạn đó
    if idx_in_parent > 0 and children[idx_in_parent - 1].tag == qn("w:p"):
        prev_p = children[idx_in_parent - 1]
        prev_p_pr = prev_p.find(qn("w:pPr"))
        if prev_p_pr is None:
            prev_p_pr = OxmlElement("w:pPr")
            prev_p.insert(0, prev_p_pr)
        if prev_p_pr.find(qn("w:sectPr")) is not None:
            return
        prev_p_pr.append(sect_pr)
        return

    # Ngược lại (ví dụ ngay trước đó là bảng), tạo một đoạn ngắt section siêu mảnh
    break_p = OxmlElement("w:p")
    p_pr = OxmlElement("w:pPr")
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), "0")
    spacing.set(qn("w:line"), "20")
    spacing.set(qn("w:lineRule"), "exact")
    p_pr.append(spacing)
    p_pr.append(sect_pr)
    break_p.append(p_pr)
    parent.insert(idx_in_parent, break_p)


def _scale_oversized_images(paragraph, max_width_emu: int) -> int:
    """Thu gọn tỷ lệ các hình ảnh rộng vượt khổ in để không bị tràn lề phải."""
    scaled = 0
    for extent in paragraph._p.findall(".//" + qn("wp:extent")):
        cx_str = extent.get("cx")
        cy_str = extent.get("cy")
        if not cx_str or not cy_str:
            continue
        cx, cy = int(cx_str), int(cy_str)
        if cx > max_width_emu > 0:
            ratio = max_width_emu / cx
            new_cx = max_width_emu
            new_cy = int(cy * ratio)
            extent.set("cx", str(new_cx))
            extent.set("cy", str(new_cy))
            # Đồng bộ kích thước bên trong <a:xfrm><a:ext>
            parent_drawing = extent.getparent()
            if parent_drawing is not None:
                for a_ext in parent_drawing.findall(".//" + qn("a:ext")):
                    a_cx = a_ext.get("cx")
                    if a_cx and abs(int(a_cx) - cx) < 5000:
                        a_ext.set("cx", str(new_cx))
                        a_ext.set("cy", str(new_cy))
            scaled += 1
    return scaled


def _configure_styles(doc: Document, preset: FormattingPreset) -> None:
    """Thiết lập chuẩn cho Normal, Heading 1, Heading 2, Heading 3."""
    # Normal
    normal = doc.styles["Normal"]
    _set_style_font_all_scripts(normal, preset.font_name, preset.body_font_size_pt)
    normal.paragraph_format.line_spacing = preset.body_line_spacing
    normal.paragraph_format.space_before = Pt(preset.body_space_before_pt)
    normal.paragraph_format.space_after = Pt(preset.body_space_after_pt)
    normal.paragraph_format.alignment = (
        WD_ALIGN_PARAGRAPH.JUSTIFY if preset.body_justify else WD_ALIGN_PARAGRAPH.LEFT
    )

    # Heading 1
    if "Heading 1" in doc.styles:
        h1 = doc.styles["Heading 1"]
        _set_style_font_all_scripts(h1, preset.font_name, preset.h1_font_size_pt)
        h1.font.bold = preset.h1_bold
        h1.font.italic = False
        h1.paragraph_format.alignment = (
            WD_ALIGN_PARAGRAPH.CENTER if preset.h1_align == "center" else WD_ALIGN_PARAGRAPH.LEFT
        )
        h1.paragraph_format.space_before = Pt(preset.h1_space_before_pt)
        h1.paragraph_format.space_after = Pt(preset.h1_space_after_pt)
        h1.paragraph_format.first_line_indent = Cm(0)
        h1.paragraph_format.keep_with_next = True

    # Heading 2
    if "Heading 2" in doc.styles:
        h2 = doc.styles["Heading 2"]
        _set_style_font_all_scripts(h2, preset.font_name, preset.h2_font_size_pt)
        h2.font.bold = preset.h2_bold
        h2.font.italic = preset.h2_italic
        h2.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        h2.paragraph_format.space_before = Pt(preset.h2_space_before_pt)
        h2.paragraph_format.space_after = Pt(preset.h2_space_after_pt)
        h2.paragraph_format.first_line_indent = Cm(0)
        h2.paragraph_format.keep_with_next = True

    # Heading 3
    if "Heading 3" in doc.styles:
        h3 = doc.styles["Heading 3"]
        _set_style_font_all_scripts(h3, preset.font_name, preset.h3_font_size_pt)
        h3.font.bold = preset.h3_bold
        h3.font.italic = preset.h3_italic
        h3.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        h3.paragraph_format.space_before = Pt(preset.h3_space_before_pt)
        h3.paragraph_format.space_after = Pt(preset.h3_space_after_pt)
        h3.paragraph_format.first_line_indent = Cm(0)
        h3.paragraph_format.keep_with_next = True


def _apply_page_setup(doc: Document, preset: FormattingPreset) -> None:
    for sec in doc.sections:
        sec.page_width = Cm(preset.page_width_cm)
        sec.page_height = Cm(preset.page_height_cm)
        sec.top_margin = Cm(preset.margin_top_cm)
        sec.bottom_margin = Cm(preset.margin_bottom_cm)
        sec.left_margin = Cm(preset.margin_left_cm)
        sec.right_margin = Cm(preset.margin_right_cm)
        sec.header_distance = Cm(1.0)
        sec.footer_distance = Cm(1.0)


def _format_table(table, preset: FormattingPreset, printable_width_cm: float, is_cover_table: bool) -> bool:
    """Chuẩn hóa bảng biểu: căn giữa, fit chiều rộng, lặp tiêu đề, cấm cắt dòng, tối ưu cỡ chữ."""
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_count = len(table.columns)
    is_dense = (not is_cover_table) and (col_count >= preset.table_dense_cols_threshold)
    target_font_size = (
        preset.table_dense_font_size_pt if is_dense else preset.table_font_size_pt
    )

    # Đặt tổng chiều rộng bảng = 100% vùng in (tránh tràn lề)
    tbl_pr = table._tbl.tblPr
    if tbl_pr is not None:
        existing_w = tbl_pr.find(qn("w:tblW"))
        if existing_w is not None:
            tbl_pr.remove(existing_w)
        tbl_w = OxmlElement("w:tblW")
        tbl_w.set(qn("w:w"), str(int(printable_width_cm * 567)))  # twips (1 cm ≈ 567 twips)
        tbl_w.set(qn("w:type"), "dxa")
        tbl_pr.append(tbl_w)

    # Bật Repeat Header Row ở dòng 0
    if not is_cover_table and preset.table_repeat_header and len(table.rows) >= 2:
        tr_pr = table.rows[0]._tr.get_or_add_trPr()
        if tr_pr.find(qn("w:tblHeader")) is None:
            tr_pr.append(OxmlElement("w:tblHeader"))

    # Cấm cắt ngang dòng khi sang trang + chuẩn hóa font chữ bên trong ô (khử trùng lặp ô gộp)
    seen_tcs: set[object] = set()
    for r_idx, row in enumerate(table.rows):
        if preset.table_prevent_row_split:
            tr_pr = row._tr.get_or_add_trPr()
            if tr_pr.find(qn("w:cantSplit")) is None:
                tr_pr.append(OxmlElement("w:cantSplit"))

        for cell in row.cells:
            tc = cell._tc
            if tc in seen_tcs:
                continue
            seen_tcs.add(tc)
            for p in cell.paragraphs:
                p.paragraph_format.left_indent = Cm(0)
                p.paragraph_format.right_indent = Cm(0)
                p.paragraph_format.first_line_indent = Cm(0)
                p.paragraph_format.space_before = Pt(1.5)
                p.paragraph_format.space_after = Pt(1.5)
                p.paragraph_format.line_spacing = 1.15
                p.paragraph_format.page_break_before = False
                for run in p.runs:
                    run.font.color.rgb = RGBColor(0, 0, 0)
                    run.underline = False
                    if not is_cover_table:
                        _set_run_font_all_scripts(run, preset.font_name, target_font_size)
                        if r_idx == 0:
                            run.bold = True
                    else:
                        _set_run_font_all_scripts(run, preset.font_name, None)

    return is_dense


def _configure_headers_and_footers(
    doc: Document,
    preset: FormattingPreset,
    has_cover: bool,
    has_front: bool,
    has_main: bool,
) -> list[str]:
    """Thiết lập Header kẻ đôi kiểu FME & đánh số trang thông minh (Bìa / La Mã / Ả Rập)."""
    logs: list[str] = []
    printable_width_cm = preset.page_width_cm - preset.margin_left_cm - preset.margin_right_cm
    sections = list(doc.sections)
    for sec in sections[1:]:
        sec.start_type = WD_SECTION.NEW_PAGE

    def clear_hf(sec) -> None:
        sec.header.is_linked_to_previous = False
        sec.footer.is_linked_to_previous = False
        _clear_element_children(sec.header._element)
        _clear_element_children(sec.footer._element)
        sec.header.add_paragraph("")
        sec.footer.add_paragraph("")

    def apply_styled_header(sec) -> None:
        sec.header.is_linked_to_previous = False
        _clear_element_children(sec.header._element)
        if not preset.enable_header:
            sec.header.add_paragraph("")
            return
        hp = sec.header.add_paragraph()
        hp.paragraph_format.space_before = Pt(0)
        hp.paragraph_format.space_after = Pt(4)
        hp.paragraph_format.first_line_indent = Cm(0)
        hp.paragraph_format.tab_stops.add_tab_stop(
            Cm(printable_width_cm), WD_TAB_ALIGNMENT.RIGHT
        )
        left_txt = preset.header_left_text.strip()
        right_txt = preset.header_right_text.strip()
        if left_txt:
            r1 = hp.add_run(left_txt)
            _set_run_font_all_scripts(r1, preset.font_name, preset.header_font_size_pt)
        if right_txt:
            r_tab = hp.add_run("\t" + right_txt)
            _set_run_font_all_scripts(r_tab, preset.font_name, preset.header_font_size_pt)
        if preset.header_double_border:
            _set_paragraph_bottom_border(hp, double_thick_thin=True)

    def apply_page_number_footer(sec, num_fmt: str, start_at: int | None) -> None:
        sec.footer.is_linked_to_previous = False
        _clear_element_children(sec.footer._element)
        fp = sec.footer.add_paragraph()
        fp.alignment = (
            WD_ALIGN_PARAGRAPH.RIGHT
            if preset.page_num_align == "right"
            else WD_ALIGN_PARAGRAPH.CENTER
        )
        fp.paragraph_format.space_before = Pt(0)
        fp.paragraph_format.space_after = Pt(0)
        fp.paragraph_format.first_line_indent = Cm(0)
        _add_page_number_field(fp, preset.font_name, preset.page_num_font_size_pt)
        _set_section_pg_num_type(sec, fmt=num_fmt, start=start_at)

    # Phân vai các section dựa trên cấu trúc đã tách
    if len(sections) >= 3 and has_cover and has_front and has_main:
        # Sec 0: Bìa (trống) | Sec 1: Mở đầu (La Mã) | Sec 2+: Nội dung chính (Ả Rập từ 1)
        clear_hf(sections[0])
        apply_styled_header(sections[1])
        apply_page_number_footer(sections[1], preset.front_page_num_format, start_at=1)
        for s_idx, sec in enumerate(sections[2:]):
            apply_styled_header(sec)
            apply_page_number_footer(
                sec, preset.main_page_num_format, start_at=1 if s_idx == 0 else None
            )
        logs.append(
            f"Đã chia {len(sections)} Section: Bìa (không số) → Phần mở đầu ({preset.front_page_num_format}) "
            f"→ Chương 1 ({preset.main_page_num_format}, reset từ 1)."
        )
    elif len(sections) == 2 and has_cover:
        # Bìa (trống) → Nội dung (kể cả tiểu luận ngắn không có Lời mở đầu / Chương 1)
        clear_hf(sections[0])
        apply_styled_header(sections[1])
        fmt = (
            preset.front_page_num_format
            if has_front and not has_main
            else preset.main_page_num_format
        )
        apply_page_number_footer(sections[1], fmt, start_at=1)
        logs.append(f"Đã cấu hình 2 Section: Bìa (trống) → Nội dung ({fmt}, từ 1).")
    elif len(sections) == 2 and has_front and has_main:
        apply_styled_header(sections[0])
        apply_page_number_footer(sections[0], preset.front_page_num_format, start_at=1)
        apply_styled_header(sections[1])
        apply_page_number_footer(sections[1], preset.main_page_num_format, start_at=1)
        logs.append(
            f"Đã cấu hình 2 Section: Mở đầu ({preset.front_page_num_format}) → Chương 1 (Ả Rập từ 1)."
        )
    else:
        for s_idx, sec in enumerate(sections):
            apply_styled_header(sec)
            apply_page_number_footer(
                sec, preset.main_page_num_format, start_at=1 if s_idx == 0 else None
            )
        logs.append("Đã áp dụng Header & đánh số trang cho toàn văn bản.")

    return logs


def update_word_fields_com(docx_path: str | Path) -> tuple[bool, str]:
    """Gọi Microsoft Word (ẩn) qua pywin32 để tự động cập nhật Mục lục, Danh mục và Số trang."""
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except ImportError:
        return False, "Chưa cài thư viện pywin32 nên bỏ qua bước tự cập nhật Mục lục qua Word."

    abs_path = str(Path(docx_path).resolve())
    word_app = None
    doc = None
    pythoncom.CoInitialize()
    try:
        word_app = win32com.client.DispatchEx("Word.Application")
        word_app.Visible = False
        word_app.DisplayAlerts = 0  # wdAlertsNone
        doc = word_app.Documents.Open(abs_path, ReadOnly=False, AddToRecentFiles=False)

        # Cập nhật tất cả TOC, TOF, Fields và Header/Footer (bọc riêng từng nhóm để 1 trường lỗi không chặn doc.Save())
        with suppress(Exception):
            for toc in doc.TablesOfContents:
                with suppress(Exception):
                    toc.Update()

        with suppress(Exception):
            for tof in doc.TablesOfFigures:
                with suppress(Exception):
                    tof.Update()

        with suppress(Exception):
            doc.Fields.Update()

        with suppress(Exception):
            for sec in doc.Sections:
                with suppress(Exception):
                    sec.Headers(1).Range.Fields.Update()
                with suppress(Exception):
                    sec.Footers(1).Range.Fields.Update()

        doc.Save()
        return True, "Đã gọi Microsoft Word tự động cập nhật Mục lục, Danh mục và Số trang."
    except Exception as exc:  # noqa: BLE001
        return False, f"Không thể tự động cập nhật Mục lục qua Word ({exc}). Bạn có thể mở file và bấm Ctrl+A → F9."
    finally:
        with suppress(Exception):
            if doc is not None:
                doc.Close(SaveChanges=False)
        with suppress(Exception):
            if word_app is not None:
                word_app.Quit(SaveChanges=False)
        pythoncom.CoUninitialize()


def _format_header_label(text: str) -> str:
    s = text.strip()
    if s and s.isupper():
        return s[0].upper() + s[1:].lower()
    return s


def format_document(
    input_path: str | Path,
    output_path: str | Path,
    preset: FormattingPreset,
    options: FormatOptions,
    on_progress: ProgressCallback | None = None,
    cover_config: CoverConfig | None = None,
) -> FormatSummary:
    """Chạy toàn bộ quy trình định dạng file .docx và xuất ra `output_path`."""
    in_path = Path(input_path).resolve()
    out_path = Path(output_path).resolve()
    if in_path == out_path:
        out_path = in_path.with_name(f"{in_path.stem}_DaDinhDang{in_path.suffix}")

    # Đồng bộ tên Loại đồ án & GVHD từ cấu hình Trang bìa lên Header nếu người dùng bật đồng bộ
    if cover_config is not None and cover_config.sync_header_with_cover:
        hdr_left = _format_header_label(cover_config.report_type) or preset.header_left_text
        adv = cover_config.advisor.strip()
        if adv:
            hdr_right = adv if adv.upper().startswith("GVHD") else f"GVHD: {adv}"
        else:
            hdr_right = preset.header_right_text
        preset = replace(preset, header_left_text=hdr_left, header_right_text=hdr_right)

    def report_progress(pct: float, msg: str) -> None:
        if on_progress:
            on_progress(pct, msg)

    summary = FormatSummary(output_path=str(out_path))
    report_progress(0.05, "Đang mở và phân tích cấu trúc file Word...")

    doc = Document(str(in_path))
    printable_width_cm = preset.page_width_cm - preset.margin_left_cm - preset.margin_right_cm
    printable_width_emu = int(printable_width_cm * 360000)

    # 1. Khổ giấy & Lề trang + Styles chuẩn
    if options.fix_page_setup:
        _apply_page_setup(doc, preset)
        summary.changes.append(
            f"Đã đặt khổ A4 ({preset.page_width_cm}×{preset.page_height_cm} cm) và căn lề "
            f"Trái {preset.margin_left_cm} / Phải {preset.margin_right_cm} / "
            f"Trên {preset.margin_top_cm} / Dưới {preset.margin_bottom_cm} cm."
        )

    if options.fix_body_text or options.fix_headings:
        _configure_styles(doc, preset)

    report_progress(0.20, "Đang nhận diện Chương, Tiểu mục, Hình ảnh và Bảng biểu...")

    # 2. Phân loại toàn bộ các đoạn văn trước khi chỉnh sửa
    has_primary = has_primary_chapter_headings(doc)
    allow_tier2 = not has_primary
    front_start_idx, main_start_idx = detect_document_zones(
        doc, has_primary_headings=has_primary
    )
    first_content_idx = (
        front_start_idx
        if front_start_idx != -1
        else (main_start_idx if main_start_idx != -1 else 0)
    )
    has_cover = first_content_idx > 0
    has_front = front_start_idx != -1
    has_main = main_start_idx != -1

    in_references = False
    classifications: list[tuple[int, str]] = []
    for idx, p in enumerate(doc.paragraphs):
        key = normalize_heading_key(p.text.strip())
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
        classifications.append((idx, kind))

    # Đánh dấu các đoạn mục tiêu để chèn Section Break trước khi xóa đoạn trống
    front_anchor_p = doc.paragraphs[front_start_idx] if has_front else None
    main_anchor_p = doc.paragraphs[main_start_idx] if has_main else None

    # 3. Chuẩn hóa từng đoạn văn theo phân loại
    h1_count = 0
    h2_count = 0
    h3_count = 0
    body_count = 0
    fig_count = 0
    scaled_img_count = 0
    fig_cap_count = 0
    tbl_cap_count = 0
    ref_count = 0
    removed_empty_count = 0

    paragraphs_to_remove = []
    all_paragraphs = list(doc.paragraphs)

    for idx, kind in classifications:
        p = all_paragraphs[idx]

        if kind == "cover":
            # Bảo vệ bố cục trang bìa, chỉ đồng bộ Font về Times New Roman & màu đen nếu bật fix_body_text
            if options.fix_body_text:
                p.paragraph_format.left_indent = Cm(0)
                p.paragraph_format.right_indent = Cm(0)
                for run in p.runs:
                    if run.text.strip():
                        _set_run_font_all_scripts(run, preset.font_name, None)
                        run.font.color.rgb = RGBColor(0, 0, 0)
            continue

        if kind == "empty":
            if options.remove_empty_paragraphs:
                # Giữ lại các đoạn mang sẵn w:sectPr, ngắt trang cứng (w:br w:type="page") hoặc thẻ trường (w:fldChar)
                p_pr = p._p.find(qn("w:pPr"))
                has_sect = p_pr is not None and p_pr.find(qn("w:sectPr")) is not None
                has_page_break = any(
                    br.get(qn("w:type")) == "page" for br in p._p.findall(".//" + qn("w:br"))
                )
                has_fld_char = p._p.find(".//" + qn("w:fldChar")) is not None
                if not (has_sect or has_page_break or has_fld_char):
                    paragraphs_to_remove.append(p)
            continue

        if kind == "toc":
            if options.fix_body_text:
                for run in p.runs:
                    if run.text.strip():
                        _set_run_font_all_scripts(run, preset.font_name, preset.body_font_size_pt)
            continue

        if kind == "equation":
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(3)
            continue

        if kind == "image":
            if options.fix_figures_and_captions:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.left_indent = Cm(0)
                p.paragraph_format.right_indent = Cm(0)
                p.paragraph_format.first_line_indent = Cm(0)
                p.paragraph_format.space_before = Pt(6)
                p.paragraph_format.space_after = Pt(3)
                p.paragraph_format.page_break_before = False
                p.paragraph_format.keep_with_next = True  # Dính chặt với chú thích Hình bên dưới
                scaled_img_count += _scale_oversized_images(p, printable_width_emu)
                fig_count += 1
            continue

        if kind in ("h1_chapter", "h1_major"):
            if options.fix_headings:
                if "Heading 1" in doc.styles:
                    p.style = doc.styles["Heading 1"]
                p.alignment = (
                    WD_ALIGN_PARAGRAPH.CENTER
                    if preset.h1_align == "center"
                    else WD_ALIGN_PARAGRAPH.LEFT
                )
                p.paragraph_format.left_indent = Cm(0)
                p.paragraph_format.right_indent = Cm(0)
                p.paragraph_format.first_line_indent = Cm(0)
                p.paragraph_format.space_before = Pt(preset.h1_space_before_pt)
                p.paragraph_format.space_after = Pt(preset.h1_space_after_pt)
                p.paragraph_format.line_spacing = 1.3
                p.paragraph_format.keep_with_next = True
                # Các chương/mục lớn tự sang trang mới. Đầu Section cũng giữ page_break_before vì Word bỏ qua
                # thuộc tính này khi đoạn đã nằm đầu trang (không sinh trang trắng), đồng thời vẫn đảm bảo
                # sang trang mới khi không chèn Section Break (VD: tắt mục Header & Số trang).
                p.paragraph_format.page_break_before = (
                    preset.h1_page_break_before and idx > first_content_idx
                )

                for run in p.runs:
                    if preset.h1_uppercase:
                        _transform_run_text_preserve_xml(run, str.upper)
                    _set_run_font_all_scripts(run, preset.font_name, preset.h1_font_size_pt)
                    run.bold = preset.h1_bold
                    run.italic = False
                    run.underline = False
                    run.font.color.rgb = RGBColor(0, 0, 0)
                h1_count += 1
            continue

        if kind == "h2":
            if options.fix_headings:
                if "Heading 2" in doc.styles:
                    p.style = doc.styles["Heading 2"]
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.left_indent = Cm(0)
                p.paragraph_format.right_indent = Cm(0)
                p.paragraph_format.first_line_indent = Cm(0)
                p.paragraph_format.space_before = Pt(preset.h2_space_before_pt)
                p.paragraph_format.space_after = Pt(preset.h2_space_after_pt)
                p.paragraph_format.line_spacing = preset.body_line_spacing
                p.paragraph_format.page_break_before = False
                p.paragraph_format.keep_with_next = True
                for run in p.runs:
                    _set_run_font_all_scripts(run, preset.font_name, preset.h2_font_size_pt)
                    run.bold = preset.h2_bold
                    run.italic = preset.h2_italic
                    run.underline = False
                    run.font.color.rgb = RGBColor(0, 0, 0)
                h2_count += 1
            continue

        if kind == "h3":
            if options.fix_headings:
                if "Heading 3" in doc.styles:
                    p.style = doc.styles["Heading 3"]
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.left_indent = Cm(0)
                p.paragraph_format.right_indent = Cm(0)
                p.paragraph_format.first_line_indent = Cm(0)
                p.paragraph_format.space_before = Pt(preset.h3_space_before_pt)
                p.paragraph_format.space_after = Pt(preset.h3_space_after_pt)
                p.paragraph_format.line_spacing = preset.body_line_spacing
                p.paragraph_format.page_break_before = False
                p.paragraph_format.keep_with_next = True
                for run in p.runs:
                    _set_run_font_all_scripts(run, preset.font_name, preset.h3_font_size_pt)
                    run.bold = preset.h3_bold
                    run.italic = preset.h3_italic
                    run.underline = False
                    run.font.color.rgb = RGBColor(0, 0, 0)
                h3_count += 1
            continue

        if kind == "fig_caption":
            if options.fix_figures_and_captions:
                p.alignment = (
                    WD_ALIGN_PARAGRAPH.CENTER
                    if preset.figure_caption_align == "center"
                    else WD_ALIGN_PARAGRAPH.LEFT
                )
                p.paragraph_format.left_indent = Cm(0)
                p.paragraph_format.right_indent = Cm(0)
                p.paragraph_format.first_line_indent = Cm(0)
                p.paragraph_format.space_before = Pt(3)
                p.paragraph_format.space_after = Pt(6)
                p.paragraph_format.line_spacing = 1.2
                p.paragraph_format.page_break_before = False
                p.paragraph_format.keep_with_next = False
                for run in p.runs:
                    _set_run_font_all_scripts(
                        run, preset.font_name, preset.figure_caption_size_pt
                    )
                    run.bold = preset.figure_caption_bold
                    run.italic = preset.figure_caption_italic
                    run.underline = False
                    run.font.color.rgb = RGBColor(0, 0, 0)
                fig_cap_count += 1
            continue

        if kind == "table_caption":
            if options.fix_figures_and_captions:
                p.alignment = (
                    WD_ALIGN_PARAGRAPH.LEFT
                    if preset.table_caption_align == "left"
                    else WD_ALIGN_PARAGRAPH.CENTER
                )
                p.paragraph_format.left_indent = Cm(0)
                p.paragraph_format.right_indent = Cm(0)
                p.paragraph_format.first_line_indent = Cm(0)
                p.paragraph_format.space_before = Pt(6)
                p.paragraph_format.space_after = Pt(3)
                p.paragraph_format.line_spacing = 1.2
                p.paragraph_format.page_break_before = False
                p.paragraph_format.keep_with_next = True  # Dính chặt với Bảng ngay bên dưới
                for run in p.runs:
                    _set_run_font_all_scripts(
                        run, preset.font_name, preset.table_caption_size_pt
                    )
                    run.bold = preset.table_caption_bold
                    run.italic = preset.table_caption_italic
                    run.underline = False
                    run.font.color.rgb = RGBColor(0, 0, 0)
                tbl_cap_count += 1
            continue

        if kind == "reference":
            if options.fix_references:
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                p.paragraph_format.left_indent = Cm(preset.ref_hanging_indent_cm)
                p.paragraph_format.right_indent = Cm(0)
                p.paragraph_format.first_line_indent = Cm(-preset.ref_hanging_indent_cm)
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(4)
                p.paragraph_format.line_spacing = 1.3
                p.paragraph_format.page_break_before = False
                for run in p.runs:
                    _set_run_font_all_scripts(run, preset.font_name, preset.body_font_size_pt)
                    run.bold = False
                    run.italic = False
                    run.underline = False
                    run.font.color.rgb = RGBColor(0, 0, 0)
                ref_count += 1
            continue

        # Body paragraph
        if options.fix_body_text:
            raw_text = p.text.strip()
            p.alignment = (
                WD_ALIGN_PARAGRAPH.JUSTIFY if preset.body_justify else WD_ALIGN_PARAGRAPH.LEFT
            )
            p.paragraph_format.left_indent = Cm(0)
            p.paragraph_format.right_indent = Cm(0)
            p.paragraph_format.line_spacing = preset.body_line_spacing
            p.paragraph_format.space_before = Pt(preset.body_space_before_pt)
            p.paragraph_format.space_after = Pt(preset.body_space_after_pt)
            p.paragraph_format.page_break_before = False

            # Đoạn ngắn kiểu gạch đầu dòng hoặc ghi chú nhỏ không ép thụt sai ý định
            if re.match(r"^([-•*+]|Ghi chú|\*Ghi chú)", raw_text):
                p.paragraph_format.first_line_indent = Cm(0.5)
            else:
                p.paragraph_format.first_line_indent = Cm(preset.body_first_line_indent_cm)

            non_empty_runs = [r for r in p.runs if r.text.strip()]
            all_bold = len(raw_text) >= 60 and non_empty_runs and all(r.bold for r in non_empty_runs)
            all_italic = (
                len(raw_text) >= 60
                and not re.match(r"^(Ghi chú|\*Ghi chú|Lưu ý)", raw_text, re.IGNORECASE)
                and non_empty_runs
                and all(r.italic for r in non_empty_runs)
            )
            for run in p.runs:
                # Dọn dấu cách lặp nhiều lần trên các node w:t (giữ nguyên w:tab, w:br, w:footnoteReference, w:drawing)
                _transform_run_text_preserve_xml(run, lambda s: re.sub(r" {2,}", " ", s))
                _set_run_font_all_scripts(run, preset.font_name, preset.body_font_size_pt)
                if all_bold:
                    run.bold = False
                if all_italic:
                    run.italic = False
                run.underline = False
                run.font.color.rgb = RGBColor(0, 0, 0)
            body_count += 1

    for p in paragraphs_to_remove:
        _remove_paragraph(p)
        removed_empty_count += 1

    if h1_count or h2_count or h3_count:
        summary.changes.append(
            f"Đã gắn Heading Style & chuẩn hóa {h1_count} Chương/Mục lớn, {h2_count} mục cấp 2, {h3_count} mục cấp 3."
        )
    if body_count:
        summary.changes.append(
            f"Đã chuẩn hóa {body_count} đoạn văn nội dung ({preset.font_name} {preset.body_font_size_pt:g} pt, "
            f"giãn dòng {preset.body_line_spacing:g}, thụt đầu dòng {preset.body_first_line_indent_cm:g} cm)."
        )
    if removed_empty_count:
        summary.changes.append(f"Đã xóa {removed_empty_count} dòng Enter trống thừa.")
    if fig_count or fig_cap_count or tbl_cap_count:
        img_note = f" (thu gọn {scaled_img_count} hình tràn lề)" if scaled_img_count else ""
        summary.changes.append(
            f"Đã căn giữa {fig_count} hình{img_note}, chuẩn hóa {fig_cap_count} tên Hình và {tbl_cap_count} tên Bảng."
        )
    if ref_count:
        summary.changes.append(f"Đã căn lề treo (Hanging Indent) cho {ref_count} tài liệu tham khảo.")

    report_progress(0.55, "Đang tối ưu các bảng biểu...")

    # 4. Chuẩn hóa Bảng biểu
    if options.fix_tables and doc.tables:
        # Xác định bảng nào nằm ở vùng trang bìa (trước đoạn nội dung đầu tiên)
        body_children = list(doc.element.body)
        first_content_elem = (
            front_anchor_p._p
            if front_anchor_p is not None
            else (main_anchor_p._p if main_anchor_p is not None else None)
        )
        first_content_pos = (
            body_children.index(first_content_elem)
            if first_content_elem is not None and first_content_elem in body_children
            else -1
        )

        dense_optimized = 0
        for tbl in doc.tables:
            tbl_pos = body_children.index(tbl._tbl) if tbl._tbl in body_children else 999999
            is_cover_tbl = first_content_pos > 0 and tbl_pos < first_content_pos
            if _format_table(tbl, preset, printable_width_cm, is_cover_tbl):
                dense_optimized += 1

        dense_msg = (
            f", tối ưu cỡ chữ {preset.table_dense_font_size_pt:g} pt cho {dense_optimized} bảng nhiều cột"
            if dense_optimized
            else ""
        )
        summary.changes.append(
            f"Đã chuẩn hóa {len(doc.tables)} bảng (Fit lề, lặp tiêu đề đầu trang, cấm cắt dòng{dense_msg})."
        )

    report_progress(0.72, "Đang chia Section, tạo Header kẻ đôi và đánh số trang...")

    # 5. Chèn/Thay Trang bìa chuẩn IUH (nếu bật) + Chia Section & Cấu hình Header / Số trang
    cover_injected = False
    if options.apply_custom_cover and cover_config is not None:
        report_progress(0.66, "Đang tạo & gắn Trang bìa chuẩn IUH (logo mới + khung xanh)...")
        first_content_elem = (
            front_anchor_p._p
            if front_anchor_p is not None
            else (main_anchor_p._p if main_anchor_p is not None else None)
        )
        inject_cover_into_document(doc, cover_config, preset, first_content_elem=first_content_elem)
        cover_injected = True
        has_cover = True
        summary.changes.append(
            f"Đã tạo & gắn Trang bìa chuẩn IUH ({cover_config.faculty}, GVHD: {cover_config.advisor or '...'})."
        )

    if options.fix_headers_and_page_numbers or cover_injected:
        base_sect_pr = doc.sections[-1]._sectPr
        inserted_breaks = cover_injected

        if cover_injected:
            # Trang bìa mới đã có sẵn Section Break ở cuối; chỉ cần thêm break trước Chương 1 nếu có Phần mở đầu
            if has_front and main_anchor_p is not None:
                _insert_section_break_before(main_anchor_p, base_sect_pr)
                inserted_breaks = True
        else:
            # Chỉ tự chèn Section Break khi file chưa được chia sẵn đủ Section
            if len(doc.sections) == 1:
                if has_cover and front_anchor_p is not None:
                    _insert_section_break_before(front_anchor_p, base_sect_pr)
                    inserted_breaks = True
                if main_anchor_p is not None and (has_cover or has_front):
                    _insert_section_break_before(main_anchor_p, base_sect_pr)
                    inserted_breaks = True
            elif (
                len(doc.sections) == 2
                and has_cover
                and has_front
                and main_anchor_p is not None
            ):
                _insert_section_break_before(main_anchor_p, base_sect_pr)
                inserted_breaks = True

        if inserted_breaks:
            # Reload qua bộ nhớ đệm để python-docx nhận diện sạch toàn bộ các Section vừa tạo
            buf = io.BytesIO()
            doc.save(buf)
            buf.seek(0)
            doc = Document(buf)
            if options.fix_page_setup:
                _apply_page_setup(doc, preset)

        if cover_injected and cover_config is not None and doc.sections:
            apply_cover_page_border(doc.sections[0]._sectPr, cover_config.border_style)
            for sec in doc.sections[1:]:
                remove_page_border(sec._sectPr)

        if options.fix_headers_and_page_numbers:
            hf_logs = _configure_headers_and_footers(
                doc, preset, has_cover=has_cover, has_front=has_front, has_main=has_main
            )
            summary.changes.extend(hf_logs)

    report_progress(0.85, "Đang lưu file kết quả mới...")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        doc.save(str(out_path))
    except PermissionError as exc:
        raise PermissionError(
            f"Không thể lưu file '{out_path.name}' vì file đích đang được mở trong Microsoft Word "
            "(hoặc bị khóa quyền ghi). Vui lòng đóng file đó trong Microsoft Word rồi thử lại."
        ) from exc

    # 6. Gọi Microsoft Word cập nhật Mục lục & Số trang (nếu người dùng tick chọn)
    if options.update_fields_with_word:
        report_progress(0.92, "Đang gọi Microsoft Word cập nhật Mục lục & Số trang...")
        ok, msg = update_word_fields_com(out_path)
        summary.word_fields_updated = ok
        if ok:
            summary.changes.append(msg)
        else:
            summary.warnings.append(msg)

    report_progress(1.0, "Hoàn tất định dạng!")
    return summary
