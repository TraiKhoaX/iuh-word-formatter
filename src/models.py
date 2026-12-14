"""Data models for IUH Word Formatter presets, lint results, and formatting options."""

from __future__ import annotations

from dataclasses import asdict, dataclass, field
from typing import Any


@dataclass
class FormattingPreset:
    """Bộ quy chuẩn định dạng văn bản cho một Khoa / loại đồ án."""

    id: str
    name: str
    faculty: str
    doc_type: str = "Đồ án / Thuyết minh"
    source_note: str = ""
    verified: bool = False

    # Khổ giấy & Lề trang (cm)
    page_width_cm: float = 21.0
    page_height_cm: float = 29.7
    margin_top_cm: float = 2.0
    margin_bottom_cm: float = 2.0
    margin_left_cm: float = 3.5
    margin_right_cm: float = 2.0

    # Văn bản nội dung chính (Body)
    font_name: str = "Times New Roman"
    body_font_size_pt: float = 13.0
    body_line_spacing: float = 1.5
    body_first_line_indent_cm: float = 1.0
    body_space_before_pt: float = 0.0
    body_space_after_pt: float = 6.0
    body_justify: bool = True

    # Tiêu đề cấp 1 (Chương / Mục lớn)
    h1_font_size_pt: float = 16.0
    h1_bold: bool = True
    h1_uppercase: bool = True
    h1_align: str = "center"  # "center" | "left"
    h1_page_break_before: bool = True
    h1_space_before_pt: float = 0.0
    h1_space_after_pt: float = 12.0

    # Tiêu đề cấp 2 (1.1., 2.1., ...)
    h2_font_size_pt: float = 13.0
    h2_bold: bool = True
    h2_italic: bool = False
    h2_space_before_pt: float = 6.0
    h2_space_after_pt: float = 6.0

    # Tiêu đề cấp 3 (1.1.1., 2.1.1., ...)
    h3_font_size_pt: float = 13.0
    h3_bold: bool = True
    h3_italic: bool = True
    h3_space_before_pt: float = 6.0
    h3_space_after_pt: float = 6.0

    # Chú thích Hình & Bảng
    figure_caption_size_pt: float = 13.0
    figure_caption_align: str = "center"  # "center" | "left"
    figure_caption_italic: bool = False
    figure_caption_bold: bool = False

    table_caption_size_pt: float = 13.0
    table_caption_align: str = "left"  # "left" | "center"
    table_caption_italic: bool = False
    table_caption_bold: bool = False

    # Bảng biểu
    table_font_size_pt: float = 12.0
    table_dense_cols_threshold: int = 6
    table_dense_font_size_pt: float = 10.5
    table_repeat_header: bool = True
    table_prevent_row_split: bool = True

    # Header & Đánh số trang
    enable_header: bool = True
    header_left_text: str = "Đồ án thiết kế cơ khí 2"
    header_right_text: str = "GVHD: ..."
    header_font_size_pt: float = 12.0
    header_double_border: bool = True

    front_page_num_format: str = "upperRoman"  # "upperRoman" (I, II) | "lowerRoman" (i, ii)
    main_page_num_format: str = "decimal"  # "decimal" (1, 2, 3)
    page_num_align: str = "right"  # "right" | "center"
    page_num_font_size_pt: float = 12.0

    # Tài liệu tham khảo
    ref_hanging_indent_cm: float = 1.0

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "FormattingPreset":
        valid_fields = cls.__dataclass_fields__.keys()
        filtered = {k: v for k, v in data.items() if k in valid_fields}
        return cls(**filtered)


@dataclass
class FormatOptions:
    """Các hạng mục người dùng tick chọn khi chạy định dạng."""

    fix_page_setup: bool = True
    fix_body_text: bool = True
    fix_headings: bool = True
    remove_empty_paragraphs: bool = True
    fix_figures_and_captions: bool = True
    fix_tables: bool = True
    fix_references: bool = True
    fix_headers_and_page_numbers: bool = True
    apply_custom_cover: bool = False
    update_fields_with_word: bool = True


@dataclass
class LintIssue:
    """Một lỗi hoặc cảnh báo định dạng phát hiện được trong tài liệu."""

    severity: str  # "error" | "warning" | "info"
    category: str
    message: str
    location: str = ""


@dataclass
class DocumentReport:
    """Kết quả quét & phân tích cấu trúc tài liệu."""

    file_path: str
    paragraph_count: int = 0
    table_count: int = 0
    image_count: int = 0
    section_count: int = 0
    detected_chapters: list[str] = field(default_factory=list)
    detected_h2_count: int = 0
    detected_h3_count: int = 0
    detected_fig_captions: int = 0
    detected_table_captions: int = 0
    detected_references: int = 0
    issues: list[LintIssue] = field(default_factory=list)

    @property
    def error_count(self) -> int:
        return sum(1 for i in self.issues if i.severity == "error")

    @property
    def warning_count(self) -> int:
        return sum(1 for i in self.issues if i.severity == "warning")


@dataclass
class FormatSummary:
    """Tóm tắt các thao tác đã thực hiện sau khi xuất file mới."""

    output_path: str
    changes: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    word_fields_updated: bool = False
