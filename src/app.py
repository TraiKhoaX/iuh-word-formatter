"""Giao diện Desktop App (CustomTkinter) cho IUH Word Formatter - Beta v0.2."""

from __future__ import annotations

import datetime
import os
import subprocess
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk
from PIL import Image

from src.cover_builder import (
    BORDER_STYLE_OPTIONS,
    DEFAULT_IUH_LOGO,
    IUH_FACULTIES,
    IUH_REPORT_TYPES,
    CoverConfig,
    build_cover_docx,
    parse_grouped_students,
)
from src.doc_analyzer import analyze_document
from src.doc_formatter import format_document
from src.models import DocumentReport, FormatOptions, FormatSummary, FormattingPreset
from src.paths import get_assets_dir, get_presets_dir, get_samples_dir
from src.presets_manager import PresetManager
from src.sample_generator import generate_clean_fme_template, generate_messy_sample_docx
from src.template_extractor import extract_preset_from_docx


ASSETS_DIR = get_assets_dir()
PRESETS_DIR = get_presets_dir()
SAMPLES_DIR = get_samples_dir()

APP_VERSION = "v1.0"
APP_AUTHOR = "Trai khoa X"
FONT_UI = "Segoe UI"


class IUHWordFormatterApp(ctk.CTk):
    def __init__(self) -> None:
        super().__init__()

        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")

        self.title(f"IUH Word Formatter {APP_VERSION} — by {APP_AUTHOR}")
        self.geometry("1200x790")
        self.minsize(1060, 700)

        icon_file = ASSETS_DIR / "app_icon.ico"
        if icon_file.exists():
            try:
                self.iconbitmap(str(icon_file))
            except Exception:
                pass

        self.preset_manager = PresetManager(PRESETS_DIR)
        self.presets: list[FormattingPreset] = self.preset_manager.list_presets()
        if not self.presets:
            default_preset = FormattingPreset(
                id="iuh_fme_do_an",
                name="IUH - Khoa CN Cơ khí (Đồ án Thiết kế Cơ khí)",
                faculty="Khoa Công nghệ Cơ khí (FME)",
            )
            self.preset_manager.save_preset(default_preset)
            self.presets = [default_preset]

        self.current_preset: FormattingPreset = self.presets[0]
        self.selected_file: Path | None = None
        self.last_output_file: Path | None = None
        self.last_cover_file: Path | None = None
        self.is_busy = False
        self._logo_preview_ctk: ctk.CTkImage | None = None

        # Biến giao diện chung
        self.file_path_var = tk.StringVar(value="Chưa chọn file Word (.docx) nào...")
        self.preset_choice_var = tk.StringVar(value=self.current_preset.name)
        self.status_var = tk.StringVar(
            value="Sẵn sàng — Chọn file Word của bạn hoặc bấm 'Tạo file lỗi mẫu để test'."
        )

        # Các biến checkbox tùy chọn định dạng (Tab 1)
        self.opt_page_setup = tk.BooleanVar(value=True)
        self.opt_body_text = tk.BooleanVar(value=True)
        self.opt_headings = tk.BooleanVar(value=True)
        self.opt_empty_paras = tk.BooleanVar(value=True)
        self.opt_figures = tk.BooleanVar(value=True)
        self.opt_tables = tk.BooleanVar(value=True)
        self.opt_refs = tk.BooleanVar(value=True)
        self.opt_headers_pages = tk.BooleanVar(value=True)
        self.opt_apply_cover = tk.BooleanVar(value=False)
        self.opt_word_update = tk.BooleanVar(value=True)

        # Các biến cấu hình Trang bìa (Tab 2)
        today = datetime.date.today()
        self.cov_ministry = tk.StringVar(value="BỘ CÔNG THƯƠNG")
        self.cov_university = tk.StringVar(value="TRƯỜNG ĐẠI HỌC CÔNG NGHIỆP TP. HỒ CHÍ MINH")
        self.cov_faculty = tk.StringVar(value=IUH_FACULTIES[0])
        self.cov_report_type = tk.StringVar(value="ĐỒ ÁN MÔN HỌC")
        self.cov_topic = tk.StringVar(value="TÊN ĐỀ TÀI ĐỒ ÁN / TIỂU LUẬN / KHÓA LUẬN")
        self.cov_advisor = tk.StringVar(value="TS. NGUYỄN VĂN A")
        self.cov_group_label = tk.StringVar(value="Nhóm 1 – Ca 1")
        self.cov_date = tk.StringVar(
            value=f"Tp. Hồ Chí Minh, ngày {today.day} tháng {today.month} năm {today.year}"
        )
        self.cov_border_label = tk.StringVar(value=BORDER_STYLE_OPTIONS["double_navy"])
        self.cov_layout_label = tk.StringVar(value="Bảng nhóm (4 cột + Ký tên)")
        self.cov_uppercase_names = tk.BooleanVar(value=True)
        self.cov_inner_cover = tk.BooleanVar(value=False)
        self.cov_sync_header = tk.BooleanVar(value=True)
        self.cov_logo_path = tk.StringVar(
            value=str(DEFAULT_IUH_LOGO) if DEFAULT_IUH_LOGO.exists() else ""
        )

        self._build_layout()
        self._load_preset_into_editor(self.current_preset)
        self._update_sidebar_summary()
        self._refresh_student_preview()
        self._refresh_logo_thumbnail()
        self._show_page("format")

    # =========================================================================
    # KHUNG CHÍNH (SIDEBAR + 4 TRANG)
    # =========================================================================
    def _build_layout(self) -> None:
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # Sidebar trái
        self.sidebar = ctk.CTkFrame(self, width=258, corner_radius=0)
        self.sidebar.grid(row=0, column=0, sticky="nsew")
        self.sidebar.grid_propagate(False)
        self.sidebar.grid_rowconfigure(6, weight=1)

        brand_box = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        brand_box.grid(row=0, column=0, padx=18, pady=(20, 12), sticky="ew")

        ctk.CTkLabel(
            brand_box,
            text="IUH Word Formatter",
            font=ctk.CTkFont(family=FONT_UI, size=20, weight="bold"),
            anchor="w",
        ).pack(fill="x")

        ctk.CTkLabel(
            brand_box,
            text=f"{APP_VERSION} • Tác giả: {APP_AUTHOR}",
            font=ctk.CTkFont(family=FONT_UI, size=12, weight="bold"),
            text_color=("#1d4ed8", "#60a5fa"),
            anchor="w",
        ).pack(fill="x", pady=(2, 0))

        ctk.CTkLabel(
            brand_box,
            text="Miễn phí cho sinh viên IUH",
            font=ctk.CTkFont(family=FONT_UI, size=11),
            text_color=("gray45", "gray68"),
            anchor="w",
        ).pack(fill="x", pady=(1, 0))

        self.nav_buttons: dict[str, ctk.CTkButton] = {}
        nav_items = [
            ("format", "  Định dạng & Kiểm tra lỗi"),
            ("cover", "  Tạo Trang Bìa IUH (Mới)"),
            ("presets", "  Quy chuẩn & Học từ Mẫu"),
            ("guide", "  Hướng dẫn sử dụng"),
        ]
        for idx, (key, label) in enumerate(nav_items, start=1):
            btn = ctk.CTkButton(
                self.sidebar,
                text=label,
                height=42,
                corner_radius=8,
                anchor="w",
                font=ctk.CTkFont(family=FONT_UI, size=13, weight="bold"),
                fg_color="transparent",
                text_color=("gray15", "gray90"),
                hover_color=("gray85", "gray25"),
                command=lambda k=key: self._show_page(k),
            )
            btn.grid(row=idx, column=0, padx=14, pady=4, sticky="ew")
            self.nav_buttons[key] = btn

        # Khung tóm tắt Quy chuẩn đang kích hoạt
        self.active_preset_card = ctk.CTkFrame(self.sidebar, corner_radius=10)
        self.active_preset_card.grid(row=7, column=0, padx=14, pady=(10, 12), sticky="sew")

        ctk.CTkLabel(
            self.active_preset_card,
            text="QUY CHUẨN ĐANG DÙNG",
            font=ctk.CTkFont(family=FONT_UI, size=11, weight="bold"),
            text_color=("#1d4ed8", "#60a5fa"),
            anchor="w",
        ).pack(fill="x", padx=12, pady=(10, 2))

        self.sidebar_preset_name_lbl = ctk.CTkLabel(
            self.active_preset_card,
            text="",
            font=ctk.CTkFont(family=FONT_UI, size=12, weight="bold"),
            text_color=("#0f172a", "#f8fafc"),
            justify="left",
            wraplength=204,
            anchor="w",
        )
        self.sidebar_preset_name_lbl.pack(fill="x", padx=12, pady=(0, 4))

        self.sidebar_preset_lbl = ctk.CTkLabel(
            self.active_preset_card,
            text="",
            font=ctk.CTkFont(family=FONT_UI, size=11),
            justify="left",
            wraplength=204,
            anchor="w",
        )
        self.sidebar_preset_lbl.pack(fill="x", padx=12, pady=(0, 10))

        # Công tắc Sáng / Tối
        theme_row = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        theme_row.grid(row=8, column=0, padx=16, pady=(0, 16), sticky="ew")
        self.theme_switch = ctk.CTkSwitch(
            theme_row,
            text="Giao diện tối (Dark)",
            font=ctk.CTkFont(family=FONT_UI, size=12),
            command=self._toggle_theme,
        )
        self.theme_switch.pack(anchor="w")

        # Vùng nội dung chính bên phải
        self.content_area = ctk.CTkFrame(self, corner_radius=0, fg_color="transparent")
        self.content_area.grid(row=0, column=1, sticky="nsew", padx=20, pady=16)
        self.content_area.grid_rowconfigure(0, weight=1)
        self.content_area.grid_columnconfigure(0, weight=1)

        self.pages: dict[str, ctk.CTkFrame] = {
            "format": self._build_format_page(self.content_area),
            "cover": self._build_cover_page(self.content_area),
            "presets": self._build_presets_page(self.content_area),
            "guide": self._build_guide_page(self.content_area),
        }

    def _toggle_theme(self) -> None:
        ctk.set_appearance_mode("dark" if self.theme_switch.get() else "light")

    def _show_page(self, key: str) -> None:
        for k, frame in self.pages.items():
            if k == key:
                frame.grid(row=0, column=0, sticky="nsew")
            else:
                frame.grid_forget()

        for k, btn in self.nav_buttons.items():
            if k == key:
                btn.configure(
                    fg_color=("#dbeafe", "#1e3a8a"),
                    text_color=("#1e40af", "#eff6ff"),
                )
            else:
                btn.configure(
                    fg_color="transparent",
                    text_color=("gray15", "gray90"),
                )

    def _update_sidebar_summary(self) -> None:
        p = self.current_preset
        saved_ids = {pr.id for pr in self.presets}
        if p.id in saved_ids:
            status_txt = "Đã kiểm chứng (Đã lưu)" if p.verified else "Tham khảo (Đã lưu)"
        else:
            status_txt = "Đang dùng tạm (chưa lưu)"

        roman_label = "I, II, III" if p.front_page_num_format == "upperRoman" else "i, ii, iii"
        align_label = "góc phải" if p.page_num_align == "right" else "giữa"
        gvhd = self.cov_advisor.get().strip() or "(chưa nhập)"

        # Hiển thị nổi bật Tên Quy chuẩn đang dùng (dù là Preset có sẵn hay học từ file mẫu Khoa khác)
        self.sidebar_preset_name_lbl.configure(text=p.name)

        source_line = f"• Nguồn: {p.source_note}\n" if p.source_note and "Học từ file:" in p.source_note else ""
        text = (
            f"• Khoa/Viện: {p.faculty}\n"
            f"{source_line}"
            f"• Trạng thái: {status_txt}\n"
            f"• Lề (T-P-Tr-D): {p.margin_left_cm:g} - {p.margin_right_cm:g} - "
            f"{p.margin_top_cm:g} - {p.margin_bottom_cm:g} cm\n"
            f"• Chữ: {p.font_name} {p.body_font_size_pt:g} pt | Giãn {p.body_line_spacing:g}\n"
            f"• Số trang: {roman_label} → 1, 2, 3 ({align_label})\n"
            f"• GVHD: {gvhd}"
        )
        self.sidebar_preset_lbl.configure(text=text)

    def _sync_active_preset_to_dropdown(self) -> None:
        """Đồng bộ dropdown ở Tab 1 để luôn hiển thị đúng Quy chuẩn đang dùng (kể cả vừa học từ mẫu)."""
        saved_names = [p.name for p in self.presets]
        active_name = self.current_preset.name
        if active_name in saved_names:
            self.preset_dropdown.configure(values=saved_names)
            self.preset_choice_var.set(active_name)
        else:
            temp_label = f"[Học từ mẫu] {active_name}"
            self.preset_dropdown.configure(values=[temp_label, *saved_names])
            self.preset_choice_var.set(temp_label)

    def _auto_sync_cover_faculty(self, detected_faculty: str) -> None:
        """Nếu Khoa vừa học từ mẫu khớp với 1 trong 19 Khoa/Viện IUH thì đồng bộ luôn cho Trang bìa."""
        low = detected_faculty.lower()
        for fac in IUH_FACULTIES:
            clean = fac.lower()
            if clean in low or low.split("(")[0].strip() in clean:
                self.cov_faculty.set(fac)
                return

    # =========================================================================
    # TRANG 1: ĐỊNH DẠNG & KIỂM TRA LỖI
    # =========================================================================
    def _build_format_page(self, parent) -> ctk.CTkFrame:
        page = ctk.CTkFrame(parent, fg_color="transparent")
        page.grid_columnconfigure(0, weight=1)
        page.grid_rowconfigure(2, weight=1)

        header = ctk.CTkFrame(page, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        ctk.CTkLabel(
            header,
            text="Định dạng & Kiểm tra lỗi bài thuyết minh Word",
            font=ctk.CTkFont(family=FONT_UI, size=22, weight="bold"),
            anchor="w",
        ).pack(fill="x")
        ctk.CTkLabel(
            header,
            text="An toàn tuyệt đối: Không bao giờ sửa đè file gốc — luôn xuất ra file mới *_DaDinhDang.docx",
            font=ctk.CTkFont(family=FONT_UI, size=12),
            text_color=("#15803d", "#4ade80"),
            anchor="w",
        ).pack(fill="x", pady=(2, 0))

        # Card 1: Chọn Quy chuẩn & Chọn File
        top_card = ctk.CTkFrame(page, corner_radius=12)
        top_card.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        top_card.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            top_card,
            text="Quy chuẩn Khoa:",
            font=ctk.CTkFont(family=FONT_UI, size=13, weight="bold"),
        ).grid(row=0, column=0, padx=(16, 10), pady=(14, 8), sticky="w")

        self.preset_dropdown = ctk.CTkOptionMenu(
            top_card,
            variable=self.preset_choice_var,
            values=[p.name for p in self.presets],
            font=ctk.CTkFont(family=FONT_UI, size=13),
            command=self._on_preset_selected,
        )
        self.preset_dropdown.grid(row=0, column=1, padx=(0, 10), pady=(14, 8), sticky="ew")

        ctk.CTkButton(
            top_card,
            text="Xem / Chỉnh thông số",
            width=165,
            height=32,
            fg_color=("gray82", "gray28"),
            text_color=("gray10", "gray95"),
            hover_color=("gray75", "gray35"),
            font=ctk.CTkFont(family=FONT_UI, size=12, weight="bold"),
            command=lambda: self._show_page("presets"),
        ).grid(row=0, column=2, padx=(0, 16), pady=(14, 8), sticky="e")

        ctk.CTkLabel(
            top_card,
            text="File Word (.docx):",
            font=ctk.CTkFont(family=FONT_UI, size=13, weight="bold"),
        ).grid(row=1, column=0, padx=(16, 10), pady=(4, 14), sticky="w")

        self.file_entry = ctk.CTkEntry(
            top_card,
            textvariable=self.file_path_var,
            state="readonly",
            font=ctk.CTkFont(family=FONT_UI, size=12),
        )
        self.file_entry.grid(row=1, column=1, padx=(0, 10), pady=(4, 14), sticky="ew")

        btn_group = ctk.CTkFrame(top_card, fg_color="transparent")
        btn_group.grid(row=1, column=2, padx=(0, 16), pady=(4, 14), sticky="e")

        ctk.CTkButton(
            btn_group,
            text="Chọn file...",
            width=105,
            height=32,
            font=ctk.CTkFont(family=FONT_UI, size=12, weight="bold"),
            command=self._browse_input_file,
        ).pack(side="left", padx=(0, 6))

        ctk.CTkButton(
            btn_group,
            text="Tạo file lỗi mẫu để test",
            width=165,
            height=32,
            fg_color=("#0f766e", "#115e59"),
            hover_color=("#0d9488", "#0f766e"),
            font=ctk.CTkFont(family=FONT_UI, size=12, weight="bold"),
            command=self._create_and_load_messy_sample,
        ).pack(side="left")

        # Vùng giữa chia 2 cột
        middle = ctk.CTkFrame(page, fg_color="transparent")
        middle.grid(row=2, column=0, sticky="nsew", pady=(0, 10))
        middle.grid_columnconfigure(0, weight=4)
        middle.grid_columnconfigure(1, weight=6)
        middle.grid_rowconfigure(0, weight=1)

        opts_card = ctk.CTkFrame(middle, corner_radius=12)
        opts_card.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        opts_card.grid_rowconfigure(1, weight=1)
        opts_card.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            opts_card,
            text="Các mục tự động chuẩn hóa",
            font=ctk.CTkFont(family=FONT_UI, size=14, weight="bold"),
            anchor="w",
        ).grid(row=0, column=0, padx=14, pady=(12, 4), sticky="ew")

        opts_scroll = ctk.CTkScrollableFrame(opts_card, fg_color="transparent")
        opts_scroll.grid(row=1, column=0, sticky="nsew", padx=8, pady=(0, 8))

        checkbox_defs = [
            (self.opt_page_setup, "Khổ giấy A4 & Căn lề trang"),
            (self.opt_body_text, "Font Times New Roman, cỡ chữ, giãn dòng & Justify"),
            (self.opt_headings, "Gắn Heading 1/2/3 tự động (cho Mục lục)"),
            (self.opt_empty_paras, "Xóa dòng Enter trống & khoảng trắng thừa"),
            (self.opt_figures, "Căn giữa Hình, thu gọn ảnh tràn lề & Caption"),
            (self.opt_tables, "Chuẩn hóa Bảng (Fit lề, lặp tiêu đề, tối ưu bảng nhiều cột)"),
            (self.opt_headers_pages, "Header kẻ đôi & Số trang (Bìa → La Mã → Ả Rập)"),
            (self.opt_refs, "Căn lề treo Tài liệu tham khảo ([1], [2]...)"),
            (self.opt_apply_cover, "Tạo / Thay thế Trang bìa chuẩn IUH (từ tab Tạo Trang Bìa)"),
            (self.opt_word_update, "Gọi Microsoft Word tự cập nhật Mục lục & Số trang"),
        ]
        for var, text in checkbox_defs:
            cb = ctk.CTkCheckBox(
                opts_scroll,
                text=text,
                variable=var,
                font=ctk.CTkFont(family=FONT_UI, size=12),
                checkbox_width=18,
                checkbox_height=18,
            )
            cb.pack(anchor="w", padx=6, pady=5)

        ctk.CTkButton(
            opts_card,
            text="Thiết lập Trang bìa, GVHD & Nhóm SV →",
            height=34,
            fg_color=("#eff6ff", "#1e3a8a"),
            text_color=("#1d4ed8", "#dbeafe"),
            hover_color=("#dbeafe", "#1d4ed8"),
            font=ctk.CTkFont(family=FONT_UI, size=12, weight="bold"),
            command=lambda: self._show_page("cover"),
        ).grid(row=2, column=0, padx=12, pady=(0, 12), sticky="ew")

        # Cột phải: Thống kê & Kết quả Linter / Log
        results_card = ctk.CTkFrame(middle, corner_radius=12)
        results_card.grid(row=0, column=1, sticky="nsew")
        results_card.grid_columnconfigure(0, weight=1)
        results_card.grid_rowconfigure(2, weight=1)

        ctk.CTkLabel(
            results_card,
            text="Báo cáo phân tích lỗi & Kết quả định dạng",
            font=ctk.CTkFont(family=FONT_UI, size=14, weight="bold"),
            anchor="w",
        ).grid(row=0, column=0, padx=14, pady=(12, 8), sticky="ew")

        stats_row = ctk.CTkFrame(results_card, fg_color="transparent")
        stats_row.grid(row=1, column=0, padx=14, pady=(0, 8), sticky="ew")
        for col in range(4):
            stats_row.grid_columnconfigure(col, weight=1)

        self.stat_labels: dict[str, ctk.CTkLabel] = {}
        stat_specs = [
            ("chapters", "Chương"),
            ("images", "Hình ảnh"),
            ("tables", "Bảng biểu"),
            ("issues", "Lỗi / Cảnh báo"),
        ]
        for col, (k, title) in enumerate(stat_specs):
            box = ctk.CTkFrame(stats_row, corner_radius=8)
            box.grid(row=0, column=col, padx=(0 if col == 0 else 6, 0), sticky="ew")
            val_lbl = ctk.CTkLabel(
                box,
                text="—",
                font=ctk.CTkFont(family=FONT_UI, size=18, weight="bold"),
            )
            val_lbl.pack(pady=(6, 0))
            ctk.CTkLabel(
                box,
                text=title,
                font=ctk.CTkFont(family=FONT_UI, size=11),
                text_color=("gray40", "gray70"),
            ).pack(pady=(0, 6))
            self.stat_labels[k] = val_lbl

        self.report_box = ctk.CTkTextbox(
            results_card,
            font=ctk.CTkFont(family=FONT_UI, size=12),
            wrap="word",
            corner_radius=8,
        )
        self.report_box.grid(row=2, column=0, padx=14, pady=(0, 8), sticky="nsew")
        self._set_report_text(
            f"Chào mừng bạn đến với IUH Word Formatter {APP_VERSION} (Tác giả: {APP_AUTHOR})!\n\n"
            "Các tính năng chính:\n"
            "  • Định dạng & Kiểm tra lỗi bài thuyết minh Word (.docx) nhanh gọn, an toàn — không sửa đè file gốc.\n"
            "  • Tab 'Tạo Trang Bìa IUH': Hỗ trợ đủ 19 Khoa/Viện IUH, logo mới bản HD sắc nét, khung viền xanh dương,\n"
            "    đồng bộ tên GVHD lên Header và nhập nhanh sinh viên gom theo lớp:\n"
            "      VD: DHCK19A (Nguyễn Văn A - 23000001, Trần Thị B - 23000002)\n"
            "  • Tab 'Quy chuẩn & Học từ Mẫu': Nạp file Mẫu (.docx) của bất kỳ Khoa nào để app tự đo & lưu chuẩn.\n"
        )

        # Thanh nhắc nhở cố định kiểm tra lại bằng tay trước khi nộp
        disclaimer_bar = ctk.CTkFrame(
            results_card, corner_radius=8, fg_color=("#fef3c7", "#451a03")
        )
        disclaimer_bar.grid(row=3, column=0, padx=14, pady=(0, 12), sticky="ew")
        ctk.CTkLabel(
            disclaimer_bar,
            text=(
                "Lưu ý quan trọng: Phần mềm chỉ hỗ trợ định dạng nhanh — hãy luôn mở Word "
                "tự kiểm tra lại toàn bộ bài bằng tay trước khi in hoặc nộp!"
            ),
            font=ctk.CTkFont(family=FONT_UI, size=11, weight="bold"),
            text_color=("#92400e", "#fde68a"),
            wraplength=540,
            justify="left",
            anchor="w",
        ).pack(fill="x", padx=10, pady=7)

        # Thanh hành động dưới cùng
        bottom_card = ctk.CTkFrame(page, corner_radius=12)
        bottom_card.grid(row=3, column=0, sticky="ew")
        bottom_card.grid_columnconfigure(0, weight=1)

        self.progress_bar = ctk.CTkProgressBar(bottom_card, height=8)
        self.progress_bar.grid(row=0, column=0, padx=14, pady=(12, 4), sticky="ew")
        self.progress_bar.set(0)

        ctk.CTkLabel(
            bottom_card,
            textvariable=self.status_var,
            font=ctk.CTkFont(family=FONT_UI, size=12),
            text_color=("gray35", "gray75"),
            anchor="w",
        ).grid(row=1, column=0, padx=14, pady=(0, 8), sticky="ew")

        actions = ctk.CTkFrame(bottom_card, fg_color="transparent")
        actions.grid(row=2, column=0, padx=14, pady=(0, 12), sticky="ew")

        self.btn_scan = ctk.CTkButton(
            actions,
            text="1. Quét & Kiểm tra lỗi",
            height=40,
            width=195,
            fg_color=("#d97706", "#b45309"),
            hover_color=("#b45309", "#92400e"),
            font=ctk.CTkFont(family=FONT_UI, size=13, weight="bold"),
            command=self._run_scan_async,
        )
        self.btn_scan.pack(side="left", padx=(0, 10))

        self.btn_format = ctk.CTkButton(
            actions,
            text="2. Định dạng & Xuất file mới",
            height=40,
            width=235,
            fg_color=("#2563eb", "#1d4ed8"),
            hover_color=("#1d4ed8", "#1e40af"),
            font=ctk.CTkFont(family=FONT_UI, size=13, weight="bold"),
            command=self._run_format_async,
        )
        self.btn_format.pack(side="left", padx=(0, 10))

        self.btn_open_output = ctk.CTkButton(
            actions,
            text="Mở file kết quả (Word)",
            height=40,
            width=180,
            state="disabled",
            fg_color=("#16a34a", "#15803d"),
            hover_color=("#15803d", "#166534"),
            font=ctk.CTkFont(family=FONT_UI, size=13, weight="bold"),
            command=self._open_last_output,
        )
        self.btn_open_output.pack(side="right")

        self.btn_open_folder = ctk.CTkButton(
            actions,
            text="Mở thư mục",
            height=40,
            width=115,
            state="disabled",
            fg_color=("gray80", "gray30"),
            text_color=("gray10", "gray95"),
            hover_color=("gray72", "gray38"),
            font=ctk.CTkFont(family=FONT_UI, size=12, weight="bold"),
            command=self._open_output_folder,
        )
        self.btn_open_folder.pack(side="right", padx=(0, 8))

        return page

    # =========================================================================
    # TRANG 2: TẠO TRANG BÌA IUH (19 KHOA/VIỆN + LOGO MỚI + NHẬP NHÓM THEO LỚP)
    # =========================================================================
    def _build_cover_page(self, parent) -> ctk.CTkFrame:
        page = ctk.CTkFrame(parent, fg_color="transparent")
        page.grid_columnconfigure(0, weight=1)
        page.grid_rowconfigure(1, weight=1)

        # Header trang
        hdr = ctk.CTkFrame(page, fg_color="transparent")
        hdr.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        ctk.CTkLabel(
            hdr,
            text="Tạo Trang Bìa chuẩn IUH (Logo mới HD • Đủ 19 Khoa/Viện)",
            font=ctk.CTkFont(family=FONT_UI, size=22, weight="bold"),
            anchor="w",
        ).pack(fill="x")
        ctk.CTkLabel(
            hdr,
            text="Chọn Khoa/Viện, nhập tên GVHD và danh sách sinh viên gom theo lớp — xuất file bìa riêng hoặc gắn thẳng vào bài thuyết minh!",
            font=ctk.CTkFont(family=FONT_UI, size=12),
            text_color=("gray40", "gray70"),
            anchor="w",
        ).pack(fill="x", pady=(2, 0))

        # Split 2 cột: Trái (Thông tin Khoa, Đề tài, GVHD, Logo) | Phải (Nhập SV gom theo lớp + Live Preview)
        split = ctk.CTkFrame(page, fg_color="transparent")
        split.grid(row=1, column=0, sticky="nsew", pady=(0, 10))
        split.grid_columnconfigure(0, weight=5)
        split.grid_columnconfigure(1, weight=5)
        split.grid_rowconfigure(0, weight=1)

        # --- CỘT TRÁI: THÔNG TIN BÌA ---
        left_scroll = ctk.CTkScrollableFrame(split, corner_radius=12)
        left_scroll.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        left_scroll.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            left_scroll,
            text="1. Thông tin Khoa, Đề tài & Giảng viên",
            font=ctk.CTkFont(family=FONT_UI, size=14, weight="bold"),
            text_color=("#1d4ed8", "#60a5fa"),
            anchor="w",
        ).grid(row=0, column=0, columnspan=2, padx=10, pady=(8, 8), sticky="ew")

        def add_row(r_idx: int, label: str, widget) -> None:
            ctk.CTkLabel(
                left_scroll, text=label, font=ctk.CTkFont(family=FONT_UI, size=12, weight="bold")
            ).grid(row=r_idx, column=0, padx=(10, 8), pady=5, sticky="w")
            widget.grid(row=r_idx, column=1, padx=(0, 10), pady=5, sticky="ew")

        add_row(
            1,
            "Khoa / Viện (19 đơn vị):",
            ctk.CTkComboBox(
                left_scroll,
                variable=self.cov_faculty,
                values=IUH_FACULTIES,
                font=ctk.CTkFont(family=FONT_UI, size=12),
            ),
        )
        add_row(
            2,
            "Loại đồ án / báo cáo:",
            ctk.CTkComboBox(
                left_scroll,
                variable=self.cov_report_type,
                values=IUH_REPORT_TYPES,
                font=ctk.CTkFont(family=FONT_UI, size=12),
            ),
        )
        add_row(
            3,
            "Tên đề tài:",
            ctk.CTkEntry(
                left_scroll,
                textvariable=self.cov_topic,
                font=ctk.CTkFont(family=FONT_UI, size=12),
            ),
        )
        advisor_entry = ctk.CTkEntry(
            left_scroll,
            textvariable=self.cov_advisor,
            placeholder_text="VD: TS. Nguyễn Văn A",
            font=ctk.CTkFont(family=FONT_UI, size=12),
        )
        advisor_entry.bind("<KeyRelease>", lambda _e: self._update_sidebar_summary())
        add_row(4, "Giảng viên hướng dẫn:", advisor_entry)

        ctk.CTkCheckBox(
            left_scroll,
            text="Đồng bộ tên GVHD & Loại đồ án lên Header của bài thuyết minh",
            variable=self.cov_sync_header,
            font=ctk.CTkFont(family=FONT_UI, size=12),
        ).grid(row=5, column=0, columnspan=2, padx=10, pady=(2, 8), sticky="w")

        add_row(
            6,
            "Nhóm / Ca (tùy chọn):",
            ctk.CTkEntry(
                left_scroll,
                textvariable=self.cov_group_label,
                placeholder_text="VD: Nhóm 3 – Ca 3 (để trống nếu làm cá nhân)",
                font=ctk.CTkFont(family=FONT_UI, size=12),
            ),
        )
        add_row(
            7,
            "Ngày / Tháng / Năm:",
            ctk.CTkEntry(
                left_scroll,
                textvariable=self.cov_date,
                font=ctk.CTkFont(family=FONT_UI, size=12),
            ),
        )
        add_row(
            8,
            "Cơ quan chủ quản:",
            ctk.CTkEntry(
                left_scroll,
                textvariable=self.cov_ministry,
                placeholder_text="BỘ CÔNG THƯƠNG (xóa trống nếu Khoa không yêu cầu)",
                font=ctk.CTkFont(family=FONT_UI, size=12),
            ),
        )

        # Nhóm 2: Khung viền, Bố cục & Logo
        ctk.CTkLabel(
            left_scroll,
            text="2. Khung viền, Bố cục & Logo trường/khoa",
            font=ctk.CTkFont(family=FONT_UI, size=14, weight="bold"),
            text_color=("#1d4ed8", "#60a5fa"),
            anchor="w",
        ).grid(row=9, column=0, columnspan=2, padx=10, pady=(12, 6), sticky="ew")

        add_row(
            10,
            "Khung viền trang bìa:",
            ctk.CTkOptionMenu(
                left_scroll,
                variable=self.cov_border_label,
                values=list(BORDER_STYLE_OPTIONS.values()),
                font=ctk.CTkFont(family=FONT_UI, size=12),
            ),
        )
        add_row(
            11,
            "Kiểu hiển thị SV:",
            ctk.CTkOptionMenu(
                left_scroll,
                variable=self.cov_layout_label,
                values=[
                    "Bảng nhóm (4 cột + Ký tên)",
                    "Bảng nhóm (3 cột, không cột Ký tên)",
                    "Cá nhân (1 sinh viên)",
                ],
                font=ctk.CTkFont(family=FONT_UI, size=12),
            ),
        )

        ctk.CTkCheckBox(
            left_scroll,
            text="Tự động viết IN HOA Họ và tên sinh viên (chuẩn mẫu FME)",
            variable=self.cov_uppercase_names,
            command=self._refresh_student_preview,
            font=ctk.CTkFont(family=FONT_UI, size=12),
        ).grid(row=12, column=0, columnspan=2, padx=10, pady=4, sticky="w")

        ctk.CTkCheckBox(
            left_scroll,
            text="Xuất kèm trang Bìa lót (tạo 2 trang bìa)",
            variable=self.cov_inner_cover,
            font=ctk.CTkFont(family=FONT_UI, size=12),
        ).grid(row=13, column=0, columnspan=2, padx=10, pady=4, sticky="w")

        # Khung Logo preview + đổi logo
        logo_card = ctk.CTkFrame(left_scroll, corner_radius=10)
        logo_card.grid(row=14, column=0, columnspan=2, padx=10, pady=(8, 10), sticky="ew")
        logo_card.grid_columnconfigure(1, weight=1)

        self.logo_thumb_lbl = ctk.CTkLabel(
            logo_card, text="Logo IUH", width=155, height=58, fg_color="white", corner_radius=6
        )
        self.logo_thumb_lbl.grid(row=0, column=0, rowspan=2, padx=10, pady=8)

        ctk.CTkLabel(
            logo_card,
            text="Logo mới IUH (bản vector HD chính thức)",
            font=ctk.CTkFont(family=FONT_UI, size=12, weight="bold"),
            anchor="w",
        ).grid(row=0, column=1, padx=(4, 10), pady=(10, 2), sticky="ew")

        logo_btns = ctk.CTkFrame(logo_card, fg_color="transparent")
        logo_btns.grid(row=1, column=1, padx=(4, 10), pady=(0, 8), sticky="w")

        ctk.CTkButton(
            logo_btns,
            text="Đổi logo Khoa riêng...",
            width=140,
            height=28,
            fg_color=("gray82", "gray28"),
            text_color=("gray10", "gray95"),
            hover_color=("gray75", "gray35"),
            font=ctk.CTkFont(family=FONT_UI, size=11, weight="bold"),
            command=self._choose_custom_logo,
        ).pack(side="left", padx=(0, 6))

        ctk.CTkButton(
            logo_btns,
            text="Dùng Logo IUH mới",
            width=125,
            height=28,
            fg_color=("gray82", "gray28"),
            text_color=("gray10", "gray95"),
            hover_color=("gray75", "gray35"),
            font=ctk.CTkFont(family=FONT_UI, size=11, weight="bold"),
            command=self._reset_default_logo,
        ).pack(side="left")

        # --- CỘT PHẢI: NHẬP NHANH SINH VIÊN GOM THEO LỚP + LIVE PREVIEW ---
        right_card = ctk.CTkFrame(split, corner_radius=12)
        right_card.grid(row=0, column=1, sticky="nsew")
        right_card.grid_columnconfigure(0, weight=1)
        right_card.grid_rowconfigure(4, weight=1)

        ctk.CTkLabel(
            right_card,
            text="3. Nhập nhanh Sinh viên gom theo Lớp (không cần gõ lặp lớp!)",
            font=ctk.CTkFont(family=FONT_UI, size=14, weight="bold"),
            text_color=("#1d4ed8", "#60a5fa"),
            anchor="w",
        ).grid(row=0, column=0, padx=14, pady=(12, 4), sticky="ew")

        tip_box = ctk.CTkFrame(right_card, corner_radius=8, fg_color=("#eff6ff", "#172554"))
        tip_box.grid(row=1, column=0, padx=14, pady=(0, 8), sticky="ew")
        ctk.CTkLabel(
            tip_box,
            text=(
                "Cú pháp siêu nhanh (hỗ trợ cả 3 kiểu):\n"
                "  • Gom trong ngoặc:  DHCK19A (Nguyễn Văn A - 23000001, Trần Thị B - 23000002)\n"
                "  • Không cần MSSV:   DHCK19A (Nguyễn Văn A, Trần Thị B, Lê Văn C)\n"
                "  • Tiêu đề theo khối: gõ dòng 'DHCK19A:' rồi xuống dòng nhập từng bạn."
            ),
            font=ctk.CTkFont(family=FONT_UI, size=11),
            text_color=("#1e3a8a", "#dbeafe"),
            justify="left",
            anchor="w",
        ).pack(fill="x", padx=10, pady=8)

        self.students_input = ctk.CTkTextbox(
            right_card,
            height=145,
            font=ctk.CTkFont(family="Consolas", size=12),
            wrap="word",
            corner_radius=8,
        )
        self.students_input.grid(row=2, column=0, padx=14, pady=(0, 8), sticky="ew")
        self.students_input.insert(
            "1.0",
            "DHCK19A (Nguyễn Văn A - 23000001, Trần Thị B - 23000002, Lê Văn C - 23000003)\n"
            "DHCK19B (Phạm Thị D - 23000004)",
        )
        self.students_input.bind("<KeyRelease>", lambda _e: self._refresh_student_preview())

        preview_hdr = ctk.CTkFrame(right_card, fg_color="transparent")
        preview_hdr.grid(row=3, column=0, padx=14, pady=(2, 4), sticky="ew")
        ctk.CTkLabel(
            preview_hdr,
            text="Xem trước bảng sinh viên tự động tách:",
            font=ctk.CTkFont(family=FONT_UI, size=13, weight="bold"),
        ).pack(side="left")

        self.student_count_lbl = ctk.CTkLabel(
            preview_hdr,
            text="",
            font=ctk.CTkFont(family=FONT_UI, size=12, weight="bold"),
            text_color=("#15803d", "#4ade80"),
        )
        self.student_count_lbl.pack(side="right")

        self.student_preview_box = ctk.CTkTextbox(
            right_card,
            font=ctk.CTkFont(family="Consolas", size=12),
            wrap="none",
            corner_radius=8,
        )
        self.student_preview_box.grid(row=4, column=0, padx=14, pady=(0, 14), sticky="nsew")

        # Thanh nút hành động cuối Trang bìa
        cover_bar = ctk.CTkFrame(page, corner_radius=12)
        cover_bar.grid(row=2, column=0, sticky="ew")

        bar_inner = ctk.CTkFrame(cover_bar, fg_color="transparent")
        bar_inner.pack(fill="x", padx=14, pady=12)

        ctk.CTkButton(
            bar_inner,
            text="Xuất file Trang bìa riêng (.docx)",
            height=40,
            width=240,
            fg_color=("#2563eb", "#1d4ed8"),
            hover_color=("#1d4ed8", "#1e40af"),
            font=ctk.CTkFont(family=FONT_UI, size=13, weight="bold"),
            command=self._export_standalone_cover,
        ).pack(side="left", padx=(0, 10))

        ctk.CTkButton(
            bar_inner,
            text="Áp dụng bìa này vào bài thuyết minh →",
            height=40,
            width=285,
            fg_color=("#0f766e", "#115e59"),
            hover_color=("#0d9488", "#0f766e"),
            font=ctk.CTkFont(family=FONT_UI, size=13, weight="bold"),
            command=self._apply_cover_and_go_format,
        ).pack(side="left", padx=(0, 10))

        self.btn_open_cover = ctk.CTkButton(
            bar_inner,
            text="Mở Trang bìa vừa xuất",
            height=40,
            width=180,
            state="disabled",
            fg_color=("#16a34a", "#15803d"),
            hover_color=("#15803d", "#166534"),
            font=ctk.CTkFont(family=FONT_UI, size=13, weight="bold"),
            command=self._open_last_cover,
        )
        self.btn_open_cover.pack(side="right")

        return page

    # =========================================================================
    # TRANG 3: QUY CHUẨN KHOA & TỰ HỌC TỪ FILE MẪU (.DOCX)
    # =========================================================================
    def _build_presets_page(self, parent) -> ctk.CTkFrame:
        page = ctk.CTkFrame(parent, fg_color="transparent")
        page.grid_columnconfigure(0, weight=1)
        page.grid_rowconfigure(2, weight=1)

        ctk.CTkLabel(
            page,
            text="Kho Quy chuẩn Khoa & Tự đọc thông số từ file Mẫu (.docx)",
            font=ctk.CTkFont(family=FONT_UI, size=22, weight="bold"),
            anchor="w",
        ).grid(row=0, column=0, sticky="ew", pady=(0, 10))

        import_banner = ctk.CTkFrame(page, corner_radius=12, fg_color=("#eff6ff", "#172554"))
        import_banner.grid(row=1, column=0, sticky="ew", pady=(0, 12))
        import_banner.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            import_banner,
            text="Tính năng thông minh: Tự học chuẩn từ file Mẫu (.docx) chính thức của bất kỳ Khoa nào",
            font=ctk.CTkFont(family=FONT_UI, size=14, weight="bold"),
            text_color=("#1e3a8a", "#bfdbfe"),
            anchor="w",
        ).grid(row=0, column=0, padx=16, pady=(12, 2), sticky="ew")

        ctk.CTkLabel(
            import_banner,
            text=(
                "Thay vì phải tra tay 19 Khoa/Viện IUH, chỉ cần tải file Template .docx của Khoa rồi nạp vào đây — "
                "app tự đo chính xác Lề, Font, Cỡ chữ, Giãn dòng, Tiêu đề, Header/Footer và lưu thành Preset dùng lâu dài."
            ),
            font=ctk.CTkFont(family=FONT_UI, size=12),
            text_color=("#1e40af", "#dbeafe"),
            wraplength=860,
            justify="left",
            anchor="w",
        ).grid(row=1, column=0, padx=16, pady=(0, 10), sticky="ew")

        imp_btns = ctk.CTkFrame(import_banner, fg_color="transparent")
        imp_btns.grid(row=2, column=0, padx=16, pady=(0, 12), sticky="w")

        ctk.CTkButton(
            imp_btns,
            text="Nhập chuẩn từ file Mẫu (.docx)...",
            height=36,
            font=ctk.CTkFont(family=FONT_UI, size=13, weight="bold"),
            command=self._import_from_template_docx,
        ).pack(side="left", padx=(0, 10))

        ctk.CTkButton(
            imp_btns,
            text="Test đọc từ file mẫu FME có sẵn",
            height=36,
            fg_color=("#0f766e", "#115e59"),
            hover_color=("#0d9488", "#0f766e"),
            font=ctk.CTkFont(family=FONT_UI, size=12, weight="bold"),
            command=self._test_extract_from_fme_sample,
        ).pack(side="left")

        form_scroll = ctk.CTkScrollableFrame(page, corner_radius=12)
        form_scroll.grid(row=2, column=0, sticky="nsew", pady=(0, 10))
        form_scroll.grid_columnconfigure((1, 3), weight=1)

        self.ed: dict[str, tk.Variable] = {}

        def add_section_title(row_idx: int, title: str) -> None:
            ctk.CTkLabel(
                form_scroll,
                text=title,
                font=ctk.CTkFont(family=FONT_UI, size=14, weight="bold"),
                text_color=("#1d4ed8", "#60a5fa"),
                anchor="w",
            ).grid(row=row_idx, column=0, columnspan=4, padx=12, pady=(14, 6), sticky="ew")

        def add_entry(row_idx: int, col_pair: int, key: str, label: str) -> None:
            var = tk.StringVar()
            self.ed[key] = var
            c = col_pair * 2
            ctk.CTkLabel(
                form_scroll, text=label, font=ctk.CTkFont(family=FONT_UI, size=12)
            ).grid(row=row_idx, column=c, padx=(12, 8), pady=5, sticky="w")
            ctk.CTkEntry(
                form_scroll, textvariable=var, font=ctk.CTkFont(family=FONT_UI, size=12)
            ).grid(row=row_idx, column=c + 1, padx=(0, 12), pady=5, sticky="ew")

        add_section_title(0, "1. Thông tin bộ Quy chuẩn (Preset)")
        add_entry(1, 0, "name", "Tên hiển thị:")
        add_entry(1, 1, "faculty", "Khoa / Viện:")
        add_entry(2, 0, "doc_type", "Loại tài liệu:")
        add_entry(2, 1, "id", "Mã file Preset (.json):")

        add_section_title(3, "2. Khổ giấy A4 & Căn lề trang (cm)")
        add_entry(4, 0, "margin_left_cm", "Lề trái (cm):")
        add_entry(4, 1, "margin_right_cm", "Lề phải (cm):")
        add_entry(5, 0, "margin_top_cm", "Lề trên (cm):")
        add_entry(5, 1, "margin_bottom_cm", "Lề dưới (cm):")

        add_section_title(6, "3. Phông chữ, Đoạn văn, Tiêu đề & Bảng biểu")
        add_entry(7, 0, "font_name", "Font chữ chuẩn:")
        add_entry(7, 1, "body_font_size_pt", "Cỡ chữ nội dung (pt):")
        add_entry(8, 0, "body_line_spacing", "Giãn dòng (lines):")
        add_entry(8, 1, "body_first_line_indent_cm", "Thụt đầu dòng (cm):")
        add_entry(9, 0, "body_space_after_pt", "Cách đoạn sau - After (pt):")
        add_entry(9, 1, "h1_font_size_pt", "Cỡ chữ Tên Chương H1 (pt):")
        add_entry(10, 0, "h2_font_size_pt", "Cỡ chữ Tiểu mục H2 (pt):")
        add_entry(10, 1, "h3_font_size_pt", "Cỡ chữ Tiểu mục H3 (pt):")
        add_entry(11, 0, "table_font_size_pt", "Cỡ chữ Bảng thường (pt):")
        add_entry(11, 1, "table_dense_font_size_pt", "Cỡ chữ Bảng >= 6 cột (pt):")

        self.ed["h3_italic"] = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            form_scroll,
            text="Tiêu đề cấp 3 (1.1.1.) in đậm + in nghiêng (chuẩn FME)",
            variable=self.ed["h3_italic"],
            font=ctk.CTkFont(family=FONT_UI, size=12),
        ).grid(row=12, column=0, columnspan=2, padx=12, pady=6, sticky="w")

        self.ed["h1_uppercase"] = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            form_scroll,
            text="Tên Chương (Heading 1) viết IN HOA toàn bộ",
            variable=self.ed["h1_uppercase"],
            font=ctk.CTkFont(family=FONT_UI, size=12),
        ).grid(row=12, column=2, columnspan=2, padx=12, pady=6, sticky="w")

        add_section_title(13, "4. Header đầu trang & Đánh số trang")
        self.ed["enable_header"] = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            form_scroll,
            text="Bật Header (có đường kẻ đôi phía dưới kiểu Khoa Cơ khí)",
            variable=self.ed["enable_header"],
            font=ctk.CTkFont(family=FONT_UI, size=12),
        ).grid(row=14, column=0, columnspan=4, padx=12, pady=6, sticky="w")

        add_entry(15, 0, "header_left_text", "Header bên trái:")
        add_entry(15, 1, "header_right_text", "Header bên phải (GVHD):")

        self.ed["front_page_num_format"] = tk.StringVar(value="upperRoman")
        ctk.CTkLabel(
            form_scroll, text="Số trang Mở đầu:", font=ctk.CTkFont(family=FONT_UI, size=12)
        ).grid(row=16, column=0, padx=(12, 8), pady=6, sticky="w")
        ctk.CTkOptionMenu(
            form_scroll,
            variable=self.ed["front_page_num_format"],
            values=["upperRoman", "lowerRoman"],
            font=ctk.CTkFont(family=FONT_UI, size=12),
        ).grid(row=16, column=1, padx=(0, 12), pady=6, sticky="ew")

        self.ed["page_num_align"] = tk.StringVar(value="right")
        ctk.CTkLabel(
            form_scroll, text="Vị trí số trang:", font=ctk.CTkFont(family=FONT_UI, size=12)
        ).grid(row=16, column=2, padx=(12, 8), pady=6, sticky="w")
        ctk.CTkOptionMenu(
            form_scroll,
            variable=self.ed["page_num_align"],
            values=["right", "center"],
            font=ctk.CTkFont(family=FONT_UI, size=12),
        ).grid(row=16, column=3, padx=(0, 12), pady=6, sticky="ew")

        save_bar = ctk.CTkFrame(page, fg_color="transparent")
        save_bar.grid(row=3, column=0, sticky="ew")

        ctk.CTkButton(
            save_bar,
            text="Áp dụng thông số này ngay",
            height=38,
            width=210,
            fg_color=("gray78", "gray30"),
            text_color=("gray10", "gray95"),
            hover_color=("gray70", "gray38"),
            font=ctk.CTkFont(family=FONT_UI, size=13, weight="bold"),
            command=lambda: self._apply_editor_preset(save_to_disk=False),
        ).pack(side="left", padx=(0, 10))

        ctk.CTkButton(
            save_bar,
            text="Lưu thành Preset Khoa (.json)",
            height=38,
            width=230,
            fg_color=("#2563eb", "#1d4ed8"),
            hover_color=("#1d4ed8", "#1e40af"),
            font=ctk.CTkFont(family=FONT_UI, size=13, weight="bold"),
            command=lambda: self._apply_editor_preset(save_to_disk=True),
        ).pack(side="left")

        return page

    # =========================================================================
    # TRANG 4: HƯỚNG DẪN SỬ DỤNG CHUNG CHO CÁC KHOA
    # =========================================================================
    def _build_guide_page(self, parent) -> ctk.CTkFrame:
        page = ctk.CTkFrame(parent, fg_color="transparent")
        page.grid_columnconfigure(0, weight=1)
        page.grid_rowconfigure(1, weight=1)

        ctk.CTkLabel(
            page,
            text="Hướng dẫn sử dụng nhanh",
            font=ctk.CTkFont(family=FONT_UI, size=22, weight="bold"),
            anchor="w",
        ).grid(row=0, column=0, sticky="ew", pady=(0, 10))

        box = ctk.CTkTextbox(
            page,
            font=ctk.CTkFont(family=FONT_UI, size=13),
            wrap="word",
            corner_radius=12,
        )
        box.grid(row=1, column=0, sticky="nsew")
        guide_text = (
            "1. QUY TRÌNH ĐỊNH DẠNG NHANH (3 BƯỚC)\n"
            "• Bước 1 — Chọn Quy chuẩn: Chọn bộ quy chuẩn phù hợp trong danh sách. Nếu Khoa/ngành của bạn có file mẫu riêng, "
            "hãy vào mục 'Quy chuẩn & Học từ Mẫu' để nạp file Mẫu (.docx) cho phần mềm tự đọc thông số.\n"
            "• Bước 2 — Quét kiểm tra lỗi: Mở mục 'Định dạng & Kiểm tra lỗi', chọn file bài thuyết minh (.docx) rồi bấm "
            "'1. Quét & Kiểm tra lỗi' để xem các lỗi định dạng đang có.\n"
            "• Bước 3 — Định dạng & Xuất file mới: Tick chọn các mục muốn tự động sửa rồi bấm '2. Định dạng & Xuất file mới'. "
            "Phần mềm luôn xuất ra file mới (*_DaDinhDang.docx) và giữ nguyên vẹn file gốc.\n\n"
            "2. TẠO TRANG BÌA CHUẨN CHO CÁC KHOA / VIỆN\n"
            "• Vào mục 'Tạo Trang Bìa IUH', chọn Khoa/Viện, loại báo cáo, tên đề tài và tên Giảng viên hướng dẫn (GVHD).\n"
            "• Nhập nhanh danh sách thành viên cùng lớp chỉ với 1 lần ghi tên lớp, ví dụ:\n"
            "    DHCK19A (Nguyễn Văn A - 23000001, Nguyễn Thị B - 23000002)\n"
            "• Bạn có thể xuất riêng file Trang bìa (.docx) hoặc áp dụng trực tiếp lên đầu bài thuyết minh khi định dạng.\n\n"
            "3. KHUYẾN NGHỊ KIỂM TRA LẠI TOÀN BỘ BẰNG TAY TRƯỚC KHI NỘP\n"
            "• Phần mềm chỉ đóng vai trò công cụ hỗ trợ định dạng nhanh các lỗi phổ biến, KHÔNG thể thay thế 100% việc rà soát thủ công "
            "(đặc biệt với công thức toán, hình vẽ phức tạp, bảng ghép ô hoặc quy định riêng của từng Giảng viên).\n"
            "• Sau khi xuất file, vui lòng mở Microsoft Word và tự kiểm tra lại toàn bộ theo danh sách sau:\n"
            "    [ ] Trang bìa: đúng tên Khoa/Viện, tên đề tài, học vị & họ tên GVHD, danh sách SV/MSSV/Lớp và khung viền.\n"
            "    [ ] Mục lục, Danh mục Hình ảnh / Bảng biểu: bấm Ctrl + A → phím F9 nếu cần cập nhật lại số trang.\n"
            "    [ ] Số trang & Header/Footer: Bìa không số → Phần mở đầu (La Mã) → Chương 1 trở đi (Ả Rập từ 1).\n"
            "    [ ] Công thức toán, bảng biểu dài, hình ảnh, chú thích Hình/Bảng và Tài liệu tham khảo.\n"
            "• Công cụ được chia sẻ miễn phí cho sinh viên tham khảo; người dùng cần tự kiểm tra kỹ trước khi in/nộp bài.\n\n"
            "4. THÔNG TIN PHẦN MỀM\n"
            f"• Phần mềm: IUH Word Formatter ({APP_VERSION})\n"
            f"• Tác giả: {APP_AUTHOR} (Trường Đại học Công nghiệp TP.HCM — IUH)\n"
            "• Mục đích: Chia sẻ miễn phí hỗ trợ sinh viên định dạng thuyết minh đồ án, tiểu luận, khóa luận nhanh và chuẩn hơn."
        )
        box.insert("1.0", guide_text)
        box.configure(state="disabled")
        return page

    # =========================================================================
    # XỬ LÝ TRANG BÌA & LIVE PREVIEW SINH VIÊN
    # =========================================================================
    def _refresh_logo_thumbnail(self) -> None:
        logo_p = Path(self.cov_logo_path.get()) if self.cov_logo_path.get() else DEFAULT_IUH_LOGO
        if logo_p.exists():
            try:
                im = Image.open(logo_p).convert("RGBA")
                ratio = min(145 / im.width, 50 / im.height)
                w, h = max(1, int(im.width * ratio)), max(1, int(im.height * ratio))
                self._logo_preview_ctk = ctk.CTkImage(light_image=im, dark_image=im, size=(w, h))
                self.logo_thumb_lbl.configure(image=self._logo_preview_ctk, text="")
                return
            except Exception:
                pass
        self.logo_thumb_lbl.configure(image=None, text="Không có logo")

    def _choose_custom_logo(self) -> None:
        path_str = filedialog.askopenfilename(
            title="Chọn ảnh Logo (PNG/JPG)",
            filetypes=[("Image files", "*.png;*.jpg;*.jpeg")],
        )
        if not path_str:
            return
        self.cov_logo_path.set(path_str)
        self._refresh_logo_thumbnail()

    def _reset_default_logo(self) -> None:
        self.cov_logo_path.set(str(DEFAULT_IUH_LOGO) if DEFAULT_IUH_LOGO.exists() else "")
        self._refresh_logo_thumbnail()

    def _collect_cover_config(self) -> CoverConfig:
        # Map nhãn khung viền -> key
        border_key = "double_navy"
        chosen_b = self.cov_border_label.get()
        for k, label in BORDER_STYLE_OPTIONS.items():
            if label == chosen_b:
                border_key = k
                break

        layout_txt = self.cov_layout_label.get()
        if "Cá nhân" in layout_txt:
            layout_mode, show_sig = "individual", False
        elif "3 cột" in layout_txt:
            layout_mode, show_sig = "table", False
        else:
            layout_mode, show_sig = "table", True

        raw_students = self.students_input.get("1.0", "end").strip()
        return CoverConfig(
            ministry=self.cov_ministry.get().strip(),
            university=self.cov_university.get().strip(),
            faculty=self.cov_faculty.get().strip(),
            report_type=self.cov_report_type.get().strip(),
            topic_title=self.cov_topic.get().strip(),
            advisor=self.cov_advisor.get().strip(),
            group_label=self.cov_group_label.get().strip(),
            students_raw=raw_students,
            uppercase_student_names=self.cov_uppercase_names.get(),
            layout_mode=layout_mode,
            show_signature_col=show_sig,
            include_inner_cover=self.cov_inner_cover.get(),
            location_date=self.cov_date.get().strip(),
            border_style=border_key,
            logo_path=self.cov_logo_path.get().strip(),
            sync_header_with_cover=self.cov_sync_header.get(),
        )

    def _refresh_student_preview(self) -> None:
        raw = self.students_input.get("1.0", "end").strip()
        students = parse_grouped_students(raw, uppercase_names=self.cov_uppercase_names.get())
        classes = list(dict.fromkeys(s.class_name for s in students if s.class_name))

        cls_summary = f" • {len(classes)} lớp ({', '.join(classes)})" if classes else ""
        self.student_count_lbl.configure(text=f"Nhận diện: {len(students)} SV{cls_summary}")

        lines = [
            f"{'STT':<4} | {'Họ và tên':<26} | {'MSSV':<11} | {'Lớp':<10}",
            "-" * 61,
        ]
        if not students:
            lines.append("  (Chưa có sinh viên nào — hãy nhập ở ô phía trên)")
        else:
            for idx, st in enumerate(students, start=1):
                lines.append(
                    f"{idx:<4} | {st.full_name[:26]:<26} | {st.student_id[:11]:<11} | {st.class_name[:10]:<10}"
                )

        self.student_preview_box.configure(state="normal")
        self.student_preview_box.delete("1.0", "end")
        self.student_preview_box.insert("1.0", "\n".join(lines))
        self.student_preview_box.configure(state="disabled")

    def _export_standalone_cover(self) -> None:
        cfg = self._collect_cover_config()
        default_name = f"TrangBia_{cfg.faculty.replace(' ', '_')[:28]}.docx"
        out_str = filedialog.asksaveasfilename(
            title="Lưu file Trang bìa chuẩn IUH (.docx)",
            initialdir=str(SAMPLES_DIR),
            initialfile=default_name,
            defaultextension=".docx",
            filetypes=[("Word Document", "*.docx")],
        )
        if not out_str:
            return
        try:
            out_path = build_cover_docx(cfg, self.current_preset, Path(out_str))
        except Exception as exc:
            messagebox.showerror("Lỗi xuất Trang bìa", str(exc))
            return
        self.last_cover_file = out_path
        self.btn_open_cover.configure(state="normal")
        self._update_sidebar_summary()
        messagebox.showinfo(
            "Đã tạo Trang bìa thành công!",
            f"Trang bìa chuẩn IUH đã được xuất tại:\n{out_path}\n\n"
            "LƯU Ý: Vui lòng mở Word kiểm tra kỹ lại tên Khoa, tên đề tài, tên GVHD, "
            "họ tên/MSSV và khung bìa bằng tay trước khi in hoặc nộp bài nhé!",
        )

    def _apply_cover_and_go_format(self) -> None:
        self.opt_apply_cover.set(True)
        self._update_sidebar_summary()
        self._show_page("format")
        self.status_var.set(
            "Đã bật tự động gắn Trang bìa chuẩn IUH + đồng bộ tên GVHD! Bấm '2. Định dạng & Xuất file mới' để chạy."
        )

    def _open_last_cover(self) -> None:
        if self.last_cover_file and self.last_cover_file.exists():
            os.startfile(str(self.last_cover_file))

    # =========================================================================
    # HÀM XỬ LÝ SỰ KIỆN ĐỊNH DẠNG & PRESET
    # =========================================================================
    def _set_report_text(self, text: str) -> None:
        self.report_box.configure(state="normal")
        self.report_box.delete("1.0", "end")
        self.report_box.insert("1.0", text)
        self.report_box.configure(state="disabled")

    def _refresh_preset_dropdown(self, select_name: str | None = None) -> None:
        self.presets = self.preset_manager.list_presets()
        names = [p.name for p in self.presets]
        self.preset_dropdown.configure(values=names)
        if select_name and select_name in names:
            self.preset_choice_var.set(select_name)
        elif names:
            self.preset_choice_var.set(names[0])

    def _on_preset_selected(self, chosen_name: str) -> None:
        for p in self.presets:
            if p.name == chosen_name:
                self.current_preset = p
                self._load_preset_into_editor(p)
                self._update_sidebar_summary()
                self.status_var.set(f"Đã chuyển sang quy chuẩn: {p.name}")
                break

    def _load_preset_into_editor(self, p: FormattingPreset) -> None:
        mapping = {
            "id": p.id,
            "name": p.name,
            "faculty": p.faculty,
            "doc_type": p.doc_type,
            "margin_left_cm": f"{p.margin_left_cm:g}",
            "margin_right_cm": f"{p.margin_right_cm:g}",
            "margin_top_cm": f"{p.margin_top_cm:g}",
            "margin_bottom_cm": f"{p.margin_bottom_cm:g}",
            "font_name": p.font_name,
            "body_font_size_pt": f"{p.body_font_size_pt:g}",
            "body_line_spacing": f"{p.body_line_spacing:g}",
            "body_first_line_indent_cm": f"{p.body_first_line_indent_cm:g}",
            "body_space_after_pt": f"{p.body_space_after_pt:g}",
            "h1_font_size_pt": f"{p.h1_font_size_pt:g}",
            "h2_font_size_pt": f"{p.h2_font_size_pt:g}",
            "h3_font_size_pt": f"{p.h3_font_size_pt:g}",
            "table_font_size_pt": f"{p.table_font_size_pt:g}",
            "table_dense_font_size_pt": f"{p.table_dense_font_size_pt:g}",
            "header_left_text": p.header_left_text,
            "header_right_text": p.header_right_text,
            "front_page_num_format": p.front_page_num_format,
            "page_num_align": p.page_num_align,
            "h3_italic": p.h3_italic,
            "h1_uppercase": p.h1_uppercase,
            "enable_header": p.enable_header,
        }
        for k, v in mapping.items():
            if k in self.ed:
                self.ed[k].set(v)

    def _read_preset_from_editor(self) -> FormattingPreset:
        def fval(key: str, default: float) -> float:
            raw = str(self.ed[key].get()).strip().replace(",", ".")
            try:
                return float(raw)
            except ValueError:
                return default

        base = self.current_preset
        new_id = str(self.ed["id"].get()).strip() or base.id
        new_name = str(self.ed["name"].get()).strip() or base.name
        return FormattingPreset(
            id=new_id,
            name=new_name,
            faculty=str(self.ed["faculty"].get()).strip() or base.faculty,
            doc_type=str(self.ed["doc_type"].get()).strip() or base.doc_type,
            source_note=base.source_note,
            verified=True,
            page_width_cm=base.page_width_cm,
            page_height_cm=base.page_height_cm,
            margin_left_cm=fval("margin_left_cm", base.margin_left_cm),
            margin_right_cm=fval("margin_right_cm", base.margin_right_cm),
            margin_top_cm=fval("margin_top_cm", base.margin_top_cm),
            margin_bottom_cm=fval("margin_bottom_cm", base.margin_bottom_cm),
            font_name=str(self.ed["font_name"].get()).strip() or "Times New Roman",
            body_font_size_pt=fval("body_font_size_pt", base.body_font_size_pt),
            body_line_spacing=fval("body_line_spacing", base.body_line_spacing),
            body_first_line_indent_cm=fval(
                "body_first_line_indent_cm", base.body_first_line_indent_cm
            ),
            body_space_before_pt=base.body_space_before_pt,
            body_space_after_pt=fval("body_space_after_pt", base.body_space_after_pt),
            body_justify=base.body_justify,
            h1_font_size_pt=fval("h1_font_size_pt", base.h1_font_size_pt),
            h1_bold=base.h1_bold,
            h1_uppercase=bool(self.ed["h1_uppercase"].get()),
            h1_align=base.h1_align,
            h1_page_break_before=base.h1_page_break_before,
            h1_space_before_pt=base.h1_space_before_pt,
            h1_space_after_pt=base.h1_space_after_pt,
            h2_font_size_pt=fval("h2_font_size_pt", base.h2_font_size_pt),
            h2_bold=base.h2_bold,
            h2_italic=base.h2_italic,
            h2_space_before_pt=base.h2_space_before_pt,
            h2_space_after_pt=base.h2_space_after_pt,
            h3_font_size_pt=fval("h3_font_size_pt", base.h3_font_size_pt),
            h3_bold=base.h3_bold,
            h3_italic=bool(self.ed["h3_italic"].get()),
            h3_space_before_pt=base.h3_space_before_pt,
            h3_space_after_pt=base.h3_space_after_pt,
            figure_caption_size_pt=base.figure_caption_size_pt,
            figure_caption_align=base.figure_caption_align,
            figure_caption_italic=base.figure_caption_italic,
            figure_caption_bold=base.figure_caption_bold,
            table_caption_size_pt=base.table_caption_size_pt,
            table_caption_align=base.table_caption_align,
            table_caption_italic=base.table_caption_italic,
            table_caption_bold=base.table_caption_bold,
            table_font_size_pt=fval("table_font_size_pt", base.table_font_size_pt),
            table_dense_cols_threshold=base.table_dense_cols_threshold,
            table_dense_font_size_pt=fval(
                "table_dense_font_size_pt", base.table_dense_font_size_pt
            ),
            table_repeat_header=base.table_repeat_header,
            table_prevent_row_split=base.table_prevent_row_split,
            enable_header=bool(self.ed["enable_header"].get()),
            header_left_text=str(self.ed["header_left_text"].get()).strip(),
            header_right_text=str(self.ed["header_right_text"].get()).strip(),
            header_font_size_pt=base.header_font_size_pt,
            header_double_border=base.header_double_border,
            front_page_num_format=str(self.ed["front_page_num_format"].get()),
            main_page_num_format=base.main_page_num_format,
            page_num_align=str(self.ed["page_num_align"].get()),
            page_num_font_size_pt=base.page_num_font_size_pt,
            ref_hanging_indent_cm=base.ref_hanging_indent_cm,
        )

    def _apply_editor_preset(self, save_to_disk: bool) -> None:
        updated = self._read_preset_from_editor()
        self.current_preset = updated
        if save_to_disk:
            saved_path = self.preset_manager.save_preset(updated)
            self._refresh_preset_dropdown(select_name=updated.name)
            messagebox.showinfo(
                "Đã lưu Preset",
                f"Đã lưu bộ quy chuẩn '{updated.name}' tại:\n{saved_path}",
            )
        else:
            self._sync_active_preset_to_dropdown()
        self._auto_sync_cover_faculty(updated.faculty)
        self._update_sidebar_summary()
        self.status_var.set(f"Đang áp dụng quy chuẩn: {updated.name} ({updated.faculty})")

    def _import_from_template_docx(self) -> None:
        file_str = filedialog.askopenfilename(
            title="Chọn file Word Mẫu (.docx) chính thức của Khoa",
            filetypes=[("Word Document", "*.docx")],
        )
        if not file_str:
            return
        self._extract_and_fill_from_path(Path(file_str))

    def _test_extract_from_fme_sample(self) -> None:
        sample_tpl = SAMPLES_DIR / "Mau_Chuan_FME_IUH.docx"
        if not sample_tpl.exists():
            generate_clean_fme_template(sample_tpl, self.presets[0])
        self._extract_and_fill_from_path(sample_tpl)

    def _extract_and_fill_from_path(self, path: Path) -> None:
        try:
            extracted, notes = extract_preset_from_docx(path)
        except Exception as exc:
            messagebox.showerror("Không đọc được file mẫu", f"Lỗi: {exc}")
            return
        self.current_preset = extracted
        self._load_preset_into_editor(extracted)
        self._sync_active_preset_to_dropdown()
        self._auto_sync_cover_faculty(extracted.faculty)
        self._update_sidebar_summary()
        self.status_var.set(f"Đã học quy chuẩn từ mẫu: {extracted.faculty} ({path.name})")
        summary_msg = "\n".join(f"• {n}" for n in notes)
        messagebox.showinfo(
            "Đã đọc xong thông số từ file Mẫu!",
            f"Nguồn: {path.name}\n"
            f"Khoa/Viện nhận diện: {extracted.faculty}\n\n"
            f"Các thông số tự động trích xuất được:\n{summary_msg}\n\n"
            "Quy chuẩn này đã được kích hoạt ngay (xem ở góc dưới bên trái). "
            "Bấm 'Lưu thành Preset Khoa (.json)' nếu muốn dùng cho các lần sau!",
        )

    def _browse_input_file(self) -> None:
        file_str = filedialog.askopenfilename(
            title="Chọn file bài thuyết minh Word (.docx)",
            filetypes=[("Word Document", "*.docx")],
        )
        if not file_str:
            return
        self.selected_file = Path(file_str)
        self.file_path_var.set(str(self.selected_file))
        self.status_var.set(f"Đã chọn: {self.selected_file.name} — Bấm '1. Quét & Kiểm tra lỗi' để phân tích.")

    def _create_and_load_messy_sample(self) -> None:
        # Ưu tiên nạp file Máy bắn cầu lông bị lỗi nếu đã tạo sẵn, ngược lại tự sinh file test
        chaos_path = SAMPLES_DIR / "MayBanCauLong_BiLoi_TumLum.docx"
        if chaos_path.exists():
            sample_path = chaos_path
        else:
            sample_path = SAMPLES_DIR / "Mau_ChuaDinhDang_CoLoi.docx"
            try:
                generate_messy_sample_docx(sample_path)
            except Exception as exc:
                messagebox.showerror("Lỗi tạo file test", str(exc))
                return
        self.selected_file = sample_path
        self.file_path_var.set(str(sample_path))
        self.status_var.set(f"Đã nạp file test: {sample_path.name}! Đang tự động quét lỗi...")
        self._run_scan_async()

    def _set_busy(self, busy: bool) -> None:
        self.is_busy = busy
        state = "disabled" if busy else "normal"
        self.btn_scan.configure(state=state)
        self.btn_format.configure(state=state)

    def _collect_options(self) -> FormatOptions:
        return FormatOptions(
            fix_page_setup=self.opt_page_setup.get(),
            fix_body_text=self.opt_body_text.get(),
            fix_headings=self.opt_headings.get(),
            remove_empty_paragraphs=self.opt_empty_paras.get(),
            fix_figures_and_captions=self.opt_figures.get(),
            fix_tables=self.opt_tables.get(),
            fix_references=self.opt_refs.get(),
            fix_headers_and_page_numbers=self.opt_headers_pages.get(),
            apply_custom_cover=self.opt_apply_cover.get(),
            update_fields_with_word=self.opt_word_update.get(),
        )

    def _run_scan_async(self) -> None:
        if self.is_busy:
            return
        if not self.selected_file or not self.selected_file.exists():
            messagebox.showwarning(
                "Chưa chọn file",
                "Vui lòng chọn file Word (.docx) hoặc bấm 'Tạo file lỗi mẫu để test'.",
            )
            return

        self._set_busy(True)
        self.progress_bar.set(0.25)
        self.status_var.set("Đang quét cấu trúc và kiểm tra lỗi định dạng...")

        target = self.selected_file
        preset = self.current_preset

        def worker() -> None:
            try:
                report = analyze_document(target, preset)
                self.after(0, lambda: self._on_scan_complete(report))
            except Exception as exc:
                self.after(0, lambda e=exc: self._on_worker_error("Lỗi khi quét file", e))

        threading.Thread(target=worker, daemon=True).start()

    def _on_scan_complete(self, report: DocumentReport) -> None:
        self._set_busy(False)
        self.progress_bar.set(1.0)

        self.stat_labels["chapters"].configure(text=str(len(report.detected_chapters)))
        self.stat_labels["images"].configure(text=str(report.image_count))
        self.stat_labels["tables"].configure(text=str(report.table_count))
        total_problems = report.error_count + report.warning_count
        self.stat_labels["issues"].configure(
            text=str(total_problems),
            text_color=("#dc2626", "#f87171") if total_problems > 0 else ("#16a34a", "#4ade80"),
        )

        lines = [
            f"FILE: {Path(report.file_path).name}",
            f"ĐỐI CHIẾU CHUẨN: {self.current_preset.name}",
            f"CẤU TRÚC NHẬN DIỆN: {len(report.detected_chapters)} Chương | "
            f"{report.detected_h2_count} mục cấp 2 | {report.detected_h3_count} mục cấp 3 | "
            f"{report.image_count} hình | {report.table_count} bảng | {report.section_count} Section",
            "-" * 72,
            f"KẾT QUẢ KIỂM TRA ({report.error_count} lỗi nghiêm trọng, {report.warning_count} cảnh báo):",
            "",
        ]
        icons = {"error": "[LỖI]     ", "warning": "[CẢNH BÁO]", "info": "[OK]      "}
        for issue in report.issues:
            lines.append(f"{icons.get(issue.severity, '•')} {issue.category}: {issue.message}")

        if report.detected_chapters:
            lines.append("")
            lines.append("CÁC CHƯƠNG NHẬN DIỆN ĐƯỢC:")
            for ch in report.detected_chapters:
                lines.append(f"  • {ch}")

        self._set_report_text("\n".join(lines))
        self.status_var.set(
            f"Quét xong! Phát hiện {total_problems} lỗi/cảnh báo — Bấm '2. Định dạng & Xuất file mới' để tự sửa."
        )

    def _run_format_async(self) -> None:
        if self.is_busy:
            return
        if not self.selected_file or not self.selected_file.exists():
            messagebox.showwarning(
                "Chưa chọn file",
                "Vui lòng chọn file Word (.docx) hoặc bấm 'Tạo file lỗi mẫu để test'.",
            )
            return

        # Kiểm tra xem Khoa trên Trang bìa có bị lệch với Khoa của Quy chuẩn định dạng không
        if self.opt_apply_cover.get():
            cov_fac = self.cov_faculty.get().strip().lower()
            pre_fac = self.current_preset.faculty.strip().lower()
            is_generic_preset = "chuẩn chung" in pre_fac
            if (
                not is_generic_preset
                and cov_fac
                and pre_fac
                and (cov_fac not in pre_fac)
                and (pre_fac.split("(")[0].strip() not in cov_fac)
            ):
                proceed = messagebox.askyesno(
                    "Cảnh báo lệch Khoa giữa Trang bìa & Quy chuẩn!",
                    f"• Quy chuẩn định dạng đang chọn: {self.current_preset.faculty}\n"
                    f"• Trang bìa đang ghi: {self.cov_faculty.get()}\n\n"
                    "Hai mục đang khác Khoa nhau! Bạn có chắc chắn muốn tiếp tục định dạng không?",
                )
                if not proceed:
                    return

        default_out = self.selected_file.with_name(
            f"{self.selected_file.stem}_DaDinhDang{self.selected_file.suffix}"
        )
        out_str = filedialog.asksaveasfilename(
            title=f"Định dạng theo chuẩn [{self.current_preset.faculty}] — Chọn nơi lưu file mới",
            initialdir=str(default_out.parent),
            initialfile=default_out.name,
            defaultextension=".docx",
            filetypes=[("Word Document", "*.docx")],
        )
        if not out_str:
            return

        out_path = Path(out_str)
        if out_path.resolve() == self.selected_file.resolve():
            messagebox.showwarning(
                "Bảo vệ file gốc",
                "Để an toàn, phần mềm không ghi đè file gốc. Tên file xuất sẽ tự thêm đuôi '_DaDinhDang'.",
            )
            out_path = default_out

        self._set_busy(True)
        self.progress_bar.set(0.05)
        self.status_var.set("Đang bắt đầu định dạng...")

        target = self.selected_file
        preset = self.current_preset
        options = self._collect_options()
        cover_cfg = self._collect_cover_config()

        def on_progress(pct: float, msg: str) -> None:
            self.after(0, lambda p=pct, m=msg: self._update_progress(p, m))

        def worker() -> None:
            try:
                summary = format_document(
                    target,
                    out_path,
                    preset,
                    options,
                    on_progress=on_progress,
                    cover_config=cover_cfg,
                )
                post_report = analyze_document(summary.output_path, preset)
                self.after(0, lambda: self._on_format_complete(summary, post_report))
            except Exception as exc:
                self.after(0, lambda e=exc: self._on_worker_error("Lỗi khi định dạng file", e))

        threading.Thread(target=worker, daemon=True).start()

    def _update_progress(self, pct: float, msg: str) -> None:
        self.progress_bar.set(pct)
        self.status_var.set(msg)

    def _on_format_complete(self, summary: FormatSummary, post_report: DocumentReport) -> None:
        self._set_busy(False)
        self.progress_bar.set(1.0)
        self.last_output_file = Path(summary.output_path)
        self.btn_open_output.configure(state="normal")
        self.btn_open_folder.configure(state="normal")

        remaining = post_report.error_count + post_report.warning_count
        self.stat_labels["chapters"].configure(text=str(len(post_report.detected_chapters)))
        self.stat_labels["images"].configure(text=str(post_report.image_count))
        self.stat_labels["tables"].configure(text=str(post_report.table_count))
        self.stat_labels["issues"].configure(
            text=str(remaining),
            text_color=("#16a34a", "#4ade80") if remaining == 0 else ("#d97706", "#fbbf24"),
        )

        lines = [
            "HOÀN TẤT ĐỊNH DẠNG THÀNH CÔNG!",
            f"FILE KẾT QUẢ: {summary.output_path}",
            f"QUY CHUẨN ÁP DỤNG: {self.current_preset.name}",
            "-" * 72,
            "CÁC THAO TÁC ĐÃ THỰC HIỆN:",
            "",
        ]
        for ch in summary.changes:
            lines.append(f"  ✓ {ch}")

        if summary.warnings:
            lines.append("")
            lines.append("LƯU Ý:")
            for w in summary.warnings:
                lines.append(f"  ! {w}")

        lines.append("")
        lines.append("-" * 72)
        lines.append(
            f"KIỂM TRA LẠI SAU ĐỊNH DẠNG: Còn {post_report.error_count} lỗi, {post_report.warning_count} cảnh báo."
        )
        if not summary.word_fields_updated:
            lines.append(
                "Mẹo: Khi mở file trong Word, bấm Ctrl+A rồi nhấn F9 để cập nhật số trang trong Mục lục."
            )
        lines.extend(
            [
                "",
                "=" * 72,
                "NHẮC NHỞ QUAN TRỌNG — HÃY TỰ KIỂM TRA LẠI FULL BẰNG TAY TRƯỚC KHI NỘP!",
                "Phần mềm chỉ hỗ trợ định dạng nhanh, vẫn có thể sót lỗi ở các đoạn đặc biệt.",
                "Trước khi in/nộp, bạn nhớ mở Word rà soát lại đủ các mục sau:",
                "  [ ] Trang bìa: tên Khoa, tên đề tài, tên GVHD, họ tên/MSSV/Lớp, khung viền.",
                "  [ ] Mục lục & Danh mục Hình/Bảng (nếu lệch số trang: bấm Ctrl + A → F9).",
                "  [ ] Đánh số trang từng phần (Bìa trống → La Mã → Ả Rập từ Chương 1).",
                "  [ ] Công thức toán, bảng biểu dài, bố cục hình ảnh và tài liệu tham khảo.",
                "  (Vui lòng tự kiểm tra kỹ trước khi nộp — không nên xuất xong nộp ngay!)",
            ]
        )

        self._set_report_text("\n".join(lines))
        self.status_var.set(
            "Định dạng hoàn tất! Hãy bấm 'Mở file kết quả (Word)' để tự kiểm tra lại toàn bộ bài trước khi nộp."
        )
        messagebox.showinfo(
            "Xuất file thành công — Nhớ kiểm tra lại bằng tay!",
            f"Đã xuất file mới tại:\n{summary.output_path}\n\n"
            "KHUYẾN NGHỊ QUAN TRỌNG:\n"
            "Phần mềm chỉ hỗ trợ định dạng tự động nhanh, vẫn có thể bị sót ở công thức, bảng ghép ô "
            "hoặc quy định riêng của từng Giảng viên.\n\n"
            "Bạn hãy mở file trong Word và kiểm tra lại toàn bộ (Trang bìa, Mục lục, Số trang, Hình/Bảng, Công thức) "
            "trước khi in hoặc nộp bài nhé!",
        )

    def _on_worker_error(self, title: str, exc: Exception) -> None:
        self._set_busy(False)
        self.progress_bar.set(0)
        self.status_var.set(f"{title}: {exc}")
        messagebox.showerror(title, f"Đã xảy ra lỗi:\n{exc}")

    def _open_last_output(self) -> None:
        if self.last_output_file and self.last_output_file.exists():
            os.startfile(str(self.last_output_file))

    def _open_output_folder(self) -> None:
        if self.last_output_file and self.last_output_file.exists():
            subprocess.Popen(["explorer", "/select,", str(self.last_output_file)])


def run_app() -> None:
    app = IUHWordFormatterApp()
    app.mainloop()
