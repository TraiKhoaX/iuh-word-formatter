"""Quản lý đường dẫn tương thích cả khi chạy từ mã nguồn (.py) lẫn file đóng gói (.exe PyInstaller)."""

from __future__ import annotations

import os
import shutil
import sys
from pathlib import Path


def is_frozen() -> bool:
    return bool(getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"))


def get_bundle_dir() -> Path:
    """Thư mục chứa tài nguyên chỉ đọc (assets, presets gốc) đi kèm trong gói."""
    if is_frozen():
        return Path(sys._MEIPASS)  # type: ignore[attr-defined]
    return Path(__file__).resolve().parent.parent


def get_writable_data_dir() -> Path:
    """Thư mục ghi dữ liệu bền vững (presets người dùng tự lưu, file mẫu tạo ra)."""
    if not is_frozen():
        return Path(__file__).resolve().parent.parent

    # Khi chạy .exe: ưu tiên lưu cạnh file .exe, nếu thư mục chỉ đọc (VD: Program Files) thì rơi về LocalAppData
    exe_sibling = Path(sys.executable).resolve().parent / "IUH_Word_Formatter_Data"
    try:
        exe_sibling.mkdir(parents=True, exist_ok=True)
        probe = exe_sibling / ".write_test"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink(missing_ok=True)
        return exe_sibling
    except OSError:
        local_app = Path(os.environ.get("LOCALAPPDATA", Path.home())) / "IUH_Word_Formatter"
        local_app.mkdir(parents=True, exist_ok=True)
        return local_app


def get_assets_dir() -> Path:
    return get_bundle_dir() / "assets"


def get_presets_dir() -> Path:
    target = get_writable_data_dir() / "presets"
    target.mkdir(parents=True, exist_ok=True)

    # Nếu đang chạy từ .exe và chưa có bộ Preset gốc nào, tự sao chép các preset đi kèm ra thư mục ghi được
    if is_frozen():
        bundled_presets = get_bundle_dir() / "presets"
        if bundled_presets.exists():
            for src_file in bundled_presets.glob("*.json"):
                dst_file = target / src_file.name
                if not dst_file.exists():
                    try:
                        shutil.copy2(src_file, dst_file)
                    except OSError:
                        pass
    return target


def get_samples_dir() -> Path:
    target = get_writable_data_dir() / "samples"
    target.mkdir(parents=True, exist_ok=True)
    return target
