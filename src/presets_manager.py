"""Quản lý đọc / lưu kho Preset quy chuẩn (.json) theo Khoa."""

from __future__ import annotations

import json
import logging
import re
from pathlib import Path

from src.models import FormattingPreset

logger = logging.getLogger(__name__)


class PresetManager:
    def __init__(self, presets_dir: Path) -> None:
        self.presets_dir = presets_dir
        self.presets_dir.mkdir(parents=True, exist_ok=True)

    def list_presets(self) -> list[FormattingPreset]:
        presets: list[FormattingPreset] = []
        for path in sorted(self.presets_dir.glob("*.json")):
            try:
                data = json.loads(path.read_text(encoding="utf-8"))
                presets.append(FormattingPreset.from_dict(data))
            except (OSError, AttributeError, TypeError, ValueError) as exc:
                logger.warning("Bỏ qua file preset không hợp lệ '%s': %s", path.name, exc)
                continue

        # Ưu tiên đưa Preset Khoa Cơ khí (đã kiểm chứng) lên đầu danh sách
        presets.sort(key=lambda p: (not p.verified, p.id != "iuh_fme_do_an", p.name))
        return presets

    def save_preset(self, preset: FormattingPreset) -> Path:
        safe_id = re.sub(r"[^a-zA-Z0-9_-]+", "_", preset.id.strip().lower()).strip("_")
        if not safe_id:
            safe_id = "custom_preset"
        preset.id = safe_id
        out_path = self.presets_dir / f"{safe_id}.json"
        out_path.write_text(
            json.dumps(preset.to_dict(), ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        return out_path

    def delete_preset(self, preset_id: str) -> bool:
        target = self.presets_dir / f"{preset_id}.json"
        if target.exists():
            target.unlink()
            return True
        return False
