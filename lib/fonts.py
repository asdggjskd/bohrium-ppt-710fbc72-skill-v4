from __future__ import annotations

import platform
import re
import subprocess
from functools import lru_cache
from pathlib import Path
from typing import Any

from PIL import ImageFont

METRIC_FALLBACKS = {
    "calibri": ["Carlito", "Liberation Sans", "Arial", "DejaVu Sans"],
    "arial": ["Liberation Sans", "Arial", "DejaVu Sans"],
    "helvetica": ["Liberation Sans", "Arial", "DejaVu Sans"],
    "times new roman": ["Liberation Serif", "Times New Roman", "DejaVu Serif"],
    "cambria": ["Caladea", "Liberation Serif", "DejaVu Serif"],
    "simsun": ["Noto Serif CJK SC", "Source Han Serif SC", "SimSun", "DejaVu Serif"],
    "microsoft yahei": ["Noto Sans CJK SC", "Source Han Sans SC", "Microsoft YaHei", "DejaVu Sans"],
    "aptos": ["Carlito", "Calibri", "Liberation Sans", "DejaVu Sans"],
}


def _family_key(value: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", value.lower())


@lru_cache(maxsize=1)
def discover_fonts() -> list[dict[str, str]]:
    records: dict[str, dict[str, str]] = {}
    try:
        completed = subprocess.run(["fc-list", "--format", "%{family}\t%{file}\n"], capture_output=True, text=True, timeout=20)
        if completed.returncode == 0:
            for line in completed.stdout.splitlines():
                if "\t" not in line:
                    continue
                family, filename = line.rsplit("\t", 1)
                path = Path(filename.strip())
                if path.is_file():
                    records[str(path)] = {"family": family.split(",")[0].strip(), "path": str(path), "source": "fc-list"}
    except (OSError, subprocess.SubprocessError):
        pass
    if not records and platform.system() == "Windows":
        font_dir = Path("C:/Windows/Fonts")
        for pattern in ("*.ttf", "*.ttc", "*.otf"):
            for path in font_dir.glob(pattern):
                records[str(path)] = {"family": path.stem, "path": str(path), "source": "system-font-directory"}
    if not records:
        for path_string in (
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf",
            "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        ):
            path = Path(path_string)
            if path.is_file():
                records[str(path)] = {"family": path.stem, "path": str(path), "source": "known-path"}
    return sorted(records.values(), key=lambda item: (item["family"].lower(), item["path"]))


def resolve_font(requested: str | None, bold: bool = False) -> dict[str, Any]:
    fonts = discover_fonts()
    requested = (requested or "DejaVu Sans").strip()
    candidates = [requested] + METRIC_FALLBACKS.get(requested.lower(), ["Liberation Sans", "Arial", "DejaVu Sans"])
    selected: dict[str, str] | None = None
    selected_name = requested
    for candidate in candidates:
        key = _family_key(candidate)
        exact = [font for font in fonts if _family_key(font["family"]) == key or _family_key(Path(font["path"]).stem) == key]
        partial = [font for font in fonts if key and (key in _family_key(font["family"]) or key in _family_key(Path(font["path"]).stem))]
        choices = exact or partial
        if choices:
            if bold:
                bold_choices = [font for font in choices if "bold" in Path(font["path"]).stem.lower()]
                selected = (bold_choices or choices)[0]
            else:
                regular = [font for font in choices if not any(token in Path(font["path"]).stem.lower() for token in ("bold", "italic"))]
                selected = (regular or choices)[0]
            selected_name = candidate
            break
    if selected is None and fonts:
        selected = next((font for font in fonts if "dejavusans" in _family_key(Path(font["path"]).stem)), fonts[0])
        selected_name = selected["family"]
    if selected is None:
        return {"requested": requested, "available": False, "path": None, "family": None, "substitution": True, "reason": "No font file discovered"}
    return {
        "requested": requested,
        "available": _family_key(requested) in {_family_key(selected["family"]), _family_key(Path(selected["path"]).stem)},
        "path": selected["path"],
        "family": selected["family"],
        "substitution": selected_name != requested,
        "metric_fallback": selected_name if selected_name != requested else None,
    }


@lru_cache(maxsize=128)
def load_font(path: str, scaled_size: int) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    try:
        return ImageFont.truetype(path, scaled_size)
    except OSError:
        return ImageFont.load_default()


def measure_text(text: str, font_path: str | None, size_pt: float) -> float:
    """Return approximate width in points using a 4x raster scale."""
    if not text:
        return 0.0
    if not font_path:
        return len(text) * size_pt * 0.52
    font = load_font(font_path, max(4, round(size_pt * 4)))
    return float(font.getlength(text)) / 4.0
