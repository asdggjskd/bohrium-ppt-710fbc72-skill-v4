from __future__ import annotations

from pathlib import Path
from typing import Any

from PIL import Image, ImageDraw

from .caseio import write_json
from .fonts import load_font, resolve_font


def write_layout_preview(layout_map: dict[str, Any], out: Path, work: Path) -> dict[str, Any]:
    """Draw actual placeholder geometry; this is deliberately not a PPTX render."""
    layouts = layout_map["layouts"]
    columns = 3
    thumb_w, thumb_h = 480, 270
    label_h = 54
    rows = (len(layouts) + columns - 1) // columns
    image = Image.new("RGB", (columns * thumb_w, 56 + rows * (thumb_h + label_h)), "white")
    draw = ImageDraw.Draw(image)
    has_cjk = any("\u4e00" <= character <= "\u9fff" for layout in layouts for character in layout["name"])
    font_record = resolve_font("Microsoft YaHei" if has_cjk else None)
    font_path = font_record.get("path")
    label_font = load_font(font_path, 18) if font_path else None
    small_font = load_font(font_path, 13) if font_path else None
    draw.text((18, 16), "STRUCTURAL LAYOUT MAP - NOT A PPTX RENDER", fill=(170, 35, 35), font=label_font)
    slide_cx = layout_map["slide_size"]["cx"]
    slide_cy = layout_map["slide_size"]["cy"]
    records = []
    for index, layout in enumerate(layouts):
        column, row = index % columns, index // columns
        x0 = column * thumb_w
        y0 = 56 + row * (thumb_h + label_h)
        draw.rectangle((x0 + 4, y0 + 4, x0 + thumb_w - 5, y0 + thumb_h - 5), fill=(250, 250, 252), outline=(80, 90, 105), width=2)
        for placeholder in layout["placeholders"]:
            geometry = placeholder["geometry"]
            if any(geometry.get(key) is None for key in ("x", "y", "cx", "cy")):
                continue
            left = x0 + 4 + geometry["x"] / slide_cx * (thumb_w - 10)
            top = y0 + 4 + geometry["y"] / slide_cy * (thumb_h - 10)
            right = x0 + 4 + (geometry["x"] + geometry["cx"]) / slide_cx * (thumb_w - 10)
            bottom = y0 + 4 + (geometry["y"] + geometry["cy"]) / slide_cy * (thumb_h - 10)
            ph_type = placeholder["type"]
            if ph_type in {"TITLE", "CENTER_TITLE", "VERTICAL_TITLE"}:
                fill, outline = (216, 230, 245), (35, 85, 135)
            elif ph_type in {"PICTURE", "TABLE", "CHART", "MEDIA"}:
                fill, outline = (218, 239, 224), (40, 120, 70)
            elif ph_type in {"FOOTER", "DATE", "SLIDE_NUMBER"}:
                fill, outline = (239, 235, 224), (130, 115, 80)
            else:
                fill, outline = (233, 233, 238), (105, 105, 120)
            draw.rectangle((left, top, max(left + 2, right), max(top + 2, bottom)), fill=fill, outline=outline, width=1)
            draw.text((left + 3, top + 2), f"{placeholder['idx']}:{ph_type}", fill=(35, 40, 50), font=small_font)
        label = f"{layout['global_index']}: {layout['name']}"
        draw.text((x0 + 8, y0 + thumb_h + 5), label[:48], fill=(20, 25, 35), font=label_font)
        draw.text((x0 + 8, y0 + thumb_h + 29), f"master={layout['master_index']} local={layout['layout_index']}", fill=(80, 85, 95), font=small_font)
        records.append({"global_index": layout["global_index"], "name": layout["name"], "master_index": layout["master_index"], "layout_index": layout["layout_index"]})
    target = out / "layout-preview.png"
    image.save(target, format="PNG", optimize=True)
    record = {"file": str(target), "kind": "structural_layout_map_not_a_render", "layout_count": len(layouts), "layouts": records, "interpretation": "Coordinates and placeholder types come from the supplied template; colors in this diagnostic are only category colors."}
    write_json(work / "layout-preview.json", record)
    return record
