from __future__ import annotations

import copy
import io
import math
import re
from pathlib import Path
from typing import Any

import fitz
from PIL import Image, ImageStat
from pptx import Presentation
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.util import Inches, Pt

from .caseio import write_json
from .fonts import measure_text, resolve_font
from .template import inspect_template, layout_by_reference, remove_all_slides, select_layout

BODY_TYPES = {"BODY", "OBJECT", "VERTICAL_BODY"}
VISUAL_TYPES = {"PICTURE", "TABLE", "CHART", "MEDIA"}
TITLE_TYPES = {"TITLE", "CENTER_TITLE", "VERTICAL_TITLE"}
LATENT_TYPES = {"FOOTER", "SLIDE_NUMBER", "DATE"}


def _tokens(text: str) -> list[str]:
    return re.findall(r"[A-Za-z0-9]+(?:[_.:/+\-][A-Za-z0-9]+)*|\s+|.", text, re.DOTALL)


def wrapped_line_count(text: str, width_pt: float, font_path: str | None, size_pt: float) -> int:
    if not text:
        return 1
    total_lines = 0
    for explicit_line in text.splitlines() or [""]:
        if not explicit_line:
            total_lines += 1
            continue
        lines = 1
        current = ""
        for token in _tokens(explicit_line):
            if measure_text(token.strip(), font_path, size_pt) > width_pt:
                if current.strip():
                    lines += 1
                    current = ""
                for character in token:
                    if current and measure_text(current + character, font_path, size_pt) > width_pt:
                        lines += 1
                        current = character
                    else:
                        current += character
                continue
            candidate = current + token
            if current and measure_text(candidate.strip(), font_path, size_pt) > width_pt:
                lines += 1
                current = token.lstrip()
            else:
                current = candidate
        total_lines += lines
    return max(1, total_lines)


def fit_paragraphs(paragraphs: list[str], width_emu: int, height_emu: int, initial_pt: float, minimum_pt: float, font_path: str | None, text_frame: Any | None = None, indent_pt: float = 0.0) -> dict[str, Any]:
    if text_frame is not None:
        horizontal_insets = (int(text_frame.margin_left) + int(text_frame.margin_right)) / 12700.0
        vertical_insets = (int(text_frame.margin_top) + int(text_frame.margin_bottom)) / 12700.0
    else:
        horizontal_insets, vertical_insets = 8.0, 6.0
    width_pt = max(12.0, width_emu / 12700.0 - horizontal_insets - indent_pt - 4.0)
    height_pt = max(12.0, height_emu / 12700.0 - vertical_insets - 4.0)
    maximum = max(initial_pt, minimum_pt)
    lowest = max(minimum_pt, maximum - 4.0)
    steps = int(math.ceil(maximum - lowest))
    final_report: dict[str, Any] = {}
    for step in range(steps + 1):
        size = max(lowest, maximum - step)
        line_counts = [wrapped_line_count(text, width_pt, font_path, size) for text in paragraphs]
        required_height = sum(lines * size * 1.25 + size * 0.20 for lines in line_counts)
        final_report = {
            "initial_pt": maximum, "final_pt": size, "minimum_pt": lowest, "steps": step,
            "line_counts": line_counts, "available_height_pt": round(height_pt, 2),
            "required_height_pt": round(required_height, 2), "overflow": required_height > height_pt,
            "auto_fit": False,
        }
        if required_height <= height_pt:
            break
    return final_report


def _placeholder(slide: Any, idx: int) -> Any | None:
    try:
        return slide.placeholders[idx]
    except KeyError:
        return None


def _clone_latent_placeholders(slide: Any, layout: Any) -> list[int]:
    cloned = []
    existing = {int(item.placeholder_format.idx) for item in slide.placeholders}
    for placeholder in layout.placeholders:
        idx = int(placeholder.placeholder_format.idx)
        if placeholder.placeholder_format.type.name in LATENT_TYPES and idx not in existing:
            slide.shapes._spTree.insert_element_before(copy.deepcopy(placeholder.element), "p:extLst")
            cloned.append(idx)
    return cloned


def _set_text(shape: Any, paragraphs: list[tuple[str, int, bool]], font_size: float) -> None:
    frame = shape.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.NONE
    for index, (text, level, bold) in enumerate(paragraphs):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.level = level
        run = paragraph.add_run()
        run.text = text
        run.font.size = Pt(font_size)
        run.font.bold = bold


def _font_size(record: dict[str, Any] | None, category: str, constraints: dict[str, Any]) -> tuple[float, float]:
    template_size = (record or {}).get("font_size_pt")
    if template_size is None:
        template_size = 32.0 if category == "title" else 20.0 if category == "body" else 18.0
    stated_min = float(constraints.get("min_font_size_pt") or 0)
    role_min = 24.0 if category == "title" else 18.0 if category == "body" else max(12.0, stated_min)
    minimum = max(stated_min, role_min, float(template_size) - 4.0)
    initial = max(float(template_size), stated_min, role_min if category != "subtitle" else 0)
    return initial, minimum


def _find_records(layout_record: dict[str, Any]) -> tuple[dict[str, Any] | None, list[dict[str, Any]], dict[str, Any] | None, list[dict[str, Any]]]:
    title = next((item for item in layout_record["placeholders"] if item["type"] in TITLE_TYPES), None)
    bodies = [item for item in layout_record["placeholders"] if item["type"] in BODY_TYPES]
    bodies.sort(key=lambda item: (item["geometry"].get("cx") or 0) * (item["geometry"].get("cy") or 0), reverse=True)
    subtitle = next((item for item in layout_record["placeholders"] if item["type"] == "SUBTITLE"), None)
    visuals = [item for item in layout_record["placeholders"] if item["type"] in VISUAL_TYPES]
    visuals.sort(key=lambda item: (item["geometry"].get("cx") or 0) * (item["geometry"].get("cy") or 0), reverse=True)
    return title, bodies, subtitle, visuals


def _geometry_from_record(record: dict[str, Any]) -> tuple[int, int, int, int]:
    geometry = record["geometry"]
    return tuple(int(geometry[key]) for key in ("x", "y", "cx", "cy"))


def _image_quality(path: Path) -> dict[str, Any]:
    with Image.open(path) as image:
        sample = image.convert("RGB")
        sample.thumbnail((512, 512))
        grayscale = sample.convert("L")
        colors = sample.getcolors(maxcolors=512 * 512)
        return {"stddev": round(float(ImageStat.Stat(grayscale).stddev[0]), 3), "distinct_colors": len(colors) if colors is not None else 512 * 512, "likely_blank_or_solid": float(ImageStat.Stat(grayscale).stddev[0]) < 2.0}


def _render_visual(visual: dict[str, Any], manifest: list[dict[str, Any]], out: Path, slide_number: int) -> tuple[Path, dict[str, Any]]:
    source_id = visual.get("source_id")
    source = next((item for item in manifest if item["source_id"] == source_id), None)
    if source is None or source.get("type") not in {"pdf", "pptx"}:
        raise ValueError(f"Visual source {source_id!r} is not an extracted PDF or PPTX")
    page_number = int(visual.get("page", 0))
    rect_values = visual.get("rect")
    if not isinstance(rect_values, list) or len(rect_values) != 4:
        raise ValueError("Visual rect must contain four point coordinates")
    rect_values = [float(value) for value in rect_values]
    visual_dir = out / "source_visuals"
    visual_dir.mkdir(parents=True, exist_ok=True)
    target = visual_dir / f"slide-{slide_number:02d}-source.png"
    if source["type"] == "pptx":
        requested_shape = visual.get("shape_index")
        candidates = [item for item in source.get("visual_assets", []) if int(item.get("page", 0)) == page_number and item.get("asset") and (requested_shape is None or item.get("shape_index") == requested_shape)]
        selected = min(candidates, key=lambda item: sum(abs(float(a) - float(b)) for a, b in zip(item["bbox"], rect_values))) if candidates else None
        locator_delta = sum(abs(float(a) - float(b)) for a, b in zip(selected["bbox"], rect_values)) if selected else None
        if selected is not None and locator_delta is not None and locator_delta <= 6.0:
            with Image.open(selected["asset"]) as rendered:
                rendered.convert("RGB").save(target, format="PNG", optimize=True)
            return target, {"source_id": source_id, "source_type": "pptx", "page": page_number, "rect_pt": selected["bbox"], "requested_rect_pt": rect_values, "shape_index": selected.get("shape_index"), "locator_delta_pt": round(locator_delta, 4), "extraction": "original_picture_asset", "image_quality": _image_quality(target)}
        source_render = source.get("source_render") or {}
        render_pdf = source_render.get("pdf")
        if not source_render.get("real_pptx_render") or not render_pdf or not Path(render_pdf).is_file():
            raise ValueError(f"PPTX source {source_id!r} has neither a matching picture asset nor a real source-page render on page {page_number}")
        with fitz.open(render_pdf) as doc:
            if not 1 <= page_number <= len(doc):
                raise ValueError(f"Visual page {page_number} outside rendered PPTX range 1..{len(doc)}")
            page = doc[page_number - 1]
            original_size = source.get("slide_size_pt") or [page.rect.width, page.rect.height]
            sx, sy = page.rect.width / float(original_size[0]), page.rect.height / float(original_size[1])
            scaled = [rect_values[0] * sx, rect_values[1] * sy, rect_values[2] * sx, rect_values[3] * sy]
            rect = fitz.Rect(*scaled) & page.rect
            if rect.is_empty or rect.width < 10 or rect.height < 10:
                raise ValueError("Rendered PPTX visual crop is empty or too small")
            page.get_pixmap(matrix=fitz.Matrix(2.5, 2.5), clip=rect, alpha=False).save(target)
        return target, {"source_id": source_id, "source_type": "pptx", "page": page_number, "shape_index": requested_shape, "rect_pt": rect_values, "requested_rect_pt": rect_values, "extraction": "real_source_page_crop_rasterized", "editability_limit": "Native chart/table/group content is rasterized in the output; text elsewhere remains editable", "render_scale": 2.5, "image_quality": _image_quality(target)}
    with fitz.open(source["file"]) as doc:
        if not 1 <= page_number <= len(doc):
            raise ValueError(f"Visual page {page_number} outside 1..{len(doc)}")
        page = doc[page_number - 1]
        rect = fitz.Rect(*rect_values) & page.rect
        if rect.is_empty or rect.width < 10 or rect.height < 10:
            raise ValueError("Visual crop is empty or too small after intersection with the source page")
        pixmap = page.get_pixmap(matrix=fitz.Matrix(2.5, 2.5), clip=rect, alpha=False)
        with Image.open(io.BytesIO(pixmap.tobytes("png"))) as rendered:
            rendered.convert("RGB").save(target, format="PNG", optimize=True)
    return target, {"source_id": source_id, "source_type": "pdf", "page": page_number, "rect_pt": [rect.x0, rect.y0, rect.x1, rect.y1], "render_scale": 2.5, "image_quality": _image_quality(target)}


def _contain_picture(slide: Any, image_path: Path, container: tuple[int, int, int, int]) -> dict[str, Any]:
    x, y, cx, cy = container
    with Image.open(image_path) as image:
        iw, ih = image.size
    if iw <= 0 or ih <= 0:
        raise ValueError("Source visual has invalid pixel dimensions")
    scale = min(cx / iw, cy / ih)
    width = max(1, int(round(iw * scale)))
    height = max(1, int(round(ih * scale)))
    left = int(round(x + (cx - width) / 2))
    top = int(round(y + (cy - height) / 2))
    picture = slide.shapes.add_picture(str(image_path), left, top, width=width, height=height)
    return {
        "picture_name": picture.name,
        "source_pixels": [iw, ih],
        "container_emu": [x, y, cx, cy],
        "placed_emu": [left, top, width, height],
        "scale_x": width / iw, "scale_y": height / ih,
        "aspect_ratio_error": abs((width / iw) / (height / ih) - 1.0),
        "effective_dpi": round(min(iw / max(width / 914400.0, 1e-6), ih / max(height / 914400.0, 1e-6)), 2),
        "fit": "contain",
    }


def _split_slide(slide: dict[str, Any]) -> list[dict[str, Any]] | None:
    bullets = list(slide.get("bullets", []))
    if len(bullets) >= 2:
        midpoint = len(bullets) // 2
        first = copy.deepcopy(slide)
        second = copy.deepcopy(slide)
        first["bullets"] = bullets[:midpoint]
        second["bullets"] = bullets[midpoint:]
        second["title"] = str(slide["title"]) + " (continued)"
        return [first, second]
    claim_parts = [part.strip() for part in re.split(r"(?<=[.!?。！？])\s+", str(slide.get("claim", ""))) if part.strip()]
    if len(claim_parts) >= 2:
        midpoint = len(claim_parts) // 2
        first = copy.deepcopy(slide)
        second = copy.deepcopy(slide)
        first["claim"] = " ".join(claim_parts[:midpoint])
        second["claim"] = " ".join(claim_parts[midpoint:])
        second["title"] = str(slide["title"]) + " (continued)"
        return [first, second]
    return None


def _build_once(template_path: Path, slides: list[dict[str, Any]], layout_map: dict[str, Any], manifest: list[dict[str, Any]], out: Path, constraints: dict[str, Any], font_choice: dict[str, Any]) -> tuple[Any, list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    prs = Presentation(template_path)
    remove_all_slides(prs)
    page_records = []
    replacements = []
    changes = []
    for slide_index, slide in enumerate(slides, start=1):
        layout_record, selection_reason = select_layout(layout_map, slide)
        layout_fonts = layout_record.get("theme_fonts", {})
        language = str(constraints.get("language") or "").lower()
        if any(token in language for token in ("zh", "chinese", "中文")) and layout_fonts.get("minorFont_ea"):
            layout_font_name = layout_fonts["minorFont_ea"]
        else:
            layout_font_name = layout_fonts.get("minorFont_latin") or layout_fonts.get("majorFont_latin") or layout_fonts.get("majorFont_ea")
        slide_font_choice = resolve_font(layout_font_name or font_choice.get("requested"))
        layout = prs.slide_masters[layout_record["master_index"]].slide_layouts[layout_record["layout_index"]]
        new_slide = prs.slides.add_slide(layout)
        cloned = _clone_latent_placeholders(new_slide, layout)
        if cloned:
            changes.append({"slide": slide_index, "change": "cloned latent footer/date/slide-number placeholders", "placeholder_indices": cloned, "reason": "preserve layout furniture on a new slide"})
        title_record, body_records, subtitle_record, visual_records = _find_records(layout_record)
        unresolved_layout = bool(slide.get("layout")) and layout_by_reference(layout_map, slide.get("layout")) is None
        page_record: dict[str, Any] = {
            "page": slide_index, "source_slides": slide.get("source_slides", []), "role": slide.get("role"), "title": slide.get("title"),
            "claim": slide.get("claim"), "layout": layout_record["name"], "layout_index": layout_record["global_index"],
            "layout_part": layout_record["part"], "layout_selection": selection_reason,
            "layout_reference_unresolved": unresolved_layout, "font_resolution": slide_font_choice, "slots": {}, "fit": [], "visual": None,
            "evidence": slide.get("evidence", []), "notes": slide.get("notes", ""), "visual_exclusions": slide.get("visual_exclusions", []),
        }
        title_shape = _placeholder(new_slide, title_record["idx"]) if title_record else None
        if title_shape is None:
            raise ValueError(f"Slide {slide_index}: selected layout {layout_record['name']!r} has no usable title placeholder")
        title_initial, title_min = _font_size(title_record, "title", constraints)
        title_fit = fit_paragraphs([str(slide["title"])], title_shape.width, title_shape.height, title_initial, title_min, slide_font_choice.get("path"), title_shape.text_frame)
        _set_text(title_shape, [(str(slide["title"]), 0, False)], title_fit["final_pt"])
        title_fit.update({"shape_role": "title", "placeholder_idx": title_record["idx"]})
        page_record["fit"].append(title_fit)
        page_record["slots"]["title"] = {"placeholder_idx": title_record["idx"], "text": slide["title"], "geometry_emu": [int(title_shape.left), int(title_shape.top), int(title_shape.width), int(title_shape.height)]}

        body_shape = _placeholder(new_slide, body_records[0]["idx"]) if body_records else None
        body_record = body_records[0] if body_records else None
        visual_container = None
        if slide.get("visual") and visual_records:
            visual_container = _geometry_from_record(visual_records[0])
        elif slide.get("visual") and len(body_records) >= 2:
            visual_record = body_records[1]
            visual_container = _geometry_from_record(visual_record)
        elif slide.get("visual") and body_shape is not None:
            x, y, cx, cy = _geometry_from_record(body_record)
            gap = int(Inches(0.18))
            text_width = int((cx - gap) * 0.50)
            body_shape.left = x
            body_shape.top = y
            body_shape.width = text_width
            body_shape.height = cy
            visual_container = (x + text_width + gap, y, cx - text_width - gap, cy)
            replacements.append({"slide": slide_index, "layout": layout_record["name"], "reason": "layout has one content placeholder but page requires source text and visual", "fallback": "split the existing content region; retain title and master inheritance", "body_placeholder_idx": body_record["idx"], "visual_container_emu": list(visual_container)})
        is_cover = slide.get("role") == "cover"
        text_shape = body_shape
        text_record = body_record
        if is_cover and subtitle_record is not None:
            text_shape = _placeholder(new_slide, subtitle_record["idx"])
            text_record = subtitle_record
        paragraphs: list[tuple[str, int, bool]] = []
        if is_cover:
            paragraphs = [(str(slide.get("claim", "")), 0, False)]
        else:
            paragraphs = [(str(slide.get("claim", "")), 0, True)] + [(str(bullet), 0, False) for bullet in slide.get("bullets", [])]
        if paragraphs and any(text for text, _, _ in paragraphs):
            if text_shape is None:
                if title_record:
                    title_x, title_y, title_cx, title_cy = _geometry_from_record(title_record)
                    left = title_x
                    top = title_y + title_cy + int(Inches(0.18))
                    width = min(title_cx, int(prs.slide_width) - 2 * left)
                    height = max(int(Inches(1.0)), int(prs.slide_height) - top - int(Inches(0.35)))
                else:
                    left, top, width, height = int(Inches(0.6)), int(Inches(1.4)), int(prs.slide_width - Inches(1.2)), int(prs.slide_height - Inches(2.0))
                text_shape = new_slide.shapes.add_textbox(left, top, width, height)
                replacements.append({"slide": slide_index, "layout": layout_record["name"], "reason": "no suitable body/subtitle placeholder", "fallback": "bounded textbox aligned to title and slide safe area", "geometry_emu": [left, top, width, height]})
            category = "subtitle" if is_cover else "body"
            initial, minimum = _font_size(text_record, category, constraints)
            text_paragraphs = [text for text, _, _ in paragraphs]
            body_fit = fit_paragraphs(text_paragraphs, text_shape.width, text_shape.height, initial, minimum, slide_font_choice.get("path"), text_shape.text_frame, 0.0 if is_cover else 12.0)
            _set_text(text_shape, paragraphs, body_fit["final_pt"])
            body_fit.update({"shape_role": category, "placeholder_idx": text_record["idx"] if text_record else None})
            page_record["fit"].append(body_fit)
            page_record["slots"][category] = {"placeholder_idx": text_record["idx"] if text_record else None, "paragraphs": text_paragraphs, "geometry_emu": [int(text_shape.left), int(text_shape.top), int(text_shape.width), int(text_shape.height)]}
        if slide.get("visual"):
            if visual_container is None:
                if body_record is not None:
                    visual_container = _geometry_from_record(body_record)
                else:
                    visual_container = (int(Inches(0.7)), int(Inches(1.5)), int(prs.slide_width - Inches(1.4)), int(prs.slide_height - Inches(2.1)))
                replacements.append({"slide": slide_index, "layout": layout_record["name"], "reason": "no dedicated visual container", "fallback": "bounded source-visual region", "visual_container_emu": list(visual_container)})
            visual_spec = slide["visual"]
            caption_text = str(visual_spec.get("caption") or visual_spec.get("figure") or visual_spec.get("table") or "").strip()
            picture_container = visual_container
            caption_geometry = None
            if caption_text and visual_container[3] >= int(Inches(1.2)):
                vx, vy, vcx, vcy = visual_container
                caption_gap = int(Inches(0.06))
                caption_height = min(int(Inches(0.56)), int(vcy * 0.24))
                picture_container = (vx, vy, vcx, vcy - caption_height - caption_gap)
                caption_geometry = (vx, vy + picture_container[3] + caption_gap, vcx, caption_height)
            image_path, visual_provenance = _render_visual(visual_spec, manifest, out, slide_index)
            picture_record = _contain_picture(new_slide, image_path, picture_container)
            picture_record.update(visual_provenance)
            picture_record["file"] = str(image_path.relative_to(out))
            picture_record["caption"] = caption_text
            page_record["visual"] = picture_record
            if caption_geometry is not None:
                placed_left, placed_top, placed_width, placed_height = picture_record["placed_emu"]
                caption_geometry = (caption_geometry[0], placed_top + placed_height + caption_gap, caption_geometry[2], caption_geometry[3])
                caption_shape = new_slide.shapes.add_textbox(*caption_geometry)
                caption_initial = max(14.0, float(constraints.get("min_font_size_pt") or 0))
                caption_minimum = max(12.0, float(constraints.get("min_font_size_pt") or 0))
                caption_fit = fit_paragraphs([caption_text], caption_shape.width, caption_shape.height, caption_initial, caption_minimum, slide_font_choice.get("path"), caption_shape.text_frame)
                _set_text(caption_shape, [(caption_text, 0, False)], caption_fit["final_pt"])
                caption_fit.update({"shape_role": "caption", "placeholder_idx": None})
                page_record["fit"].append(caption_fit)
                page_record["slots"]["caption"] = {"placeholder_idx": None, "paragraphs": [caption_text], "geometry_emu": [int(value) for value in caption_geometry]}
        notes = str(slide.get("notes", "")).strip()
        locators = "; ".join(f"{item.get('source_id')} p.{item.get('page')}" for item in slide.get("evidence", []))
        new_slide.notes_slide.notes_text_frame.text = notes + ("\nEvidence: " + locators if locators else "")
        if slide.get("source_slides"):
            changes.append({"slide": slide_index, "change": "preserved explicit original-to-output slide mapping", "source_slides": slide["source_slides"], "reason": "starting-deck adaptation provenance"})
        if page_record.get("visual", {}) and page_record["visual"].get("editability_limit"):
            changes.append({"slide": slide_index, "change": "reused native source graphic through a real rendered crop", "reason": page_record["visual"]["editability_limit"]})
        page_records.append(page_record)
    return prs, page_records, replacements, changes


def build_deck(template_path: Path, slides: list[dict[str, Any]], layout_map: dict[str, Any], manifest: list[dict[str, Any]], out: Path, constraints: dict[str, Any], theme_font: str | None) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    font_choice = resolve_font(theme_font)
    working = copy.deepcopy(slides)
    all_changes: list[dict[str, Any]] = [{"file": "deck.pptx", "change": "opened supplied template and removed its existing slide instances before adding adapted slides", "reason": "retain masters/layouts/themes without leaving unadapted pages"}]
    max_attempts = 24
    for attempt in range(max_attempts):
        prs, pages, replacements, changes = _build_once(template_path, working, layout_map, manifest, out, constraints, font_choice)
        overflow_index = next((index for index, page in enumerate(pages) if any(item["overflow"] and item.get("shape_role") != "caption" for item in page["fit"])), None)
        if overflow_index is None:
            deck_path = out / "deck.pptx"
            prs.core_properties.title = str(working[0].get("title", "Source-backed academic presentation")) if working else "Source-backed academic presentation"
            prs.core_properties.subject = "Template-adapted editable academic presentation with page-level evidence"
            prs.save(deck_path)
            layout_map["replacements"] = replacements
            write_json(out / "layout_map.json", layout_map)
            for page, slide in zip(pages, working):
                page["page"] = page["page"]
                page["source_outline_page"] = slide.get("page")
            write_json(out / "pages.json", pages)
            return pages, all_changes + changes, replacements, [{"slide": index + 1, "fit": page["fit"]} for index, page in enumerate(pages)], working
        target = constraints.get("slide_count")
        maximum = target if target is not None else constraints.get("max_slides")
        can_split = maximum is None or len(working) < int(maximum)
        split = _split_slide(working[overflow_index]) if can_split else None
        if split:
            working[overflow_index:overflow_index + 1] = split
            for page_number, slide in enumerate(working, start=1):
                slide["page"] = page_number
            all_changes.append({"file": "outline.json", "slide": overflow_index + 1, "change": "split into an evidence-linked continuation page", "reason": "text overflow persisted at minimum font size"})
            continue
        deck_path = out / "deck.pptx"
        prs.save(deck_path)
        layout_map["replacements"] = replacements
        write_json(out / "layout_map.json", layout_map)
        write_json(out / "pages.json", pages)
        return pages, all_changes + changes, replacements, [{"slide": index + 1, "fit": page["fit"]} for index, page in enumerate(pages)], working
    raise RuntimeError("Pagination did not converge within 24 attempts")
