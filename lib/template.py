from __future__ import annotations

import hashlib
import posixpath
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

from pptx import Presentation

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
EMU_PER_PX = 9525.0
LATENT_TYPES = {"FOOTER", "SLIDE_NUMBER", "DATE"}


def _part_name(part: Any) -> str:
    return str(part.partname)


def _geometry(shape: Any) -> dict[str, Any]:
    values = []
    for attribute in ("left", "top", "width", "height"):
        try:
            value = getattr(shape, attribute)
            values.append(int(value) if value is not None else None)
        except (AttributeError, ValueError):
            values.append(None)
    keys = ("x", "y", "cx", "cy")
    result = dict(zip(keys, values))
    result["px"] = {key: round(value / EMU_PER_PX, 3) if value is not None else None for key, value in zip(keys, values)}
    return result


def _expected(placeholder_type: str) -> str:
    if placeholder_type in {"TITLE", "CENTER_TITLE", "VERTICAL_TITLE"}:
        return "title"
    if placeholder_type == "SUBTITLE":
        return "subtitle_or_claim"
    if placeholder_type == "PICTURE":
        return "source_visual"
    if placeholder_type in {"BODY", "OBJECT", "VERTICAL_BODY", "TABLE", "CHART", "MEDIA"}:
        return "body_or_source_visual"
    if placeholder_type == "FOOTER":
        return "footer"
    if placeholder_type == "SLIDE_NUMBER":
        return "slide_number"
    if placeholder_type == "DATE":
        return "date"
    return "auxiliary"


def _explicit_placeholder_size(placeholder: Any) -> float | None:
    for level in range(1, 10):
        node = placeholder.element.find(f".//{{{A_NS}}}lvl{level}pPr/{{{A_NS}}}defRPr")
        if node is not None and node.get("sz"):
            return int(node.get("sz")) / 100.0
    for node in placeholder.element.findall(f".//{{{A_NS}}}rPr") + placeholder.element.findall(f".//{{{A_NS}}}defRPr"):
        if node.get("sz"):
            return int(node.get("sz")) / 100.0
    return None


def _master_font_sizes(master_part: str, archive: zipfile.ZipFile) -> dict[str, float]:
    result: dict[str, float] = {}
    try:
        root = ET.fromstring(archive.read(master_part.lstrip("/")))
    except Exception:
        return result
    for style_name, key in (("titleStyle", "title"), ("bodyStyle", "body"), ("otherStyle", "other")):
        node = root.find(f".//{{{P_NS}}}{style_name}/{{{A_NS}}}lvl1pPr/{{{A_NS}}}defRPr")
        if node is not None and node.get("sz"):
            result[key] = int(node.get("sz")) / 100.0
    return result


def _theme(theme_path: str, archive: zipfile.ZipFile) -> dict[str, Any]:
    try:
        root = ET.fromstring(archive.read(theme_path))
    except Exception:
        return {"part": "/" + theme_path, "fonts": {}, "colors": {}}
    fonts: dict[str, str] = {}
    for group in ("majorFont", "minorFont"):
        node = root.find(f".//{{{A_NS}}}{group}")
        if node is None:
            continue
        for script in ("latin", "ea", "cs"):
            child = node.find(f"{{{A_NS}}}{script}")
            if child is not None:
                fonts[f"{group}_{script}"] = child.get("typeface", "")
    colors: dict[str, str] = {}
    scheme = root.find(f".//{{{A_NS}}}clrScheme")
    if scheme is not None:
        for child in list(scheme):
            name = child.tag.rsplit("}", 1)[-1]
            color = next(iter(child), None)
            if color is not None:
                colors[name] = color.get("val", color.get("lastClr", ""))
    signature = hashlib.sha256((repr(sorted(fonts.items())) + repr(sorted(colors.items()))).encode("utf-8")).hexdigest()
    return {"part": "/" + theme_path, "fonts": fonts, "colors": colors, "semantic_signature": signature}


def _master_theme_part(master_part: str, archive: zipfile.ZipFile) -> str | None:
    master_name = master_part.lstrip("/")
    rel_name = posixpath.join(posixpath.dirname(master_name), "_rels", posixpath.basename(master_name) + ".rels")
    if rel_name not in archive.namelist():
        return None
    root = ET.fromstring(archive.read(rel_name))
    for rel in root.findall(f"{{{R_NS}}}Relationship"):
        if rel.get("Type", "").endswith("/theme"):
            return "/" + posixpath.normpath(posixpath.join(posixpath.dirname(master_name), rel.get("Target", "")))
    return None


def inspect_template(path: Path) -> tuple[Any, dict[str, Any], dict[str, Any]]:
    prs = Presentation(path)
    template = {
        "file": str(path),
        "slide_size": {
            "cx": int(prs.slide_width), "cy": int(prs.slide_height),
            "width_in": round(prs.slide_width / 914400.0, 4), "height_in": round(prs.slide_height / 914400.0, 4),
        },
        "masters": [], "themes": [],
    }
    layout_map: dict[str, Any] = {
        "template_file": str(path),
        "slide_size": template["slide_size"],
        "layouts": [], "mapping": {}, "replacements": [],
        "selection_rule": "Use exact layout name/global_index; otherwise score actual placeholder types by page role",
    }
    with zipfile.ZipFile(path) as archive:
        theme_paths = sorted(name for name in archive.namelist() if name.startswith("ppt/theme/") and name.endswith(".xml"))
        template["themes"] = [_theme(name, archive) for name in theme_paths]
        theme_by_part = {item["part"]: item for item in template["themes"]}
        global_index = 0
        for master_index, master in enumerate(prs.slide_masters):
            master_part = _part_name(master.part)
            master_name = master.element.cSld.get("name", f"Master {master_index + 1}")
            master_sizes = _master_font_sizes(master_part, archive)
            theme_part = _master_theme_part(master_part, archive)
            theme_record = theme_by_part.get(theme_part, {})
            template["masters"].append({"index": master_index, "name": master_name, "part": master_part, "font_sizes_pt": master_sizes, "theme_part": theme_part})
            for local_index, layout in enumerate(master.slide_layouts):
                placeholders = []
                for placeholder in layout.placeholders:
                    ph_type = placeholder.placeholder_format.type.name
                    idx = int(placeholder.placeholder_format.idx)
                    explicit_size = _explicit_placeholder_size(placeholder)
                    category = "title" if ph_type in {"TITLE", "CENTER_TITLE", "VERTICAL_TITLE"} else "body" if ph_type in {"BODY", "OBJECT", "VERTICAL_BODY"} else "other"
                    placeholders.append({
                        "idx": idx,
                        "type": ph_type,
                        "name": placeholder.name,
                        "expected": _expected(ph_type),
                        "geometry": _geometry(placeholder),
                        "font_size_pt": explicit_size or master_sizes.get(category),
                        "font_size_source": "layout" if explicit_size else "master" if master_sizes.get(category) else "runner_default",
                    })
                layout_part = _part_name(layout.part)
                record = {
                    "global_index": global_index,
                    "master_index": master_index,
                    "layout_index": local_index,
                    "name": layout.name,
                    "part": layout_part,
                    "master_part": master_part,
                    "master_name": master_name,
                    "theme_part": theme_part,
                    "theme_fonts": theme_record.get("fonts", {}),
                    "placeholders": placeholders,
                }
                layout_map["layouts"].append(record)
                layout_map["mapping"][f"{layout.name}#{global_index}"] = {str(item["idx"]): item["expected"] for item in placeholders}
                global_index += 1
    return prs, template, layout_map


def layout_by_reference(layout_map: dict[str, Any], reference: Any) -> dict[str, Any] | None:
    if reference is None:
        return None
    needle = str(reference).strip()
    for layout in layout_map["layouts"]:
        if needle == str(layout["global_index"]) or needle.casefold() == layout["name"].casefold():
            return layout
    return None


def select_layout(layout_map: dict[str, Any], slide: dict[str, Any]) -> tuple[dict[str, Any], str]:
    explicit = layout_by_reference(layout_map, slide.get("layout"))
    if explicit is not None:
        return explicit, "agent_selected_exact_name_or_index"
    role = slide.get("role", "evidence")
    has_visual = bool(slide.get("visual"))
    best: tuple[float, dict[str, Any]] | None = None
    for layout in layout_map["layouts"]:
        types = [placeholder["type"] for placeholder in layout["placeholders"]]
        title_count = sum(item in {"TITLE", "CENTER_TITLE", "VERTICAL_TITLE"} for item in types)
        content_placeholders = [item for item in layout["placeholders"] if item["type"] in {"BODY", "OBJECT", "VERTICAL_BODY", "PICTURE", "TABLE", "CHART", "MEDIA"}]
        body_count = len(content_placeholders)
        areas = sorted((max(0, item["geometry"].get("cx") or 0) * max(0, item["geometry"].get("cy") or 0) for item in content_placeholders), reverse=True)
        balance = areas[1] / areas[0] if len(areas) >= 2 and areas[0] else 0.0
        subtitle_count = types.count("SUBTITLE")
        score = 0.0
        if role == "cover":
            score = 12 * (("CENTER_TITLE" in types) or title_count > 0) + 5 * subtitle_count - 2 * body_count
        elif role == "section":
            score = 8 * title_count + 3 * subtitle_count - 3 * body_count
        else:
            score = 8 * min(title_count, 1) + 4 * min(body_count, 1)
            if has_visual:
                score += 6 + 4 * balance - 2 * max(0, body_count - 2) if body_count >= 2 else -8
            if body_count == 0:
                score -= 20
        if layout["placeholders"] and best is None:
            score += 0.01
        if best is None or score > best[0]:
            best = (score, layout)
    if best is None:
        raise ValueError("Template contains no selectable slide layouts")
    return best[1], "role_and_actual_placeholder_score"


def remove_all_slides(prs: Any) -> None:
    slide_id_list = prs.slides._sldIdLst
    for slide_id in list(slide_id_list):
        relationship_id = slide_id.rId
        prs.part.drop_rel(relationship_id)
        slide_id_list.remove(slide_id)


def find_layout_record(layout_map: dict[str, Any], partname: str) -> dict[str, Any] | None:
    return next((layout for layout in layout_map["layouts"] if layout["part"] == partname), None)


def _relationship_targets(deck_path: Path) -> dict[str, str]:
    targets: dict[str, str] = {}
    with zipfile.ZipFile(deck_path) as archive:
        for slide_name in [name for name in archive.namelist() if name.startswith("ppt/slides/slide") and name.endswith(".xml")]:
            rel_name = posixpath.join(posixpath.dirname(slide_name), "_rels", posixpath.basename(slide_name) + ".rels")
            if rel_name not in archive.namelist():
                continue
            root = ET.fromstring(archive.read(rel_name))
            for rel in root.findall(f"{{{R_NS}}}Relationship"):
                if rel.get("Type", "").endswith("/slideLayout"):
                    targets["/" + slide_name] = "/" + posixpath.normpath(posixpath.join(posixpath.dirname(slide_name), rel.get("Target", "")))
    return targets


def _theme_signatures(path: Path) -> list[str]:
    with zipfile.ZipFile(path) as archive:
        return [_theme(name, archive).get("semantic_signature", "") for name in sorted(archive.namelist()) if name.startswith("ppt/theme/") and name.endswith(".xml")]


def audit_saved_deck(deck_path: Path, template_path: Path, layout_map: dict[str, Any], pages: list[dict[str, Any]] | None = None, constraints: dict[str, Any] | None = None) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    prs = Presentation(deck_path)
    relationship_targets = _relationship_targets(deck_path)
    _, _, output_layout_map = inspect_template(deck_path)
    output_layouts = {item["part"]: item for item in output_layout_map["layouts"]}
    output_master_parts = {item["master_part"] for item in output_layout_map["layouts"]}
    graph_issues = []
    for source_layout in layout_map["layouts"]:
        target_layout = output_layouts.get(source_layout["part"])
        if target_layout is None:
            graph_issues.append({"layout": source_layout["part"], "reason": "layout part missing in output"})
            continue
        if target_layout["master_part"] != source_layout["master_part"] or target_layout["name"] != source_layout["name"]:
            graph_issues.append({"layout": source_layout["part"], "reason": "layout name or master relationship changed"})
        source_ph = {item["idx"]: item["type"] for item in source_layout["placeholders"]}
        target_ph = {item["idx"]: item["type"] for item in target_layout["placeholders"]}
        if source_ph != target_ph:
            graph_issues.append({"layout": source_layout["part"], "reason": "layout placeholder idx/type map changed"})
    for master_part in {item["master_part"] for item in layout_map["layouts"]}:
        if master_part not in output_master_parts:
            graph_issues.append({"master": master_part, "reason": "master has no preserved layout relationship in output"})
    slide_records = []
    geometry_failures = []
    relationship_failures = []
    placeholder_failures = []
    font_size_failures = []
    autofit_failures = []
    direct_font_overrides = []
    for index, slide in enumerate(prs.slides, start=1):
        slide_part = _part_name(slide.part)
        layout_part = _part_name(slide.slide_layout.part)
        relationship_target = relationship_targets.get(slide_part)
        if relationship_target != layout_part:
            relationship_failures.append(index)
        layout_record = find_layout_record(layout_map, layout_part)
        expected = {item["idx"]: item for item in (layout_record or {}).get("placeholders", [])}
        placeholder_records = []
        for placeholder in slide.placeholders:
            idx = int(placeholder.placeholder_format.idx)
            actual_geometry = _geometry(placeholder)
            expected_geometry = expected.get(idx, {}).get("geometry", {})
            deltas = {}
            for key in ("x", "y", "cx", "cy"):
                actual = actual_geometry.get(key)
                wanted = expected_geometry.get(key)
                if actual is not None and wanted is not None:
                    deltas[key] = round(abs(actual - wanted) / EMU_PER_PX, 4)
            max_delta = max(deltas.values(), default=None)
            ph_type = placeholder.placeholder_format.type.name
            if max_delta is not None and max_delta > 2.0 and ph_type in {"TITLE", "CENTER_TITLE", "VERTICAL_TITLE", "FOOTER", "SLIDE_NUMBER", "DATE"}:
                geometry_failures.append({"slide": index, "idx": idx, "delta_px": deltas})
            if ph_type in {"TITLE", "CENTER_TITLE", "VERTICAL_TITLE", "FOOTER", "SLIDE_NUMBER", "DATE"} and expected_geometry:
                if any(expected_geometry.get(key) is not None and actual_geometry.get(key) is None for key in ("x", "y", "cx", "cy")):
                    geometry_failures.append({"slide": index, "idx": idx, "reason": "actual placeholder geometry is unresolved"})
            actual_sizes = []
            if getattr(placeholder, "has_text_frame", False) and ph_type not in LATENT_TYPES:
                for paragraph in placeholder.text_frame.paragraphs:
                    for run in paragraph.runs:
                        if run.text.strip():
                            actual_sizes.append(round(run.font.size.pt, 3) if run.font.size is not None else None)
            placeholder_records.append({
                "idx": idx, "type": ph_type, "name": placeholder.name,
                "geometry": actual_geometry, "layout_delta_px": deltas,
                "text_characters": len(placeholder.text) if hasattr(placeholder, "text") else 0,
                "run_font_sizes_pt": actual_sizes,
            })
            page = pages[index - 1] if pages and index <= len(pages) else {}
            expected_fit = next((fit for fit in page.get("fit", []) if fit.get("placeholder_idx") == idx), None)
            if expected_fit and hasattr(placeholder, "text") and placeholder.text.strip():
                if not actual_sizes or any(size is None or abs(size - expected_fit["final_pt"]) > 0.01 or size + 0.001 < expected_fit["minimum_pt"] for size in actual_sizes):
                    font_size_failures.append({"slide": index, "idx": idx, "expected": expected_fit, "actual_sizes": actual_sizes})
        actual_placeholder_types = {int(item.placeholder_format.idx): item.placeholder_format.type.name for item in slide.placeholders}
        for idx, expected_item in expected.items():
            if idx not in actual_placeholder_types:
                placeholder_failures.append({"slide": index, "idx": idx, "reason": "expected layout placeholder missing"})
            elif actual_placeholder_types[idx] != expected_item["type"]:
                placeholder_failures.append({"slide": index, "idx": idx, "reason": f"placeholder type changed: {actual_placeholder_types[idx]} != {expected_item['type']}"})
        if constraints and constraints.get("min_font_size_pt"):
            for shape in slide.shapes:
                if shape.is_placeholder or not getattr(shape, "has_text_frame", False):
                    continue
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        if run.text.strip() and (run.font.size is None or run.font.size.pt + 0.001 < float(constraints["min_font_size_pt"])):
                            font_size_failures.append({"slide": index, "shape": shape.name, "reason": "fallback text run lacks required explicit minimum size"})
        xml = slide.element
        autofit_nodes = xml.findall(f".//{{{A_NS}}}normAutofit") + xml.findall(f".//{{{A_NS}}}spAutoFit")
        if autofit_nodes:
            autofit_failures.append(index)
        for node in xml.findall(f".//{{{A_NS}}}rPr/{{{A_NS}}}latin") + xml.findall(f".//{{{A_NS}}}defRPr/{{{A_NS}}}latin"):
            if node.get("typeface"):
                direct_font_overrides.append({"slide": index, "typeface": node.get("typeface")})
        slide_records.append({
            "slide": index,
            "slide_part": slide_part,
            "layout_name": slide.slide_layout.name,
            "layout_part": layout_part,
            "layout_relationship_target": relationship_target,
            "master_part": _part_name(slide.slide_layout.slide_master.part),
            "placeholders": placeholder_records,
            "auto_fit_nodes": len(autofit_nodes),
        })
    input_themes = _theme_signatures(template_path)
    output_themes = _theme_signatures(deck_path)
    # Notes slides may add a second equivalent theme; every original semantic theme must survive.
    theme_preserved = all(output_themes.count(signature) >= input_themes.count(signature) for signature in set(input_themes))
    audit = {
        "deck": str(deck_path),
        "slide_count": len(prs.slides),
        "slides": slide_records,
        "theme_semantic_signatures_input": input_themes,
        "theme_semantic_signatures_output": output_themes,
        "theme_preserved": theme_preserved,
        "master_layout_graph_issues": graph_issues,
        "direct_font_overrides": direct_font_overrides,
    }
    checks = [
        {"check": "master/layout relationship graph and placeholder maps", "result": "pass" if not graph_issues else "fail", "detail": "all original master/layout parts, relationships, names and placeholder maps preserved" if not graph_issues else graph_issues},
        {"check": "slide placeholders match selected layouts", "result": "pass" if not placeholder_failures else "fail", "detail": "all expected placeholder indices and types are present" if not placeholder_failures else placeholder_failures},
        {"check": "saved PPTX run sizes match fitting records", "result": "pass" if not font_size_failures else "fail", "detail": "saved runs retain explicit fitted sizes and required minima" if not font_size_failures else font_size_failures},
        {"check": "slide-to-layout OOXML relationships", "result": "pass" if not relationship_failures else "fail", "detail": "all saved slides resolve to their reported layout" if not relationship_failures else f"slides failing: {relationship_failures}"},
        {"check": "master and theme preservation", "result": "pass" if theme_preserved else "fail", "detail": "semantic theme font/color signatures preserved" if theme_preserved else "theme signatures changed"},
        {"check": "title/footer/page-number geometry <=2px", "result": "pass" if not geometry_failures else "fail", "detail": "no placeholder deviation above 2 px" if not geometry_failures else geometry_failures},
        {"check": "auto-fit disabled", "result": "pass" if not autofit_failures else "fail", "detail": "no normAutofit/spAutoFit nodes" if not autofit_failures else f"slides with auto-fit: {autofit_failures}"},
        {"check": "theme typefaces not overridden", "result": "pass" if not direct_font_overrides else "fail", "detail": "no direct latin typeface overrides on slides" if not direct_font_overrides else direct_font_overrides},
    ]
    return audit, checks
