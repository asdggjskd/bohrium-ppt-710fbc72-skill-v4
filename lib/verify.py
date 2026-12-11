from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from .caseio import write_json
from .evidence import _content_tokens, substantive_visuals, visual_uses_substantive_source


def relative_path(path: str | Path | None, out: Path) -> str | None:
    if not path:
        return None
    try:
        return str(Path(path).resolve().relative_to(out.resolve())).replace("\\", "/")
    except (ValueError, OSError):
        return str(path)


def artifact_record(out: Path, export: dict[str, Any] | None = None, not_before: float | None = None) -> dict[str, Any]:
    record: dict[str, Any] = {}

    def fresh(path: Path) -> bool:
        return path.is_file() and (not_before is None or path.stat().st_mtime >= not_before - 0.02)

    if fresh(out / "deck.pptx"):
        record["editable_source"] = "deck.pptx"
    for key, filename in (("template", "template.json"), ("layout_map", "layout_map.json"), ("outline", "outline.json"), ("pages", "pages.json"), ("evidence_map", "evidence_map.json"), ("verification_record", "verification.json"), ("change_record", "change_log.json"), ("source_deck_map", "source_deck_map.json"), ("quality_metrics", "quality_metrics.json")):
        if fresh(out / filename):
            record[key] = filename
    if export:
        if export.get("real_pptx_render") and export.get("pdf"):
            record["rendered_pdf"] = relative_path(export["pdf"], out)
            record["page_previews"] = [relative_path(path, out) for path in export.get("previews", [])]
            record["preview"] = "preview.png" if fresh(out / "preview.png") else None
        elif export.get("previews"):
            record["structural_page_previews"] = [relative_path(path, out) for path in export.get("previews", [])]
            record["structural_preview"] = "preview.png" if fresh(out / "preview.png") else None
        if export.get("structural_pdf"):
            record["structural_preview_pdf"] = relative_path(export["structural_pdf"], out)
        record["exports"] = [value for value in (record.get("rendered_pdf"), record.get("structural_preview_pdf")) if value]
        record["preview_kind"] = "real_pptx_render" if export.get("real_pptx_render") else "structural_fallback_not_pptx_render"
    return record


def initial_result(context: dict[str, Any], out: Path) -> dict[str, Any]:
    return {
        "case_id": context["case_id"],
        "parse": context["parse"],
        "case_status": "blocked" if context["missing_information"] else "incomplete",
        "artifact": artifact_record(out, not_before=context.get("_started_at")),
        "evidence": [],
        "verification": [],
        "change_log": [],
        "missing_information": list(context["missing_information"]),
        "uncertainty": [],
    }


def source_mapping_audit(slides: list[dict[str, Any]], source_pages: list[dict[str, Any]]) -> dict[str, Any]:
    starting_pages = [page for page in source_pages if page.get("is_starting_deck")]
    valid_originals = {int(page["page"]) for page in starting_pages}
    mapped = [int(number) for slide in slides for number in slide.get("source_slides", [])]
    meaningful = {int(page["page"]) for page in starting_pages if str(page.get("slide_text") or "").strip() or str(page.get("notes") or "").strip() or page.get("image_blocks")}
    reviews = []
    for original in starting_pages:
        number = int(original["page"])
        targets = [slide for slide in slides if number in slide.get("source_slides", [])]
        target_visible = " ".join(str(slide.get(field, "")) for slide in targets for field in ("title", "claim", "notes")) + " " + " ".join(str(bullet) for slide in targets for bullet in slide.get("bullets", []))
        original_tokens = _content_tokens(str(original.get("slide_text") or ""))
        target_tokens = _content_tokens(target_visible)
        text_coverage = round(len(original_tokens & target_tokens) / len(original_tokens), 4) if original_tokens else None
        original_note_tokens = _content_tokens(str(original.get("notes") or ""))
        target_note_tokens = _content_tokens(" ".join(str(slide.get("notes", "")) for slide in targets))
        notes_coverage = round(len(original_note_tokens & target_note_tokens) / len(original_note_tokens), 4) if original_note_tokens else None
        reviews.append({"original_slide": number, "output_slides": [slide["page"] for slide in targets], "text_token_coverage": text_coverage, "notes_token_coverage": notes_coverage, "low_text_coverage": text_coverage is not None and text_coverage < 0.35, "low_notes_coverage": notes_coverage is not None and notes_coverage < 0.35})
    return {
        "invalid_original_slides": sorted(set(mapped) - valid_originals),
        "unmapped_original_slides": sorted(meaningful - set(mapped)),
        "mapped_original_slides": sorted(set(mapped)),
        "content_review": reviews,
        "interpretation": "Page mapping is not proof of preservation; token coverage is a review screen for omitted text/notes, not a semantic-equivalence score.",
    }


def content_checks(slides: list[dict[str, Any]], pages: list[dict[str, Any]], constraints: dict[str, Any], source_pages: list[dict[str, Any]] | None = None) -> list[dict[str, Any]]:
    checks = []
    target = constraints.get("slide_count")
    minimum = constraints.get("min_slides")
    maximum = constraints.get("max_slides")
    count_ok = len(slides) == int(target) if target is not None else (minimum is None or len(slides) >= int(minimum)) and (maximum is None or len(slides) <= int(maximum))
    checks.append({"check": "required slide count", "result": "pass" if count_ok else "fail", "detail": f"exact={target}, minimum={minimum}, maximum={maximum}, actual={len(slides)}"})
    required_roles = {"cover", "problem", "method", "result", "limitations", "conclusion"} if len(slides) >= 6 else {"cover", "result", "conclusion"}
    roles = {str(role) for slide in slides for role in slide.get("roles", [slide.get("role")])}
    missing_roles = sorted(required_roles - roles)
    checks.append({"check": "academic narrative role coverage", "result": "pass" if not missing_roles else "fail", "detail": "required roles present: " + ", ".join(sorted(required_roles)) if not missing_roles else "missing roles: " + ", ".join(missing_roles)})
    notes_missing = [index for index, slide in enumerate(slides, start=1) if not str(slide.get("notes", "")).strip()]
    checks.append({"check": "speaker notes on every slide", "result": "pass" if not notes_missing else "fail", "detail": "all slides have notes" if not notes_missing else f"slides without notes: {notes_missing}"})
    unresolved = [page["page"] for page in pages if page.get("layout_reference_unresolved")]
    checks.append({"check": "explicit layout references resolved", "result": "pass" if not unresolved else "fail", "detail": "all requested names/indices occur in layout_map" if not unresolved else f"slides with unresolved references: {unresolved}"})
    overflow = [{"slide": page["page"], "fit": item} for page in pages for item in page.get("fit", []) if item.get("overflow")]
    checks.append({"check": "text fits without auto-fit", "result": "pass" if not overflow else "fail", "detail": "all text fits after bounded font steps/splitting" if not overflow else overflow})
    bad_steps = [{"slide": page["page"], "fit": item} for page in pages for item in page.get("fit", []) if item.get("steps", 0) > 4 or item.get("final_pt", 0) + 0.001 < item.get("minimum_pt", 0)]
    checks.append({"check": "font step and minimum-size bounds", "result": "pass" if not bad_steps else "fail", "detail": "at most four 1 pt steps and no size below minimum" if not bad_steps else bad_steps})
    bad_images = [{"slide": page["page"], "visual": page.get("visual")} for page in pages if page.get("visual") and page["visual"].get("aspect_ratio_error", 1) > 0.002]
    checks.append({"check": "source visuals keep aspect ratio", "result": "pass" if not bad_images else "fail", "detail": "all images use contain scaling with aspect error <=0.002" if not bad_images else bad_images})
    visual_warnings = [{"slide": page["page"], "image_quality": page["visual"].get("image_quality"), "effective_dpi": page["visual"].get("effective_dpi")} for page in pages if page.get("visual") and ((page["visual"].get("image_quality") or {}).get("likely_blank_or_solid") or float(page["visual"].get("effective_dpi") or 0) < 96)]
    checks.append({"check": "source visual information content", "result": "warn" if visual_warnings else "pass", "detail": visual_warnings or "no placed visual is solid/blank or below 96 effective dpi"})
    source_pages = source_pages or []
    starting_pages = [page for page in source_pages if page.get("is_starting_deck")]
    if starting_pages:
        mapping = source_mapping_audit(slides, source_pages)
        low_content = [item["original_slide"] for item in mapping["content_review"] if item["low_text_coverage"] or item["low_notes_coverage"]]
        mapping_result = "fail" if mapping["invalid_original_slides"] else "warn" if mapping["unmapped_original_slides"] or low_content else "pass"
        mapping["low_content_review_slides"] = low_content
        mapping["rule"] = "invalid source slide numbers are blocking; unmapped pages or low text/notes token coverage require review"
        checks.append({"check": "starting-deck original-to-output mapping", "result": mapping_result, "detail": mapping})
    else:
        checks.append({"check": "starting-deck original-to-output mapping", "result": "pass", "detail": "no distinct starting-deck content requires mapping"})
    opportunities = [{"source_id": page["source_id"], "page": page["page"], "shape_index": block.get("shape_index"), "kind": block.get("kind"), "rect": block["bbox"], "starting_deck": bool(page.get("is_starting_deck"))} for page in source_pages for block in substantive_visuals(page)]
    actual_visuals = [dict(page["visual"], output_slide=page["page"]) for page in pages if page.get("visual")]
    exclusions = [dict(item, output_slide=slide["page"]) for slide in slides for item in slide.get("visual_exclusions", [])]

    def matches(locator: dict[str, Any], opportunity: dict[str, Any]) -> bool:
        if locator.get("source_id") != opportunity["source_id"] or int(locator.get("page", 0)) != int(opportunity["page"]):
            return False
        if locator.get("shape_index") is not None and opportunity.get("shape_index") is not None and locator["shape_index"] != opportunity["shape_index"]:
            return False
        rect = locator.get("rect_pt", locator.get("rect"))
        if not isinstance(rect, list) or len(rect) != 4:
            return False
        a, b = [float(value) for value in rect], [float(value) for value in opportunity["rect"]]
        intersection = max(0.0, min(a[2], b[2]) - max(a[0], b[0])) * max(0.0, min(a[3], b[3]) - max(a[1], b[1]))
        area = max(0.0, b[2] - b[0]) * max(0.0, b[3] - b[1])
        return area > 0 and intersection / area >= 0.80

    used_visuals = [{"slide": visual["output_slide"], "source_id": visual.get("source_id"), "source_page": visual.get("page"), "shape_index": visual.get("shape_index"), "substantive_match": visual_uses_substantive_source(visual, source_pages)} for visual in actual_visuals]
    uncovered_starting = []
    for opportunity in (item for item in opportunities if item["starting_deck"]):
        if any(matches(visual, opportunity) for visual in actual_visuals):
            continue
        exclusion = next((item for item in exclusions if matches(item, opportunity)), None)
        if exclusion is None:
            uncovered_starting.append(opportunity)
    research_ids = {item["source_id"] for item in opportunities if not item["starting_deck"]}
    research_used = any(visual.get("source_id") in research_ids and visual_uses_substantive_source(visual, source_pages) for visual in actual_visuals)
    visual_result = "warn" if uncovered_starting or (research_ids and not research_used) else "pass"
    checks.append({"check": "substantive source visuals represented", "result": visual_result, "detail": {"opportunities": opportunities, "used_visuals": used_visuals, "uncovered_starting_deck_visuals": uncovered_starting, "explicit_exclusions": exclusions, "research_visual_used": research_used if research_ids else None, "rule": "each substantive starting-deck visual must be used or explicitly excluded with a reason; cited research sources must have at least one matched visual when available"}})
    return checks


def _definition_types(definition: Any) -> list[str]:
    if not isinstance(definition, dict):
        return []
    value = definition.get("type")
    if isinstance(value, str):
        return [value]
    if isinstance(value, list):
        return [str(item) for item in value if isinstance(item, str)]
    return []


def _definition_type(definition: Any) -> str | None:
    types = _definition_types(definition)
    return next((item for item in types if item != "null"), types[0] if types else None)


def _coerce_contract_value(value: Any, definition: Any, semantic: str) -> Any:
    if value is None and "null" in _definition_types(definition):
        return None
    expected = _definition_type(definition)
    if expected == "string" and not isinstance(value, str):
        path_map = {
            "evidence": "evidence_map.json", "verification": "verification.json", "changes": "change_log.json",
            "sources": "sources.json", "previews": "rendered/", "uncertainty": "uncertainty.json", "missing": "missing_information.json",
            "artifacts": "result.json", "pages": "pages.json", "source_deck_map": "source_deck_map.json", "metrics": "quality_metrics.json",
        }
        if semantic in path_map:
            return path_map[semantic]
        return json.dumps(value, ensure_ascii=False)
    if expected == "array" and not isinstance(value, list):
        return [value]
    if expected == "object" and isinstance(value, str):
        if semantic == "status":
            return {"status": value}
        if semantic == "summary":
            return {"summary": value}
        return {"path": value, "available": True}
    if expected == "object" and isinstance(value, list):
        return {"items": value}
    return value


def _matches_contract_type(value: Any, definition: Any) -> bool:
    if isinstance(value, dict) and "missing_information" in value:
        return True
    expected_types = _definition_types(definition)
    if not expected_types:
        return True
    checks = {
        "string": lambda item: isinstance(item, str),
        "array": lambda item: isinstance(item, list),
        "object": lambda item: isinstance(item, dict),
        "boolean": lambda item: isinstance(item, bool),
        "integer": lambda item: isinstance(item, int) and not isinstance(item, bool),
        "number": lambda item: isinstance(item, (int, float)) and not isinstance(item, bool),
        "null": lambda item: item is None,
    }
    return any(checks.get(expected, lambda item: True)(value) for expected in expected_types)


def mirror_contract(result: dict[str, Any], fields: list[dict[str, Any]], out: Path, export: dict[str, Any] | None, sources: list[dict[str, Any]]) -> list[dict[str, Any]]:
    artifacts = result["artifact"]
    missing_added = []
    runtime_value = None
    try:
        runtime_value = json.loads((out / "quality_metrics.json").read_text(encoding="utf-8"))["runtime_seconds"]["total_before_finalization"]
    except (OSError, ValueError, KeyError, TypeError):
        pass
    semantic_values = {
        "editable": artifacts.get("editable_source"),
        "pdf": artifacts.get("rendered_pdf"),
        "previews": artifacts.get("page_previews", []),
        "preview": artifacts.get("preview"),
        "evidence": result["evidence"],
        "verification": result["verification"],
        "changes": result["change_log"],
        "sources": sources,
        "export": "export.json" if export else None,
        "template_audit": "template_audit.json" if (out / "template_audit.json").is_file() else None,
        "artifacts": artifacts,
        "source_deck_map": "source_deck_map.json" if (out / "source_deck_map.json").is_file() else None,
        "metrics": "quality_metrics.json" if (out / "quality_metrics.json").is_file() else None,
        "runtime": runtime_value,
        "status": result["case_status"],
        "missing": result["missing_information"],
        "uncertainty": result["uncertainty"],
        "template": artifacts.get("template"),
        "layout": artifacts.get("layout_map"),
        "outline": artifacts.get("outline"),
        "pages": artifacts.get("pages"),
        "summary": f"{result['case_status']}: editable presentation and source-linked verification records",
    }
    for field in fields:
        key = field["key"]
        lower = key.lower()
        if key == "case_id":
            result[key] = result["case_id"]
            continue
        if "template" in lower and "audit" in lower:
            semantic = "template_audit"
        elif any(token in lower for token in ("verif", "validat", "checks", "audit")):
            semantic = "verification"
        elif lower == "runtime_seconds":
            semantic = "runtime"
        elif lower in {"editable_source", "editable_presentation", "presentation", "presentation_file", "pptx", "pptx_file", "deck", "deck_file", "editable_pptx", "output_pptx"} or ("pptx" in lower and "preview" not in lower):
            semantic = "editable"
        elif "pdf" in lower or lower in {"rendered_export", "export_file"}:
            semantic = "pdf"
        elif "previews" in lower or "page_images" in lower or "slide_images" in lower or "rendered_pages" in lower:
            semantic = "previews"
        elif "preview" in lower or "thumbnail" in lower:
            semantic = "preview"
        elif ("export" in lower or "render" in lower) and any(token in lower for token in ("verif", "validat", "checks", "audit", "report")):
            semantic = "verification"
        elif "export" in lower or "render" in lower or lower in {"execution_log", "render_log", "rendering_record"}:
            semantic = "export"
        elif "template" in lower and "audit" in lower:
            semantic = "template_audit"
        elif "evidence" in lower or "citation" in lower:
            semantic = "evidence"
        elif "source_deck" in lower or "slide_map" in lower or "original_to" in lower:
            semantic = "source_deck_map"
        elif "metric" in lower or "runtime" in lower or "efficiency" in lower:
            semantic = "metrics"
        elif "verif" in lower or "validat" in lower or "checks" in lower:
            semantic = "verification"
        elif "change" in lower or "version" in lower or "history" in lower:
            semantic = "changes"
        elif "source" in lower and "editable" not in lower:
            semantic = "sources"
        elif "status" in lower:
            semantic = "status"
        elif "missing" in lower:
            semantic = "missing"
        elif "uncertain" in lower or "limitation" in lower:
            semantic = "uncertainty"
        elif "provenance" in lower:
            semantic = "sources"
        elif "template" in lower:
            semantic = "template"
        elif "layout" in lower:
            semantic = "layout"
        elif "outline" in lower:
            semantic = "outline"
        elif "pages" in lower or "structure" in lower or "notes" in lower or "visual" in lower:
            semantic = "pages"
        elif "artifact" in lower or lower in {"main_result", "primary_result", "result_artifact", "deliverable", "outputs", "files"}:
            semantic = "artifacts"
        elif "summary" in lower or "description" in lower:
            semantic = "summary"
        else:
            semantic = None
        value = semantic_values.get(semantic) if semantic else None
        empty = value is None or value == [] or value == ""
        if semantic is None or (empty and semantic not in {"missing", "uncertainty"}):
            reason = "No honest value is available for this original contract field"
            if semantic == "pdf":
                reason = "Real PPTX-derived PDF is unavailable; see export.json and structural preview limits"
            elif semantic == "editable":
                reason = "Editable PPTX was not generated"
            value = {"missing_information": {"field": key, "reason": reason}}
            if field.get("required", True):
                missing_added.append({"field": key, "reason": reason, "blocking": semantic not in {"pdf", "previews", "preview"}})
        else:
            value = _coerce_contract_value(value, field.get("definition"), semantic)
        result[key] = value
    return missing_added


def finalize_result(context: dict[str, Any], out: Path, slides: list[dict[str, Any]], pages: list[dict[str, Any]], evidence: list[dict[str, Any]], checks: list[dict[str, Any]], changes: list[dict[str, Any]], uncertainty: list[dict[str, Any]], export: dict[str, Any], sources: list[dict[str, Any]], content_origin: str) -> dict[str, Any]:
    missing = list(context["missing_information"])
    write_json(out / "evidence_map.json", evidence)
    write_json(out / "verification.json", checks)
    write_json(out / "change_log.json", changes)
    write_json(out / "uncertainty.json", uncertainty)
    write_json(out / "missing_information.json", missing)
    result = {
        "case_id": context["case_id"],
        "parse": context["parse"],
        "case_status": "incomplete",
        "content_origin": content_origin,
        "artifact": artifact_record(out, export, context.get("_started_at")),
        "evidence": evidence,
        "verification": checks,
        "change_log": changes,
        "missing_information": missing,
        "uncertainty": uncertainty,
        "sources": sources,
        "constraints": context["constraints"],
    }
    for key, filename in (("template", "template.json"), ("layout_map", "layout_map.json"), ("outline", "outline.json"), ("pages", "pages.json"), ("export_record", "export.json")):
        path = out / filename
        if path.is_file() and (context.get("_started_at") is None or path.stat().st_mtime >= context["_started_at"] - 0.02):
            result[key] = filename
    contract_missing = mirror_contract(result, context["contract_fields"], out, export, sources)
    existing_fields = {item.get("field") for item in missing}
    for item in contract_missing:
        if item["field"] not in existing_fields:
            missing.append(item)
    result["missing_information"] = missing

    def propagate_final_values() -> None:
        for field in context["contract_fields"]:
            key = field["key"]
            lower = key.lower()
            definition = field.get("definition")
            if "status" in lower:
                result[key] = _coerce_contract_value(result["case_status"], definition, "status")
            elif "summary" in lower or "description" in lower:
                summary = f"{result['case_status']}: editable presentation and source-linked verification records"
                result[key] = _coerce_contract_value(summary, definition, "summary")
            elif "missing" in lower:
                result[key] = _coerce_contract_value(missing, definition, "missing")
            elif "uncertain" in lower:
                result[key] = _coerce_contract_value(result["uncertainty"], definition, "uncertainty")

    checks.append({"check": "editable PPTX artifact available", "result": "pass" if result["artifact"].get("editable_source") else "fail", "detail": result["artifact"].get("editable_source") or "no current-run deck.pptx"})
    result["verification"] = checks
    failed_checks = [check for check in checks if check.get("result") == "fail"]
    hard_missing = list(context["missing_information"]) + [item for item in contract_missing if item.get("blocking", True)]
    if context["parse"]["status"] == "failed":
        result["case_status"] = "failed"
    elif hard_missing:
        result["case_status"] = "blocked"
    elif failed_checks:
        result["case_status"] = "incomplete"
    else:
        result["case_status"] = "complete"
    propagate_final_values()
    type_mismatches = [field["key"] for field in context["contract_fields"] if field["key"] in result and not _matches_contract_type(result[field["key"]], field.get("definition"))]
    missing_keys = [field["key"] for field in context["contract_fields"] if field["key"] not in result]
    contract_check = {"check": "original output_contract keys mirrored with declared types", "result": "pass" if not type_mismatches and not missing_keys else "fail", "detail": {"fields": len(context["contract_fields"]), "missing_keys": missing_keys, "type_mismatches": type_mismatches}}
    checks.append(contract_check)
    result["verification"] = checks
    if contract_check["result"] == "fail" and result["case_status"] == "complete":
        result["case_status"] = "incomplete"
        propagate_final_values()
    write_json(out / "evidence_map.json", evidence)
    write_json(out / "verification.json", checks)
    write_json(out / "change_log.json", changes)
    write_json(out / "uncertainty.json", uncertainty)
    write_json(out / "missing_information.json", missing)
    write_json(out / "result.json", result)
    return result


def finalize_early(context: dict[str, Any], out: Path) -> dict[str, Any]:
    result = initial_result(context, out)
    checks = [
        {"check": "case input discovery", "result": "pass" if not context["missing_information"] else "fail", "detail": context["missing_information"] or "required case, template and source inputs discovered"},
        {"check": "prepare-only stage", "result": "fail", "detail": "Awaiting agent-authored outline and full rendering; this is an intentional partial result"},
    ]
    result["verification"] = checks
    result["uncertainty"] = [{"reason": "Prepare-only run does not certify a completed presentation"}]
    mirror_contract(result, context["contract_fields"], out, None, [])
    result["case_status"] = "blocked" if context["missing_information"] else "incomplete"
    for field in context["contract_fields"]:
        key = field["key"]
        lower = key.lower()
        definition = field.get("definition")
        if "status" in lower:
            result[key] = _coerce_contract_value(result["case_status"], definition, "status")
        elif "summary" in lower or "description" in lower:
            result[key] = _coerce_contract_value(f"{result['case_status']}: preparation or input validation is incomplete", definition, "summary")
        elif "missing" in lower:
            result[key] = _coerce_contract_value(result["missing_information"], definition, "missing")
        elif "uncertain" in lower:
            result[key] = _coerce_contract_value(result["uncertainty"], definition, "uncertainty")
    write_json(out / "verification.json", checks)
    write_json(out / "result.json", result)
    return result
