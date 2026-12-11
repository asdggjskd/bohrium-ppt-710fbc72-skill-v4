#!/usr/bin/env python3
from __future__ import annotations

import argparse
import json
import time
import traceback
from pathlib import Path
from typing import Any

from lib.caseio import discover_case, portable_inventory, write_json
from lib.deck import build_deck
from lib.evidence import build_draft_outline, build_fallback_outline, extract_sources, load_agent_outline, validate_evidence
from lib.export import export_deck
from lib.fonts import resolve_font
from lib.layout_preview import write_layout_preview
from lib.runtime import save_probe
from lib.template import audit_saved_deck, inspect_template
from lib.verify import _coerce_contract_value, content_checks, finalize_early, finalize_result, source_mapping_audit


def _theme_font(template: dict[str, Any], constraints: dict[str, Any]) -> str | None:
    if not template.get("themes"):
        return None
    fonts = template["themes"][0].get("fonts", {})
    language = str(constraints.get("language") or "").lower()
    if any(token in language for token in ("zh", "chinese", "中文")) and fonts.get("minorFont_ea"):
        return fonts["minorFont_ea"]
    return fonts.get("minorFont_latin") or fonts.get("majorFont_latin") or fonts.get("majorFont_ea")


def _requirements(context: dict[str, Any], source_pages: list[dict[str, Any]], layout_map: dict[str, Any]) -> dict[str, Any]:
    return {
        "instruction": "Agent authors work/outline.json from actual sources; do not treat this requirements file as scientific content.",
        "constraints": context["constraints"],
        "task_text": context["task_text"],
        "required_output_keys": [field["key"] for field in context["contract_fields"]],
        "layouts": [{"name": item["name"], "global_index": item["global_index"], "placeholders": [{"idx": ph["idx"], "type": ph["type"], "expected": ph["expected"]} for ph in item["placeholders"]]} for item in layout_map["layouts"]],
        "sources": [{"source_id": page["source_id"], "page": page["page"], "source_type": page["source_type"], "is_starting_deck": bool(page.get("is_starting_deck")), "title": page.get("title", ""), "slide_text": page.get("slide_text", ""), "notes": page.get("notes", ""), "width_pt": page["width_pt"], "height_pt": page["height_pt"], "image_blocks": page["image_blocks"], "preview": page["preview"]} for page in source_pages],
        "full_source_text": "source_pages.json in the same work directory as this requirements file",
        "draft_outline": "outline.draft.json is a prefilled starting-deck/source draft; revise it into outline.json and do not submit it unchanged as Agent review",
        "mapping_rule": "For every adapted slide, preserve source_slides as original starting-deck slide numbers; use multiple numbers when slides are merged",
        "visual_exclusion_rule": "For every substantive original visual not carried forward, add visual_exclusions with source_id, page, rect and a concrete reason",
        "evidence_rule": "quote must be an exact substring of the cited source page; every visible number must occur in that slide's evidence quotes",
    }


def _failure(context: dict[str, Any], out: Path, slides: list[dict[str, Any]], pages: list[dict[str, Any]], source_pages: list[dict[str, Any]], sources: list[dict[str, Any]], exc: Exception, start: float) -> dict[str, Any]:
    error_record = {"type": type(exc).__name__, "reason": str(exc), "traceback": traceback.format_exc(limit=12)}
    write_json(out / "runtime_error.json", error_record)
    try:
        evidence = validate_evidence(slides, source_pages)[0] if slides else []
    except Exception as validation_exc:
        evidence = []
        error_record["evidence_validation_error"] = str(validation_exc)
        write_json(out / "runtime_error.json", error_record)
    export = {"real_pptx_render": False, "pdf": None, "previews": [], "checks": [], "renderer": "not_run"}
    checks = [{"check": "runtime stage completed", "result": "fail", "detail": error_record}]
    result = finalize_result(context, out, slides, pages, evidence, checks, [], [{"reason": "Runtime stopped before all artifacts could be certified"}], export, sources, "partial_after_runtime_error")
    result["case_status"] = "failed"
    for field in context["contract_fields"]:
        key = field["key"]
        if "status" in key.lower():
            result[key] = _coerce_contract_value("failed", field.get("definition"), "status")
        elif "summary" in key.lower() or "description" in key.lower():
            result[key] = _coerce_contract_value("failed: runtime stopped before all artifacts could be certified", field.get("definition"), "summary")
    result["runtime_seconds"] = round(time.monotonic() - start, 3)
    write_json(out / "result.json", result)
    return result


def run_case(case_path: Path, out: Path, work: Path, prepare_only: bool = False) -> dict[str, Any]:
    start = time.monotonic()
    wall_start = time.time()
    out.mkdir(parents=True, exist_ok=True)
    work.mkdir(parents=True, exist_ok=True)
    save_probe(out)
    context = discover_case(case_path)
    context["_started_at"] = wall_start
    write_json(out / "case_brief.json", portable_inventory(context))
    write_json(work / "input_inventory.json", portable_inventory(context))
    finalize_early(context, out)
    source_pages: list[dict[str, Any]] = []
    sources: list[dict[str, Any]] = []
    slides: list[dict[str, Any]] = []
    pages: list[dict[str, Any]] = []
    try:
        if context["missing_information"]:
            result = finalize_early(context, out)
            result["runtime_seconds"] = round(time.monotonic() - start, 3)
            write_json(out / "result.json", result)
            return result
        source_pages, sources, source_notes = extract_sources(context["sources"], work, out, context.get("starting_deck"))
        context["parse"]["notes"].extend(source_notes)
        if source_notes:
            context["parse"]["status"] = "partial"
        if not any(item.get("status") == "ok" and item.get("characters", 0) > 0 for item in sources):
            context["missing_information"].append({"field": "research_material", "reason": "No source yielded extractable text"})
            result = finalize_early(context, out)
            result["runtime_seconds"] = round(time.monotonic() - start, 3)
            write_json(out / "result.json", result)
            return result
        prs, template, layout_map = inspect_template(context["template"])
        write_json(out / "template.json", template)
        write_json(out / "layout_map.json", layout_map)
        write_layout_preview(layout_map, out, work)
        write_json(work / "outline_requirements.json", _requirements(context, source_pages, layout_map))
        draft_slides = build_draft_outline(source_pages, context["constraints"])
        write_json(work / "outline.draft.json", {"slides": draft_slides, "status": "draft_requires_agent_review", "target_slide_count": context["constraints"].get("slide_count"), "instruction": "Revise this draft into outline.json; preserve source_slides when adapting original slides, correct roles/order, shorten text, and verify every source quote."})
        preparation_seconds = time.monotonic() - start
        if prepare_only:
            result = finalize_early(context, out)
            result["runtime_seconds"] = round(time.monotonic() - start, 3)
            write_json(out / "result.json", result)
            return result
        agent_slides, outline_status = load_agent_outline(work)
        uncertainty: list[dict[str, Any]] = [{"reason": note} for note in context["parse"]["notes"]]
        outline_error_check = None
        if agent_slides is not None:
            slides = agent_slides
            content_origin = "agent_authored"
            try:
                raw_outline = json.loads((work / "outline.json").read_text(encoding="utf-8-sig"))
                raw_draft = json.loads((work / "outline.draft.json").read_text(encoding="utf-8-sig"))
                outline_items = raw_outline.get("slides") if isinstance(raw_outline, dict) else raw_outline
                if outline_items == raw_draft.get("slides"):
                    content_origin = "unedited_draft"
                    outline_error_check = {"check": "Agent review of prefilled draft", "result": "fail", "detail": "outline.json is identical to outline.draft.json; revise scientific narrative, slide allocation, evidence and source_slides before completion"}
                    uncertainty.append({"reason": "The prefilled draft was submitted without detectable Agent revision"})
            except (OSError, ValueError, TypeError, AttributeError):
                pass
        else:
            slides = build_fallback_outline(source_pages, context["constraints"])
            content_origin = "deterministic_source_excerpt_fallback"
            uncertainty.append({"reason": "Agent-authored outline absent; deterministic source excerpts require scientific narrative review"})
            if outline_status:
                content_origin = "fallback_after_invalid_agent_outline"
                uncertainty.append({"reason": outline_status})
                outline_error_check = {"check": "agent outline parses", "result": "fail", "detail": outline_status}
            else:
                outline_error_check = {"check": "agent-authored scientific narrative", "result": "fail", "detail": "No Agent outline was supplied; deterministic excerpts are a recoverable safety net, not a certified final presentation. Author outline.json and rerun."}
        if not slides:
            raise ValueError("No source-backed slides could be constructed")
        starting_ids = {page["source_id"] for page in source_pages if page.get("is_starting_deck")}
        for slide in slides:
            if slide.get("source_slides"):
                continue
            inferred = [int(item["page"]) for item in slide.get("evidence", []) if item.get("source_id") in starting_ids and isinstance(item.get("page"), int)]
            visual = slide.get("visual") or {}
            if visual.get("source_id") in starting_ids and isinstance(visual.get("page"), int):
                inferred.append(visual["page"])
            slide["source_slides"] = list(dict.fromkeys(inferred))
        theme_font = _theme_font(template, context["constraints"])
        font_choice = resolve_font(theme_font)
        write_json(out / "font_resolution.json", font_choice)
        build_started = time.monotonic()
        pages, changes, replacements, fit_records, slides = build_deck(context["template"], slides, layout_map, sources, out, context["constraints"], theme_font)
        build_seconds = time.monotonic() - build_started
        font_records = [page.get("font_resolution", font_choice) for page in pages]
        write_json(out / "font_resolution.json", {"default": font_choice, "slides": font_records})
        write_json(out / "outline.json", {"slides": slides, "content_origin": content_origin})
        evidence, evidence_checks = validate_evidence(slides, source_pages)
        audit, inheritance_checks = audit_saved_deck(out / "deck.pptx", context["template"], layout_map, pages, context["constraints"])
        write_json(out / "template_audit.json", audit)
        export_started = time.monotonic()
        export = export_deck(out / "deck.pptx", out, work, pages, template["slide_size"], theme_font)
        export_seconds = time.monotonic() - export_started
        checks = []
        if outline_error_check:
            checks.append(outline_error_check)
        checks.extend(content_checks(slides, pages, context["constraints"], source_pages))
        checks.extend(evidence_checks)
        checks.extend(inheritance_checks)
        checks.extend(export.get("checks", []))
        source_extraction_ok = all(item.get("status") == "ok" or (item.get("type") == "pptx" and item.get("status") == "partial" and item.get("characters", 0) == 0) for item in sources)
        checks.append({"check": "source extraction", "result": "pass" if source_extraction_ok else "fail", "detail": {"sources": sources, "pptx_exception": "A textless PPTX may remain a structural/picture source when another readable research source supports verbatim evidence; failed PPTX parsing and non-PPTX text failures remain blocking checks"}})
        checks.append({"check": "font discovery and measurement", "result": "pass" if all(item.get("path") for item in font_records) else "fail", "detail": font_records})
        if any(item.get("substitution") for item in font_records):
            changes.append({"file": "deck.pptx", "change": "theme fonts preserved; metric-compatible fonts used only for text measurement", "reason": "requested theme font unavailable in runtime", "font_resolution": font_records})
            uncertainty.append({"reason": "At least one theme font is unavailable for local measurement; inspect PDF font audit for actual renderer substitution", "fonts": font_records})
        if not export.get("real_pptx_render"):
            uncertainty.append({"reason": "No real PPTX-derived PDF could be produced; structural previews are labeled and do not certify Office rendering", "export_error": export.get("export_error")})
        for check in checks:
            if check.get("result") == "warn":
                uncertainty.append({"reason": f"Review warning: {check['check']}", "detail": check.get("detail")})
        rasterized = [page["page"] for page in pages if page.get("visual") and page["visual"].get("editability_limit")]
        if rasterized:
            uncertainty.append({"reason": "Native source graphics were reused as rasterized real-render crops; their internal data series/cells are not editable", "slides": rasterized})
        starting_pages = [page for page in source_pages if page.get("is_starting_deck")]
        mapping_audit = source_mapping_audit(slides, source_pages)
        mapped_original = mapping_audit["mapped_original_slides"]
        original_numbers = [page["page"] for page in starting_pages]
        source_deck_map = {
            "available": bool(starting_pages),
            "starting_source_id": starting_pages[0]["source_id"] if starting_pages else None,
            "original_slide_count": len(starting_pages),
            "output_slides": [{"page": page["page"], "source_slides": page.get("source_slides", []), "title": page.get("title"), "layout": page.get("layout"), "visual_extraction": (page.get("visual") or {}).get("extraction"), "visual_exclusions": page.get("visual_exclusions", [])} for page in pages],
            **mapping_audit,
        }
        write_json(out / "source_deck_map.json", source_deck_map)
        text_coverages = [item["text_token_coverage"] for item in mapping_audit["content_review"] if item["text_token_coverage"] is not None]
        quality_metrics = {
            "scope": "measured properties of this run; not a base-Agent comparison",
            "slides": len(pages), "evidence_items": len(evidence),
            "slides_with_evidence": len({item.get("slide") for item in evidence}),
            "source_visuals": sum(bool(page.get("visual")) for page in pages),
            "starting_deck_mapping_coverage": round(len(set(original_numbers) & set(mapped_original)) / len(original_numbers), 4) if original_numbers else None,
            "mean_original_text_token_coverage": round(sum(text_coverages) / len(text_coverages), 4) if text_coverages else None,
            "layout_replacements": len(replacements), "core_checks_total": len(checks),
            "core_failures": sum(check.get("result") == "fail" for check in checks),
            "core_warnings": sum(check.get("result") == "warn" for check in checks),
            "real_pptx_render": bool(export.get("real_pptx_render")),
            "runtime_seconds": {"prepare": round(preparation_seconds, 3), "build": round(build_seconds, 3), "export_and_verify": round(export_seconds, 3), "total_before_finalization": round(time.monotonic() - start, 3)},
        }
        write_json(out / "quality_metrics.json", quality_metrics)
        changes.append({"file": "result.json", "change": "mirrored original output_contract and recorded verification outcomes", "reason": "runtime contract"})
        result = finalize_result(context, out, slides, pages, evidence, checks, changes, uncertainty, export, sources, content_origin)
        result["runtime_seconds"] = round(time.monotonic() - start, 3)
        result["runtime_breakdown_seconds"] = quality_metrics["runtime_seconds"]
        result["template_audit"] = "template_audit.json"
        result["font_resolution"] = "font_resolution.json"
        result["source_deck_map"] = "source_deck_map.json"
        result["quality_metrics"] = "quality_metrics.json"
        for field in context["contract_fields"]:
            if field["key"].lower() == "runtime_seconds":
                result[field["key"]] = _coerce_contract_value(result["runtime_seconds"], field.get("definition"), "runtime")
        write_json(out / "result.json", result)
        return result
    except Exception as exc:
        return _failure(context, out, slides, pages, source_pages, sources, exc, start)


def main() -> int:
    parser = argparse.ArgumentParser(description="Adapt one research case to a real PPTX master/layout template")
    parser.add_argument("--case", required=True, help="Path to one case.json")
    parser.add_argument("--out", required=True, help="Case output directory")
    parser.add_argument("--work", help="Intermediate directory; default is sibling work directory")
    parser.add_argument("--prepare-only", action="store_true", help="Write input/template/source inventory and an honest partial result")
    args = parser.parse_args()
    out = Path(args.out).resolve()
    work = Path(args.work).resolve() if args.work else out.parent / "work"
    result = run_case(Path(args.case).resolve(), out, work, args.prepare_only)
    print(json.dumps({"case_id": result.get("case_id"), "case_status": result.get("case_status"), "result": str(out / "result.json"), "runtime_seconds": result.get("runtime_seconds")}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
