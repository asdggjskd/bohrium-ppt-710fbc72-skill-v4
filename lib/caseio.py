from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any, Iterator

SOURCE_SUFFIXES = {".pdf", ".pptx", ".md", ".txt", ".docx", ".csv", ".tsv", ".json"}
TEMPLATE_SUFFIXES = {".pptx", ".potx"}
PATH_TOKENS = ("input", "material", "resource", "source", "template", "deck", "paper", "attachment", "file")


def read_json(path: Path) -> Any:
    with path.open("r", encoding="utf-8-sig") as handle:
        return json.load(handle)


def write_json(path: Path, value: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_suffix(path.suffix + ".tmp")
    with temporary.open("w", encoding="utf-8", newline="\n") as handle:
        json.dump(value, handle, ensure_ascii=False, indent=2)
        handle.write("\n")
    temporary.replace(path)


def iter_scalars(value: Any, path: tuple[str, ...] = ()) -> Iterator[tuple[tuple[str, ...], Any]]:
    if isinstance(value, dict):
        for key, child in value.items():
            yield from iter_scalars(child, path + (str(key),))
    elif isinstance(value, list):
        for index, child in enumerate(value):
            yield from iter_scalars(child, path + (str(index),))
    else:
        yield path, value


def contract_fields(contract: Any) -> list[dict[str, Any]]:
    required_names: set[str] = set()
    if isinstance(contract, dict) and isinstance(contract.get("properties"), dict):
        required_names = {str(item) for item in contract.get("required", [])} if isinstance(contract.get("required"), list) else set()
        contract = contract["properties"]
    elif isinstance(contract, dict) and "fields" in contract and isinstance(contract["fields"], (dict, list)):
        contract = contract["fields"]
    fields: list[dict[str, Any]] = []
    if isinstance(contract, dict):
        for key, definition in contract.items():
            if key in {"description", "version", "$schema", "title", "type"}:
                continue
            required = str(key) in required_names if required_names else bool(definition.get("required", True)) if isinstance(definition, dict) else True
            fields.append({"key": str(key), "definition": definition, "required": required})
    elif isinstance(contract, list):
        for item in contract:
            if isinstance(item, str):
                fields.append({"key": item, "definition": {}, "required": True})
            elif isinstance(item, dict):
                key = item.get("key", item.get("name", item.get("field")))
                if key:
                    fields.append({"key": str(key), "definition": item, "required": bool(item.get("required", True))})
    return fields


def _looks_like_file(value: str) -> bool:
    return Path(value).suffix.lower() in SOURCE_SUFFIXES | TEMPLATE_SUFFIXES


def _resolve_file(case_dir: Path, value: str) -> Path:
    candidate = Path(value.strip().strip('"'))
    if not candidate.is_absolute():
        candidate = case_dir / candidate
    return candidate.resolve()


def _classify_pptx(path: Path, key_path: str, inventory: dict[str, Any]) -> None:
    label = (key_path + " " + path.name).lower()
    is_template = any(token in label for token in ("template", "master", "target", "layout", "模板", "母版"))
    is_start = any(token in label for token in ("start", "existing", "source_deck", "input_deck", "原始", "起始"))
    if is_template and inventory["template"] is None:
        inventory["template"] = path
    elif is_start and inventory["starting_deck"] is None:
        inventory["starting_deck"] = path
    elif inventory["template"] is None:
        inventory["template"] = path
    elif inventory["starting_deck"] is None:
        inventory["starting_deck"] = path
    if is_start or inventory["starting_deck"] == path:
        inventory["starting_deck"] = path


def _integer_constraint(value: Any, minimum: int, maximum: int) -> int | None:
    if isinstance(value, bool):
        return None
    try:
        number = int(str(value).strip())
    except (TypeError, ValueError):
        return None
    return number if minimum <= number <= maximum else None


def _float_constraint(value: Any, minimum: float, maximum: float) -> float | None:
    if isinstance(value, bool):
        return None
    try:
        number = float(str(value).strip())
    except (TypeError, ValueError):
        return None
    return number if minimum <= number <= maximum else None


def derive_constraints(case: dict[str, Any], task_text: str) -> dict[str, Any]:
    constraints: dict[str, Any] = {
        "slide_count": None, "min_slides": None, "max_slides": None,
        "time_minutes": None, "min_font_size_pt": None, "audience": None, "language": None,
    }
    exact_slide_keys = {"slide_count", "slides_count", "num_slides", "n_slides", "page_count", "number_of_slides"}
    max_slide_keys = {"slide_limit", "max_slides", "maximum_slides", "max_slide_count"}
    min_slide_keys = {"min_slides", "minimum_slides", "min_slide_count"}
    time_keys = {"time_minutes", "duration_minutes", "presentation_minutes", "talk_minutes", "minutes"}
    font_keys = {"min_font_size_pt", "minimum_font_size_pt", "min_font_pt", "minimum_font_pt", "min_font_size"}
    for path, value in iter_scalars(case):
        if not path or path[0] in {"output_contract", "contract", "contracts"}:
            continue
        key = path[-1].lower()
        if key in exact_slide_keys and constraints["slide_count"] is None:
            constraints["slide_count"] = _integer_constraint(value, 1, 100)
        elif key in max_slide_keys and constraints["max_slides"] is None:
            constraints["max_slides"] = _integer_constraint(value, 1, 100)
        elif key in min_slide_keys and constraints["min_slides"] is None:
            constraints["min_slides"] = _integer_constraint(value, 1, 100)
        elif key in time_keys and constraints["time_minutes"] is None:
            constraints["time_minutes"] = _integer_constraint(value, 1, 600)
        elif key in font_keys and constraints["min_font_size_pt"] is None:
            constraints["min_font_size_pt"] = _float_constraint(value, 6, 96)
        elif key in {"audience", "target_audience"} and isinstance(value, str):
            constraints["audience"] = value
        elif key in {"language", "presentation_language"} and isinstance(value, str):
            constraints["language"] = value
    exact_patterns = [
        r"(?:exactly|produce|create|fixed at)\s*(?:exactly\s*)?(\d{1,2})\s*(?:slides?|pages?)",
        r"(\d{1,2})\s*(?:slides?|pages?)\s*(?:total|exactly|required)",
        r"(?:共|固定为|恰好|页数为)\s*(\d{1,2})\s*(?:页|张)",
    ]
    max_patterns = [
        r"(?:maximum|max|no more than|up to|at most|limited to)\s*(?:of\s*)?(\d{1,2})\s*(?:slides?|pages?)",
        r"(\d{1,2})\s*(?:slides?|pages?)\s*(?:maximum|max)",
        r"(?:不超过|至多|最多)\s*(\d{1,2})\s*(?:页|张)",
    ]
    min_patterns = [r"(?:at least|minimum of|no fewer than)\s*(\d{1,2})\s*(?:slides?|pages?)", r"(?:不少于|至少)\s*(\d{1,2})\s*(?:页|张)"]
    if constraints["slide_count"] is None:
        for pattern in exact_patterns:
            match = re.search(pattern, task_text, re.IGNORECASE)
            if match:
                constraints["slide_count"] = int(match.group(1))
                break
    if constraints["max_slides"] is None:
        for pattern in max_patterns:
            match = re.search(pattern, task_text, re.IGNORECASE)
            if match:
                constraints["max_slides"] = int(match.group(1))
                break
    if constraints["min_slides"] is None:
        for pattern in min_patterns:
            match = re.search(pattern, task_text, re.IGNORECASE)
            if match:
                constraints["min_slides"] = int(match.group(1))
                break
    if constraints["slide_count"] is not None:
        if constraints["min_slides"] is None:
            constraints["min_slides"] = constraints["slide_count"]
        if constraints["max_slides"] is None:
            constraints["max_slides"] = constraints["slide_count"]
    if constraints["time_minutes"] is None:
        match = re.search(r"(\d{1,3})\s*(?:minutes?|mins?|分钟)", task_text, re.IGNORECASE)
        if match:
            constraints["time_minutes"] = int(match.group(1))
    if constraints["min_font_size_pt"] is None:
        match = re.search(r"(?:minimum|min(?:imum)? font|at least|不低于|不小于|最小字号)[^\d]{0,24}(\d{1,2}(?:\.\d+)?)\s*(?:pt|磅|号)?", task_text, re.IGNORECASE)
        if match:
            constraints["min_font_size_pt"] = float(match.group(1))
    return constraints


def discover_case(case_path: Path) -> dict[str, Any]:
    case_path = case_path.resolve()
    case_dir = case_path.parent
    notes: list[str] = []
    missing: list[dict[str, Any]] = []
    try:
        case = read_json(case_path)
        if not isinstance(case, dict):
            raise ValueError("case.json root must be an object")
        parse_status = "ok"
    except Exception as exc:
        return {
            "case": {}, "case_path": case_path, "case_id": "unknown", "task_text": "",
            "contract": {}, "contract_fields": [], "constraints": derive_constraints({}, ""),
            "template": None, "starting_deck": None, "sources": [], "files": [],
            "parse": {"status": "failed", "notes": [f"Cannot parse case.json: {exc}"]},
            "missing_information": [{"field": "case.json", "reason": str(exc)}],
        }
    task_path = case_dir / "task.md"
    if not task_path.exists() and Path("/input/task.md").exists():
        task_path = Path("/input/task.md")
    task_text = task_path.read_text(encoding="utf-8-sig") if task_path.exists() else ""
    if not task_text:
        notes.append("task.md was not found beside case.json or at /input/task.md")
        missing.append({"field": "task.md", "reason": "Required original task instructions are absent or empty"})
    case_id = case.get("case_id", case.get("id"))
    if case_id is None:
        case_id = "unknown"
        missing.append({"field": "case_id", "reason": "Required case identifier is absent"})
    contract = case.get("output_contract", case.get("contract", case.get("contracts")))
    fields = contract_fields(contract)
    if not fields:
        missing.append({"field": "output_contract", "reason": "No output contract fields could be read"})
    if "output_contract" not in case and contract is not None:
        notes.append("Used a legacy contract/contracts key; mirrored its original fields")
    inventory: dict[str, Any] = {"template": None, "starting_deck": None, "sources": [], "files": [], "pptx_candidates": {}}
    seen: set[Path] = set()

    def add_file(path: Path, key_path: str = "") -> None:
        if path == case_path or not path.is_file():
            return
        if path.suffix.lower() not in SOURCE_SUFFIXES | TEMPLATE_SUFFIXES:
            return
        if path.suffix.lower() in TEMPLATE_SUFFIXES:
            inventory["pptx_candidates"].setdefault(path, []).append(key_path)
        if path in seen:
            return
        seen.add(path)
        inventory["files"].append(path)
        if path.suffix.lower() in SOURCE_SUFFIXES and path.name not in {"case.json", "challenge.json", "config.json", "task.md"}:
            inventory["sources"].append(path)

    for path_parts, value in iter_scalars(case):
        if not path_parts or path_parts[0] in {"output_contract", "contract", "contracts"} or not isinstance(value, str):
            continue
        key_path = ".".join(path_parts)
        if _looks_like_file(value):
            resolved = _resolve_file(case_dir, value)
            if resolved.is_file():
                add_file(resolved, key_path)
            elif not any(token in key_path.lower() for token in ("description", "comment", "citation", "doi")):
                missing.append({"field": key_path, "reason": f"Referenced input file does not exist: {value}"})
        else:
            try:
                resolved_dir = _resolve_file(case_dir, value)
            except (OSError, ValueError):
                continue
            if resolved_dir.is_dir() and any(token in key_path.lower() for token in PATH_TOKENS):
                for child in sorted(resolved_dir.rglob("*")):
                    if child.is_file():
                        add_file(child.resolve(), key_path)
    if case_dir.is_dir():
        for child in sorted(case_dir.rglob("*")):
            if child.is_file() and not any(part in {".git", "__pycache__", "work", "output"} for part in child.parts):
                add_file(child.resolve(), "discovered")
    candidates = inventory["pptx_candidates"]

    def candidate_label(path: Path) -> str:
        return (" ".join(candidates[path]) + " " + path.name).lower()

    explicit_templates = [path for path in candidates if any(token in candidate_label(path) for token in ("template", "master", "target", "layout", "模板", "母版"))]
    explicit_starts = [path for path in candidates if any(token in candidate_label(path) for token in ("start", "existing", "source_deck", "input_deck", "原始", "起始"))]
    if explicit_templates:
        inventory["template"] = explicit_templates[0]
    else:
        viable = [path for path in candidates if path not in explicit_starts]
        if len(viable) == 1:
            inventory["template"] = viable[0]
            notes.append("Template role inferred from the sole non-starting PPTX")
        elif viable:
            inventory["template"] = viable[0]
            missing.append({"field": "template_pptx", "reason": "Multiple PPTX files are present but no explicit template/master role can be resolved"})
    if explicit_starts:
        starting_choices = [path for path in explicit_starts if path != inventory["template"]]
        if starting_choices:
            inventory["starting_deck"] = starting_choices[0]
    if inventory["starting_deck"] is None and inventory["template"] is not None:
        remaining = [path for path in candidates if path != inventory["template"]]
        if len(remaining) == 1:
            inventory["starting_deck"] = remaining[0]
        elif len(remaining) > 1:
            inventory["starting_deck"] = remaining[0]
            missing.append({"field": "starting_deck", "reason": "Multiple non-template PPTX files are present but the starting deck is ambiguous"})
        else:
            inventory["starting_deck"] = inventory["template"]
            notes.append("The sole PPTX serves as both template and starting deck")
    inventory.pop("pptx_candidates")
    unique_sources: list[Path] = []
    for path in inventory["sources"]:
        if path.suffix.lower() in TEMPLATE_SUFFIXES and path != inventory["starting_deck"]:
            continue
        unique_sources.append(path)
    inventory["sources"] = unique_sources
    if inventory["template"] is None:
        missing.append({"field": "template_pptx", "reason": "No readable PPTX/POTX template or starting deck was found"})
    if inventory["starting_deck"] is None:
        inventory["starting_deck"] = inventory["template"]
    if not inventory["sources"]:
        missing.append({"field": "research_material", "reason": "No readable research source or starting-deck content was found"})
    constraints = derive_constraints(case, task_text)
    if constraints.get("min_slides") and constraints.get("max_slides") and constraints["min_slides"] > constraints["max_slides"]:
        missing.append({"field": "slide_count", "reason": "Minimum slide count exceeds maximum slide count"})
    if parse_status == "ok" and notes:
        parse_status = "partial"
    return {
        "case": case,
        "case_path": case_path,
        "case_id": case_id,
        "task_text": task_text,
        "contract": contract,
        "contract_fields": fields,
        "constraints": constraints,
        **inventory,
        "parse": {"status": parse_status, "notes": notes},
        "missing_information": missing,
    }


def portable_inventory(context: dict[str, Any]) -> dict[str, Any]:
    return {
        "case_id": context["case_id"],
        "case_file": str(context["case_path"]),
        "constraints": context["constraints"],
        "output_contract_fields": context["contract_fields"],
        "template": str(context["template"]) if context["template"] else None,
        "starting_deck": str(context["starting_deck"]) if context["starting_deck"] else None,
        "sources": [str(path) for path in context["sources"]],
        "parse": context["parse"],
        "missing_information": context["missing_information"],
    }
