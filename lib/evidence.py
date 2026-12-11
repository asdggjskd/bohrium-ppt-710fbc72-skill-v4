from __future__ import annotations

import hashlib
import io
import json
import re
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

import fitz
from PIL import Image
from pptx import Presentation

from .caseio import write_json

EXTRACTOR_VERSION = 4


def file_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def source_id_for(path: Path, digest: str) -> str:
    stem = re.sub(r"[^A-Za-z0-9_-]+", "-", path.stem).strip("-") or "source"
    return f"{stem}-{digest[:8]}"


def _pdf_pages(path: Path, source_id: str, work: Path) -> tuple[list[dict[str, Any]], list[str]]:
    pages: list[dict[str, Any]] = []
    notes: list[str] = []
    preview_dir = work / "source_previews" / source_id
    preview_dir.mkdir(parents=True, exist_ok=True)
    with fitz.open(path) as doc:
        for page_index, page in enumerate(doc):
            raw = page.get_text("dict", sort=True)
            images = []
            for block in raw.get("blocks", []):
                if block.get("type") == 1:
                    images.append({"bbox": [round(float(v), 3) for v in block.get("bbox", (0, 0, 0, 0))], "width": block.get("width"), "height": block.get("height")})
            page_number = page_index + 1
            pages.append({
                "source_id": source_id,
                "source_type": "pdf",
                "page": page_number,
                "width_pt": float(page.rect.width),
                "height_pt": float(page.rect.height),
                "text": page.get_text("text", sort=True),
                "image_blocks": images,
                "preview": str(preview_dir / f"page-{page_number:03d}.png") if page_index < 60 else None,
            })
            if page_index < 60:
                page.get_pixmap(matrix=fitz.Matrix(1, 1), alpha=False).save(preview_dir / f"page-{page_number:03d}.png")
        if len(doc) > 60:
            notes.append(f"Source previews limited to first 60 pages for {path.name}; text remains complete")
    return pages, notes


def _shape_bbox(shape: Any) -> list[float] | None:
    try:
        values = [int(getattr(shape, key)) for key in ("left", "top", "width", "height")]
        if values[2] <= 0 or values[3] <= 0:
            return None
        return [round(values[0] / 12700.0, 3), round(values[1] / 12700.0, 3), round((values[0] + values[2]) / 12700.0, 3), round((values[1] + values[3]) / 12700.0, 3)]
    except Exception:
        return None


def _group_text(shape: Any) -> list[str]:
    texts = []
    if getattr(shape, "has_text_frame", False) and shape.text_frame.text.strip():
        texts.append(shape.text_frame.text)
    if getattr(shape, "has_table", False):
        texts.extend("\t".join(cell.text for cell in row.cells) for row in shape.table.rows)
    if hasattr(shape, "shapes"):
        for child in shape.shapes:
            texts.extend(_group_text(child))
    return texts


def _pptx_pages(path: Path, source_id: str, work: Path) -> list[dict[str, Any]]:
    prs = Presentation(path)
    pages = []
    asset_dir = work / "source_assets" / source_id
    for index, slide in enumerate(prs.slides, start=1):
        texts: list[str] = []
        image_blocks = []
        shapes = []
        for shape_index, shape in enumerate(slide.shapes, start=1):
            shape_type = getattr(getattr(shape, "shape_type", None), "name", str(getattr(shape, "shape_type", "")))
            placeholder_type = getattr(getattr(getattr(shape, "placeholder_format", None), "type", None), "name", "") if getattr(shape, "is_placeholder", False) else ""
            bbox = _shape_bbox(shape)
            shape_texts = _group_text(shape)
            texts.extend(shape_texts)
            kind = None
            if getattr(shape, "has_chart", False):
                kind = "chart"
            elif getattr(shape, "has_table", False):
                kind = "table"
            elif shape_type == "GROUP":
                kind = "group"
            elif shape_type == "GRAPHIC_FRAME":
                kind = "graphic_frame"
            elif shape_type == "EMBEDDED_OLE_OBJECT":
                kind = "embedded_ole"
            shape_record = {"shape_index": shape_index, "name": shape.name, "shape_type": shape_type, "placeholder_type": placeholder_type or None, "bbox": bbox, "text": "\n".join(shape_texts), "graphic_kind": kind}
            shapes.append(shape_record)
            is_picture = shape_type in {"PICTURE", "LINKED_PICTURE"} or placeholder_type == "PICTURE"
            if bbox is None or not (is_picture or kind):
                continue
            block = {"bbox": bbox, "shape_index": shape_index, "kind": "picture" if is_picture else kind}
            if is_picture:
                try:
                    blob = shape.image.blob
                    with Image.open(io.BytesIO(blob)) as source_image:
                        source_image.load()
                        if source_image.mode in {"RGBA", "LA"}:
                            rgba = source_image.convert("RGBA")
                            flattened = Image.new("RGBA", rgba.size, "white")
                            flattened.alpha_composite(rgba)
                            converted = flattened.convert("RGB")
                        else:
                            converted = source_image.convert("RGB")
                        asset_dir.mkdir(parents=True, exist_ok=True)
                        asset = asset_dir / f"slide-{index:03d}-shape-{shape_index:03d}.png"
                        converted.save(asset, format="PNG", optimize=True)
                        width_px, height_px = converted.size
                    block.update({"width": width_px, "height": height_px, "asset": str(asset)})
                    shape_record["asset"] = str(asset)
                except Exception as exc:
                    block["asset_error"] = str(exc)
            image_blocks.append(block)
        title_shape = getattr(slide.shapes, "title", None)
        title = title_shape.text.strip() if title_shape is not None and getattr(title_shape, "has_text_frame", False) else ""
        slide_text = "\n".join(texts)
        try:
            notes = slide.notes_slide.notes_text_frame.text.strip()
        except Exception:
            notes = ""
        pages.append({
            "source_id": source_id,
            "source_type": "pptx",
            "page": index,
            "width_pt": float(prs.slide_width) / 12700.0,
            "height_pt": float(prs.slide_height) / 12700.0,
            "title": title,
            "slide_text": slide_text,
            "notes": notes,
            "text": slide_text + (("\nSpeaker notes:\n" + notes) if notes else ""),
            "image_blocks": image_blocks,
            "shapes": shapes,
            "preview": None,
        })
    return pages


def _render_starting_deck(path: Path, source_id: str, pages: list[dict[str, Any]], work: Path) -> tuple[dict[str, Any], list[str]]:
    from .export import office_pdf

    render_dir = work / "source_renders" / source_id
    pdf_path = render_dir / "source.pdf"
    record = office_pdf(path, pdf_path, work / "source-office-runtime")
    notes = []
    if record.get("real_pptx_render"):
        with fitz.open(pdf_path) as doc:
            record["page_count"] = len(doc)
            if len(doc) != len(pages):
                notes.append(f"Starting deck render has {len(doc)} pages but PPTX parsing found {len(pages)}")
            for index, pdf_page in enumerate(doc):
                if index >= len(pages) or index >= 60:
                    break
                preview = render_dir / f"page-{index + 1:03d}.png"
                pdf_page.get_pixmap(matrix=fitz.Matrix(110 / 72.0, 110 / 72.0), alpha=False).save(preview)
                pages[index]["preview"] = str(preview)
                pages[index]["render_width_pt"] = float(pdf_page.rect.width)
                pages[index]["render_height_pt"] = float(pdf_page.rect.height)
    else:
        notes.append(f"Starting deck {path.name}: no real source render; native chart/table/group reuse is unavailable, though text and extracted pictures remain usable")
    write_json(work / "source_deck_render.json", record)
    return record, notes


def _docx_text(path: Path) -> str:
    with zipfile.ZipFile(path) as archive:
        root = ET.fromstring(archive.read("word/document.xml"))
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    paragraphs = []
    for paragraph in root.findall(".//w:p", ns):
        text = "".join(node.text or "" for node in paragraph.findall(".//w:t", ns))
        if text:
            paragraphs.append(text)
    return "\n".join(paragraphs)


def _cached_sources(paths: list[Path], work: Path, out: Path, starting_deck: Path | None) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[str]] | None:
    pages_path = work / "source_pages.json"
    manifest_path = out / "sources.json"
    if not pages_path.is_file() or not manifest_path.is_file():
        return None
    try:
        cached_pages = json.loads(pages_path.read_text(encoding="utf-8"))
        cached_manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        if not isinstance(cached_pages, list) or not isinstance(cached_manifest, list) or len(cached_manifest) != len(paths):
            return None
        if any(item.get("extractor_version") != EXTRACTOR_VERSION for item in cached_manifest):
            return None
        by_file = {str(Path(item["file"]).resolve()): item for item in cached_manifest}
        for path in paths:
            entry = by_file.get(str(path.resolve()))
            expected_start = starting_deck is not None and path.resolve() == starting_deck.resolve()
            if entry is None or entry.get("sha256") != file_sha256(path) or bool(entry.get("is_starting_deck")) != expected_start:
                return None
        for entry in cached_manifest:
            if any(not Path(asset["asset"]).is_file() for asset in entry.get("visual_assets", [])):
                return None
            source_render = entry.get("source_render") or {}
            if source_render.get("real_pptx_render") and not Path(source_render.get("pdf", "")).is_file():
                return None
        if any(page.get("preview") and not Path(page["preview"]).is_file() for page in cached_pages):
            return None
        cached_ids = {item.get("source_id") for item in cached_manifest}
        if not cached_pages or any(item.get("source_id") not in cached_ids or not isinstance(item.get("text"), str) for item in cached_pages):
            return None
        notes = [f"{Path(item['file']).name}: {item.get('reason', 'cached source was not fully readable')}" for item in cached_manifest if item.get("status") != "ok"]
        notes.extend(f"{Path(item['file']).name}: cached starting-deck render is unavailable; native graphics cannot be certified" for item in cached_manifest if item.get("is_starting_deck") and item.get("source_render") and not item["source_render"].get("real_pptx_render"))
        return cached_pages, cached_manifest, notes
    except Exception:
        return None


def extract_sources(paths: list[Path], work: Path, out: Path, starting_deck: Path | None = None) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[str]]:
    cached = _cached_sources(paths, work, out, starting_deck)
    if cached is not None:
        write_json(work / "source_cache.json", {"hit": True, "extractor_version": EXTRACTOR_VERSION, "source_count": len(cached[1]), "validation": "current file SHA-256 and extractor version match every cached source"})
        return cached
    all_pages: list[dict[str, Any]] = []
    manifest: list[dict[str, Any]] = []
    notes: list[str] = []
    for path in paths:
        digest = file_sha256(path)
        source_id = source_id_for(path, digest)
        suffix = path.suffix.lower()
        entry: dict[str, Any] = {"source_id": source_id, "file": str(path), "sha256": digest, "type": suffix.lstrip("."), "extractor_version": EXTRACTOR_VERSION}
        try:
            if suffix == ".pdf":
                pages, source_notes = _pdf_pages(path, source_id, work)
                notes.extend(source_notes)
            elif suffix == ".pptx":
                pages = _pptx_pages(path, source_id, work)
                if pages:
                    entry["slide_size_pt"] = [pages[0]["width_pt"], pages[0]["height_pt"]]
                if starting_deck is not None and path.resolve() == starting_deck.resolve():
                    entry["is_starting_deck"] = True
                    for page in pages:
                        page["is_starting_deck"] = True
                    if any(page.get("slide_text", "").strip() or page.get("notes", "").strip() or page.get("image_blocks") for page in pages):
                        render_record, render_notes = _render_starting_deck(path, source_id, pages, work)
                        entry["source_render"] = render_record
                        notes.extend(render_notes)
            else:
                if suffix == ".docx":
                    text = _docx_text(path)
                else:
                    text = path.read_text(encoding="utf-8-sig", errors="replace")
                text_pages = text.split("\f")
                pages = [{
                    "source_id": source_id,
                    "source_type": suffix.lstrip("."),
                    "page": index,
                    "width_pt": None,
                    "height_pt": None,
                    "text": text,
                    "image_blocks": [],
                    "preview": None,
                } for index, text in enumerate(text_pages, start=1)]
            all_pages.extend(pages)
            entry["visual_assets"] = [dict(block, page=page["page"]) for page in pages for block in page.get("image_blocks", []) if block.get("asset")]
            entry["page_count"] = len(pages)
            entry["characters"] = sum(len(page["text"]) for page in pages)
            entry["status"] = "ok" if entry["characters"] > 0 else "partial"
            if entry["characters"] == 0:
                entry["reason"] = "No extractable text; scanned/image-only input requires OCR and cannot support verbatim evidence in this run"
                notes.append(f"{path.name}: {entry['reason']}")
        except Exception as exc:
            entry["status"] = "failed"
            entry["reason"] = str(exc)
            notes.append(f"Could not extract {path}: {exc}")
        manifest.append(entry)
    write_json(work / "source_pages.json", all_pages)
    write_json(out / "sources.json", manifest)
    write_json(work / "source_cache.json", {"hit": False, "extractor_version": EXTRACTOR_VERSION, "source_count": len(manifest), "validation": "sources were extracted because no hash-and-version-valid preparation cache was available"})
    return all_pages, manifest, notes


def source_index(pages: list[dict[str, Any]]) -> dict[tuple[str, int], dict[str, Any]]:
    return {(page["source_id"], int(page["page"])): page for page in pages}


def flatten_evidence(slides: list[dict[str, Any]]) -> list[dict[str, Any]]:
    flattened = []
    for slide_index, slide in enumerate(slides, start=1):
        for evidence_index, evidence in enumerate(slide.get("evidence", []), start=1):
            item = dict(evidence) if isinstance(evidence, dict) else {"quote": None, "invalid_reason": "evidence item is not an object"}
            item.update({
                "slide": slide_index,
                "evidence_id": f"s{slide_index:02d}-e{evidence_index:02d}",
                "claim": slide.get("claim", ""),
            })
            flattened.append(item)
    return flattened


NUMBER_PATTERN = r"(?<![A-Za-z])[-+]?\d[\d,]*(?:\.\d+)?(?:%|\s?(?:pt|px|nm|mm|cm|mM|μM|µM|ms|s|K|k|Hz|eV))?(?![A-Za-z])"
STOPWORDS = {"the", "a", "an", "and", "or", "of", "to", "in", "on", "for", "with", "without", "by", "is", "are", "was", "were", "be", "been", "being", "this", "that", "these", "those", "it", "its", "as", "at", "from", "into", "than", "then", "their", "his", "her", "has", "have", "had", "does", "do", "did", "can", "could", "would", "should", "may", "might", "not", "no", "all", "each", "per"}


def _numbers(text: str) -> list[str]:
    return [re.sub(r"[\s,]+", "", item).lower() for item in re.findall(NUMBER_PATTERN, text)]


def _content_tokens(text: str) -> set[str]:
    tokens = set()
    for token in re.findall(r"[A-Za-z][A-Za-z0-9_-]{2,}|[\u4e00-\u9fff]", text.lower()):
        if token in STOPWORDS:
            continue
        if token.endswith("ies") and len(token) > 5:
            token = token[:-3] + "y"
        elif token.endswith("ing") and len(token) > 6:
            token = token[:-3]
        elif token.endswith("s") and len(token) > 3:
            token = token[:-1]
        tokens.add(token)
    return tokens


def _lexical_support(text: str, quotes: str) -> tuple[float, list[str]]:
    claim_tokens = _content_tokens(text)
    quote_tokens = _content_tokens(quotes)
    if not claim_tokens:
        return 1.0, []
    missing = sorted(token for token in claim_tokens if token not in quote_tokens)
    coverage = 1.0 - len(missing) / len(claim_tokens)
    return coverage, missing


def validate_evidence(slides: list[dict[str, Any]], pages: list[dict[str, Any]]) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    index = source_index(pages)
    flattened = flatten_evidence(slides)
    checks: list[dict[str, Any]] = []
    for item in flattened:
        evidence_id = item["evidence_id"]
        try:
            page_number = int(item.get("page", 0) or 0)
        except (TypeError, ValueError):
            page_number = 0
        key = (item.get("source_id", ""), page_number)
        page = index.get(key)
        quote = item.get("quote")
        if page is None:
            checks.append({"check": f"evidence locator {evidence_id}", "result": "fail", "detail": "source_id/page not found or invalid"})
            continue
        hit = isinstance(quote, str) and bool(quote.strip()) and quote in page["text"]
        checks.append({
            "check": f"verbatim evidence {evidence_id}",
            "result": "pass" if hit else "fail",
            "detail": "exact substring match" if hit else "quote is not an exact substring of the cited source page",
        })
    for slide_index, slide in enumerate(slides, start=1):
        slide_evidence = [item for item in flattened if item["slide"] == slide_index]
        checks.append({
            "check": f"slide {slide_index} evidence coverage",
            "result": "pass" if slide_evidence else "fail",
            "detail": f"{len(slide_evidence)} evidence item(s)",
        })
        quotes = " ".join(str(item.get("quote", "")) for item in slide_evidence)
        quote_numbers = set(_numbers(quotes))
        visible_texts = [("title", str(slide.get("title", ""))), ("claim", str(slide.get("claim", "")))] + [(f"bullet {index}", str(text)) for index, text in enumerate(slide.get("bullets", []), start=1)]
        visual = slide.get("visual") or {}
        caption = str(visual.get("caption") or visual.get("figure") or visual.get("table") or "").strip()
        if caption:
            visible_texts.append(("visible caption", caption))
        missing_numbers = [{"text": label, "numbers": [number for number in _numbers(text) if number not in quote_numbers]} for label, text in visible_texts]
        missing_numbers = [item for item in missing_numbers if item["numbers"]]
        checks.append({
            "check": f"slide {slide_index} numeric provenance",
            "result": "pass" if not missing_numbers else "fail",
            "detail": "all visible numbers match complete numeric tokens in page evidence" if not missing_numbers else missing_numbers,
        })
        lexical_failures = []
        if slide.get("role") != "cover":
            for label, text in visible_texts[1:]:
                coverage, missing_tokens = _lexical_support(text, quotes)
                if coverage < 0.50:
                    lexical_failures.append({"text": label, "coverage": round(coverage, 3), "missing_tokens": missing_tokens})
        checks.append({
            "check": f"slide {slide_index} claim-evidence lexical support",
            "result": "pass" if not lexical_failures else "warn",
            "detail": "claim and bullet content tokens have at least 0.50 source-quote coverage" if not lexical_failures else lexical_failures,
        })
    checks.append({
        "check": "minimum evidence inventory",
        "result": "pass" if len(flattened) >= max(5, len(slides)) else "fail",
        "detail": f"{len(flattened)} evidence items for {len(slides)} slides",
    })
    return flattened, checks


def _clean(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def _sentences_with_quotes(text: str) -> list[dict[str, str]]:
    sentences = []
    for paragraph in re.split(r"\n\s*\n", text):
        for match in re.finditer(r"[^.!?。！？]{18,}(?:[.!?。！？](?=\s|$)|$)", paragraph, re.DOTALL):
            quote = match.group(0).strip()
            cleaned = _clean(quote)
            if 25 <= len(cleaned) <= 700 and not cleaned.startswith(("{", "[", "---")):
                sentences.append({"text": cleaned, "quote": quote})
    return sentences


def _role_for_text(text: str) -> str:
    lower = text.lower()
    if any(token in lower for token in ("limitation", "limitations", "threats to validity", "局限", "限制")):
        return "limitations"
    if any(token in lower for token in ("conclusion", "conclusions", "结论")):
        return "conclusion"
    if any(token in lower for token in ("method", "methods", "methodology", "experimental", "方法", "实验")):
        return "method"
    if any(token in lower for token in ("result", "results", "evaluation", "结果", "评估")):
        return "result"
    if any(token in lower for token in ("introduction", "research question", "problem", "研究问题", "引言")):
        return "problem"
    return "evidence"


ROLE_HEADINGS = {
    "problem": ("research question", "research aim", "objective", "problem", "introduction", "background", "研究问题", "引言", "背景"),
    "method": ("method", "methods", "materials and methods", "methodology", "experimental", "experiments", "方法", "实验"),
    "result": ("result", "results", "findings", "evaluation", "结果", "评估"),
    "limitations": ("limitation", "limitations", "threats to validity", "局限", "限制"),
    "conclusion": ("conclusion", "conclusions", "结论"),
}


def _heading_pattern(role: str) -> str:
    suffix = r"(?:\s+(?:and|&)\s+[A-Za-z][A-Za-z -]{1,30})?" if role in {"problem", "method", "result", "limitations", "conclusion"} else ""
    return r"(?im)^\s*(?:#{1,6}\s*)?(?:\d+(?:\.\d+)*[.)]?\s+)?(?:" + "|".join(re.escape(item) for item in ROLE_HEADINGS[role]) + r")" + suffix + r"\s*:?\s*$"


def _page_supports_role(page: dict[str, Any], role: str) -> bool:
    return bool(re.search(_heading_pattern(role), page["text"]))


def _sentences_for_role(page: dict[str, Any], role: str) -> list[dict[str, str]]:
    text = page["text"]
    heading = re.search(_heading_pattern(role), text)
    if heading:
        remaining = text[heading.end():]
        next_headings = []
        for other_role in ROLE_HEADINGS:
            if other_role == role:
                continue
            match = re.search(_heading_pattern(other_role), remaining)
            if match:
                next_headings.append(match.start())
        segment = remaining[:min(next_headings)] if next_headings else remaining
        sentences = _sentences_with_quotes(segment)
        if sentences:
            return sentences
    return _sentences_with_quotes(text)


def substantive_visuals(page: dict[str, Any]) -> list[dict[str, Any]]:
    width, height = page.get("width_pt"), page.get("height_pt")
    if not width or not height:
        return []
    candidates = []
    for block in page.get("image_blocks", []):
        bbox = block.get("bbox", [])
        if len(bbox) != 4:
            continue
        visual_width, visual_height = float(bbox[2]) - float(bbox[0]), float(bbox[3]) - float(bbox[1])
        area = max(0.0, visual_width) * max(0.0, visual_height)
        if visual_width >= 50 and visual_height >= 40 and area / (float(width) * float(height)) >= 0.05:
            candidates.append(block)
    return candidates


def substantive_visual(page: dict[str, Any]) -> dict[str, Any] | None:
    candidates = substantive_visuals(page)
    if not candidates:
        return None
    return max(candidates, key=lambda block: (block["bbox"][2] - block["bbox"][0]) * (block["bbox"][3] - block["bbox"][1]))


def visual_uses_substantive_source(visual: dict[str, Any], pages: list[dict[str, Any]]) -> bool:
    page = next((item for item in pages if item.get("source_id") == visual.get("source_id") and int(item.get("page", 0)) == int(visual.get("page", 0))), None)
    if page is None or not page.get("width_pt") or not page.get("height_pt"):
        return False
    rect = visual.get("rect_pt", visual.get("rect"))
    if not isinstance(rect, list) or len(rect) != 4:
        return False
    rect = [float(value) for value in rect]
    used_area = max(0.0, rect[2] - rect[0]) * max(0.0, rect[3] - rect[1])
    if used_area / (float(page["width_pt"]) * float(page["height_pt"])) < 0.05:
        return False
    for block in substantive_visuals(page):
        bbox = [float(value) for value in block["bbox"]]
        intersection = max(0.0, min(rect[2], bbox[2]) - max(rect[0], bbox[0])) * max(0.0, min(rect[3], bbox[3]) - max(rect[1], bbox[1]))
        if intersection / used_area >= 0.80:
            return True
    return False


def build_fallback_outline(pages: list[dict[str, Any]], constraints: dict[str, Any]) -> list[dict[str, Any]]:
    candidates = [page for page in pages if len(_clean(page["text"])) > 40]
    if not candidates:
        return []
    source_counts: dict[str, int] = {}
    for page in candidates:
        source_counts[page["source_id"]] = source_counts.get(page["source_id"], 0) + len(page["text"])
    primary_source = max(source_counts, key=source_counts.get)
    primary = [page for page in candidates if page["source_id"] == primary_source]
    target = constraints.get("slide_count") or min(constraints.get("max_slides") or 8, max(constraints.get("min_slides") or 5, len(primary) + 2))
    role_priority = ["problem", "method", "result", "limitations", "conclusion"]
    if target < 6:
        role_priority = {1: [], 2: ["conclusion"], 3: ["result", "conclusion"], 4: ["problem", "result", "conclusion"], 5: ["problem", "method", "result", "conclusion"]}[target]
    selected: list[tuple[str, dict[str, Any]]] = []
    used: set[tuple[str, int]] = set()
    for role in role_priority:
        match = next((page for page in primary if _page_supports_role(page, role)), None)
        if match:
            selected.append((role, match))
            used.add((match["source_id"], match["page"]))
    for page in primary:
        if len(selected) >= target - 1:
            break
        key = (page["source_id"], page["page"])
        if key not in used:
            selected.append((_role_for_text(page["text"][:2500]), page))
            used.add(key)
    while len(selected) < target - 1:
        selected.append(("evidence", primary[(len(selected)) % len(primary)]))
    selected = selected[:target - 1]
    first = primary[0]
    first_sentences = _sentences_with_quotes(first["text"])
    title_block = re.split(r"\n\s*\n", first["text"], maxsplit=1)[0].strip(" #\t\r\n")
    title_line = title_block or "Source-backed presentation"
    cover_quote = title_line if title_line in first["text"] else (first_sentences[0]["quote"] if first_sentences else first["text"][:160])
    display_title = re.sub(r"^synthetic\s+example\s*[?—–-]\s*", "", _clean(title_line), flags=re.IGNORECASE)
    slides = [{
        "page": 1,
        "role": "cover",
        "title": display_title[:180],
        "claim": "Source-backed academic presentation",
        "bullets": [],
        "notes": "Introduce the source and scope. Fallback outline: verify title and author details against the original material.",
        "evidence": [{"source_id": first["source_id"], "page": first["page"], "quote": cover_quote}],
    }]
    for index, (role, page) in enumerate(selected, start=2):
        sentences = _sentences_for_role(page, role)
        if not sentences:
            quote = page["text"].strip()[:300]
            sentences = [{"text": _clean(quote), "quote": quote}]
        chosen = sentences[:3]
        claim = chosen[0]["text"][:260]
        title = {
            "problem": "Research problem",
            "method": "Method",
            "result": "Source-reported results",
            "limitations": "Limitations",
            "conclusion": "Conclusion",
            "evidence": "Source evidence",
        }.get(role, "Source evidence")
        visual = None
        substantive = substantive_visual(page) if page["source_type"] in {"pdf", "pptx"} else None
        if substantive is not None:
            visual = {"source_id": page["source_id"], "page": page["page"], "rect": substantive["bbox"], "caption": "Source visual; see page evidence"}
        slides.append({
            "page": index,
            "role": role if role in {"problem", "method", "result", "limitations", "conclusion"} else "evidence",
            "title": title,
            "claim": claim,
            "bullets": [sentence["text"][:360] for sentence in chosen[1:]],
            "notes": "Explain the sourced excerpt and its limitation. This deterministic fallback requires scientific review by the Agent.",
            "evidence": [{"source_id": page["source_id"], "page": page["page"], "quote": sentence["quote"]} for sentence in chosen],
            "visual": visual,
        })
    if not any(slide.get("visual") and visual_uses_substantive_source(slide["visual"], pages) for slide in slides):
        visual_candidates = [(page, substantive_visual(page)) for page in pages]
        visual_candidates = [(page, block) for page, block in visual_candidates if block is not None]
        if visual_candidates:
            page, block = max(visual_candidates, key=lambda item: (item[1]["bbox"][2] - item[1]["bbox"][0]) * (item[1]["bbox"][3] - item[1]["bbox"][1]))
            target_slide = next((slide for slide in slides if slide.get("role") == "result"), None) or next((slide for slide in slides if slide.get("role") != "cover"), slides[0])
            target_slide["visual"] = {"source_id": page["source_id"], "page": page["page"], "rect": block["bbox"], "caption": "Source visual; verify its relationship to the page claim"}
    return slides


def build_draft_outline(pages: list[dict[str, Any]], constraints: dict[str, Any]) -> list[dict[str, Any]]:
    """Prefill an editable draft from original slides; never treat it as Agent review."""
    starting = [page for page in pages if page.get("is_starting_deck") and (page.get("slide_text", "").strip() or page.get("notes", "").strip() or page.get("image_blocks"))]
    if not starting:
        return build_fallback_outline(pages, constraints)
    slides = []
    for page in starting:
        slide_text = str(page.get("slide_text") or page.get("text") or "").strip()
        title = str(page.get("title") or "").strip()
        parts = [part.strip() for part in slide_text.splitlines() if part.strip()]
        if title and parts and parts[0] == title:
            parts = parts[1:]
        if not title:
            title = parts[0][:180] if parts else f"Source slide {page['page']}"
            if parts:
                parts = parts[1:]
        claim = parts[0] if parts else title
        quote = slide_text or str(page.get("text") or title).strip()
        if quote not in str(page.get("text", "")):
            quote = str(page.get("text", "")).strip() or title
        role = "cover" if page["page"] == 1 else _role_for_text(title + "\n" + slide_text)
        block = substantive_visual(page)
        slides.append({
            "page": len(slides) + 1,
            "source_slides": [page["page"]],
            "role": role,
            "title": title,
            "claim": claim,
            "bullets": parts[1:5],
            "notes": str(page.get("notes") or "").strip() or f"Draft from original slide {page['page']}: verify the scientific narrative, audience fit and speaking sequence.",
            "evidence": [{"source_id": page["source_id"], "page": page["page"], "quote": quote}],
            "visual": {"source_id": page["source_id"], "page": page["page"], "shape_index": block.get("shape_index"), "rect": block["bbox"], "caption": "Original source visual"} if block else None,
        })
    return slides


def load_agent_outline(work: Path) -> tuple[list[dict[str, Any]] | None, str | None]:
    path = work / "outline.json"
    if not path.exists():
        return None, None
    try:
        data = json.loads(path.read_text(encoding="utf-8-sig"))
        slides = data.get("slides") if isinstance(data, dict) else data
        if not isinstance(slides, list) or not slides:
            raise ValueError("outline.json must contain a non-empty slides array")
        normalized = []
        for index, slide in enumerate(slides, start=1):
            if not isinstance(slide, dict):
                raise ValueError(f"slide {index} is not an object")
            item = dict(slide)
            item["page"] = index
            item.setdefault("role", "evidence")
            allowed_roles = {"cover", "problem", "method", "result", "limitations", "conclusion", "section", "evidence"}
            if item["role"] not in allowed_roles:
                raise ValueError(f"slide {index} has an unknown role")
            layout = item.get("layout")
            if layout is not None and (not isinstance(layout, str) or not layout.strip()):
                raise ValueError(f"slide {index} layout must be a non-empty string or null")
            raw_sources = item.get("source_slides", [])
            if not isinstance(raw_sources, list) or any(isinstance(value, bool) or not isinstance(value, int) or value < 1 for value in raw_sources):
                raise ValueError(f"slide {index} source_slides must contain positive integers")
            item["source_slides"] = list(dict.fromkeys(raw_sources))
            raw_roles = item.get("roles")
            if raw_roles is not None and (not isinstance(raw_roles, list) or any(value not in allowed_roles for value in raw_roles)):
                raise ValueError(f"slide {index} roles must be an array of known role names")
            item["title"] = str(item.get("title", "")).strip()
            item["claim"] = str(item.get("claim", "")).strip()
            item["notes"] = str(item.get("notes", "")).strip()
            raw_bullets = item.get("bullets", [])
            if not isinstance(raw_bullets, list):
                raise ValueError(f"slide {index} bullets must be an array")
            item["bullets"] = [str(bullet).strip() for bullet in raw_bullets if str(bullet).strip()]
            if len(item["bullets"]) > 6:
                raise ValueError(f"slide {index} exceeds the six-bullet schema limit")
            raw_evidence = item.get("evidence", [])
            if not isinstance(raw_evidence, list):
                raise ValueError(f"slide {index} evidence must be an array")
            for evidence in raw_evidence:
                if not isinstance(evidence, dict) or not isinstance(evidence.get("source_id"), str) or not isinstance(evidence.get("quote"), str) or not evidence["quote"].strip():
                    raise ValueError(f"slide {index} has an invalid evidence object or quote")
                if isinstance(evidence.get("page"), bool) or not isinstance(evidence.get("page"), int) or evidence["page"] < 1:
                    raise ValueError(f"slide {index} has a non-integer evidence page")
            item["evidence"] = raw_evidence
            if item.get("visual") is not None:
                visual = item["visual"]
                if not isinstance(visual, dict) or not isinstance(visual.get("source_id"), str) or not isinstance(visual.get("page"), int) or not isinstance(visual.get("rect"), list) or len(visual["rect"]) != 4 or not all(isinstance(value, (int, float)) and not isinstance(value, bool) for value in visual["rect"]):
                    raise ValueError(f"slide {index} has an invalid visual locator")
                if visual.get("shape_index") is not None and (isinstance(visual["shape_index"], bool) or not isinstance(visual["shape_index"], int) or visual["shape_index"] < 1):
                    raise ValueError(f"slide {index} visual shape_index must be a positive integer")
            raw_exclusions = item.get("visual_exclusions", [])
            if not isinstance(raw_exclusions, list):
                raise ValueError(f"slide {index} visual_exclusions must be an array")
            for exclusion in raw_exclusions:
                if not isinstance(exclusion, dict) or not isinstance(exclusion.get("source_id"), str) or not isinstance(exclusion.get("page"), int) or not isinstance(exclusion.get("rect"), list) or len(exclusion["rect"]) != 4 or not all(isinstance(value, (int, float)) and not isinstance(value, bool) for value in exclusion["rect"]) or not str(exclusion.get("reason", "")).strip():
                    raise ValueError(f"slide {index} has an invalid visual exclusion; source_id, page, rect and reason are required")
            item["visual_exclusions"] = raw_exclusions
            if not item["title"] or not item["claim"]:
                raise ValueError(f"slide {index} lacks title or claim")
            normalized.append(item)
        return normalized, "agent_authored"
    except Exception as exc:
        return None, f"Invalid agent outline: {exc}"
