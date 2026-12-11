from __future__ import annotations

import os
import re
import shutil
import subprocess
import unicodedata
from pathlib import Path
from typing import Any

import fitz
from PIL import Image, ImageDraw, ImageStat

from .caseio import write_json
from .fonts import resolve_font
from .runtime import find_command


def _normal_text(text: str) -> str:
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", text or "")).replace("•", "")


def _nonblank(path: Path) -> dict[str, Any]:
    try:
        with Image.open(path) as image:
            grayscale = image.convert("L")
            stat = ImageStat.Stat(grayscale)
            return {"file": path.name, "bytes": path.stat().st_size, "size": list(image.size), "stddev": round(stat.stddev[0], 3), "nonblank": path.stat().st_size >= 1024 and stat.stddev[0] > 1.0}
    except Exception as exc:
        return {"file": path.name, "nonblank": False, "reason": str(exc)}


def _render_with_pdftoppm(pdf_path: Path, render_dir: Path, dpi: int) -> tuple[list[Path], dict[str, Any]]:
    command = find_command("pdftoppm")
    if not command:
        return [], {"renderer": "pdftoppm", "status": "missing"}
    for old in render_dir.glob("page-*.png"):
        old.unlink()
    prefix = render_dir / "page"
    try:
        completed = subprocess.run([command, "-png", "-r", str(dpi), str(pdf_path), str(prefix)], capture_output=True, text=True, timeout=240)
        if completed.returncode != 0:
            raise RuntimeError((completed.stderr or completed.stdout)[-1000:])
        generated = sorted(render_dir.glob("page-*.png"), key=lambda path: int(re.search(r"(\d+)$", path.stem).group(1)))
        normalized = []
        for index, source in enumerate(generated, start=1):
            target = render_dir / f"page-{index:02d}.png"
            if source != target:
                source.replace(target)
            normalized.append(target)
        return normalized, {"renderer": "pdftoppm", "status": "ok", "dpi": dpi}
    except Exception as exc:
        return [], {"renderer": "pdftoppm", "status": "failed", "reason": str(exc)}


def _render_with_fitz(pdf_path: Path, render_dir: Path, dpi: int) -> list[Path]:
    paths = []
    with fitz.open(pdf_path) as doc:
        for index, page in enumerate(doc, start=1):
            target = render_dir / f"page-{index:02d}.png"
            page.get_pixmap(matrix=fitz.Matrix(dpi / 72.0, dpi / 72.0), alpha=False).save(target)
            paths.append(target)
    return paths


def _font_audit(pdf_path: Path) -> tuple[list[dict[str, Any]], str]:
    command = find_command("pdffonts")
    records = []
    if command:
        try:
            completed = subprocess.run([command, str(pdf_path)], capture_output=True, text=True, timeout=60)
            if completed.returncode == 0:
                for line in completed.stdout.splitlines()[2:]:
                    fields = line.split()
                    if len(fields) >= 8:
                        records.append({"font": fields[0], "embedded": fields[-5].lower() == "yes", "subset": fields[-4].lower() == "yes", "unicode": fields[-3].lower() == "yes"})
                return records, "pdffonts"
        except Exception:
            pass
    with fitz.open(pdf_path) as doc:
        seen = set()
        for page in doc:
            for item in page.get_fonts(full=True):
                xref = item[0]
                if xref in seen:
                    continue
                seen.add(xref)
                basefont = item[3]
                try:
                    extracted = doc.extract_font(xref)
                    embedded = bool(extracted and len(extracted) >= 4 and extracted[3])
                except Exception:
                    embedded = False
                records.append({"font": basefont, "embedded": embedded, "subset": "+" in basefont, "unicode": None})
    return records, "pymupdf"


def _container_overruns(page: fitz.Page, expected: dict[str, Any], slide_size: dict[str, Any]) -> list[dict[str, Any]]:
    slots = []
    for name, slot in expected.get("slots", {}).items():
        geometry = slot.get("geometry_emu")
        if not geometry or len(geometry) != 4:
            continue
        x, y, cx, cy = geometry
        rect = fitz.Rect(x / slide_size["cx"] * page.rect.width, y / slide_size["cy"] * page.rect.height, (x + cx) / slide_size["cx"] * page.rect.width, (y + cy) / slide_size["cy"] * page.rect.height)
        text = " ".join(([slot.get("text", "")] if slot.get("text") else []) + slot.get("paragraphs", []))
        slots.append((name, rect, _normal_text(text)))
    overruns = []
    for block in page.get_text("dict").get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            text = "".join(span.get("text", "") for span in line.get("spans", []))
            normalized = _normal_text(text)
            if len(normalized) < 4:
                continue
            candidates = [(name, rect) for name, rect, expected_text in slots if expected_text and normalized in expected_text]
            if not candidates:
                continue
            bbox = fitz.Rect(line["bbox"])
            center = fitz.Point((bbox.x0 + bbox.x1) / 2, (bbox.y0 + bbox.y1) / 2)
            containing = [(name, rect) for name, rect in candidates if rect.contains(center)]
            if containing:
                name, rect = min(containing, key=lambda item: item[1].get_area())
            else:
                def distance_to_rect(item: tuple[str, fitz.Rect]) -> float:
                    candidate_rect = item[1]
                    dx = max(candidate_rect.x0 - center.x, 0, center.x - candidate_rect.x1)
                    dy = max(candidate_rect.y0 - center.y, 0, center.y - candidate_rect.y1)
                    return dx * dx + dy * dy
                name, rect = min(candidates, key=distance_to_rect)
            if bbox.x0 < rect.x0 - 4 or bbox.y0 < rect.y0 - 4 or bbox.x1 > rect.x1 + 4 or bbox.y1 > rect.y1 + 4:
                overruns.append({"slot": name, "text": text, "line_bbox": list(bbox), "container": list(rect)})
    return overruns


def _verify_pdf(pdf_path: Path, pages: list[dict[str, Any]], slide_size: dict[str, Any]) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    checks = []
    details: dict[str, Any] = {}
    with fitz.open(pdf_path) as doc:
        count_ok = len(doc) == len(pages)
        checks.append({"check": "PPTX/PDF page count", "result": "pass" if count_ok else "fail", "detail": f"pptx={len(pages)}, pdf={len(doc)}"})
        page_records = []
        expected_ratio = slide_size["cx"] / slide_size["cy"]
        for index, page in enumerate(doc):
            expected = pages[index] if index < len(pages) else {}
            expected_texts = [expected.get("title", "")]
            for slot in expected.get("slots", {}).values():
                expected_texts.extend(slot.get("paragraphs", []))
                if slot.get("text"):
                    expected_texts.append(slot["text"])
            actual_text = page.get_text("text")
            missing = [text for text in expected_texts if text and _normal_text(text) not in _normal_text(actual_text)]
            expected_visual = bool(expected.get("visual"))
            image_count = len(page.get_images(full=True))
            ratio = page.rect.width / page.rect.height
            overruns = _container_overruns(page, expected, slide_size)
            page_records.append({
                "page": index + 1, "missing_text": missing, "text_match": not missing, "container_overruns": overruns,
                "expected_visual": expected_visual, "pdf_image_count": image_count,
                "image_present": image_count > 0 if expected_visual else None,
                "aspect_ratio": ratio, "aspect_ratio_error": abs(ratio / expected_ratio - 1.0),
            })
        checks.append({"check": "PPTX/PDF per-page text", "result": "pass" if all(item["text_match"] for item in page_records) else "fail", "detail": page_records})
        checks.append({"check": "PDF text within mapped containers", "result": "pass" if all(not item["container_overruns"] for item in page_records) else "fail", "detail": [{"page": item["page"], "overruns": item["container_overruns"]} for item in page_records if item["container_overruns"]]})
        visual_pages = [item for item in page_records if item["expected_visual"]]
        checks.append({"check": "expected source visuals in PDF", "result": "pass" if all(item["image_present"] for item in visual_pages) else "fail", "detail": visual_pages})
        checks.append({"check": "PDF slide aspect ratio", "result": "pass" if all(item["aspect_ratio_error"] < 0.01 for item in page_records) else "fail", "detail": "all pages match PPTX within 1%"})
        details["pages"] = page_records
    fonts, font_method = _font_audit(pdf_path)
    checks.append({"check": "PDF fonts embedded", "result": "pass" if fonts and all(item["embedded"] for item in fonts) else "warn", "detail": {"method": font_method, "fonts": fonts, "interpretation": "unembedded or substituted fonts are recorded for inspection; page text, container and visual checks independently determine rendering validity"}})
    details["fonts"] = fonts
    return checks, details


def _structural_preview(pages: list[dict[str, Any]], out: Path, font_name: str | None) -> tuple[list[Path], Path | None]:
    render_dir = out / "rendered"
    render_dir.mkdir(parents=True, exist_ok=True)
    for old in render_dir.glob("page-*.png"):
        old.unlink()
    font = resolve_font(font_name)
    font_path = font.get("path")
    from .fonts import load_font
    title_font = load_font(font_path, 72) if font_path else None
    body_font = load_font(font_path, 42) if font_path else None
    paths = []
    images = []
    for index, page in enumerate(pages, start=1):
        image = Image.new("RGB", (1600, 900), "white")
        draw = ImageDraw.Draw(image)
        draw.rectangle((0, 0, 1600, 56), fill=(35, 65, 100))
        draw.text((80, 95), "STRUCTURAL PREVIEW — NOT A PPTX RENDER", fill=(180, 40, 40), font=body_font)
        draw.text((80, 180), str(page.get("title", ""))[:120], fill=(20, 30, 45), font=title_font)
        texts = [page.get("claim", "")] + list(page.get("slots", {}).get("body", {}).get("paragraphs", []))
        y = 310
        for text in texts:
            text = str(text)
            current = ""
            for word in re.findall(r"\S+\s*|\s+", text):
                if draw.textlength(current + word, font=body_font) > 1400 and current:
                    draw.text((100, y), current, fill=(35, 35, 35), font=body_font)
                    y += 62
                    current = word
                else:
                    current += word
            if current and y < 820:
                draw.text((100, y), current, fill=(35, 35, 35), font=body_font)
                y += 82
        target = render_dir / f"page-{index:02d}.png"
        image.save(target)
        paths.append(target)
        images.append(image)
    pdf_path = None
    if images:
        pdf_path = out / "structural-preview.pdf"
        images[0].save(pdf_path, "PDF", save_all=True, append_images=images[1:], resolution=110.0)
    return paths, pdf_path


def office_pdf(deck_path: Path, pdf_path: Path, work: Path, timeout: int = 240) -> dict[str, Any]:
    """Render one PPTX through a real Office engine; reusable for source decks."""
    record: dict[str, Any] = {"real_pptx_render": False, "renderer": None, "pdf": None, "export_processes": []}
    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    if pdf_path.exists():
        pdf_path.unlink()
    office = find_command("soffice") or find_command("libreoffice")
    powerpoint = find_command("powerpnt")
    powershell = shutil.which("powershell.exe") or shutil.which("pwsh")
    backends = []
    if office:
        backends.append("libreoffice")
    if powerpoint and powershell:
        backends.append("powerpoint_com")
    errors = []
    for backend in backends:
        try:
            env = os.environ.copy()
            if backend == "libreoffice":
                profile = work / "libreoffice-profile"
                profile.mkdir(parents=True, exist_ok=True)
                command = [office, "--headless", "--nologo", "--nodefault", "--nolockcheck", "--nofirststartwizard", f"-env:UserInstallation={profile.resolve().as_uri()}", "--convert-to", "pdf:impress_pdf_Export", "--outdir", str(pdf_path.parent), str(deck_path)]
                env["HOME"] = str(work)
                expected_pdf = pdf_path.parent / f"{deck_path.stem}.pdf"
            else:
                script = "$ErrorActionPreference='Stop'; $app=$null; $deck=$null; $failure=$null; try { $app=New-Object -ComObject PowerPoint.Application; $app.Visible=-1; $deck=$app.Presentations.Open($env:PPT_ADAPTER_DECK,-1,0,-1); $deck.SaveAs($env:PPT_ADAPTER_PDF,32) } catch { $failure=$_ } finally { if ($null -ne $deck) { try { $deck.Close() } catch {} }; if ($null -ne $app) { try { $app.Quit() } catch {} } }; if ($null -ne $failure) { [Console]::Error.WriteLine($failure.ToString()); exit 1 }"
                env["PPT_ADAPTER_DECK"] = str(deck_path)
                env["PPT_ADAPTER_PDF"] = str(pdf_path)
                command = [powershell, "-NoProfile", "-NonInteractive", "-Command", script]
                expected_pdf = pdf_path
            completed = subprocess.run(command, capture_output=True, text=True, timeout=timeout, env=env)
            record["export_processes"].append({"backend": backend, "returncode": completed.returncode, "stdout_tail": completed.stdout[-1500:], "stderr_tail": completed.stderr[-1500:]})
            if completed.returncode != 0 or not expected_pdf.is_file():
                raise RuntimeError(f"{backend} did not produce {pdf_path.name}")
            if expected_pdf != pdf_path:
                expected_pdf.replace(pdf_path)
            record.update({"renderer": backend, "real_pptx_render": True, "pdf": str(pdf_path)})
            break
        except Exception as exc:
            errors.append({"backend": backend, "reason": str(exc)})
    if not record["real_pptx_render"]:
        record["export_error"] = errors or "No LibreOffice/soffice or PowerPoint renderer discovered"
    return record


def export_deck(deck_path: Path, out: Path, work: Path, pages: list[dict[str, Any]], slide_size: dict[str, Any], theme_font: str | None) -> dict[str, Any]:
    pdf_path = out / "deck.pdf"
    office_record = office_pdf(deck_path, pdf_path, work)
    record: dict[str, Any] = {"pptx": str(deck_path), "previews": [], "checks": [], **office_record}
    render_dir = out / "rendered"
    render_dir.mkdir(parents=True, exist_ok=True)
    previews: list[Path] = []
    if record["real_pptx_render"]:
        record["checks"].append({"check": "Office PDF export", "result": "pass", "detail": f"PPTX rendered by {record['renderer']}"})
        previews, render_record = _render_with_pdftoppm(pdf_path, render_dir, 110)
        if not previews:
            previews = _render_with_fitz(pdf_path, render_dir, 110)
            render_record = {"renderer": "pymupdf", "status": "ok", "dpi": 110, "fallback_reason": render_record}
        record["png_renderer"] = render_record
        checks, details = _verify_pdf(pdf_path, pages, slide_size)
        record["checks"].extend(checks)
        record["pdf_verification"] = details
    else:
        record["checks"].append({"check": "Office PDF export", "result": "fail", "detail": record.get("export_error") or "No real Office renderer discovered"})
        previews, structural_pdf = _structural_preview(pages, out, theme_font)
        record["renderer"] = "structural_fallback"
        record["structural_pdf"] = str(structural_pdf) if structural_pdf else None
        record["preview_kind"] = "structural_fallback_not_pptx_render"
    record["previews"] = [str(path) for path in previews]
    blank_records = [_nonblank(path) for path in previews]
    record["preview_checks"] = blank_records
    record["checks"].append({"check": "page preview count", "result": "pass" if len(previews) == len(pages) else "fail", "detail": f"expected={len(pages)}, actual={len(previews)}"})
    record["checks"].append({"check": "non-blank page previews", "result": "pass" if blank_records and all(item["nonblank"] for item in blank_records) else "fail", "detail": blank_records})
    if previews:
        shutil.copyfile(previews[0], out / "preview.png")
        record["preview"] = str(out / "preview.png")
    write_json(out / "export.json", record)
    return record
