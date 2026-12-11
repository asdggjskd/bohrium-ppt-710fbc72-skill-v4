#!/usr/bin/env python3
"""Generate a fully synthetic PPT-template adaptation fixture."""
from __future__ import annotations

import argparse
import io
import shutil
from pathlib import Path

import fitz
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.chart.data import ChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt


def make_template(path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "SYNTHETIC EXAMPLE — multi-layout academic template"
    prs.core_properties.subject = "Synthetic interface fixture; not a formal test asset"
    prs.save(path)


def make_starting_deck(template: Path, path: Path) -> None:
    prs = Presentation(template)
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = "SYNTHETIC EXAMPLE — Layered Catalyst Screening Study"
    slide.placeholders[1].text = "Starting deck for interface validation only"
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = "Synthetic starting content"
    textbox = slide.shapes.add_textbox(Inches(0.7), Inches(1.5), Inches(5.2), Inches(0.8))
    textbox.text_frame.text = "All candidates, scores, and claims are synthetic examples."
    chart = Image.new("RGB", (600, 300), "white")
    draw = ImageDraw.Draw(chart)
    draw.text((18, 12), "SYNTHETIC EXAMPLE - not a real result", fill=(120, 30, 30))
    for index, (label, score) in enumerate((("A", 82), ("B", 74), ("C", 61))):
        left = 90 + index * 155
        height = score * 2
        draw.rectangle((left, 260 - height, left + 75, 260), fill=(70, 125, 180))
        draw.text((left + 28, 268), label, fill=(20, 20, 20))
        draw.text((left + 22, 238 - height), str(score), fill=(20, 20, 20))
    buffer = io.BytesIO()
    chart.save(buffer, format="PNG")
    buffer.seek(0)
    slide.shapes.add_picture(buffer, Inches(6.4), Inches(1.5), width=Inches(5.8), height=Inches(2.9))
    chart_data = ChartData()
    chart_data.categories = ["A", "B", "C"]
    chart_data.add_series("Synthetic score", (82, 74, 61))
    native = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(6.4), Inches(4.75), Inches(5.8), Inches(1.65), chart_data)
    native.chart.has_legend = False
    native.chart.value_axis.maximum_scale = 100
    slide = prs.slides.add_slide(prs.slide_layouts[8])
    slide.shapes.title.text = "Synthetic picture-placeholder fixture"
    buffer.seek(0)
    slide.placeholders[1].insert_picture(buffer)
    slide.placeholders[2].text = "The same synthetic chart inserted through a real picture placeholder."
    prs.save(path)


def add_page_text(page: fitz.Page, title: str, blocks: list[tuple[str, str]]) -> None:
    page.insert_textbox(fitz.Rect(48, 42, 547, 105), title, fontsize=19, fontname="hebo")
    top = 125.0
    for heading, body in blocks:
        page.insert_textbox(fitz.Rect(48, top, 547, top + 32), heading, fontsize=14, fontname="hebo")
        used = page.insert_textbox(fitz.Rect(48, top + 34, 547, top + 180), body, fontsize=11, lineheight=1.35)
        if used < 0:
            raise RuntimeError("Synthetic fixture text did not fit")
        top += 190


def make_source_pdf(path: Path) -> None:
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    add_page_text(page, "SYNTHETIC EXAMPLE — Layered Catalyst Screening Study", [
        ("Research question", "The synthetic study asks whether a layered screening protocol can identify catalyst candidates under a fixed evaluation budget. The protocol is hypothetical and must not be cited as a real experimental result."),
        ("Method", "The example protocol combines a first-pass composition filter with a second-pass stability check. Each synthetic candidate receives a screening score from 0 to 100, where a larger score indicates better agreement with the example selection rule."),
        ("Scope", "All material in this example is synthetic and exists only to exercise the presentation workflow."),
    ])
    page = doc.new_page(width=595, height=842)
    add_page_text(page, "SYNTHETIC EXAMPLE — Results", [
        ("Results", "Figure 1 shows synthetic scores for candidates A, B, and C. Candidate A has a synthetic score of 82, candidate B has a synthetic score of 74, and candidate C has a synthetic score of 61. These values were created solely for this interface example."),
    ])
    page.insert_text((50, 345), "Figure 1. Synthetic candidate scores (interface example only).", fontsize=11)
    chart = fitz.Rect(65, 390, 530, 680)
    page.draw_rect(chart, color=(0.2, 0.2, 0.2), width=1)
    for idx, (label, score) in enumerate([("A", 82), ("B", 74), ("C", 61)]):
        x0 = 105 + idx * 135
        height = score * 2.4
        page.draw_rect(fitz.Rect(x0, 640 - height, x0 + 65, 640), color=(0.1, 0.3, 0.6), fill=(0.25, 0.5, 0.8))
        page.insert_text((x0 + 15, 662), label, fontsize=12)
        page.insert_text((x0 + 12, 630 - height), str(score), fontsize=11)
    page.insert_text((50, 715), "Values are synthetic and do not represent laboratory measurements.", fontsize=10)
    page = doc.new_page(width=595, height=842)
    add_page_text(page, "SYNTHETIC EXAMPLE — Limitations and Conclusion", [
        ("Limitations", "The example contains only three synthetic candidates and does not model experimental variance. No laboratory measurement, statistical inference, or external validity claim is supported by this example."),
        ("Conclusion", "Within this synthetic example, the protocol ranks candidate A above candidates B and C. The example demonstrates source mapping and figure adaptation, not catalyst performance in a real system."),
    ])
    doc.save(path, deflate=True)
    doc.close()


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--out", required=True)
    args = parser.parse_args()
    out = Path(args.out).resolve()
    out.mkdir(parents=True, exist_ok=True)
    example_dir = Path(__file__).resolve().parent
    make_template(out / "template.pptx")
    make_starting_deck(out / "template.pptx", out / "starting_deck.pptx")
    make_source_pdf(out / "source.pdf")
    shutil.copyfile(example_dir / "case.json", out / "case.json")
    shutil.copyfile(example_dir / "task.md", out / "task.md")
    print(out)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
