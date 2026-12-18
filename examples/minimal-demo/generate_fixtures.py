#!/usr/bin/env python3
"""Generate SYNTHETIC fixtures for the Deck Forge minimal demo.

Everything created here is invented test data for software validation only.
No binary deliverable is shipped in the skill bundle; this script recreates
them in a caller-selected work directory.
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parents[2] / "scripts"
sys.path.insert(0, str(SCRIPTS))

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from PIL import Image, ImageDraw

from fg_build import scale_default_template_to_widescreen


def make_template(out: Path):
    p = Presentation()
    scale_default_template_to_widescreen(p, int(p.slide_width), Inches(13.333))
    p.slide_width = Inches(13.333)
    p.slide_height = Inches(7.5)
    s = p.slides.add_slide(p.slide_layouts[0])
    s.shapes.title.text = "TEMPLATE SAMPLE — replace this slide"
    s.placeholders[1].text = "The builder removes sample slides and keeps masters/layouts/theme."
    bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.10))
    bar.fill.solid()
    bar.fill.fore_color.rgb = RGBColor(0x1F, 0x5A, 0x92)
    bar.line.fill.background()
    p.save(out / "template.pptx")


def make_starting_deck(out: Path):
    d = Presentation()
    scale_default_template_to_widescreen(d, int(d.slide_width), Inches(13.333))
    d.slide_width = Inches(13.333)
    d.slide_height = Inches(7.5)
    for i, layout in enumerate([0, 1, 5, 5, 1], 1):
        sl = d.slides.add_slide(d.slide_layouts[layout])
        if i == 1:
            sl.shapes.title.text = "Starting deck: catalyst screening"
            sl.placeholders[1].text = "Synthetic fixture — not a real result"
            sl.notes_slide.notes_text_frame.text = "Opening note kept by the fixture."
        elif i == 2:
            sl.shapes.title.text = "Baseline conversion is 60%"
            body = sl.placeholders[1]
            body.text = "Initial rate rose 12% at 298 K."
            p2 = body.text_frame.add_paragraph()
            p2.text = "Selectivity remained 84%."
            pt = body.text_frame.paragraphs[0]
            pt.runs[0].font.size = Pt(24)
            pt.runs[0].font.bold = True
            sl.notes_slide.notes_text_frame.text = "Old baseline note."
        elif i == 3:
            sl.shapes.title.text = "Yield table"
            tbl = sl.shapes.add_table(3, 3, Inches(1.0), Inches(1.9), Inches(8.5), Inches(2.7)).table
            for r, row in enumerate([["Catalyst", "Yield (%)", "n"], ["A", "58", "3"], ["B", "64", "3"]]):
                for c, val in enumerate(row):
                    tbl.cell(r, c).text = val
            sl.notes_slide.notes_text_frame.text = "Table note unchanged unless requested."
        elif i == 4:
            sl.shapes.title.text = "Activity comparison"
            from pptx.chart.data import CategoryChartData
            from pptx.enum.chart import XL_CHART_TYPE
            cd = CategoryChartData()
            cd.categories = ["A", "B"]
            cd.add_series("Yield", (58, 64))
            sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1.0), Inches(1.9),
                                Inches(8.5), Inches(4.0), cd)
            sl.notes_slide.notes_text_frame.text = "Chart note."
        else:
            sl.shapes.title.text = "Untouched closing"
            sl.placeholders[1].text = "Keep this slide intact under scoped edits."
            sl.notes_slide.notes_text_frame.text = "Closing note."
    d.save(out / "starting_deck.pptx")


def make_images(out: Path):
    im = Image.new("RGB", (1200, 675), "white")
    dr = ImageDraw.Draw(im)
    dr.rectangle([70, 90, 1130, 600], outline=(190, 200, 215), width=3)
    bars = [230, 410, 320, 520, 460]
    for i, h in enumerate(bars):
        x = 150 + i * 180
        dr.rectangle([x, 570 - h, x + 105, 570], fill=(31 + i * 18, 90, 150 - i * 8))
        dr.text((x + 48, 590), chr(65 + i), fill=(30, 40, 55))
    im.save(out / "synthetic_figure.png")
    im2 = Image.new("RGB", (600, 600), (235, 242, 250))
    dr = ImageDraw.Draw(im2)
    dr.ellipse([120, 120, 480, 480], outline=(31, 90, 146), width=24)
    dr.line([300, 150, 300, 450], fill=(197, 90, 17), width=14)
    dr.line([170, 300, 430, 300], fill=(197, 90, 17), width=14)
    im2.save(out / "synthetic_schematic.png")


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--out", required=True, help="directory for generated synthetic fixtures")
    args = ap.parse_args(argv)
    out = Path(args.out).resolve()
    out.mkdir(parents=True, exist_ok=True)
    if (out / "template.pptx").exists():
        raise SystemExit(f"refusing to overwrite existing fixture in {out}; choose a fresh directory")
    make_template(out)
    make_starting_deck(out)
    make_images(out)
    (out / "paper.md").write_text(
        "# Synthetic paper (illustration only)\n\n"
        "===== PAGE 1 =====\n"
        "Abstract. Under synthetic condition C, catalyst B reached 64% yield (n = 3), compared with 58% for catalyst A. "
        "The reported difference was 6 percentage points. This fixture is invented and must not be cited as real science.\n\n"
        "===== PAGE 2 =====\n"
        "Figure 2. Synthetic yield comparison for catalysts A–E. Conditions: 298 K, 1 bar, 3 replicates for A and B.\n"
        "Limitation: the sample size is small and the material is a synthetic smoke-test fixture.\n",
        encoding="utf-8",
    )
    (out / "case.json").write_text(json.dumps({
        "case_id": "SYNTH-DEMO-001",
        "title": "Synthetic academic deck demo",
        "audience": "peer reviewers",
        "duration_minutes": 6,
        "slide_count": 9,
        "language": "en",
        "output_contract": {
            "properties": {
                "case_id": {"type": "string"},
                "status": {"type": "string", "enum": ["complete", "partial", "failed"]},
                "deck_title": {"type": "string"},
                "actual_slide_count": {"type": "integer"},
                "slides_plan": {"type": "array"},
                "deliverables": {"type": "object"},
                "uncertainty": {"type": "array"},
            },
            "required": ["case_id", "status", "deck_title", "actual_slide_count", "slides_plan", "deliverables", "uncertainty"],
            "additionalProperties": False,
        },
    }, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps({"generated": str(out), "kind": "SYNTHETIC software fixture only",
                      "files": sorted(p.name for p in out.iterdir() if p.is_file())}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
