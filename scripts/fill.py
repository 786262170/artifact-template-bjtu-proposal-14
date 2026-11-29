"""Inspect the 14-page template or fill its named, editable fields."""
import argparse
import json
from io import BytesIO
from copy import deepcopy
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_COLOR_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

REFERENCE = Path(__file__).resolve().parents[1] / "assets" / "reference.pptx"
FIGURES = {"3.visual", "4.visual", "7.route"}


def fields(deck):
    for page, slide in enumerate(deck.slides, 1):
        for shape in slide.shapes:
            if shape.name.startswith("field:"):
                yield f"{page}.{shape.name[6:]}", slide, shape


def insert_text(shape, value):
    paragraph = shape.text_frame.paragraphs[0]
    style = deepcopy(paragraph.runs[0]._r.rPr)
    shape.text_frame.clear()
    paragraph = shape.text_frame.paragraphs[0]
    for index, line in enumerate(value.splitlines()):
        if index:
            paragraph.add_line_break()
        run = paragraph.add_run()
        run.text = line
        if style is not None:
            run._r.insert(0, deepcopy(style))
        color = run.font.color
        if color.type == MSO_COLOR_TYPE.RGB and str(color.rgb) in {"9AA7B2", "95A5A6", "8A97A3"}:
            color.rgb = RGBColor.from_string("344B5F")


def insert_figure(slide, shape, path):
    with Image.open(path) as image:
        width, height = image.size
    scale = min(shape.width / width, shape.height / height)
    w, h = round(width * scale), round(height * scale)
    left = shape.left + (shape.width - w) // 2
    top = shape.top + (shape.height - h) // 2
    shape.text_frame.clear()
    slide.shapes.add_picture(str(path), left, top, width=w, height=h)


def draw_timeline(slide, ranges, values):
    """Ranges refer to the nine period columns, from 1 through 9 inclusive."""
    if not isinstance(ranges, list) or len(ranges) != 3:
        raise ValueError("timeline must contain three ranges or null entries")
    shapes = {shape.name: shape for shape in slide.shapes}
    for row, span in enumerate(ranges, 1):
        if span is None:
            continue
        if (not isinstance(span, list) or len(span) != 2 or
                any(type(n) is not int for n in span) or not 1 <= span[0] <= span[1] <= 9):
            raise ValueError(f"Invalid timeline range for phase {row}")
        start, end = span
        if not values[f"13.phase{row}"].strip() or any(
                not values[f"13.period{i}"].strip() for i in range(start, end + 1)):
            raise ValueError("Each selected phase and period needs a label")
        first = shapes[f"field:period{start}"]
        last = shapes[f"field:period{end}"]
        phase = shapes[f"field:phase{row}"]
        pad = Inches(0.04)
        bar = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, first.left + pad, phase.top + Inches(0.1),
            last.left + last.width - first.left - 2 * pad, Inches(0.29))
        bar.name = f"phase-bar-{row}"
        bar.fill.solid()
        bar.fill.fore_color.rgb = RGBColor.from_string("005EAA")
        bar.line.fill.background()


def fill(deck, data, folder):
    required = {key for key, _, _ in fields(deck)}
    values = data["fields"]
    if not isinstance(values, dict):
        raise ValueError("fields must be an object")
    if set(values) != required:
        raise ValueError(f"Missing {sorted(required - set(values))}, unknown {sorted(set(values) - required)}")
    for key, slide, shape in fields(deck):
        value = values[key]
        if isinstance(value, str) and not ("【" in value and value == shape.text):
            insert_text(shape, value)
        elif key in FIGURES and isinstance(value, dict) and set(value) == {"image"}:
            insert_figure(slide, shape, folder / value["image"])
        else:
            raise ValueError(f"Replace the template hint in {key} with text or a supported image")
    draw_timeline(deck.slides[12], data.get("timeline", [None, None, None]), values)
    for key, text in data.get("notes", {}).items():
        if key not in {str(i) for i in range(1, len(deck.slides) + 1)} or not isinstance(text, str):
            raise ValueError(f"Invalid note for page {key}")
        deck.slides[int(key) - 1].notes_slide.notes_text_frame.text = text


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    sub.add_parser("fields", help="print an editable JSON skeleton")
    render = sub.add_parser("fill", help="create a new PPTX from completed JSON")
    render.add_argument("input", type=Path)
    render.add_argument("output", type=Path)
    args = parser.parse_args()
    deck = Presentation(REFERENCE)
    if args.command == "fields":
        hints = {key: shape.text for key, _, shape in fields(deck)}
        print(json.dumps({"fields": hints, "notes": {}, "timeline": [None, None, None]}, ensure_ascii=False, indent=2))
        return
    data = json.loads(args.input.read_text(encoding="utf-8"))
    fill(deck, data, args.input.parent)
    # Serialize before opening the destination so invalid inputs leave no partial deck.
    stream = BytesIO()
    deck.save(stream)
    with args.output.open("xb") as out:
        out.write(stream.getbuffer())


if __name__ == "__main__":
    main()
