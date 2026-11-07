"""Inspect a .pptx for the point-select feature: print JSON with per-slide
shape geometry (EMU -> px at 96dpi) plus a text snippet, so the client can
overlay hit areas on a rendered page image."""
import json
import sys

from pptx import Presentation
from pptx.util import Emu

EMU_PER_PX = 9525  # 96 dpi


def shape_entry(shape, index):
    def px(value):
        try:
            return round(Emu(value).emu / EMU_PER_PX, 1)
        except Exception:
            return None

    text = ""
    try:
        if getattr(shape, "has_text_frame", False):
            text = "\n".join(p.text for p in shape.text_frame.paragraphs)[:4000]
    except Exception:
        pass
    kind = type(shape).__name__
    return {
        "index": index,
        "id": shape.shape_id,
        "name": shape.name,
        "kind": kind,
        "x": px(shape.left),
        "y": px(shape.top),
        "w": px(shape.width),
        "h": px(shape.height),
        "text": text,
    }


def main():
    path = sys.argv[1]
    presentation = Presentation(path)
    slides = []
    for number, slide in enumerate(presentation.slides, start=1):
        shapes = [shape_entry(shape, index) for index, shape in enumerate(slide.shapes)]
        shapes = [entry for entry in shapes if entry["x"] is not None]
        slides.append({"number": number, "shapes": shapes})
    print(json.dumps({
        "width": round(presentation.slide_width / EMU_PER_PX, 1),
        "height": round(presentation.slide_height / EMU_PER_PX, 1),
        "slides": slides,
    }, ensure_ascii=True))


if __name__ == "__main__":
    main()
