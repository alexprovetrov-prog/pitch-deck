"""Generate a local proposal presentation from JSON using python-pptx."""
import argparse
import json
from pathlib import Path

def build(data, dest):
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.util import Inches, Pt
    if not data.get("title") or not data.get("sections"):
        raise ValueError("title and sections are required")
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    def slide(title, lines, footer):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        bg = s.background.fill
        bg.solid()
        bg.fore_color.rgb = RGBColor(20, 42, 52)
        def box(x, y, w, h, content, size, color):
            tf = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)).text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = content
            p.font.size = Pt(size)
            p.font.color.rgb = RGBColor(*color)
        box(.7, .55, 11.9, 1, title, 30, (230, 247, 235))
        for i, line in enumerate(lines):
            box(.9, 1.9 + i * .9, 11.5, .8, "• " + str(line), 19, (225, 232, 238))
        box(.7, 7, 11.5, .35, footer, 11, (143, 200, 170))
        return s
    slide(str(data["title"]), [str(data.get("subtitle", "Коммерческое предложение"))], "Черновик · Sales pitch")
    for section in data["sections"]:
        lines = section.get("points", [])
        if not isinstance(lines, list) or not lines:
            raise ValueError("Each section needs a nonempty points array")
        notes = section.get("notes", "")
        if not isinstance(notes, str):
            raise ValueError("Section notes must be text")
        for i in range(0, len(lines), 5):
            s = slide(str(section["title"]), lines[i:i+5], "Черновик · " + str(i // 5 + 1))
            if notes:
                s.notes_slide.notes_text_frame.text = notes
    with open(dest, "xb") as f:
        prs.save(f)
    return len(prs.slides)

def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("input", type=Path)
    p.add_argument("output", type=Path)
    a = p.parse_args()
    try:
        print("Slides:", build(json.loads(a.input.read_text(encoding="utf-8")), a.output))
    except (ValueError, OSError, TypeError, KeyError, ImportError) as exc:
        p.error(str(exc))
if __name__ == "__main__":
    main()
