"""batch_insert_images.add_side_text: one bulleted box (shape "Side text") right of the slide's pictures, one bulleted
paragraph per line at the given size, top at the pictures' top, running to the slide margins. Decks without side_text
get no such box. An {equation: ...} line becomes a math object whose plain text the slide-text checks read as
"lhs = (num) / (den)".
Run: python examples_and_configs/test_side_text.py   (builds in memory, writes nothing)"""
import io
import sys
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Inches

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from batch_insert_images import add_side_text

png = io.BytesIO()
Image.new("RGB", (120, 100), "black").save(png, "PNG")
prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
slide = prs.slides.add_slide(prs.slide_layouts[6])
plain = prs.slides.add_slide(prs.slide_layouts[6])
png.seek(0)
pic = slide.shapes.add_picture(png, Inches(0.15), Inches(1.2), Inches(7.0), Inches(5.8))
lines = ["First note", "Second note"]
box = add_side_text(slide, lines, prs.slide_width, prs.slide_height, size_pt=24)
paras = box.text_frame.paragraphs
checks = {
    "name": box.name == "Side text",
    "left of box = picture right + 0.2 in": abs(box.left.inches - (0.15 + 7.0 + 0.2)) < 0.01,
    "top = picture top": abs(box.top.inches - 1.2) < 0.01,
    "right edge at 0.15 in margin": abs(box.left.inches + box.width.inches - (13.333 - 0.15)) < 0.01,
    "bottom edge at 0.15 in margin": abs(box.top.inches + box.height.inches - (7.5 - 0.15)) < 0.01,
    "one paragraph per line": [p.text for p in paras] == lines,
    "size": all(r.font.size.pt == 24 for p in paras for r in p.runs),
    "bulleted": all(p._p.pPr.find(qn("a:buChar")) is not None for p in paras),
    "no side text on a slide without it": not any(s.name == "Side text" for s in plain.shapes),
}
eq_slide = prs.slides.add_slide(prs.slide_layouts[6])
png.seek(0)
eq_slide.shapes.add_picture(png, Inches(0.15), Inches(1.2), Inches(7.0), Inches(5.8))
eq_box = add_side_text(eq_slide, [{"equation": {"lhs": "A", "num": "top part", "den": "whole"}}, "Plain note"],
                       prs.slide_width, prs.slide_height, size_pt=24)
from ppt_image_inserter.approved_text import deck_strings
from ppt_image_inserter.equation import M
checks["equation is a math fraction"] = eq_box.text_frame.paragraphs[0]._p.find(f".//{{{M}}}f") is not None
checks["bullet is U+2022"] = all(p._p.pPr.find(qn("a:buChar")).get("char") == "•" for p in paras)
checks["equation bulleted"] = eq_box.text_frame.paragraphs[0]._p.pPr.find(qn("a:buChar")) is not None
checks["checks read the equation"] = ("slide 3", "A = (top part) / (whole)") in deck_strings(prs)
checks["plain line after it unchanged"] = ("slide 3", "Plain note") in deck_strings(prs)
fr_slide = prs.slides.add_slide(prs.slide_layouts[6])
png.seek(0)
fr_slide.shapes.add_picture(png, Inches(0.15), Inches(1.2), Inches(7.0), Inches(5.8))
fr_box = add_side_text(fr_slide, [{"fraction": {"lhs": "A", "num": "top part", "den": "whole"}}, "Plain note"],
                       prs.slide_width, prs.slide_height, size_pt=24)
fp = fr_box.text_frame.paragraphs
checks["fraction: no math object"] = fr_box._element.find(f".//{{{M}}}oMath") is None
checks["fraction: lhs, num, den, note lines"] = [p.text for p in fp] == ["A =", "top part", "whole", "Plain note"]
checks["fraction: numerator underlined (bar)"] = fp[1].runs[0].font.underline is True
checks["fraction: only lhs and note bulleted"] = [p._p.pPr.find(qn("a:buChar")) is not None for p in fp] == [True, False, False, True]
bad = [k for k, v in checks.items() if not v]
print("PASS" if not bad else f"FAIL: {bad}")
sys.exit(0 if not bad else 1)
