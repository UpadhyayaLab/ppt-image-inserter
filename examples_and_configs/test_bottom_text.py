"""workflow._add_bottom_text: a one-line bottom_text keeps its box (one line tall, bottom edge at the slide margin); a
list of lines gives one paragraph per line, all in the same style, in a box that grows upward from the same bottom edge.
Run: python examples_and_configs/test_bottom_text.py   (builds in memory, writes nothing)"""
import sys
from pathlib import Path

from pptx import Presentation
from pptx.enum.text import MSO_ANCHOR
from pptx.util import Inches

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from ppt_image_inserter.workflow import _add_bottom_text

STYLE = {"size": 18, "italic": True, "align": "left", "margin": 0.15}
prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
one = prs.slides.add_slide(prs.slide_layouts[6])
many = prs.slides.add_slide(prs.slide_layouts[6])
_add_bottom_text(one, "Oct 29, 2026", 13.333, 7.5, STYLE)
_add_bottom_text(many, ["First takeaway", "Second takeaway", "Third takeaway"], 13.333, 7.5, STYLE)
b1 = next(s for s in one.shapes if s.name == "Bottom text")
b3 = next(s for s in many.shapes if s.name == "Bottom text")
line_h = 18 / 72 * 1.5
paras = b3.text_frame.paragraphs
checks = {
    "one line: text": b1.text_frame.text == "Oct 29, 2026",
    "one line: height": abs(b1.height.inches - line_h) < 0.01,
    "one line: bottom edge": abs(b1.top.inches + b1.height.inches - (7.5 - 0.15)) < 0.01,
    "list: one paragraph per line": [p.text for p in paras] == ["First takeaway", "Second takeaway", "Third takeaway"],
    "list: all styled": all(p.font.size.pt == 18 and p.font.italic for p in paras),
    "list: height 3 lines": abs(b3.height.inches - 3 * line_h) < 0.01,
    "list: same bottom edge": abs(b3.top.inches + b3.height.inches - (7.5 - 0.15)) < 0.01,
    "list: anchored to the bottom (wraps upward)": b3.text_frame.vertical_anchor == MSO_ANCHOR.BOTTOM,
    "one line: anchor unchanged": b1.text_frame.vertical_anchor is None,
}
bad = [k for k, v in checks.items() if not v]
print("PASS" if not bad else f"FAIL: {bad}")
sys.exit(0 if not bad else 1)
