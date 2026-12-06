"""add_corner_note skips the title slide and every slide in skip (an images entry with corner_note: false), and shows
an entry's own text where overrides gives one (an images entry with corner_note: "...").
Run: python examples_and_configs/test_corner_note.py   (writes only to a temp folder)"""
import os
import sys
import tempfile

from pptx import Presentation

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from batch_insert_images import add_corner_note

path = os.path.join(tempfile.mkdtemp(prefix="corner_note_"), "deck.pptx")
prs = Presentation()
for _ in range(5):
    prs.slides.add_slide(prs.slide_layouts[6])
prs.save(path)
add_corner_note(path, "Large markers: condition medians", skip={1}, overrides={2: "One point per experiment"})
notes = [next((s.text_frame.text for s in slide.shapes if s.name == "Corner note"), None)
         for slide in Presentation(path).slides]
want = [None, None, "One point per experiment", "Large markers: condition medians", "Large markers: condition medians"]
print("PASS" if notes == want else f"FAIL: {notes}")
sys.exit(0 if notes == want else 1)
