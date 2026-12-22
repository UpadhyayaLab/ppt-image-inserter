"""Scripted check of a built 12/19 MT results deck against its generated config:
python check_mt19_deck.py <deck.pptx> <config.yaml>
Slide 1 = title_slide_text; then one slide per config entry, in order: title, subtitle, picture count; every
figure named in the config exists under base_dir. Exit 1 on any mismatch."""
import os
import sys

import yaml
from pptx import Presentation

deck, cfgp = sys.argv[1], sys.argv[2]
cfg = yaml.safe_load(open(cfgp, encoding="utf-8"))
slides = list(Presentation(deck).slides)
bad = []


def texts(s):
    return [sh.text_frame.text for sh in s.shapes if sh.has_text_frame and sh.text_frame.text.strip()]


if cfg["title_slide_text"] not in texts(slides[0]):
    bad.append(f"slide 1: title slide text {texts(slides[0])}")
if len(slides) != len(cfg["images"]) + 1:
    bad.append(f"{len(slides)} slides for {len(cfg['images'])} entries + title")
for k, (e, s) in enumerate(zip(cfg["images"], slides[1:]), 2):
    t = [line for x in texts(s) for line in x.split("\n")]   # subtitle = second paragraph of the title box
    paths = e["images"] if "images" in e else [e["path"]]
    pics = sum(1 for sh in s.shapes if sh.shape_type == 13)
    if not t or t[0] != e["title"]:
        bad.append(f"slide {k}: title {t[:1]} != {e['title']!r}")
    if e.get("subtitle") and e["subtitle"] not in t:
        bad.append(f"slide {k}: subtitle missing {e['subtitle']!r}")
    if not e.get("subtitle") and len(t) > 1:
        bad.append(f"slide {k}: extra text {t[1:]}")
    if pics != len(paths):
        bad.append(f"slide {k}: {pics} pictures for {len(paths)} figures")
    for p in paths:
        full = os.path.abspath(os.path.join(cfg["base_dir"], p))
        if not os.path.exists("\\\\?\\" + full):           # long paths, as the generator's exists()
            bad.append(f"slide {k}: figure gone {p}")
    print(f"{k}\t{e['title']}\t{' | '.join(paths)}")
print(f"{len(slides)} slides; {len(bad)} problems")
for b in bad:
    print("[FAIL]", b)
sys.exit(1 if bad else 0)
