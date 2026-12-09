#!/usr/bin/env python
"""Build the GzB example cell candidates montage deck for the group (FF 2026-12-08, via director "Figure 5 supplement
description": "ask ppt agent to make review page into montage ppt I can share with the group"; slide text and
layout: director, after FF's answers; then FF "we should use balck bg!", labels "actually just leave as is it is fine", "say (slide X of Y) where Y is
the number of slides in the section (not overall)").

Slides: one text slide (what is shown), then montage slides, 12 cells each (3 columns x 4 rows), cells in order of
cell number, 1.5 kPa first, then 6 kPa (experiment 20240620; no 12 kPa: FF "we can skip 12 kpa it is ok"). Each cell
is its three pictures side by side with no gaps (F-actin, GzB, merge; rendered by the implementer, placed unchanged)
under the label "cell N, A μm²" (area from synapse_areas.csv, whole number). Black background, white text. Every picture on every slide is placed
at ONE scale (inches per pixel): the largest that lets every slide's rows fit between the title and the footnote and
every cell fit its column. Each row is as tall as its tallest cell; each cell sits top-left in its slot. Layout and
sizes: deck_common.py.

Usage (--no-export to skip the PNG export):
    C:/Users/Upadhyaya_Lab/miniforge3/python.exe examples_and_configs/ctl_mechanosensing/build_gzb_example_cells_deck.py
"""
import argparse
import csv
import sys
from pathlib import Path

from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parent))
from deck_common import DECK_DIR, FIG_BOTTOM, FOOT_MAX_LINES, MARGIN, RUNS, SLIDE_W, build, footnote_lines, \
    title_bottom  # noqa: E402

# ---- settings and slide text --------------------------------------------------------------------------------------
OUT_PPTX = f"{DECK_DIR}/gzb_example_cell_candidates.pptx"
CAND = Path(RUNS) / "example_cell_images_20261208/candidates"
AREAS_CSV = CAND / "synapse_areas.csv"
GELS = [("1p5kPa", "Gel3_3p0", "1.5 kPa", 76), ("6kPa", "Gel2_5p0", "6 kPa", 77)]   # csv gel, folder, label, cells
CHANNELS = ["factin", "gzb", "merge"]   # left to right
COLS, ROWS = 3, 4
LABEL_PT = 16
COL_GAP, ROW_GAP = 0.2, 0.05            # inches between column slots / rows
LABEL_GAP = 0.08                        # label to pictures: keeps the burned-in scale bars clear of the text
LABEL_H = LABEL_PT * 1.2 / 72 + LABEL_GAP   # room for the label line above each cell's pictures

INTRO_TITLE = "Example cell candidates, 20240620"
INTRO = ["Polarized cells with at least 3 GzB puncta: 1.5 kPa, 76 cells; 6 kPa, 77 cells",
         "Synapse maximum projections: F-actin (magenta), GzB (cyan), merge",
         "Display: 0 to each image's maximum, per channel; brightness is not comparable between cells",
         "Scale bar: 5 μm"]
TITLE = "Example cell candidates, 20240620, {kpa} (slide {x} of {y})"   # x of y within the stiffness
LABEL = "cell {cell}, {area} μm²"
FOOT = ("Left to right: F-actin (magenta), GzB (cyan), merge. Maximum projections over the synapse planes. Display 0 "
        "to each image's maximum per channel. Scale bar: 5 μm.")
SOURCE = ('director "Figure 5 supplement description" 2026-12-08 after FF\'s answers ("leaave out 73 to 76 of 76)", '
          '"leave out Median synapse area", "footnote on every slide should mention that these are mip over synapse"): '
          'exact titles, opening slide, footnote and label form; black background and slide counter: FF via director 2026-12-08')
# --------------------------------------------------------------------------------------------------------------------


def cells():
    """[(gel label, [(cell, area, [3 picture paths], (w, h))])] in cell order; stops on any mismatch."""
    rows = list(csv.DictReader(open(AREAS_CSV, encoding="utf-8")))
    out, problems = [], []
    for gel, folder, kpa, n in GELS:
        found = []
        for r in sorted((r for r in rows if r["gel"] == gel), key=lambda r: int(r["cell"])):
            paths = [CAND / folder / f"{folder}_cell{r['cell']}_{c}.png" for c in CHANNELS]
            missing = [str(p) for p in paths if not p.exists()]
            if missing:
                problems += missing
                continue
            sizes = {Image.open(p).size for p in paths}
            if len(sizes) != 1:
                problems.append(f"{folder} cell {r['cell']}: pictures differ in size {sizes}")
                continue
            found.append((int(r["cell"]), round(float(r["area_um2"])), paths, sizes.pop()))
        on_disk = len(list((CAND / folder).glob("*.png")))
        if len(found) != n or on_disk != 3 * n:
            problems.append(f"{kpa}: {len(found)} cells in the csv with pictures, {on_disk} PNGs on disk; expected {n}")
        out.append((kpa, found))
    if problems:
        sys.exit("[STOP]\n  " + "\n  ".join(problems))
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--no-export", action="store_true")
    args = ap.parse_args()

    if footnote_lines(FOOT) > FOOT_MAX_LINES:
        sys.exit(f"[STOP] the footnote needs {footnote_lines(FOOT)} lines; not shrinking")
    pages = []
    for kpa, found in cells():
        chunks = [found[k:k + COLS * ROWS] for k in range(0, len(found), COLS * ROWS)]
        pages += [(TITLE.format(kpa=kpa, x=x, y=len(chunks)), chunk) for x, chunk in enumerate(chunks, 1)]
    top = max(title_bottom(t) for t, _ in pages) + 0.05
    height = FIG_BOTTOM - top                        # footnote: two lines
    slot_w = (SLIDE_W - 2 * MARGIN - (COLS - 1) * COL_GAP) / COLS

    # One scale for every slide: every cell fits its slot's width; every slide's rows fit the height.
    widest = max(3 * w for _, page in pages for *_, (w, h) in page)
    scale = slot_w / widest
    for _, page in pages:
        rows = [page[r:r + COLS] for r in range(0, len(page), COLS)]
        pix = sum(max(h for *_, (w, h) in row) for row in rows)
        scale = min(scale, (height - len(rows) * LABEL_H - (len(rows) - 1) * ROW_GAP) / pix)
    print(f"one scale on every slide: {scale * 1000:.3f} in per 1000 px; largest picture "
          f"{max(max(w, h) for _, p in pages for *_, (w, h) in p) * scale:.2f} in")

    slides = [{"title": INTRO_TITLE, "bullets": INTRO, "layout": "text", "bullet_h": 5.5}]
    for title, page in pages:
        figures, positions, labels = [], [], []
        y = top
        for r in range(0, len(page), COLS):
            row = page[r:r + COLS]
            for c, (cell, area, paths, (w, h)) in enumerate(row):
                x = MARGIN + c * (slot_w + COL_GAP)
                labels.append((LABEL.format(cell=cell, area=area), {"left": x, "top": y, "width": slot_w,
                                                                     "height": LABEL_H - LABEL_GAP}))
                for i, p in enumerate(paths):
                    figures.append(p)
                    positions.append({"left": x + i * w * scale, "top": y + LABEL_H, "width": w * scale,
                                      "height": h * scale})
            y += LABEL_H + max(h for *_, (w, h) in row) * scale + ROW_GAP
        slides.append({"title": title, "figures": figures, "positions": positions, "labels": labels,
                       "label_pt": LABEL_PT, "footnote": FOOT, "layout": "grid"})
        cells_on = [lab for lab, _ in labels]
        print(f"{title}: {len(labels)} cells ({cells_on[0]} to {cells_on[-1]}), rows end at {y - ROW_GAP:.2f} in")

    lines = [INTRO_TITLE, FOOT] + INTRO + sorted({s["title"] for s in slides}) + \
        [lab for s in slides[1:] for lab, _ in s["labels"]]
    build(slides, None, None, OUT_PPTX, [(lines, SOURCE)], export=not args.no_export, black=True)


if __name__ == "__main__":
    main()
