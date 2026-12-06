#!/usr/bin/env python
"""Build the GzB puncta segmentation deck (FF 2026-12-05: "make seprate deck showing the granzyme B segmentation (and
describingt how it wors). with montages. several cells per slide").

Slides: title; methods slides (pipeline_text.py: data slide(s) for experiments 20240531 and 20240620, GzB puncta
segmentation);
"How GzB puncta are found" (steps figure across the slide under the title, bullets under it); then the montage
sheets of each set in MONTAGE_SETS, gel by gel (two cells per sheet, one on a gel's last sheet when the set says so;
figure at full height under the title, no bullets). Layout, sizes and run folders: deck_common.py.

Usage (--no-export to skip the PNG export):
    C:/Users/Upadhyaya_Lab/miniforge3/python.exe examples_and_configs/ctl_mechanosensing/build_gzb_puncta_segmentation_deck.py
"""
import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from deck_common import DECK_DIR, FOOT_TOP, PIPE_MAX_LINES, RUN_ALL, RUN_ALL_0531, RUN_PILOT, build, figure_box, \
    pipeline_lines  # noqa: E402
import pipeline_text as pt  # noqa: E402

# ---- settings and slide text --------------------------------------------------------------------------------------
OUT_PPTX = f"{DECK_DIR}/gzb_puncta_segmentation.pptx"   # name: FF 2026-12-06 via director
STEPS_PNG = Path(RUN_ALL) / "spot/fig_gzb_segmentation_steps_slide.png"
# Montage sets, in slide order: (experiment, tiles folder, gels in slide order, sheets per gel, cells on a gel's
# last sheet). Sheets: MONTAGE_FILE in the tiles folder, k = 1 .. sheets per gel.
MONTAGE_SETS = [
    ("20240531", Path(RUN_ALL_0531) / "tiles", ["1p5kPa", "6kPa", "12kPa"], 8, 1),
    ("20240620", Path(RUN_PILOT) / "tiles", ["1p5kPa", "6kPa", "12kPa"], 8, 1),
]
MONTAGE_FILE = "slide_montage_2contrast_{gel}_{k}.png"
GEL_LABELS = {"1p5kPa": "1.5 kPa", "6kPa": "6 kPa", "12kPa": "12 kPa"}   # file-name gel -> slide label

TITLE_SLIDE = "GzB puncta segmentation"
SUBTITLE = "20240531 and 20240620, polarized cells"
STEPS = ("How GzB puncta are found",
         ["GzB: maximum projection of the synapse planes",
          "Band-pass filter keeps spot-sized signal",
          "Peaks above one fixed threshold are punctum centers",
          "Each punctum: connected pixels above half its peak"],
         "Threshold 2.5, one value for all gels. Red circles: filter peaks. Red +: punctum centers. Yellow: punctum "
         "outlines. White: synapse outline. Scale bar: 1 μm. Filtered images shown with gamma 0.4.")
STEPS_GAP_PT = 6   # space after each steps bullet (director 2026-12-05: text stays 28 pt)
MONTAGE_TITLE = "GzB puncta on {gel} ({exp})"
MONTAGE_FOOT = ("{n} of 15 randomly chosen polarized cells per stiffness. Left: GzB, own display range per cell. "
                "Middle: upper display limit divided by 4. Right: punctum outlines in yellow. White: synapse outline. "
                "Scale bar: 2 μm.")
CELLS_WORD = {1: "One", 2: "Two"}
SOURCE = ('FF 2026-12-05: "make seprate deck showing the granzyme B segmentation (and describingt how it wors)"; '
          'director "Figure 5 supplement description": "FF judges text on the slides, so build with this text"')
SOURCE_BOTH = ('director "Figure 5 supplement description", overnight plan 2026-12-05, exact text (standing go '
               'from FF; FF judges it on the slides)')
SOURCE_MONTAGES = ('director "Figure 5 supplement description", overnight plan 2026-12-05 (standing go from FF): '
                   'montage titles and footnotes exactly')
# --------------------------------------------------------------------------------------------------------------------
BULLET_LINE_IN = 28 / 72 * 1.2 + STEPS_GAP_PT / 72   # one 28 pt bullet line + its space after (fit check only)


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--no-export", action="store_true")
    args = ap.parse_args()

    montages = []   # (title, figure, footnote)
    for exp, tiles, gels, sheets, last_cells in MONTAGE_SETS:
        for gel in gels:
            for k in range(1, sheets + 1):
                n = CELLS_WORD[last_cells if k == sheets else 2]
                montages.append((MONTAGE_TITLE.format(gel=GEL_LABELS[gel], exp=exp),
                                 tiles / MONTAGE_FILE.format(gel=gel, k=k), MONTAGE_FOOT.format(n=n)))
    missing = [str(f) for f in [STEPS_PNG] + [m[1] for m in montages] if not f.exists()]
    if missing:
        sys.exit("[ERROR] missing figure(s):\n  " + "\n  ".join(missing))

    title, bullets, foot = STEPS
    slides = [{"title": title, "figure": STEPS_PNG, "bullets": bullets, "footnote": foot, "layout": "below",
               "bullet_gap_pt": STEPS_GAP_PT}]
    box = figure_box(slides[0])
    room = FOOT_TOP - (box["top"] + box["height"] + 0.1)
    need = len(bullets) * BULLET_LINE_IN
    print(f"steps slide: figure box {box['width']:.2f} x {box['height']:.2f} in; bullet room {room:.2f} in, "
          f"{len(bullets)} lines need about {need:.2f} in")
    if need > room:
        sys.exit("[STOP] the steps slide's bullets do not fit under the figure at 28 pt; not shrinking")
    slides += [{"title": t, "figure": fig, "bullets": [], "footnote": f, "layout": "top"} for t, fig, f in montages]

    lines = [TITLE_SLIDE, title, foot] + bullets
    montage_lines = [t for t, _, _ in montages] + [f for _, _, f in montages]
    data = pt.data_slides(pt.LAST_SEGMENTATION)
    if pipeline_lines(data[0]["groups"]) > PIPE_MAX_LINES:   # director: more than 14 lines -> two slides
        data = pt.data_slides(pt.LAST_SEGMENTATION, split=True)
    methods = data + [pt.GZB_SEGMENTATION]
    new = [SUBTITLE, pt.EXPERIMENTS_BOTH] + pt.CELLS_BOTH[:2] + [s["title"] for s in data]
    build(methods + slides, TITLE_SLIDE, SUBTITLE, OUT_PPTX,
          [(new, SOURCE_BOTH), (lines, SOURCE), (montage_lines, SOURCE_MONTAGES), (pt.lines(methods), pt.SOURCE)],
          export=not args.no_export)


if __name__ == "__main__":
    main()
