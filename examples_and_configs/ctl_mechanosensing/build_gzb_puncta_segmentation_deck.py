#!/usr/bin/env python
"""Build the GzB puncta segmentation deck (FF 2026-12-05: "make seprate deck showing the granzyme B segmentation (and
describingt how it wors). with montages. several cells per slide").

13 slides: title; two methods slides (pipeline_text.py: data and cell selection, GzB puncta segmentation);
"How GzB puncta are found" (steps figure across the slide under the title, bullets under it); nine montage slides,
1.5 kPa 1-3, 6 kPa 1-3, 12 kPa 1-3 (figure under the title, no bullets). Layout, sizes and run folders: deck_common.py.

Usage (--no-export to skip the PNG export):
    C:/Users/Upadhyaya_Lab/miniforge3/python.exe examples_and_configs/ctl_mechanosensing/build_gzb_puncta_segmentation_deck.py
"""
import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from deck_common import DECK_DIR, FOOT_TOP, RUN_ALL, RUN_PILOT, build, figure_box  # noqa: E402
import pipeline_text as pt  # noqa: E402

# ---- settings and slide text --------------------------------------------------------------------------------------
OUT_PPTX = f"{DECK_DIR}/gzb_puncta_segmentation_20240620.pptx"
STEPS_PNG = Path(RUN_ALL) / "spot/fig_gzb_segmentation_steps_slide.png"
TILES_DIR = Path(RUN_PILOT) / "tiles"                      # slide_montage_<gel>_<k>.png
GELS = {"1p5kPa": "1.5 kPa", "6kPa": "6 kPa", "12kPa": "12 kPa"}   # file-name gel -> slide label, in slide order
MONTAGES_PER_GEL = 3

TITLE_SLIDE = "GzB puncta segmentation"
SUBTITLE = "20240620, polarized cells, 1.5 / 6 / 12 kPa"
STEPS = ("How GzB puncta are found",
         ["GzB: maximum projection of the synapse planes",
          "Band-pass filter keeps spot-sized signal",
          "Peaks above one fixed threshold are punctum centers",
          "Each punctum: connected pixels above half its peak"],
         "Threshold 2.5, one value for all gels. Red: punctum centers. Yellow: punctum outlines. White: synapse "
         "outline. Scale bar: 1 μm. Filtered images shown with gamma 0.4.")
STEPS_GAP_PT = 6   # space after each steps bullet (director 2026-12-05: text stays 28 pt)
MONTAGE_TITLE = "GzB puncta on {gel}"
MONTAGE_FOOT = ("Five of 15 randomly chosen polarized cells per stiffness. Top: GzB, own display range per cell. "
                "Bottom: punctum outlines in yellow. White: synapse outline. Scale bar: 2 μm.")
SOURCE = ('FF 2026-12-05: "make seprate deck showing the granzyme B segmentation (and describingt how it wors)"; '
          'director "Figure 5 supplement description": "FF judges text on the slides, so build with this text"')
# --------------------------------------------------------------------------------------------------------------------
BULLET_LINE_IN = 28 / 72 * 1.2 + STEPS_GAP_PT / 72   # one 28 pt bullet line + its space after (fit check only)


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--no-export", action="store_true")
    args = ap.parse_args()

    montages = [(label, TILES_DIR / f"slide_montage_{gel}_{k}.png")
                for gel, label in GELS.items() for k in range(1, MONTAGES_PER_GEL + 1)]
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
    slides += [{"title": MONTAGE_TITLE.format(gel=label), "figure": fig, "bullets": [], "footnote": MONTAGE_FOOT,
                "layout": "top"} for label, fig in montages]

    lines = [TITLE_SLIDE, SUBTITLE, title, foot, MONTAGE_FOOT] + bullets + [s["title"] for s in slides[1:]]
    methods = [pt.data_slide(pt.LAST_SEGMENTATION), pt.GZB_SEGMENTATION]
    build(methods + slides, TITLE_SLIDE, SUBTITLE, OUT_PPTX, [(lines, SOURCE), (pt.lines(methods), pt.SOURCE)],
          export=not args.no_export)


if __name__ == "__main__":
    main()
