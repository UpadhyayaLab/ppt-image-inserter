#!/usr/bin/env python
"""Build the GzB puncta segmentation deck (FF 2026-12-05: "make seprate deck showing the granzyme B segmentation (and
describingt how it wors). with montages. several cells per slide").

Slides: title; two methods slides, text only (pipeline_text.py: data, GzB puncta pipeline);
"How GzB puncta are found" (the steps figure across the slide under the title, bullets under it);
nine montage slides, 1.5 kPa 1-3, 6 kPa 1-3, 12 kPa 1-3 (2 rows x 5 cells each, figure under the title, no bullets).
Layout and sizes: deck_common.py.

Text: all of it in the block below, for quick changes; the approved-text file is written from it with its source.

Usage:
    C:/Users/Upadhyaya_Lab/miniforge3/python.exe examples_and_configs/ctl_mechanosensing/build_gzb_puncta_segmentation_deck.py
        --steps-png <all-polarized folder>/spot/fig_gzb_segmentation_steps_slide.png
        --tiles-dir <pilot folder>/tiles
    (--out-pptx <path> for a test build elsewhere; --no-export to skip the PNG export)
"""
import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from deck_common import FOOT_TOP, build, figure_box  # noqa: E402
import pipeline_text as pt  # noqa: E402

OUT_PPTX = "K:/FF/PPT/PPT_autogeneration/actin_foci_ctl_mechanosensing paper/gzb_puncta_segmentation_20240620.pptx"
GELS = {"1p5kPa": "1.5 kPa", "6kPa": "6 kPa", "12kPa": "12 kPa"}   # file-name gel -> slide label, in slide order
MONTAGES_PER_GEL = 3

# ---- slide text ---------------------------------------------------------------------------------------------------
TITLE_SLIDE = "GzB puncta segmentation"
SUBTITLE = "20240620, polarized cells, 1.5 / 6 / 12 kPa"
STEPS = ("How GzB puncta are found",
         ["GzB: maximum projection of the synapse planes",
          "Band-pass filter keeps spot-sized signal",
          "Peaks above one fixed threshold are punctum centers",
          "Each punctum: connected pixels above half its peak"],
         "Threshold 2.5, one value for all gels. Red: punctum centers. Yellow: punctum outlines. White: synapse outline. Scale bar: 1 μm. "
         "Filtered images shown with gamma 0.4.")
MONTAGE_TITLE = "GzB puncta on {gel}"
MONTAGE_FOOT = ("Five of 15 randomly chosen polarized cells per stiffness. Top: GzB, own display range per cell. "
                "Bottom: punctum outlines in yellow. White: synapse outline. Scale bar: 2 μm.")
SOURCE = ('FF 2026-12-05: "make seprate deck showing the granzyme B segmentation (and describingt how it wors)"; '
          'director "Figure 5 supplement description": "FF judges text on the slides, so build with this text"')
# --------------------------------------------------------------------------------------------------------------------
STEPS_GAP_PT = 6   # space after each slide-2 bullet (director 2026-12-05, option (a): text stays 28 pt)
BULLET_LINE_IN = 28 / 72 * 1.2 + STEPS_GAP_PT / 72   # one 28 pt bullet line + its space after (fit check only)


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--steps-png", required=True, type=Path)
    ap.add_argument("--tiles-dir", required=True, type=Path)
    ap.add_argument("--out-pptx", default=OUT_PPTX)
    ap.add_argument("--no-export", action="store_true")
    args = ap.parse_args()

    figs = [args.steps_png] + [args.tiles_dir / f"slide_montage_{g}_{k}.png"
                               for g in GELS for k in range(1, MONTAGES_PER_GEL + 1)]
    missing = [str(f) for f in figs if not f.exists()]
    if missing:
        sys.exit("[ERROR] missing figure(s):\n  " + "\n  ".join(missing))

    title, bullets, foot = STEPS
    slides = [{"title": title, "figure": args.steps_png, "bullets": bullets, "footnote": foot, "layout": "below",
               "bullet_gap_pt": STEPS_GAP_PT}]
    box = figure_box(slides[0])
    room = FOOT_TOP - (box["top"] + box["height"] + 0.1)
    need = len(bullets) * BULLET_LINE_IN
    print(f"slide 2: figure box {box['width']:.2f} x {box['height']:.2f} in; bullet room {room:.2f} in, "
          f"{len(bullets)} lines need about {need:.2f} in")
    if need > room:
        sys.exit("[STOP] slide 2's bullets do not fit under the figure at 28 pt; not shrinking (director's rule)")

    for gel, label in GELS.items():
        for k in range(1, MONTAGES_PER_GEL + 1):
            slides.append({"title": MONTAGE_TITLE.format(gel=label), "figure": args.tiles_dir /
                           f"slide_montage_{gel}_{k}.png", "bullets": [], "footnote": MONTAGE_FOOT, "layout": "top"})

    lines = [TITLE_SLIDE, SUBTITLE, title, foot, MONTAGE_FOOT] + bullets + [s["title"] for s in slides[1:]]
    methods = [pt.p1_data(pt.LAST_SEGMENTATION), pt.P3_GZB]
    build(methods + slides, TITLE_SLIDE, SUBTITLE, args.out_pptx, [(lines, SOURCE), (pt.lines(methods), pt.SOURCE)],
          export=not args.no_export)


if __name__ == "__main__":
    main()
