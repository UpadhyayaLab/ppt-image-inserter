#!/usr/bin/env python
"""Build the GzB granule line-profile deck (FF 2026-12-05: "make a real ppt based on this", the page "GzB granule
line profiles") from the slide versions of the analysis figures (*_slide.png), one figure per slide, as large as fits.

Slides: title; five methods slides, text only (pipeline_text.py; FF 2026-12-05: "we need methods slide(s) at the
begining", then "not sufficient detail! look at my actin foci ppt"); "Where the lines are read" (square figure left, bullets right); two line-profile slides and the density
slide (bullets in one band under the title, figure under them). Layout and sizes: deck_common.py.

Text: all of it in the block below, for quick changes; the approved-text file is written from it with its source.

Usage:
    C:/Users/Upadhyaya_Lab/miniforge3/python.exe examples_and_configs/ctl_mechanosensing/build_gzb_line_profiles_deck.py
        --profiles-dir <...>/granule_line_profiles --density-dir <...>/foci_density_vs_granule_distance
        [--out-pptx <...>/gzb_granule_line_profiles_20240620_all_polarized.pptx]   (default: the pilot deck)
    (--no-export to skip the PNG export)
"""
import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from deck_common import build  # noqa: E402
import pipeline_text as pt  # noqa: E402

OUT_PPTX = "K:/FF/PPT/PPT_autogeneration/actin_foci_ctl_mechanosensing paper/gzb_granule_line_profiles_20240620.pptx"

# ---- slide text ---------------------------------------------------------------------------------------------------
TITLE_SLIDE = "GzB puncta and actin foci: line profiles"
SUBTITLE = "20240620, polarized cells, 1.5 / 6 / 12 kPa"
SUBTITLE_BY_DECK = {"gzb_granule_line_profiles_20240620": SUBTITLE + " (pilot, 45 cells)"}   # other decks: SUBTITLE
TITLE_P = "F-actin along lines through GzB puncta"   # GzB rows dropped (FF 2026-12-05: "drop both")
ENDS = "F-actin is divided by its value at the line ends, 1.5 μm from the punctum."
MIN3 = " Cells with at least 3 puncta."
# (folder key, figure file, title, bullets, footnote, layout)
FIGURES = [
    ("profiles", "fig_verification_line_positions_slide.png", "Where the lines are read",
     ["50 lines through each GzB punctum", "Length ±1.5 μm"],
     "Yellow: 1.5 μm circles (left) and the 50 lines (right). Red: GzB punctum centers. White: synapse outline. "
     "Dashed box: zoomed area. Scale bars: 2 μm (left), 0.5 μm (right).", "side"),
    ("profiles", "fig_granule_line_profiles_per_cell_slide.png", TITLE_P, ["Averaged per cell"],
     f"Mean ± SEM over cells. Profiles averaged with their mirror image. {ENDS}{MIN3}", "top"),
    ("profiles", "fig_granule_line_profiles_per_punctum_slide.png", TITLE_P, ["Averaged per punctum"],
     f"Mean ± SEM over puncta. Profiles averaged with their mirror image. {ENDS}{MIN3}", "top"),
    ("density", "fig_foci_density_vs_granule_distance_slide.png",
     "Actin foci density by distance to the nearest GzB punctum", [],
     f"Mean ± SEM over cells. Foci counted as focus centers per μm² of synapse.{MIN3}", "top"),
]
SOURCE_TITLES = 'FF 2026-12-05 saw the exact slide text and said "go" (via director "Figure 5 supplement description")'
SOURCE_REST = ('FF 2026-12-05: "i cannot approe text in this manner. just ok for now." '
               '(via director "Figure 5 supplement description")')
SOURCE_NEW = ('FF 2026-12-05: "we need methods slide(s) at the begining, be clear and concie"; director "Figure 5 '
              'supplement description": "FF judges text on the slides, so build with this text"')
SOURCE_DROP_GZB = ('FF 2026-12-05: "the granzme b profiles have very little to offer here", "drop both"; new title '
                   'from director "Figure 5 supplement description"')
# Methods slides: pipeline_text.py
# --------------------------------------------------------------------------------------------------------------------


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--profiles-dir", required=True, type=Path)
    ap.add_argument("--density-dir", required=True, type=Path)
    ap.add_argument("--out-pptx", default=OUT_PPTX)
    ap.add_argument("--no-export", action="store_true")
    args = ap.parse_args()
    dirs = {"profiles": args.profiles_dir, "density": args.density_dir}

    pilot = Path(args.out_pptx).stem in SUBTITLE_BY_DECK
    methods = [pt.p1_data(pt.LAST_PILOT if pilot else pt.LAST_ALL_POLARIZED), pt.P3_GZB,
               pt.P4_FOCI, pt.P5_PROFILES, pt.P6_DENSITY]
    slides = list(methods)
    for key, name, title, bullets, footnote, layout in FIGURES:
        fig = dirs[key] / name
        if not fig.exists():
            sys.exit(f"[ERROR] missing figure {fig}")
        slides.append({"title": title, "figure": fig, "bullets": bullets, "footnote": footnote, "layout": layout})

    subtitle = SUBTITLE_BY_DECK.get(Path(args.out_pptx).stem, SUBTITLE)
    old_titles = [TITLE_SLIDE, SUBTITLE] + [f[2] for f in FIGURES if f[2] != TITLE_P]
    old_rest = [b for f in FIGURES for b in f[3]] + [FIGURES[0][4]]
    new = [subtitle] + [f[4] for f in FIGURES[1:]]
    build(slides, TITLE_SLIDE, subtitle, args.out_pptx,
          [(old_titles, SOURCE_TITLES), (old_rest, SOURCE_REST), (new, SOURCE_NEW), ([TITLE_P], SOURCE_DROP_GZB),
           (pt.lines(methods), pt.SOURCE)],
          export=not args.no_export)


if __name__ == "__main__":
    main()
