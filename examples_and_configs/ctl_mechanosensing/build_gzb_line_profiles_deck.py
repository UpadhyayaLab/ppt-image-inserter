#!/usr/bin/env python
"""Build the two GzB line-profile decks: pilot (15 random polarized cells per stiffness) and all polarized cells.

Each deck: title; five methods slides (pipeline_text.py: data and cell selection, GzB puncta segmentation, actin foci
segmentation, line profiles, foci density); F-actin line profiles averaged per cell and per punctum; actin foci
density by distance to the nearest GzB punctum. The all-polarized deck also has FF's three raw-data slides of this
experiment, copied unchanged from his deck right after "Data and cell selection" (12 slides; pilot 9).
Figures are the analysis's *_slide.png files from each deck's run folder. Layout, sizes and run folders: deck_common.py.

Usage (both decks; --deck <stem> for one, --no-export to skip the PNG export):
    C:/Users/Upadhyaya_Lab/miniforge3/python.exe examples_and_configs/ctl_mechanosensing/build_gzb_line_profiles_deck.py
"""
import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from deck_common import DECK_DIR, RUN_ALL, RUN_PILOT, build  # noqa: E402
import pipeline_text as pt  # noqa: E402

# ---- settings and slide text --------------------------------------------------------------------------------------
TITLE_SLIDE = "GzB puncta and actin foci: line profiles"
SUBTITLE = "20240620, polarized cells, 1.5 / 6 / 12 kPa"
# Raw data: FF's slides "Actin and granules at the synapse", 2024-06-20, 1.5 / 6 / 12 kPa (FF 2026-12-05: "we could
# just insert the raw data here - before the nalysis. I mean copying the slides exactly"). His deck is only read.
RAW_DATA_DECK = "K:/FF/PPT/Actin_foci_granules_PPT/20260124_Actin Foci, Granules.pptx"
RAW_DATA_SLIDES = [52, 53, 54]   # slide numbers in his deck, as PowerPoint shows them
RAW_DATA_AT = 3                  # deck slide number of the first copy: right after "Data and cell selection"
# deck stem: (run folder, subtitle, last bullet(s) of "Data and cell selection", raw-data slides copied)
DECKS = {
    "gzb_granule_line_profiles_20240620": (RUN_PILOT, SUBTITLE + " (pilot, 45 cells)", pt.LAST_PILOT, []),
    "gzb_granule_line_profiles_20240620_all_polarized": (RUN_ALL, SUBTITLE, pt.LAST_ALL_POLARIZED, RAW_DATA_SLIDES),
}
TITLE_P = "F-actin along lines through GzB puncta"
ENDS = "F-actin is divided by its value at the line ends, 1.5 μm from the punctum."
MIN3 = " Cells with at least 3 puncta."
# (figure under the run folder, title, bullets, footnote, layout)
FIGURES = [
    ("granule_line_profiles/fig_granule_line_profiles_per_cell_slide.png", TITLE_P, ["Averaged per cell"],
     f"Mean ± SEM over cells. Profiles averaged with their mirror image. {ENDS}{MIN3}", "top"),
    ("granule_line_profiles/fig_granule_line_profiles_per_punctum_slide.png", TITLE_P, ["Averaged per punctum"],
     f"Mean ± SEM over puncta. Profiles averaged with their mirror image. {ENDS}{MIN3}", "top"),
    ("foci_density_vs_granule_distance/fig_foci_density_vs_granule_distance_slide.png",
     "Actin foci density by distance to the nearest GzB punctum", [],
     f"Mean ± SEM over cells. Foci counted as focus centers per μm² of synapse.{MIN3}", "top"),
]
# Approval of each line, for the approved-text file (all via director "Figure 5 supplement description")
SOURCE_TITLES = 'FF 2026-12-05 saw the exact slide text and said "go" (via director "Figure 5 supplement description")'
SOURCE_REST = ('FF 2026-12-05: "i cannot approe text in this manner. just ok for now." '
               '(via director "Figure 5 supplement description")')
SOURCE_NEW = ('FF 2026-12-05: "we need methods slide(s) at the begining, be clear and concie"; director "Figure 5 '
              'supplement description": "FF judges text on the slides, so build with this text"')
SOURCE_DROP_GZB = ('FF 2026-12-05: "the granzme b profiles have very little to offer here", "drop both"; new title '
                   'from director "Figure 5 supplement description"')
# --------------------------------------------------------------------------------------------------------------------


def build_deck(stem, export):
    run, subtitle, last, raw = DECKS[stem]
    methods = [pt.data_slide(last), pt.GZB_SEGMENTATION, pt.FOCI_SEGMENTATION, pt.LINE_PROFILES, pt.FOCI_DENSITY]
    slides = list(methods)
    for rel, title, bullets, footnote, layout in FIGURES:
        fig = Path(run) / rel
        if not fig.exists():
            sys.exit(f"[ERROR] missing figure {fig}")
        slides.append({"title": title, "figure": fig, "bullets": bullets, "footnote": footnote, "layout": layout})
    at = RAW_DATA_AT - 2   # index in slides (the title slide is not in the list)
    slides[at:at] = [{"layout": "copy", "source": RAW_DATA_DECK, "slide": n} for n in raw]

    approved = [
        ([TITLE_SLIDE, SUBTITLE] + [f[1] for f in FIGURES if f[1] != TITLE_P], SOURCE_TITLES),
        ([b for f in FIGURES for b in f[2]], SOURCE_REST),
        ([subtitle] + [f[3] for f in FIGURES], SOURCE_NEW),
        ([TITLE_P], SOURCE_DROP_GZB),
        (pt.lines(methods), pt.SOURCE),
    ]
    build(slides, TITLE_SLIDE, subtitle, f"{DECK_DIR}/{stem}.pptx", approved, export=export)


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--deck", choices=list(DECKS), action="append", help="build only this deck (repeatable)")
    ap.add_argument("--no-export", action="store_true")
    args = ap.parse_args()
    for stem in args.deck or DECKS:
        build_deck(stem, export=not args.no_export)


if __name__ == "__main__":
    main()
