#!/usr/bin/env python
"""Build the live-cell centrosome-granule follow-up deck (FF 2026-12-07, via director ctl-mechanosensing-7a: one new
deck in K:/FF/PPT/PPT_autogeneration, "ppt agent will build it").

Ten slides, no title slide. Slide text and image paths: slides_handoff_20261207.md (ctl-mechanosensing-25, with
slide 10 from ctl-mechanosensing-dd); FF on the text, 2026-12-07: "1. it doesn't matter" (accepted as it stands), on
cell 9: "3. show onslide". Two images per slide at most, each with its label under it ("pair" layout); slides 9-10
one figure across the slide. Long titles break before the date ("\v"), so PowerPoint never splits a date at its
hyphen. Layout and sizes: deck_common.py.

Usage (--no-export to skip the PNG export):
    C:/Users/Upadhyaya_Lab/miniforge3/python.exe examples_and_configs/ctl_mechanosensing/build_live_cell_followup_deck.py
"""
import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from deck_common import FOOT_MAX_LINES, build, footnote_lines, title_bottom  # noqa: E402

# ---- settings and slide text --------------------------------------------------------------------------------------
OUT_PPTX = ("K:/FF/PPT/PPT_autogeneration/CTL_live_cell_centrosome_granule/"
            "live_cell_centrosome_granule_followup_20261207.pptx")
HANDOFF = ("K:/FF/Papers/ctl_mechanosensing/Manuscript/notes/methods_verification_20261125/live_cell_sources_20261207/"
           "slides_handoff_20261207.md")
LIVE = "G:/FF/centrosome_granule/CTL_live_cell"
A = (f"{LIVE}/20240416_Activated_CTLs_Gels_EGFP-Centrin-2_LysoTracker-Red/3p0/cells/centrin2_lysotracker/frames/"
     "cent_lytic_granule_progress/granule_time_MIP/granule_bottom_plane")
S = f"{LIVE}/combined_results/with_beads/DMSO_CK666_SMIFH2"
C = f"{LIVE}/combined_results/slide_crops_20261207"
ZFIG = (f"{LIVE}/20250510_Activated_CTLs_Centrin2/bg_sub_fovs/3p0/no_treatment/cells/frames/"
        "cent_lytic_granule_figures_20261207/z50z75_slide/z50z75_onecell_cell1_20261207_thresholds_v5.png")
CALIB = f"{LIVE}/combined_results/plane_bead_calibration_20261207/plane_minus_bead_histograms_20261207.png"


def crop(name):
    return f"{C}/{name}_crop_v2_20261207.png"


def curve(gel, cut):
    return f"{S}/{gel}_all_cells_20250504_ver_20261207_9b_cent{cut}/centrosome_proportion_polarized_font120_tall_20261207.png"


T_APRIL = "Granule plane found at the lowest imaged plane(2024-04-16, 1.5 kPa)"
F_APRIL = "No bead images for this experiment, so the plane cannot be checked against the gel surface."
T_FAR = "Granule plane more than 1 μm from the bead surface(2025-05-10, 1.5 kPa)"
F_FAR = ("Distance from the granule plane to the bead surface away from the cell. Cells over 1 μm were left out of "
         "the polarization analysis.")
F_SLIDE6 = None   # no footnote (ctl-mechanosensing-7a 2026-12-07: the draft rests on an unverified email-to-cell link)
F_CURVES = ("Black: DMSO; blue: CK666; red: SMIFH2. Polarized cells / all cells at 15 min. Synapse from the bead "
            "surface. Fisher's exact test, DMSO vs CK666 and DMSO vs SMIFH2.")

PAIRS = [   # (title, [(image, [label lines])], footnote)
    (T_APRIL, [(crop("20240416_3p0_Cell_2_granule_bottom_plane"), ["Cell 2"]),
               (f"{A}/Cell_25_granule_bottom_plane.jpg", ["Cell 25"])], F_APRIL),
    (T_APRIL, [(crop("20240416_3p0_Cell_42_granule_bottom_plane"), ["Cell 42"]),
               (f"{A}/Cell_43_granule_bottom_plane.jpg", ["Cell 43"])], F_APRIL),
    (T_APRIL, [(crop("20240416_3p0_Cell_45_granule_bottom_plane"), ["Cell 45"])], F_APRIL),
    (T_FAR, [(crop("20250510_3p0_Cell_7_bead_xz_MIP_brightened"), ["Cell 7: 1.73 μm"]),
             (crop("20250510_3p0_Cell_9_bead_xz_MIP_brightened"), ["Cell 9: 1.09 μm"])], F_FAR),
    (T_FAR, [(crop("20250510_3p0_Cell_21_bead_xz_MIP_brightened"), ["Cell 21: 1.99 μm"])], F_FAR),
    ("Cell 1, 2025-05-10, 1.5 kPa", [(crop("20250510_3p0_Cell_1_bead_xz_MIP_brightened"), ["Cell 1"])], F_SLIDE6),
    ("Centrosome polarization with inhibitors, 1.5 kPa:cutoff 2.5 vs 2 μm",
     [(curve("3p0", "2p5"), ["2.5 μm: 21/34, 5/20, 6/23", "p = 0.012, 0.014"]),
      (curve("3p0", "2"), ["2 μm: 20/34, 5/20, 6/23", "p = 0.024, 0.029"])], F_CURVES),
    ("Centrosome polarization with inhibitors, 12 kPa:cutoff 2.5 vs 2 μm",
     [(curve("8p0", "2p5"), ["2.5 μm: 25/33, 15/26, 6/22", "p = 0.17, 0.0007"]),
      (curve("8p0", "2"), ["2 μm: 25/33, 15/26, 6/22", "p = 0.17, 0.0007"])], F_CURVES),
]
SINGLES = [   # (title, image, footnote): one figure across the slide
    ("Granule plane vs bead surface, per cell", CALIB,
     "Granule plane without the current 0.39 μm offset, minus the bead surface under the centrosome; median over "
     "time per cell."),
    ("Live granule Z50 and Z75, one cell, two smoothing options", ZFIG,
     "Heights from the granule synapse plane. Dotted lines: 2, 3 and 4 μm."),
]
SOURCE = (f'FF 2026-12-07 via ctl-mechanosensing-7a, on the text of {HANDOFF}: "1. it doesn\'t matter" (accepted as '
          'it stands); cell 9: "3. show onslide"')
# --------------------------------------------------------------------------------------------------------------------


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--no-export", action="store_true")
    args = ap.parse_args()

    slides = [{"title": t, "figures": [f for f, _ in imgs], "labels": [lab for _, lab in imgs], "footnote": foot,
               "layout": "pair", "figure_top": title_bottom(t)} for t, imgs, foot in PAIRS]
    slides += [{"title": t, "figure": f, "bullets": [], "footnote": foot, "layout": "top",
                "figure_top": title_bottom(t)} for t, f, foot in SINGLES]

    images = [f for s in slides for f in s.get("figures", [s.get("figure")])]
    missing = [f for f in images if not Path(f).exists()]
    if missing:
        sys.exit("[ERROR] missing image(s):\n  " + "\n  ".join(missing))
    for k, s in enumerate(slides, 1):
        if s["footnote"] is None:
            print(f"[OPEN] slide {k} '{s['title']}': no footnote yet")
        elif footnote_lines(s["footnote"]) > FOOT_MAX_LINES:
            sys.exit(f"[STOP] slide {k}: the footnote needs {footnote_lines(s['footnote'])} lines; not shrinking")

    lines = [part for s in slides for part in s["title"].split("")]   # the deck reads a title line by line
    lines += [s["footnote"] for s in slides if s["footnote"]]
    lines += [line for s in slides for lab in s.get("labels", []) for line in lab]
    build(slides, None, None, OUT_PPTX, [(lines, SOURCE)], export=not args.no_export)


if __name__ == "__main__":
    main()
