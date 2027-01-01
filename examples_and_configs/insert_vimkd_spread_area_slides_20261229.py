"""
insert_vimkd_spread_area_slides_20261229.py

Spread-area deck for the fixed-Jurkat vimentin-knockdown all-experiments set (10 experiments, siCtrl vs siVim),
modeled on VimKD_Jurkats_siCtrl_vs_siVim_all_summary.pptx. Reuses that deck's builder
(insert_vimkd_all_summary_slides.py: title slide, one by-day violin per slide, same layout constants); the panel list,
titles and output path differ, and per FF the title slide has no subtitle and there is no family divider slide.

Panels:
  - actin_bottom_mask_area_by_day.png, actin_MIP_area_by_day.png: by_day_violin_panels replot of 2026-12-29
    (results.mat as of that date; Jun 28 2022 siVim n = 109).
  FF 2026-12-29: "just remove nuc aspect ratio stuff" -> no nuclear aspect ratio slide.

Usage:
    conda run -n PPT_editing python examples_and_configs/insert_vimkd_spread_area_slides_20261229.py
"""

import os
import sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import insert_vimkd_all_summary_slides as base  # noqa: E402

RC = Path("M:/FF/FF_4TB_2_Backup_fullHD/Vimentin_Project_2ndharddrive/VimentinKD_NucleusData_Fixed/results_compilation")
NEW = RC / "VimKD_spread_area_by_day_violins_20261229"

OUTPUT_PATH = Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/VimentinKD/"
                   "VimKD_Jurkats_siCtrl_vs_siVim_spread_area_20261229.pptx")

DECK_TITLE = "Vimentin knockdown: cell spread area (all experiments)"

SLIDES = [
    (NEW / "actin_bottom_mask_area_by_day.png", "Synapse area (bottom plane)"),
    (NEW / "actin_MIP_area_by_day.png", "Actin MIP area"),
]


def main():
    if OUTPUT_PATH.exists():
        sys.exit("Refusing to overwrite existing deck: {}".format(OUTPUT_PATH))
    missing = [str(p) for p, _ in SLIDES if not p.exists()]
    if missing:
        sys.exit("Missing panel(s): {}".format(missing))

    prs = Presentation()
    prs.slide_width = Inches(base.SLIDE_W)
    prs.slide_height = Inches(base.SLIDE_H)
    base.build_title_slide(prs, DECK_TITLE, "-")
    # FF 2026-12-29: "remove subtitle from first slide and second slide entirly" -> title slide keeps only the title
    # (the builder's subtitle box is dropped), and no family divider slide.
    sub = prs.slides[0].shapes[1]
    sub._element.getparent().remove(sub._element)
    for path, title in SLIDES:
        base.build_slide(prs, title, path)
        print("  [OK] {} -> {!r}".format(path, title))
    prs.save(str(OUTPUT_PATH))
    print("Done. {} slides written to:\n  {}".format(len(prs.slides._sldIdLst), OUTPUT_PATH))


if __name__ == "__main__":
    main()
