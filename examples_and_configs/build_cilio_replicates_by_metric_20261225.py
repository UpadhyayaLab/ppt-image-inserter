#!/usr/bin/env python
"""Ciliobrevin D replicates deck, ONE METRIC AT A TIME across every Jurkat Cilio D experiment and timepoint (FF
2026-12-25 via the director "Centrosome nuclear invagination visualization": "you should make a real ppt showing one
metric for all expts! maybe 2 slides each . not the huge table at beginning. look at ppt-inserter see what we have
done slewhere").

Same format and tool as the GzB granules replicates deck (ctl_mechanosensing/build_gzb_granules_replicates_deck.py,
deck K:/FF/PPT/PPT_autogeneration/actin_foci_ctl_mechanosensing paper/gzb_granules_replicates_20261210.pptx): one
plot per experiment side by side at ONE scale (same inches per pixel), the experiment in bold above each panel centered
over the plot's axes, a second regular line under it where a panel carries a mark, a footnote band; built by
deck_common.build -> batch_insert_images.py from a generated YAML config, approved-text and lint checks, slide PNG
export. Only the module constants that name the CTL paper (TEMPLATE, CONFIG_DIR) are pointed elsewhere here.

Panels are the existing styled PNGs (never re-rendered here): Jun 4 2023 from the other implementer's
platform_look_20261225\\styled, the five 2026 experiments from cilio_platform_look_20261225\\<tag>\\styled and
cilio_volcurv_look_20261225\\<tag>\\styled. Experiments in date order, never pooled; 7 panels per metric -> two slides
(4 + 3) so no panel is shrunk to fit one.

Usage (base miniforge python, PowerShell):
    & 'C:/Users/Upadhyaya_Lab/miniforge3/python.exe' examples_and_configs/build_cilio_replicates_by_metric_20261225.py [--metrics invag_depth ...] [--no-export]
"""
import argparse
import sys
from pathlib import Path

import numpy as np
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parent / "ctl_mechanosensing"))
import deck_common  # noqa: E402
from deck_common import FIG_BOTTOM, FOOT_PT, LABEL_PT, MARGIN, SLIDE_H, SLIDE_W, TITLE_BOTTOM, build, \
    footnote_lines, title_bottom  # noqa: E402
from build_actin_foci_early_times_deck import GRID_GAP, GRID_TOP, MISSING, STATS  # noqa: E402
from build_actin_foci_time_course_deck import LABEL_GAP, axes_span  # noqa: E402
from build_gzb_granules_replicates_deck import axes_x  # noqa: E402
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from ppt_image_inserter.longpath import path_exists, safe_path  # noqa: E402  (panel paths run past 260 characters)

# ---- settings --------------------------------------------------------------------------------------------------------
REPO = Path(__file__).resolve().parents[1]
OUT_DIR = "K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/CilioD"   # where the Cilio D decks go
OUT_PPTX = f"{OUT_DIR}/CilioD_replicates_by_metric_20261225.pptx"
deck_common.TEMPLATE = "K:/FF/PPT/PPT_autogeneration/actin_foci_ctl_mechanosensing paper/gzb_granule_line_profiles_template.pptx"  # read only: the GzB deck's own template
deck_common.CONFIG_DIR = REPO / "examples_and_configs/configs/live/Jurkats"

J04 = ("J:/FF/vim_data/ciliobrevin-D/20230604_MAC_CilioD/results_compilation/CilioD_20230604_7min_12min_20261225/"
       "for_paper_subset/platform_look_20261225")
J12 = ("L:/FF/Nucleus_H3K27me3/Ciliobrevin_Jurkats/06122026_firstReplicate_50uM30minCilio_7min_h3k27me3-640LP45_"
       "p561LP45_egfpCentrin2-488LP45_h405LP40_/results_compilation/Jurkats_Ciliobrevin_H3K27me3_20260612_20261112")
J13 = ("L:/FF/Nucleus_H3K27me3/Ciliobrevin_Jurkats/06132026_50uM30minCilio_7-12min_h3k27me3-640LP45_p561LP45_"
       "egfpCentrin2-488LP45_h405LP40_/results_compilation/Jurkats_Ciliobrevin_H3K27me3_20260613_20261112")
O29 = ("L:/FF/Nucleus_centrosome/ciliobrevin_fixed/10292026_jurkats_ciliobrevin_h3k27me3640LP45_p549LP45_"
       "egfpcentrin2488LP45_h405LP40_/results_compilation_20261101")
D19 = "L:/FF/Nucleus_centrosome/ciliobrevin_fixed/12192026_cilioTreatmentJurkats_/results_compilation/bTub_20261221"

NO_WORK = "Treatment did not work"       # FF 2026-12-25 ("teatment did not work", "Only June 2026"); dated in the footnote
FROM_MT = "Centrosome from MT"           # Dec 19: no centrin; explained in the footnote
# (label, second line or None, Jun 4 2023 timepoint suffix or the 2026 tag)
EXPS = [("Jun 4, 2023, 7 min", None, ("j04", "7min")),
        ("Jun 4, 2023, 12 min", None, ("j04", "12min")),
        ("Jun 12, 2026, 7 min", NO_WORK, (J12, "jun12_2026_7min")),
        ("Jun 13, 2026, 7 min", NO_WORK, (J13, "jun13_2026_7min")),
        ("Jun 13, 2026, 12 min", NO_WORK, (J13, "jun13_2026_12min")),
        ("Oct 29, 2026, 7 min", None, (O29, "oct29_2026_7min")),
        ("Dec 19, 2026, 7 min", FROM_MT, (D19, "dec19_2026_7min"))]
SPLIT = 4                                # slide 1: the first four panels, slide 2: the rest (date order)
PANEL_LABEL_PT = 20                      # 24 (deck_common LABEL_PT) runs "Treatment did not work" off the 4th panel's slot

# metric key: (slide title, 2026 look folder, file stem, 2026 styled subfolder, Jun 4 2023 styled subfolder, shared y)
# Invag. Depth: the restyle to one y range, 0-5.6 (run_cilio_deck_restyle_invag_depth_20261225.m, figure-reviewer
# 2026-12-25), Jun 4 2023 without its in-image title
METRICS = {"invag_depth": ("Invag. Depth: Ctrl vs Cilio D", "cilio_platform_look_20261225", "chull_max_D_by_cent",
                           "styled_deck", "styled_deck_cilio", False)}
SAME_Y = "Same y-axis range in all panels"   # off for invag_depth: slide 2's footnote ran to 3 lines (band holds 2)

DRUG = "Cilio D = 50 µM ciliobrevin D"
FOOT_NO_WORK = "Treatment did not work: FF, 2026-12-25"
FOOT_FROM_MT = "Centrosome from MT: no centrin stain"
SOURCE_REUSED = "approved for actin_foci_early_times (statistics footnote); reused per the GzB replicates precedent"
SOURCE_NEW = None   # titles, panel labels and the other footnote lines: written for this deck; set on FF's OK
# ----------------------------------------------------------------------------------------------------------------------


def panel_file(metric, where):
    look, stem, sub26, sub04 = METRICS[metric][1:5]
    if where[0] == "j04":
        return f"{J04}/{sub04}/{stem}_{where[1]}.png"
    return f"{where[0]}/for_paper_subset/{look}/{where[1]}/{sub26}/{stem}.png"


def panels(title, files, exps, footnote, wmax):
    """As build_gzb_granules_replicates_deck.panels: side by side at one scale, as large as fits above the footnote;
    the experiment bold above each panel, centered over its axes; its mark (if any) in regular weight on the line under."""
    for f in files:                      # need() with the long-path test (its Path.exists fails past 260 characters)
        if not path_exists(f):
            MISSING.append(f)
    if MISSING:
        return None
    sizes = [Image.open(safe_path(f)).size for f in files]
    gap = GRID_GAP[0]
    label_h = PANEL_LABEL_PT * 1.2 / 72
    top = GRID_TOP + 2 * label_h + LABEL_GAP
    bottom = min(FIG_BOTTOM, SLIDE_H - MARGIN - footnote_lines(footnote) * FOOT_PT * 1.2 / 72 - 0.1)
    n = max(SPLIT, len(files))   # both slides of a metric at the SAME scale: size for a full slide of SPLIT panels,
    # from the widest panel of the WHOLE metric (wmax, passed in), not of this slide (slide 1 came out 6 % smaller)
    scale = min((SLIDE_W - 2 * MARGIN - gap * (n - 1)) / (n * wmax), (bottom - top) / max(h for _, h in sizes))
    x = (SLIDE_W - scale * sum(w for w, _ in sizes) - gap * (len(files) - 1)) / 2
    figures, positions, labels = [], [], []
    for f, (lab, mark, _), (w, h) in zip(files, exps, sizes):
        figures.append(f)
        positions.append({"left": x, "top": top, "width": w * scale, "height": h * scale})
        x0, x1 = axes_x(safe_path(f))
        box = {"left": x + x0 * scale, "top": GRID_TOP, "width": (x1 - x0 + 1) * scale, "height": label_h,
               "center": True, "bold": True}
        labels.append((lab, box))
        if mark:
            labels.append((mark, dict(box, top=GRID_TOP + label_h, bold=False)))
        x += w * scale + gap
    return {"title": title, "figures": figures, "positions": positions, "labels": labels, "label_pt": PANEL_LABEL_PT,
            "footnote": footnote, "layout": "grid"}


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--metrics", nargs="+", default=list(METRICS))
    ap.add_argument("--no-export", action="store_true")
    args = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if Path(OUT_DIR, "~$" + Path(OUT_PPTX).name).exists():
        sys.exit(f"[STOP] {OUT_PPTX} is open in PowerPoint (lock file); not building")

    slides = []
    for m in args.metrics:
        title = METRICS[m][0]
        every = [panel_file(m, e[2]) for e in EXPS]
        wmax = max((Image.open(safe_path(f)).size[0] for f in every if path_exists(f)), default=1)
        for part, exps in enumerate([EXPS[:SPLIT], EXPS[SPLIT:]], start=1):
            files = [panel_file(m, e[2]) for e in exps]
            foot = [STATS, "; ".join([DRUG] + ([FOOT_NO_WORK] if any(e[1] == NO_WORK for e in exps) else [])
                                     + ([FOOT_FROM_MT] if any(e[1] == FROM_MT for e in exps) else [])
                                     + ([SAME_Y] if METRICS[m][5] else []))]
            slides.append(panels(f"{title} ({part} of 2)", files, exps, foot, wmax))
    if MISSING:
        sys.exit("[STOP] missing files (no substitutes):\n  " + "\n  ".join(MISSING))
    for s in slides:
        if title_bottom(s["title"]) > TITLE_BOTTOM:
            sys.exit(f"[STOP] title wraps: {s['title']}")
        print(s["title"], [(round(p["width"], 2), round(p["height"], 2)) for p in s["positions"]],
              f"footnote {footnote_lines(s['footnote'])} line(s)")

    new = sorted({s["title"] for s in slides} | {t for s in slides for t, _ in s["labels"]} |
                 {s["footnote"][1] for s in slides})
    groups = [([STATS], SOURCE_REUSED)] + ([(new, SOURCE_NEW)] if SOURCE_NEW else [])
    build(slides, None, None, OUT_PPTX, groups, export=not args.no_export)


if __name__ == "__main__":
    main()
