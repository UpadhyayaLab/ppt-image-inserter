#!/usr/bin/env python
"""Build the actin foci replicates deck for co-authors (FF 2026-12-10, via director "Figure 5 supplement description":
"we need one of the PPT just to be justifying the shown metrics (in either main or supp) across each replicate.";
slide list, titles and footnotes: the director's brief of 2026-12-10).

Five slides, one per plot of the paper: that plot for its three replicate experiments side by side, never pooled, the
experiment date in bold above each panel centered over the plot's axes, and "(shown in figure)" in regular weight
under the date of the experiment the paper shows. Figure files: exactly the list ctl-mechanosensing-00 sent (FILES).
Layout helpers: build_actin_foci_time_course_deck.py; slide building: deck_common.py.
2026-12-13 (director "Figure 5 supplement description", on FF's "go with all"): Supp. Figure 5 C-E are pooled over
the three experiments, so slides 3-5 get a fourth panel "Pooled" (four across, same size and top as the experiment
panels: for C and D the 900 x 900 legend versions from the pooled deck's panels, as the deck showed 20240425 before,
not the paper crops; checked: same axes box as the experiment plots) and "(shown in figure)" moves to it; 20240418 comes from the
run with the 2024 stiffness assignment at 6 min (tests/foci_20261213_swap), with the footnote line SWAP_FOOT.

Usage (--no-export to skip the PNG export):
    C:/Users/Upadhyaya_Lab/miniforge3/python.exe examples_and_configs/ctl_mechanosensing/build_actin_foci_replicates_deck.py
"""
import argparse
import sys
from pathlib import Path

from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parent))
from deck_common import DECK_DIR, FIG_BOTTOM, LABEL_PT, MARGIN, SLIDE_W, TITLE_BOTTOM, build, footnote_lines, \
    title_bottom  # noqa: E402
from build_actin_foci_time_course_deck import GRID_GAP, GRID_TOP, LABEL_GAP, LINES_FOOT, MISSING, RUN_BY_EXP, \
    SCATTER_FOOT, SOURCE_SCATTER, STATS, SWAP_FOOT, YRANGE, axes_span, need, panel_row  # noqa: E402

# ---- settings and slide text --------------------------------------------------------------------------------------
OUT_PPTX = f"{DECK_DIR}/actin_foci_replicates_20261210.pptx"
SHOWN = "(shown in figure)"
SCATTER_DIFFER = "One dot per cell; axis ranges differ between panels"
# title, [(experiment, figure file)] in panel order, experiment the paper shows, footnote lines
# files: exactly ctl-mechanosensing-00's list of 2026-12-10 (15 paths)
EXP15 = ["20240426", "20240531", "20240620"]
EXPTC = ["20240321", "20240418", "20240425"]


def fig15(name):
    return [(e, f"G:/FF/actin_foci/{e}_Fixed_CTLs_Gels_Lamp1_GzB/tests/foci_20261210/aggregate/figures/{name}")
            for e in EXP15]


def figtc(name, pooled):
    """The three experiments' plots (20240418 from its RUN_BY_EXP run) and the pooled picture (full path, label
    "Pooled")."""
    return [(e, f"G:/FF/actin_foci/{e}_Fixed_CTLs_Gels_Actomyosin/{RUN_BY_EXP.get(e, 'tests/foci_20261210')}"
                f"/aggregate/figures/{name}") for e in EXPTC] + [(POOLED, pooled)]


POOLED = "Pooled"
POOLED_DIR = "K:/FF/Papers/ctl_mechanosensing/Figures/Supp foci figure draft/pooled_swap_20261213"   # E (paper crop)
POOLED_PANELS = "G:/FF/actin_foci/pooled_timecourse_20261213_swap/deck_panels"   # C, D: 900 x 900 with legend
GAP4 = 0.1                                # four across: gap between panels (as build_foci_timecourse_pooled_deck.py)


SLIDES = [
    ("Foci number at 15 min (Figure 1K)", fig15("actin_foci_count_bystiffness_15min_sc.png"), "20240620",
     [STATS, YRANGE]),
    ("Foci density at 15 min (Figure 1L)", fig15("foci_density_bystiffness_15min.png"), "20240620", [STATS, YRANGE]),
    ("Foci number vs time (Supp. Figure 5C)", figtc("line_actin_foci_count_vs_time_openaxes_legend_sc.png",
                                                    f"{POOLED_PANELS}/foci_number_vs_time_pooled.png"),
     POOLED, [LINES_FOOT, SWAP_FOOT]),
    ("Foci number vs synapse area at 6 min (Supp. Figure 5D)", figtc("scatter_count_vs_synapse_area_6min_sc.png",
                                                                     f"{POOLED_PANELS}/foci_number_vs_synapse_area_6min_pooled.png"),
     POOLED, [SCATTER_DIFFER, SWAP_FOOT]),
    ("Foci density at 6 min (Supp. Figure 5E)", figtc("foci_density_bystiffness_6min.png",
                                                      f"{POOLED_DIR}/E_pooled_foci_density_bystiffness_6min.png"), POOLED,
     [STATS, f"{YRANGE}; {SWAP_FOOT}"]),     # two lines kept, as on the time-course deck (director 2026-12-13)
]
SOURCE_REUSED = ('approved for actin_foci_time_course_20261210 (footnotes); reused here per the director\'s brief '
                 '2026-12-10 ("same fonts, label style and footnotes as the 15 min deck")')
SOURCE_NEW = None   # titles, "(shown in figure)", line and scatter footnotes: director's brief; set on FF's OK
# SWAP_FOOT (alone and appended to YRANGE): new text FF has not seen, NOT APPROVED; set SOURCE_SWAP_FOOT on FF's OK
SOURCE_SWAP_FOOT = None
# --------------------------------------------------------------------------------------------------------------------


def panels4(title, exp_files, shown, footnote):
    """Four panels across (three experiments and pooled), one width, tops aligned: label in bold above, centered over
    the plot's axes; SHOWN under the shown label."""
    labs = [e for e, _ in exp_files]
    assert shown in labs, f"{title}: shown panel {shown} not among {labs}"
    label_h = LABEL_PT * 1.2 / 72
    pw = (SLIDE_W - 2 * MARGIN - 3 * GAP4) / 4
    pic_top = GRID_TOP + 2 * label_h + LABEL_GAP
    figures, positions, labels = [], [], []
    for c, (lab, f) in enumerate(exp_files):
        f = Path(need(f))
        w, h = Image.open(f).size
        x = MARGIN + c * (pw + GAP4)
        figures.append(f)
        positions.append({"left": x, "top": pic_top, "width": pw, "height": pw * h / w})
        x0, x1, _ = axes_span(f)
        box = {"left": x + x0 / w * pw, "top": GRID_TOP, "width": (x1 - x0 + 1) / w * pw, "height": label_h,
               "center": True, "bold": True}
        labels.append((lab, box))
        if lab == shown:
            labels.append((SHOWN, dict(box, top=GRID_TOP + label_h, bold=False)))
    return {"title": title, "figures": figures, "positions": positions, "labels": labels, "label_pt": LABEL_PT,
            "footnote": footnote, "layout": "grid"}


def panels(title, exp_files, shown, footnote):
    """Three equal squares, one per experiment: date in bold above, centered over the plot's axes; the shown
    experiment gets SHOWN in regular weight on a second line. All plots start below both lines so they align."""
    exps = [e for e, _ in exp_files]
    assert shown in exps, f"{title}: shown experiment {shown} not among {exps}"
    gap = GRID_GAP[0]
    label_h = LABEL_PT * 1.2 / 72
    size = min((SLIDE_W - 2 * MARGIN - 2 * gap) / 3, FIG_BOTTOM - GRID_TOP - 2 * label_h - LABEL_GAP)
    left0 = (SLIDE_W - 3 * size - 2 * gap) / 2
    figures, positions, labels = panel_row([Path(f) for _, f in exp_files], exps, GRID_TOP + label_h, size, left0, gap)
    out = []
    for (lab, box) in labels:
        out.append((lab, dict(box, top=GRID_TOP)))                       # date on line 1
        if lab == shown:
            out.append((SHOWN, dict(box, top=GRID_TOP + label_h, bold=False)))   # note on line 2, same font
    return {"title": title, "figures": figures, "positions": positions, "labels": out, "label_pt": LABEL_PT,
            "footnote": footnote, "layout": "grid"}


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--no-export", action="store_true")
    args = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    if any(len(files) not in (3, 4) for _, files, _, _ in SLIDES):
        sys.exit("[STOP] figure list not filled in (need three files per slide from ctl-mechanosensing-00)")
    slides = [panels4(*s) if len(s[1]) == 4 else panels(*s) for s in SLIDES]
    if MISSING:
        sys.exit("[STOP] missing files (no substitutes):\n  " + "\n  ".join(MISSING))
    sizes = {Image.open(f).size for s in slides for f in s["figures"]}
    if sizes != {(900, 900)}:
        sys.exit(f"[STOP] plot sizes differ: {sizes}; the equal-size layout assumes 900 x 900")
    for s in slides:
        low = max(p["top"] + p["height"] for p in s["positions"])
        if low > FIG_BOTTOM or max(p["left"] + p["width"] for p in s["positions"]) > SLIDE_W - MARGIN:
            sys.exit(f"[STOP] {s['title']}: a panel reaches the footnote band or the slide edge")
    for s in slides:
        if title_bottom(s["title"]) > TITLE_BOTTOM:
            sys.exit(f"[STOP] title wraps: {s['title']}")
        if footnote_lines(s["footnote"]) > 2:
            sys.exit(f"[STOP] footnote too long: {s['footnote']}")
    print(f"{len(slides)} slides")

    feet = {line for s in slides for line in s["footnote"]}
    reused = [t for t in (STATS, YRANGE) if t in feet]
    groups = [(reused, SOURCE_REUSED)]
    if SCATTER_FOOT in feet:
        groups.append(([SCATTER_FOOT], SOURCE_SCATTER))
    new = [s["title"] for s in slides] + [SHOWN] + [t for t in (LINES_FOOT, SCATTER_DIFFER) if t in feet]
    if SOURCE_NEW:
        groups.append((new, SOURCE_NEW))
    if SOURCE_SWAP_FOOT:
        groups.append(([SWAP_FOOT, f"{YRANGE}; {SWAP_FOOT}"], SOURCE_SWAP_FOOT))
    build(slides, None, None, OUT_PPTX, groups, export=not args.no_export)


if __name__ == "__main__":
    main()
