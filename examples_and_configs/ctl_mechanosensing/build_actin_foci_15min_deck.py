#!/usr/bin/env python
"""Build the actin foci 15 min deck (FF 2026-12-10, via director "Figure 5 supplement description": "can we pls make
analogous ppt with everything for 15 min? it will be shorter ppt due to no timepoint comparisons."; slide list,
titles and footnotes: the director's brief of 2026-12-10).

Three experiments, always in the order 20240426, 20240531, 20240620, never pooled. One slide per measure: three
panels side by side, one per experiment (the <measure>_bystiffness_15min.png of last night's run, stiffness 1.5, 6,
12 kPa inside each), the experiment date in bold above each panel, centered over the plot's axes. Slide 4 is the
foci number vs synapse area scatter (left out until the scatter PNGs exist); the last slide is a table of cells and
median foci number. Layout helpers: build_actin_foci_time_course_deck.py; slide building: deck_common.py.

Usage (--no-export to skip the PNG export):
    C:/Users/Upadhyaya_Lab/miniforge3/python.exe examples_and_configs/ctl_mechanosensing/build_actin_foci_15min_deck.py
"""
import argparse
import csv
import sys
from pathlib import Path

from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parent))
from deck_common import DECK_DIR, FIG_BOTTOM, LABEL_PT, MARGIN, SLIDE_W, TITLE_BOTTOM, build, footnote_lines, \
    title_bottom  # noqa: E402
from build_actin_foci_time_course_deck import FOOT_1, SOURCE_FOOT_1, GRID_GAP, GRID_TOP, LABEL_GAP, MISSING, STATS, \
    TABLE_PT, YRANGE, need, panel_row  # noqa: E402

# ---- settings and slide text --------------------------------------------------------------------------------------
OUT_PPTX = f"{DECK_DIR}/actin_foci_15min_20261210.pptx"
EXPS = ["20240426", "20240531", "20240620"]
FIGS = {e: Path(f"G:/FF/actin_foci/{e}_Fixed_CTLs_Gels_Lamp1_GzB/tests/foci_20261210/aggregate/figures") for e in EXPS}
# redrawn figures (director 2026-12-10); tests files equal last night's foci_20261209 per ctl-mechanosensing-bf
KPAS = [("1.5", "1.5 kPa"), ("6", "6 kPa"), ("12", "12 kPa")]   # csv value, label; stiffness increases

# slide order: measure file stem (or "scatter" / "table"), title
SLIDES = [("actin_foci_count", "Foci number at 15 min"), ("synapse_area", "Synapse area at 15 min"),
          ("foci_density", "Foci density at 15 min"), ("scatter", "Foci number vs synapse area at 15 min"),
          ("actin_foci_area", "Foci area at 15 min"), ("foci_area_fraction", "Fraction of synapse covered at 15 min"),
          ("mean_focus_area", "Mean area per focus at 15 min"), ("table", "Cells and medians at 15 min")]
SCATTER_FOOT = "One dot per cell; axis ranges differ between panels"   # director 2026-12-10: per-experiment limits
HEADER = ["", "Cells in", "Cells analyzed", "Median foci number"]   # as the time-course tables
TABLE_COLS = [3.2, 2.2, 2.6, 3.0]
ROW_H = 0.45
SOURCE_REUSED = ('approved for actin_foci_time_course_20261210 (footnotes, table header and footnote); '
                 'reused here per the director\'s brief 2026-12-10 ("same fonts, label style and footnotes")')
SOURCE_NEW = None   # titles and the date labels: director's brief 2026-12-10; set once FF's OK is relayed
# --------------------------------------------------------------------------------------------------------------------


def panels(title, files, footnote):
    """Three equal squares, one per experiment, its date in bold above, centered over the plot's axes."""
    gap = GRID_GAP[0]
    label_h = LABEL_PT * 1.2 / 72
    size = min((SLIDE_W - 2 * MARGIN - 2 * gap) / 3, FIG_BOTTOM - GRID_TOP - label_h - LABEL_GAP)
    left0 = (SLIDE_W - 3 * size - 2 * gap) / 2
    figures, positions, labels = panel_row(files, EXPS, GRID_TOP, size, left0, gap)
    return {"title": title, "figures": figures, "positions": positions, "labels": labels, "label_pt": LABEL_PT,
            "footnote": footnote, "layout": "grid"}


def table_slide(title):
    out = [HEADER]
    for e in EXPS:
        rows = list(csv.DictReader(open(need(FIGS[e].parent / f"foci_summary_{e}.csv"), encoding="utf-8")))
        tests = list(csv.DictReader(open(need(FIGS[e].parent / f"foci_tests_{e}.csv"), encoding="utf-8")))
        for k, label in KPAS:
            r = [r for r in rows if r["time_min"] == "15" and r["kpa"] == k]
            assert len(r) == 1, f"{e} {label}: {len(r)} rows in the summary csv"
            r = r[0]
            n_tests = {t["n"] for t in tests if t["row"] == "n_cells" and t["group"] == label}
            assert n_tests == {r["cells_with_result"]}, \
                f"{e} {label}: cells_with_result {r['cells_with_result']} but tests csv n {n_tests}"
            out.append([f"{e}, {label}", r["cells_in"], r["cells_with_result"],
                        f"{float(r['actin_foci_count_median']):g}"])
    return {"title": title, "layout": "table", "table": out, "table_pt": TABLE_PT,
            "table_box": {"left": (SLIDE_W - sum(TABLE_COLS)) / 2, "top": 1.0, "width": sum(TABLE_COLS),
                          "height": len(out) * ROW_H, "col_widths": TABLE_COLS},
            "bullets": [], "footnote": FOOT_1}


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--no-export", action="store_true")
    args = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    slides = []
    for key, title in SLIDES:
        if key == "table":
            slides.append(table_slide(title))
        elif key == "scatter":
            files = [FIGS[e] / "scatter_count_vs_synapse_area_15min.png" for e in EXPS]
            if any(f.exists() for f in files):
                slides.append(panels(title, files, SCATTER_FOOT))
            else:
                print("[NOTE] no scatter plots yet; scatter slide left out")
        else:
            slides.append(panels(title, [FIGS[e] / f"{key}_bystiffness_15min.png" for e in EXPS], [STATS, YRANGE]))
    if MISSING:
        sys.exit("[STOP] missing files (no substitutes):\n  " + "\n  ".join(MISSING))
    sizes = {Image.open(f).size for s in slides if s["layout"] == "grid" for f in s["figures"]}
    if sizes != {(900, 900)}:
        sys.exit(f"[STOP] plot sizes differ: {sizes}; the equal-size layout assumes 900 x 900")
    for s in slides:
        if title_bottom(s["title"]) > TITLE_BOTTOM:
            sys.exit(f"[STOP] title wraps: {s['title']}")
        if footnote_lines(s["footnote"]) > 2:
            sys.exit(f"[STOP] footnote too long: {s['footnote']}")
    print(f"{len(slides)} slides; table:\n  " + "\n  ".join(" | ".join(r) for r in slides[-1]["table"]))

    reused = [STATS, YRANGE]
    new = [s["title"] for s in slides] + EXPS + [SCATTER_FOOT]
    build(slides, None, None, OUT_PPTX, [(reused, SOURCE_REUSED), ([FOOT_1], SOURCE_FOOT_1)] + ([(new, SOURCE_NEW)] if SOURCE_NEW else []),
          export=not args.no_export)


if __name__ == "__main__":
    main()
