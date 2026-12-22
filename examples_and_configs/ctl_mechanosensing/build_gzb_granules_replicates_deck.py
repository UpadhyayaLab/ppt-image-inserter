#!/usr/bin/env python
"""Build the GzB granules replicates deck for co-authors (FF 2026-12-10, via director "Figure 5 supplement
description": "make a version for the foci - granules fig as well"; slide list, titles and footnotes: the director's
brief of 2026-12-10). Same style as actin_foci_replicates_20261210.pptx (build_actin_foci_replicates_deck.py).

Two slides, each one plot of Supp. Figure 7 for the two experiments with a GzB channel, side by side, never pooled:
the experiment date in bold above each panel centered over the plot's axes, "(shown in figure)" in regular weight
under the date of the experiment the figure shows. The plots are the figure's own renders (2026-12-08), placed
uncropped, both panels of a slide at the same scale (same inches per pixel). Files: exactly ctl-mechanosensing-bf's.

Usage (--no-export to skip the PNG export):
    C:/Users/Upadhyaya_Lab/miniforge3/python.exe examples_and_configs/ctl_mechanosensing/build_gzb_granules_replicates_deck.py
"""
import argparse
import sys
from pathlib import Path

import numpy as np
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parent))
from deck_common import DECK_DIR, FIG_BOTTOM, FOOT_PT, LABEL_PT, MARGIN, SLIDE_H, SLIDE_W, TITLE_BOTTOM, build, \
    footnote_lines, title_bottom  # noqa: E402
from build_actin_foci_time_course_deck import GRID_GAP, GRID_TOP, LABEL_GAP, MISSING, STATS, axes_span, \
    need  # noqa: E402
from build_actin_foci_replicates_deck import SHOWN  # noqa: E402

# ---- settings and slide text --------------------------------------------------------------------------------------
OUT_PPTX = f"{DECK_DIR}/gzb_granules_replicates_20261210.pptx"
FIG_DIR = "K:/FF/Papers/ctl_mechanosensing/Figures/Supp GzB figure draft/replicates_C_D"
EXPS = ["20240531", "20240620"]           # panel order; the figure shows 20240531
SHOWN_EXP = "20240531"
DASHED = "Dashed line: value expected for puncta placed at random within the synapse"
PROFILES = "Solid lines: GzB puncta; dotted lines: puncta rotated about the synapse center. Mean ± SEM over cells"
AXIS_FOOT = "Same y-axis range in both panels"   # bf 2026-12-10: C and D each share one y-range across experiments
AXIS_FOOT_STACK = "Same y-axis range in both rows"   # stacked slide (director 2026-12-10: six panels in two rows)
# title, file pattern, footnote lines (AXIS_FOOT appended when set), layout: "row" side by side or "stack"
# (director 2026-12-10: stack the line profiles, 20240531 on top, left-aligned, date to the left)
SLIDES = [("Radial position of GzB puncta (Supp. Figure 7C)", "C_gzb_radius_{e}.png", [STATS, DASHED], "row"),
          ("F-actin around GzB puncta (Supp. Figure 7D)", "D_line_profiles_{e}.png", [PROFILES], "stack")]
STACK_LABEL_W, STACK_LABEL_GAP, STACK_GAP = 2.6, 0.1, 0.15   # label column, column to picture, between panels
SOURCE_REUSED = ('approved for actin_foci_time_course_20261210 (statistics footnote); reused here per the '
                 'director\'s brief 2026-12-10')
SOURCE_NEW = None   # titles, "(shown in figure)", the other footnotes: director's brief; set on FF's OK
# --------------------------------------------------------------------------------------------------------------------


def axes_x(path):
    """(left, right) pixel x of all the plot's axes: left = the leftmost column whose longest unbroken dark run is at
    least 80% of the longest in any column (a y-axis line; text has no long runs, and in a row of subplots this is
    the first one's axis); right = as axes_span (end of the x-axis row)."""
    a = np.asarray(Image.open(path).convert("L")) < 80
    runs = []
    for col in a.T:
        d = np.diff(np.concatenate(([0], col.astype(int), [0])))
        starts, ends = np.flatnonzero(d == 1), np.flatnonzero(d == -1)
        runs.append(int((ends - starts).max()) if len(starts) else 0)
    runs = np.array(runs)
    x0 = int(np.flatnonzero(runs >= 0.8 * runs.max())[0])
    _, x1, _ = axes_span(path)
    assert runs[x0] > a.shape[0] / 5 and x1 - x0 > a.shape[1] / 3, f"{path}: axes not found ({x0}, {x1})"
    return x0, x1


def panels(title, files, footnote):
    """Panels side by side at one scale (inches per pixel), as large as fits above the footnote; date bold above
    each, centered over the plot's axes; SHOWN in regular weight on a second line under the shown experiment."""
    sizes = [Image.open(need(f)).size for f in files]
    gap = GRID_GAP[0]
    label_h = LABEL_PT * 1.2 / 72
    top = GRID_TOP + 2 * label_h + LABEL_GAP
    bottom = min(FIG_BOTTOM, SLIDE_H - MARGIN - footnote_lines(footnote) * FOOT_PT * 1.2 / 72 - 0.1)
    scale = min((SLIDE_W - 2 * MARGIN - gap * (len(files) - 1)) / sum(w for w, _ in sizes),
                (bottom - top) / max(h for _, h in sizes))
    x = (SLIDE_W - scale * sum(w for w, _ in sizes) - gap * (len(files) - 1)) / 2
    figures, positions, labels = [], [], []
    for f, e, (w, h) in zip(files, EXPS, sizes):
        figures.append(f)
        positions.append({"left": x, "top": top, "width": w * scale, "height": h * scale})
        x0, x1 = axes_x(f)
        box = {"left": x + x0 * scale, "top": GRID_TOP, "width": (x1 - x0 + 1) * scale, "height": label_h,
               "center": True, "bold": True}
        labels.append((e, box))
        if e == SHOWN_EXP:
            labels.append((SHOWN, dict(box, top=GRID_TOP + label_h, bold=False)))
        x += w * scale + gap
    return {"title": title, "figures": figures, "positions": positions, "labels": labels, "label_pt": LABEL_PT,
            "footnote": footnote, "layout": "grid"}


def stacked(title, files, footnote):
    """Panels one above the other at one scale, left-aligned so their axes line up, as large as fits (director
    2026-12-10, slide 2). Date bold to the left of each panel, vertically centered on its y-axis line, SHOWN in
    regular weight on the line below it for the shown experiment."""
    sizes = [Image.open(need(f)).size for f in files]
    label_h = LABEL_PT * 1.2 / 72
    bottom = min(FIG_BOTTOM, SLIDE_H - MARGIN - footnote_lines(footnote) * FOOT_PT * 1.2 / 72 - 0.1)
    scale = min((bottom - GRID_TOP - STACK_GAP * (len(files) - 1)) / sum(h for _, h in sizes),
                (SLIDE_W - 2 * MARGIN - STACK_LABEL_W - STACK_LABEL_GAP) / max(w for w, _ in sizes))
    lab_left = (SLIDE_W - STACK_LABEL_W - STACK_LABEL_GAP - scale * max(w for w, _ in sizes)) / 2
    x = lab_left + STACK_LABEL_W + STACK_LABEL_GAP
    y = GRID_TOP
    figures, positions, labels = [], [], []
    for f, e, (w, h) in zip(files, EXPS, sizes):
        figures.append(f)
        positions.append({"left": x, "top": y, "width": w * scale, "height": h * scale})
        y0, y1 = axes_y(f)
        mid = y + (y0 + y1) / 2 * scale
        n = 2 if e == SHOWN_EXP else 1
        box = {"left": lab_left, "top": mid - n * label_h / 2, "width": STACK_LABEL_W, "height": label_h,
               "center": True, "bold": True}
        labels.append((e, box))
        if n == 2:
            labels.append((SHOWN, dict(box, top=box["top"] + label_h, bold=False)))
        y += h * scale + STACK_GAP
    return {"title": title, "figures": figures, "positions": positions, "labels": labels, "label_pt": LABEL_PT,
            "footnote": footnote, "layout": "grid"}


def axes_y(path):
    """(top, bottom) pixel rows of the first y-axis line (the column axes_x finds as the left edge): the longest dark
    run, joined to neighbouring runs across breaks of up to 5 px (20240531 has a 1 px break at row 130)."""
    a = np.asarray(Image.open(path).convert("L")) < 80
    x0, _ = axes_x(path)
    col = a[:, x0].astype(int)
    d = np.diff(np.concatenate(([0], col, [0])))
    starts, ends = np.flatnonzero(d == 1), np.flatnonzero(d == -1)
    k = int(np.argmax(ends - starts))
    lo, hi = k, k
    while lo > 0 and starts[lo] - ends[lo - 1] <= 5:
        lo -= 1
    while hi < len(starts) - 1 and starts[hi + 1] - ends[hi] <= 5:
        hi += 1
    return int(starts[lo]), int(ends[hi]) - 1


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--no-export", action="store_true")
    args = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    slides = []
    for title, pattern, foot, layout in SLIDES:
        files = [f"{FIG_DIR}/{pattern.format(e=e)}" for e in EXPS]
        slides.append((stacked if layout == "stack" else panels)(title, files,
                                                                 foot + [AXIS_FOOT_STACK if layout == "stack"
                                                                         else AXIS_FOOT]))
    if MISSING:
        sys.exit("[STOP] missing files (no substitutes):\n  " + "\n  ".join(MISSING))
    for s in slides:
        if title_bottom(s["title"]) > TITLE_BOTTOM:
            sys.exit(f"[STOP] title wraps: {s['title']}")
        if footnote_lines(s["footnote"]) > 3:
            sys.exit(f"[STOP] footnote too long: {s['footnote']}")
        print(s["title"], [(round(p["width"], 2), round(p["height"], 2)) for p in s["positions"]])

    new = [s["title"] for s in slides] + [SHOWN, DASHED, PROFILES, AXIS_FOOT, AXIS_FOOT_STACK]
    groups = [([STATS], SOURCE_REUSED)] + ([(new, SOURCE_NEW)] if SOURCE_NEW else [])
    build(slides, None, None, OUT_PPTX, groups, export=not args.no_export)


if __name__ == "__main__":
    main()
