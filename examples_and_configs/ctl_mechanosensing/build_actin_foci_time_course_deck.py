#!/usr/bin/env python
"""Build the actin foci time-course deck (FF 2026-12-10, via director "Figure 5 supplement description": "now: let's
begin preparing the processing! the 3 experiments, each stiffness and timepoint"; layout = slides 1-16 of
actin_foci_early_times_20261209.pptx, per experiment, three stiffnesses).

One section per experiment, in time order, never pooled: 20240321, 20240418, 20240425. Each section (order: SECTION_ORDER): summary
table; foci number vs synapse area scatter (2.5 | 4 | 6 min, once the plots exist); six measures by time (12 kPa | 6 kPa | 1.5 kPa); the six measures by stiffness at 2.5, 4 and 6 min (3 x 2); foci
detection overlays, one slide per gel (first 12 cells with an overlay, 4 x 3; overlay folders from
aggregate/overlay_folders_<exp>.csv). An experiment whose aggregate figures
folder does not exist yet is skipped (listed), so sections can be built as the pipeline finishes them.
Plots are placed unchanged; every plot of one kind has the same size on every slide.

Usage (--no-export to skip the PNG export):
    C:/Users/Upadhyaya_Lab/miniforge3/python.exe examples_and_configs/ctl_mechanosensing/build_actin_foci_time_course_deck.py
"""
import argparse
import csv
import re
import sys
from pathlib import Path

import numpy as np
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parent))
from deck_common import DECK_DIR, FIG_BOTTOM, LABEL_PT, MARGIN, SLIDE_W, TITLE_BOTTOM, build, footnote_lines, \
    title_bottom  # noqa: E402
from build_actin_foci_early_times_deck import CELL_LABEL, DET_PT, FOOT_DETECT, GRID_GAP, GRID_TOP, MEASURES, \
    MISSING, STATS, TABLE_PT, TIMES, YRANGE, detection, need, six_panels  # noqa: E402

# ---- settings and slide text --------------------------------------------------------------------------------------
OUT_PPTX = f"{DECK_DIR}/actin_foci_time_course_20261210.pptx"
ROOT = "G:/FF/actin_foci"
RUN = "tests/foci_20261210"
# 2026-12-13 (director "Figure 5 supplement description", on FF's "go with all"): 20240418 at 6 min uses the 2024
# stiffness assignment (Gel1_6min_8p0 = 6 kPa, Gel2_6min_5p0 = 12 kPa), redrawn in its own run folder.
RUN_BY_EXP = {"20240418": "tests/foci_20261213_swap"}
SWAP_EXP = "20240418"
# Footnote line on every slide of SWAP_EXP (all of them show 6 min); on the combined slides it is appended to the
# second line after "; " (director 2026-12-13: keep two lines, no plot shrinks). New text FF has not seen: NOT
# APPROVED (stays listed as unapproved; SOURCE_SWAP_FOOT is set only on FF's OK).
SWAP_FOOT = "20240418, 6 min: 6 and 12 kPa gels assigned as in the 2024 analysis"
SOURCE_SWAP_FOOT = None
EXPS = ["20240321", "20240418", "20240425"]
KPAS = [("12kPa", "12", "12 kPa"), ("6kPa", "6", "6 kPa"), ("1p5kPa", "1.5", "1.5 kPa")]   # file, csv, label
OVERLAY_DIR = "progress_foci/foci_0123_point25/final_overlay"

TITLE_1 = "Actin foci at 2.5, 4 and 6 min (experiment {exp})"
NOTES = {"20240425": ["4 min, 12 kPa: poor cell attachment noted in the lab log"]}
# Lines below are new (not last night's pattern): FF "ok and ok" via director 2026-12-10.
AREA_HEADER = "Median area covered by foci (μm²)"   # was "Median foci area (μm²)"; the column is total foci area per cell
SOURCE_AREA_HEADER = ('FF 2026-12-10 via director "Figure 5 supplement description", asked \'rename the column "Median '
                      'foci area (µm²)" to "Median area covered by foci (µm²)"?\': "6. yes"')
HEADER = ["", "Cells in", "Cells analyzed", "Median foci number", AREA_HEADER, "Median synapse area (μm²)"]
FOOT_1 = "3SI CTLs on anti-CD3 + ICAM-1 gels; 12, 6 and 1.5 kPa; foci definition as in Supp Fig 5"
SOURCE_FOOT_1 = ('FF 2026-12-10 via director "Figure 5 supplement description", asked \'The footnote "foci definition '
                 'as in Supp Fig 6" on four table slides: change to Supp Fig 5?\': "ok on 1"')
BYTIME_TITLE = "{m} ({exp})"
BYSTIFF_TITLE = "1.5 kPa vs 6 kPa vs 12 kPa at {t} ({exp})"   # matches the violins' x-axis order
DETECT_TITLE = "Foci detection: {t}, {kpa} ({exp})"
SOURCE_OLD = ('director "Figure 5 supplement description" 2026-12-10: "keep last night\'s wording pattern exactly", '
              'only experiment, time and stiffness change; last night\'s approved deck actin_foci_early_times_20261209')
SOURCE_NEW = ('FF 2026-12-10 via director "Figure 5 supplement description": "ok and ok" to the six new lines '
              '(table column "Cells in", stiffness footnote, experiment in titles, three-stiffness titles, "6 kPa" label) '
              'and first 12 cells with an overlay')

SOURCE_BYSTIFF = ('FF 2026-12-10 via director "Figure 5 supplement description", asked whether by-stiffness titles '
                  'should match the x-axis order: "up to you"; the director chose yes, "1.5 kPa vs 6 kPa vs 12 kPa at <t> (<exp>)"')

# Scatter slide (FF 2026-12-10: "you should also add scatter plots of number vs synapse area"); text proposed by the
# director and shown to FF with the question of changes; FF: "ok show me stuff asa" (approval, via director 2026-12-10).
SCATTER_TITLE = "Foci number vs synapse area ({exp})"
SCATTER_FOOT = "One dot per cell; same axes in all three panels"
SOURCE_SCATTER = ('FF 2026-12-10 via director "Figure 5 supplement description", shown the exact scatter title, panel '
                  'labels and footnote and asked for changes: "ok show me stuff asa"')
# Combined slide (FF 2026-12-10 via director: "i want experiments interspersed", "show one metric in oneexpt then in
# others", "can you try to show both substrate and stiffness comparison in a single slide?"): one per measure and
# experiment; top row the measure vs time (12 | 6 | 1.5 kPa), bottom row by stiffness (2.5 | 4 | 6 min).
# Titles proposed by the director, shown to FF, not approved yet: listed as unapproved until SOURCE_COMBINED is set.
COMBINED_TITLE = "{m} ({exp})"
COMBINED_MEASURES = {"actin_foci_count": "Foci number", "actin_foci_area": "Foci area", "foci_density": "Foci density",
                     "foci_area_fraction": "Fraction of synapse covered by foci",
                     "mean_focus_area": "Mean area per focus", "synapse_area": "Synapse area"}
SOURCE_COMBINED = None
# Line plot slide (FF 2026-12-10: "pls also add [p]lots like this"; one per experiment, mean ± SEM, drawn by
# ctl-mechanosensing-00): six aggregate/figures/line_<measure>_vs_time.png in a 2 x 3 grid, no panel labels.
# Text proposed by the director, shown to FF, not approved yet: listed as unapproved until SOURCE_LINES is set.
LINES_TITLE = "Foci measures vs time ({exp})"
LINES_FOOT = "Mean ± SEM over cells; one line per stiffness"
LINES_ORDER = ["actin_foci_count", "synapse_area", "foci_density", "actin_foci_area", "foci_area_fraction",
               "mean_focus_area"]           # row by row, the deck's measure order
SOURCE_LINES = None
# Vertical row labels (FF: "include label on left (vertical text) indicating whether Stiffness or Timepoint is
# varied"); wording proposed by the director, shown to FF, not approved yet (covered by SOURCE_COMBINED).
ROW_LABELS = ["Timepoint varied", "Stiffness varied"]   # top row (by time), bottom row (by stiffness)
ROW_LABEL_GAP = 0.15                      # row label to the first picture's left edge
# Deck order, one entry per block, experiments in date order inside each (FF 2026-12-10 "ok thanks" to the director's
# metric order; "skip foci detection for now"). A measure name = its combined slides; other blocks: "scatter",
# "table", "detection" (left out for now), "bytime", "bystiffness" (replaced by the combined slides).
# Line plots after the violins and scatters (FF 2026-12-10 via the director: "pls put violins before this").
DECK_ORDER = ["actin_foci_count", "synapse_area", "foci_density", "scatter", "actin_foci_area", "foci_area_fraction",
              "mean_focus_area", "lines", "table"]

TABLE_COLS = [2.3, 1.4, 1.9, 2.1, 2.3, 2.333]
ROW_H = 0.45
LABEL_GAP = 0.03                          # panel label box to its picture
# Rendered table ends near 6.15 in (three-line header). Notes moved down 1/3 in, the amount the table grew (48 px of
# 1080), to keep the previous gap (director 2026-12-10).
NOTE_TOP = 6.0 + 1 / 3
# --------------------------------------------------------------------------------------------------------------------


def summary_rows(exp, agg):
    return list(csv.DictReader(open(need(agg / f"foci_summary_{exp}.csv"), encoding="utf-8")))


def table_rows(exp, agg):
    rows = summary_rows(exp, agg)
    out = [HEADER]
    for _, t in TIMES:
        tm = t.split()[0]
        for _, k, label in KPAS[::-1]:    # FF: "stiffness should increasefrom left to right" (1.5, 6, 12 kPa)
            r = [r for r in rows if r["time_min"] == tm and r["kpa"] == k]
            assert len(r) == 1, f"{exp} {t}, {label}: {len(r)} rows in the summary csv"
            r = r[0]
            out.append([f"{t}, {label}", r["cells_in"], r["cells_with_result"],
                        f"{float(r['actin_foci_count_median']):g}", f"{float(r['actin_foci_area_median']):.2f}",
                        f"{round(float(r['synapse_area_median']))}"])
    return out


def three_panels(title, files, panel_labels, footnote):
    """Three plots side by side (by time: 12 | 6 | 1.5 kPa; scatter: 2.5 | 4 | 6 min), equal squares, bold label above
    each, centered over its axes."""
    label_h = LABEL_PT * 1.2 / 72
    gap = GRID_GAP[0]
    size = min((SLIDE_W - 2 * MARGIN - 2 * gap) / 3, FIG_BOTTOM - GRID_TOP - label_h - LABEL_GAP)
    left0 = (SLIDE_W - 3 * size - 2 * gap) / 2
    figures, positions, labels = panel_row(files, panel_labels, GRID_TOP, size, left0, gap)
    return {"title": title, "figures": figures, "positions": positions, "labels": labels, "label_pt": LABEL_PT,
            "footnote": footnote, "layout": "grid"}


def axes_span(path):
    """(left, right) pixel x of the plot's axes. Left: the y-axis line = the leftmost column within 95% of the most
    dark pixels in any column. Right: the last dark pixel of the lower-half row with the most dark pixels (the x-axis
    line; its left end also holds the y tick label "0", so it is not used). Checked: the y-axis column is at least a
    third of the height and lies left of the axes' right end."""
    a = np.asarray(Image.open(path).convert("L")) < 80
    cols = a.sum(axis=0)
    x0 = int(np.flatnonzero(cols >= 0.95 * cols.max())[0])
    half = a.shape[0] // 2
    y = half + int(np.argmax(a[half:].sum(axis=1)))
    x1 = int(np.flatnonzero(a[y])[-1])
    assert cols[x0] > a.shape[0] / 3 and x1 - x0 > a.shape[1] / 3, f"{path}: axes not found ({x0}, {x1})"
    return x0, x1, a.shape[1]


def panel_row(files, labs, top, size, left0, gap):
    """One row of equal squares with a bold label above each, centered over that plot's axes (FF 2026-12-10: "labels
    should be in bld above the plots centered ovver axes"). The label box spans the axes width."""
    label_h = LABEL_PT * 1.2 / 72
    figures, positions, labels = [], [], []
    for c, (f, lab) in enumerate(zip(files, labs)):
        x = left0 + c * (size + gap)
        figures.append(need(f))
        positions.append({"left": x, "top": top + label_h + LABEL_GAP, "width": size, "height": size})
        x0, x1, w = axes_span(f)
        labels.append((lab, {"left": x + x0 / w * size, "top": top, "width": (x1 - x0 + 1) / w * size,
                             "height": label_h, "center": True, "bold": True}))
    return figures, positions, labels


def combined(title, figs, m, footnote):
    """Six equal squares: top row m vs time (12 | 6 | 1.5 kPa), bottom row m by stiffness (2.5 | 4 | 6 min), each with
    its label above it; as large as fits between the title and the two-line footnote."""
    label_h, gap, row_gap = LABEL_PT * 1.2 / 72, GRID_GAP[0], 0.08
    size = min((SLIDE_W - 2 * MARGIN - 2 * gap) / 3,
               (FIG_BOTTOM - GRID_TOP - 2 * (label_h + LABEL_GAP) - row_gap) / 2)
    left0 = (SLIDE_W - 3 * size - 2 * gap) / 2
    top_kpas = KPAS[::-1]     # FF 2026-12-10: "stiffness should increasefrom left to right" (1.5 | 6 | 12 kPa)
    rows = [([figs / f"{m}_bytime_{f}.png" for f, _, _ in top_kpas], [lab for _, _, lab in top_kpas]),
            ([figs / f"{m}_bystiffness_{tk}.png" for tk, _ in TIMES], [t for _, t in TIMES])]
    figures, positions, labels = [], [], []
    for r, (files, labs) in enumerate(rows):
        f, p, lab = panel_row(files, labs, GRID_TOP + r * (size + label_h + LABEL_GAP + row_gap), size, left0, gap)
        figures += f
        positions += p
        labels += lab
        # vertical row label left of the row, reading bottom to top, centered on the pictures' height
        cx, cy = left0 - ROW_LABEL_GAP - label_h / 2, p[0]["top"] + size / 2
        labels.append((ROW_LABELS[r], {"left": cx - size / 2, "top": cy - label_h / 2, "width": size,
                                       "height": label_h, "center": True, "bold": True, "rotate": 270}))
    return {"title": title, "figures": figures, "positions": positions, "labels": labels, "label_pt": LABEL_PT,
            "footnote": footnote, "layout": "grid", "kind": "combined"}


def gel_folders(agg, exp):
    """{(time key, stiffness key): (gel label, gel dir, analyzed cells or None)} from aggregate/overlay_folders_<exp>.csv
    (gel label, full path of its final_overlay folder, optional third column: the cell numbers with a result, space
    separated; written by the plotting implementer). The gel dir is the folder above OVERLAY_DIR."""
    rows = list(csv.reader(open(need(agg / f"overlay_folders_{exp}.csv"), encoding="utf-8")))
    out = {}
    for row in rows[1:]:
        gel, folder = row[0], row[1]
        analyzed = [int(c) for c in row[2].split()] if len(row) > 2 and row[2].strip() else None
        g = re.match(r"^(2p5min|4min|6min)_Gel\d+_(12kPa|6kPa|1p5kPa)$", gel.strip())
        folder = Path(folder.strip())
        assert g, f"unexpected gel label {gel!r} in overlay_folders_{exp}.csv"
        assert folder.as_posix().endswith(OVERLAY_DIR), f"{gel}: {folder} does not end with {OVERLAY_DIR}"
        assert g.groups() not in out, f"two overlay folders for {g.groups()} in overlay_folders_{exp}.csv"
        out[g.groups()] = (gel.strip(), folder.parents[2], analyzed)
    return out


def first_cells(gel_dir, n=12):
    found = sorted(int(m.group(1)) for p in (gel_dir / OVERLAY_DIR).glob("cell*_final_overlay.png")
                   if (m := re.match(r"cell(\d+)_final_overlay\.png$", p.name)))
    return found[:n]


def run_of(exp):
    return RUN_BY_EXP.get(exp, RUN)


def with_swap(exp, footnote):
    """footnote plus the SWAP_FOOT line for SWAP_EXP (unchanged for the other experiments)."""
    if exp != SWAP_EXP:
        return footnote
    return ([footnote] if isinstance(footnote, str) else list(footnote)) + [SWAP_FOOT]


def section(exp):
    root = Path(f"{ROOT}/{exp}_Fixed_CTLs_Gels_Actomyosin/{run_of(exp)}")
    agg, figs = root / "aggregate", root / "aggregate/figures"
    table = table_rows(exp, agg)
    notes = NOTES.get(exp, [])
    top = 1.0
    blocks = {}
    blocks["table"] = [{"title": TITLE_1.format(exp=exp), "layout": "table", "table": table, "table_pt": TABLE_PT,
               "table_box": {"left": (SLIDE_W - sum(TABLE_COLS)) / 2, "top": top, "width": sum(TABLE_COLS),
                             "height": len(table) * ROW_H, "col_widths": TABLE_COLS},
               "bullets": notes, "bullet_top": NOTE_TOP, "bullet_h": 0.6, "footnote": with_swap(exp, FOOT_1)}]
    scatter = [figs / f"scatter_count_vs_synapse_area_{tkey}.png" for tkey, _ in TIMES]
    if any(p.exists() for p in scatter):
        blocks["scatter"] = [three_panels(SCATTER_TITLE.format(exp=exp), scatter, [t for _, t in TIMES],
                                         with_swap(exp, SCATTER_FOOT))]
    else:
        blocks["scatter"] = []
        print(f"[NOTE] {exp}: no scatter plots yet; scatter slide left out")
    lines = [figs / f"line_{m}_vs_time.png" for m in LINES_ORDER]
    if any(p.exists() for p in lines):
        size = (FIG_BOTTOM - GRID_TOP - GRID_GAP[1]) / 2           # 2 x 3 equal squares, no labels
        left0 = (SLIDE_W - 3 * size - 2 * GRID_GAP[0]) / 2
        blocks["lines"] = [{"title": LINES_TITLE.format(exp=exp), "figures": [need(p) for p in lines],
                            "positions": [{"left": left0 + (i % 3) * (size + GRID_GAP[0]),
                                           "top": GRID_TOP + (i // 3) * (size + GRID_GAP[1]),
                                           "width": size, "height": size} for i in range(6)],
                            "labels": [], "label_pt": LABEL_PT, "footnote": with_swap(exp, LINES_FOOT), "layout": "grid",
                            "kind": "lines"}]
    else:
        blocks["lines"] = []
        print(f"[NOTE] {exp}: no line plots yet; line slide left out")
    foot = [STATS, YRANGE]
    blocks["bytime"] = [three_panels(BYTIME_TITLE.format(m=title, exp=exp),
                                     [figs / f"{m}_bytime_{f}.png" for f, _, _ in KPAS], [lab for _, _, lab in KPAS], foot)
                        for m, title in MEASURES]
    blocks["bystiffness"] = [six_panels(BYSTIFF_TITLE.format(t=t, exp=exp), figs, suffix, foot) for suffix, t in TIMES]
    foot_c = [STATS, f"{YRANGE}; {SWAP_FOOT}"] if exp == SWAP_EXP else foot   # two lines kept (director 2026-12-13)
    for m, _ in MEASURES:
        blocks[m] = [combined(COMBINED_TITLE.format(m=COMBINED_MEASURES[m], exp=exp), figs, m, foot_c)]
    blocks["detection"] = []
    if "detection" not in DECK_ORDER:
        return blocks, table
    gels = gel_folders(agg, exp)
    table_csv = summary_rows(exp, agg)
    for tkey, t in TIMES:
        for k, _, label in KPAS:
            if (tkey, k) not in gels:
                MISSING.append(f"overlay_folders_{exp}.csv: no row for {tkey}, {k}")
                continue
            gel, gel_dir, analyzed = gels[(tkey, k)]
            if analyzed is None:
                cells = first_cells(gel_dir)
                print(f"[NOTE] {exp} {gel}: no analyzed-cell list; first 12 overlays (may include excluded cells)")
            else:
                n = int(next(r for r in table_csv if r["gel"] == gel)["cells_with_result"])
                assert len(analyzed) == n, f"{exp} {gel}: {len(analyzed)} analyzed cells listed, summary says {n}"
                cells = sorted(analyzed)[:12]
            blocks["detection"].append(detection(DETECT_TITLE.format(t=t, kpa=label, exp=exp), gel_dir, cells))
    return blocks, table


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--no-export", action="store_true")
    ap.add_argument("--only", help="keep only slides whose title matches this regex (quick looks)")
    args = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    sections, ready = {}, []
    for exp in EXPS:
        if not Path(f"{ROOT}/{exp}_Fixed_CTLs_Gels_Actomyosin/{run_of(exp)}/aggregate/figures").is_dir():
            print(f"[SKIP] {exp}: no aggregate/figures folder yet")
            continue
        sections[exp], table = section(exp)
        ready.append(exp)
        print(f"{exp}: table:\n  " + "\n  ".join(" | ".join(r) for r in table))
    slides = []
    for block in DECK_ORDER:
        slides += [s for e in ready for s in sections[e][block]]
    if args.only:
        slides = [s for s in slides if re.search(args.only, s["title"])]
        print(f"--only {args.only!r}: {len(slides)} slides")
    if not slides:
        sys.exit("[STOP] no experiment is ready")
    if MISSING:
        sys.exit("[STOP] missing files (no substitutes):\n  " + "\n  ".join(MISSING))
    plots = [f for s in slides if s["layout"] == "grid" and "Foci detection" not in s["title"] for f in s["figures"]]
    sizes = {Image.open(f).size for f in plots}
    if sizes != {(900, 900)}:
        sys.exit(f"[STOP] plot sizes differ: {sizes}; the equal-size layout assumes 900 x 900")
    for s in slides:
        if title_bottom(s["title"]) > TITLE_BOTTOM:
            sys.exit(f"[STOP] title wraps: {s['title']}")
        if s.get("footnote") and footnote_lines(s["footnote"]) > (1 if s["footnote"] in (FOOT_DETECT, SCATTER_FOOT) else 2):
            sys.exit(f"[STOP] footnote too long: {s['footnote']}")
        if "Foci detection" in s["title"] and len(s["figures"]) != 12:
            print(f"[NOTE] {s['title']}: {len(s['figures'])} overlays")

    old = [TITLE_1.format(exp=e) for e in ready] + [n for e in ready for n in NOTES.get(e, [])] + \
        [STATS, YRANGE, FOOT_DETECT, "12 kPa", "1.5 kPa"] + \
        sorted({lab for s in slides if "Foci detection" in s["title"] for lab, _ in s["labels"]})
    scat = [s["title"] for s in slides if s["title"].startswith("Foci number vs synapse area")]
    scat += [SCATTER_FOOT, "2.5 min", "4 min", "6 min"]   # time labels: also under the combined slides' bottom row
    bystiff = [s["title"] for s in slides if s["title"].startswith("1.5 kPa vs 6 kPa vs 12 kPa")]
    comb = [s["title"] for s in slides if s.get("kind") == "combined"]
    comb += ROW_LABELS if comb else []
    line = [s["title"] for s in slides if s.get("kind") == "lines"]
    line += [LINES_FOOT] if line else []
    new = [s["title"] for s in slides if s["layout"] == "grid" and s["title"] not in bystiff + scat + comb + line] + \
        ["6 kPa"]
    approved = [(old, SOURCE_OLD), (bystiff, SOURCE_BYSTIFF), (scat, SOURCE_SCATTER), ([AREA_HEADER], SOURCE_AREA_HEADER),
                ([FOOT_1], SOURCE_FOOT_1)] + \
        ([(new, SOURCE_NEW)] if SOURCE_NEW else []) + ([(comb, SOURCE_COMBINED)] if SOURCE_COMBINED and comb else []) + \
        ([(line, SOURCE_LINES)] if SOURCE_LINES and line else []) +         ([([SWAP_FOOT, f"{YRANGE}; {SWAP_FOOT}"], SOURCE_SWAP_FOOT)] if SOURCE_SWAP_FOOT else [])
    build(slides, None, None, OUT_PPTX, approved, export=not args.no_export)


if __name__ == "__main__":
    main()
