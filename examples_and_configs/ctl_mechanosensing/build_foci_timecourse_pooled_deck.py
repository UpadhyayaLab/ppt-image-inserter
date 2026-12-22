#!/usr/bin/env python
"""Build the foci time-course deck per experiment and pooled (FF 2026-12-12, via director "Figure 5 supplement
description": "pls prepare a nice PPT to share (like we have before) with these metrics."; on the slide order: "the
synapse area should be included first that is the key"; slide list and every line of text: the director's brief of
2026-12-12, text FF has seen).

Same look as the replicate decks (build_actin_foci_replicates_deck.py): titles 32 pt, short labels only. Panel slides:
four panels across (20240321, 20240418, 20240425, Pooled) at one scale, each with its label in bold above, centered
over the plot's axes. No slide key (director 2026-12-12): the line plots and scatters carry their own legend, the
violins have the stiffness on the x axis. Panels: ctl-mechanosensing-00's deck_panels, all the same pixel size.
Slide 2 (cells per group): from the foci_summary csvs, cross-checked against 00's pooled_n_check.csv and
deck_panels_values.csv; [STOP] if any group differs.
2026-12-13 (director "Figure 5 supplement description", on FF's "go with all"): 20240418 at 6 min uses the 2024
stiffness assignment (Gel1_6min_8p0 = 6 kPa, Gel2_6min_5p0 = 12 kPa; run tests/foci_20261213_swap); panels, pooled
summary and comparison picture from the _swap folders; [STOP] unless the 6 min n match the director's (EXPECTED_N_6MIN).

Usage (--no-export to skip the PNG export):
    C:/Users/Upadhyaya_Lab/miniforge3/python.exe examples_and_configs/ctl_mechanosensing/build_foci_timecourse_pooled_deck.py
"""
import argparse
import csv
import sys
from pathlib import Path

from PIL import Image, ImageFont

sys.path.insert(0, str(Path(__file__).resolve().parent))
from deck_common import DECK_DIR, FIG_BOTTOM, FOOT_PT, LABEL_PT, MARGIN, SLIDE_H, SLIDE_W, TITLE_BOTTOM, build, \
    footnote_lines, title_bottom  # noqa: E402
from build_actin_foci_early_times_deck import TABLE_PT  # noqa: E402
from build_gzb_granules_replicates_deck import axes_x  # noqa: E402

# ---- settings and slide text --------------------------------------------------------------------------------------
OUT_PPTX = f"{DECK_DIR}/Foci_timecourse_pooled_vs_experiments.pptx"
PANEL_DIR = Path("G:/FF/actin_foci/pooled_timecourse_20261213_swap/deck_panels")
N_CHECK = "pooled_n_check.csv"      # in PANEL_DIR; 00: time_min, kpa, n_<col>, sum_equals_pooled
VALUES = "deck_panels_values.csv"   # in PANEL_DIR; 00: rows "mean_sem" give n per metric, version, time and kPa
SUMMARY = {"20240321": "G:/FF/actin_foci/20240321_Fixed_CTLs_Gels_Actomyosin/tests/foci_20261210/aggregate",
           "20240418": "G:/FF/actin_foci/20240418_Fixed_CTLs_Gels_Actomyosin/tests/foci_20261213_swap/aggregate",
           "20240425": "G:/FF/actin_foci/20240425_Fixed_CTLs_Gels_Actomyosin/tests/foci_20261210/aggregate",
           "pooled": "G:/FF/actin_foci/pooled_timecourse_20261213_swap/aggregate"}   # foci_summary_<col>.csv
COLS = [("20240321", "20240321"), ("20240418", "20240418"), ("20240425", "20240425"),
        ("pooled", "Pooled")]                                       # file suffix, label above the panel
TIMES = [("2.5", "2.5 min"), ("4", "4 min"), ("6", "6 min")]
KPAS = [("1.5", "1.5 kPa"), ("6", "6 kPa"), ("12", "12 kPa")]

TITLE = "Actin foci time course: per experiment and pooled"
SUBTITLE = "CTLs fixed at 2.5, 4 and 6 min on 1.5, 6 and 12 kPa. Experiments: 20240321, 20240418, 20240425"
N_TITLE = "Cells per group"
N_FOOT = "Pooled: all analyzed cells of the three experiments, one group per stiffness"
# Second footnote line of slide 2 (director 2026-12-13); new text FF has not seen: NOT APPROVED (stays listed as
# unapproved; SOURCE_SWAP_FOOT is set only on FF's OK).
SWAP_FOOT = "20240418, 6 min: 6 and 12 kPa gels assigned as in the 2024 analysis"
SOURCE_SWAP_FOOT = None
# 6 min cells per group the director expects (20240321, 20240418, 20240425, pooled); [STOP] if the csvs differ
EXPECTED_N_6MIN = {"6": [119, 119, 110, 348], "12": [125, 118, 90, 333]}
MEAN_SEM = "Mean ± SEM over cells"
# title, panel file stem (<stem>_<col>.png, 00 2026-12-12), footnote
PANEL_SLIDES = [("Synapse area vs time", "synapse_area_vs_time", MEAN_SEM),
                ("Foci number vs time", "foci_number_vs_time", MEAN_SEM),
                ("Foci number vs synapse area at 6 min", "foci_number_vs_synapse_area_6min", "Each dot is one cell"),
                ("Foci density at 6 min", "foci_density_6min",
                 "Rank-sum test, Benjamini-Hochberg. ***p<0.001, **p<0.01, *p<0.05, n.s., not significant")]
GEL_SLIDE = False   # HOLD (director 2026-12-12): slide 7 stays out until the director confirms
GEL_TITLE = "20240418, 6 min: gel labels"
GEL_TABLE = [["Gel folder", "Folder name", "Experiment log (gel composition)", "2024 results files"],
             ["Gel1_6min_8p0", "12 kPa", "8.0:0.1 (12 kPa)", "6 kPa"],
             ["Gel2_6min_5p0", "6 kPa", "5.0:0.1 (6 kPa)", "12 kPa"]]
GEL_COLS = [2.7, 2.2, 4.4, 2.9]
GEL_FOOT = "This deck uses the folder names"
COMPARE_TITLE = "Supp. Figure 5 C–E: 20240425 and pooled"
COMPARE_PNG = ("K:/FF/Papers/ctl_mechanosensing/Figures/Supp foci figure draft/pooled_swap_20261213/"
               "compare_current_20240425_vs_pooled.png")

GAP = 0.1                                 # between panels
LABEL_GAP = 0.03                          # label box to its picture
MIN_LABEL_GAP = 0.1                       # clear space between neighbouring labels (inches)
N_COLS = [3.0, 2.2, 2.2, 2.2, 2.2]
ROW_H = 0.45
# Slide text: seen by FF, not approved (director 2026-12-12: FF answered only "the synapse area should be included
# first that is the key" and "ok show me when ready"); it stays listed as unapproved until FF approves it.
SOURCE_APPROVED = None
# --------------------------------------------------------------------------------------------------------------------
MISSING = []
BOLD = ImageFont.truetype("C:/Windows/Fonts/calibrib.ttf", LABEL_PT * 10)   # 720 px per inch


def need(path):
    if not Path(path).exists():
        MISSING.append(str(path))
    return path


def text_w(text):
    return BOLD.getlength(text) / 720


def panel_slide(title, stem, footnote):
    """Four equal squares across at one scale, a label row above them, block centered between the title and the
    footnote; labels centered over each plot's axes; [STOP] if two labels would touch or one leaves the slide."""
    files = [PANEL_DIR / f"{stem}_{c}.png" for c, _ in COLS]
    if any(not Path(need(f)).exists() for f in files):
        return None
    sizes = {Image.open(f).size for f in files}
    assert len(sizes) == 1, f"{title}: panel sizes differ {sizes}"
    (w, h), = sizes
    label_h = LABEL_PT * 1.2 / 72
    pw = (SLIDE_W - 2 * MARGIN - 3 * GAP) / 4
    ph = pw * h / w
    block = label_h + LABEL_GAP + ph
    bottom = min(FIG_BOTTOM, SLIDE_H - MARGIN - footnote_lines(footnote) * FOOT_PT * 1.2 / 72 - 0.1)
    top = TITLE_BOTTOM + 0.05 + max(0, (bottom - TITLE_BOTTOM - 0.05 - block) / 2)
    pic_top = top + label_h + LABEL_GAP
    figures, positions, labels, extents = [], [], [], []
    x = MARGIN
    for f, (_, lab) in zip(files, COLS):
        figures.append(f)
        positions.append({"left": x, "top": pic_top, "width": pw, "height": ph})
        x0, x1 = axes_x(f)
        cx = x + (x0 + x1 + 1) / 2 * pw / w
        labels.append((lab, {"left": cx - 2, "top": top, "width": 4, "height": label_h, "center": True,
                             "bold": True}))
        extents.append((cx - text_w(lab) / 2, cx + text_w(lab) / 2, lab))
        x += pw + GAP
    for (_, r, a), (l, _, b) in zip(extents, extents[1:]):
        if l - r < MIN_LABEL_GAP:
            sys.exit(f"[STOP] {title}: labels '{a}' and '{b}' {l - r:.2f} in apart (need {MIN_LABEL_GAP})")
    if extents[0][0] < MARGIN or extents[-1][1] > SLIDE_W - MARGIN:
        sys.exit(f"[STOP] {title}: a label runs past the slide margin")
    return {"title": title, "figures": figures, "positions": positions, "labels": labels, "label_pt": LABEL_PT,
            "footnote": footnote, "layout": "grid"}


def summary_n(col):
    """{(time, kpa): analyzed cells} from foci_summary_<col>.csv (cells_with_result)."""
    rows = csv.DictReader(open(need(Path(SUMMARY[col]) / f"foci_summary_{col}.csv"), encoding="utf-8"))
    return {(r["time_min"], r["kpa"]): int(r["cells_with_result"]) for r in rows}


def cross_check(n):
    """[STOP] unless every group's n equals 00's pooled_n_check.csv and every mean_sem row of deck_panels_values.csv,
    and pooled = sum of the three experiments."""
    bad = []
    for r in csv.DictReader(open(need(PANEL_DIR / N_CHECK), encoding="utf-8")):
        g = (r["time_min"], r["kpa"])
        bad += [f"{N_CHECK} {g} {c}: {r[f'n_{c}']} vs {n[c].get(g)}" for c, _ in COLS if int(r[f"n_{c}"]) != n[c].get(g)]
    rows = [r for r in csv.DictReader(open(need(PANEL_DIR / VALUES), encoding="utf-8")) if r["row"] == "mean_sem"]
    bad += [f"{VALUES} {r['metric']} {r['version']} {r['time_min']}, {r['kpa']}: {r['n']} vs "
            f"{n[r['version']].get((r['time_min'], r['kpa']))}"
            for r in rows if int(r["n"]) != n[r["version"]].get((r["time_min"], r["kpa"]))]
    groups = {(t, k) for t, _ in TIMES for k, _ in KPAS}
    bad += [f"pooled {g}: {n['pooled'][g]} != sum {sum(n[c][g] for c, _ in COLS[:3])}"
            for g in groups if n["pooled"][g] != sum(n[c][g] for c, _ in COLS[:3])]
    if bad:
        sys.exit("[STOP] cells per group differ:\n  " + "\n  ".join(bad))
    print(f"n cross-check: 9 groups x 4 columns match {N_CHECK} and {len(rows)} mean_sem rows of {VALUES}")


def n_slide():
    """Table of n: rows time x stiffness, columns the three experiments and pooled."""
    n = {c: summary_n(c) for c, _ in COLS}
    cross_check(n)
    for k, want in EXPECTED_N_6MIN.items():
        got = [n[c][("6", k)] for c, _ in COLS]
        if got != want:
            sys.exit(f"[STOP] 6 min, {k} kPa: cells {got}, expected {want}")
    table = [[""] + [c for c, _ in COLS[:3]] + ["Pooled"]]
    for t, tl in TIMES:
        for k, kl in KPAS:
            table.append([f"{tl}, {kl}"] + [str(n[c][(t, k)]) for c, _ in COLS])
    return {"title": N_TITLE, "layout": "table", "table": table, "table_pt": TABLE_PT,
            "table_box": {"left": (SLIDE_W - sum(N_COLS)) / 2, "top": 1.0, "width": sum(N_COLS),
                          "height": len(table) * ROW_H, "col_widths": N_COLS},
            "bullets": [], "footnote": [N_FOOT, SWAP_FOOT]}


def gel_slide():
    return {"title": GEL_TITLE, "layout": "table", "table": GEL_TABLE, "table_pt": TABLE_PT,
            "table_box": {"left": (SLIDE_W - sum(GEL_COLS)) / 2, "top": 1.2, "width": sum(GEL_COLS),
                          "height": len(GEL_TABLE) * ROW_H, "col_widths": GEL_COLS},
            "bullets": [], "footnote": GEL_FOOT}


def compare_slide():
    w, h = Image.open(need(COMPARE_PNG)).size
    top, bottom = TITLE_BOTTOM + 0.05, SLIDE_H - MARGIN
    height = min(bottom - top, (SLIDE_W - 2 * MARGIN) * h / w)
    width = height * w / h
    return {"title": COMPARE_TITLE, "figures": [COMPARE_PNG], "labels": [], "label_pt": LABEL_PT,
            "positions": [{"left": (SLIDE_W - width) / 2, "top": top, "width": width, "height": height}],
            "footnote": None, "layout": "grid"}


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--no-export", action="store_true")
    args = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    slides = [n_slide()] + [panel_slide(*s) for s in PANEL_SLIDES] + ([gel_slide()] if GEL_SLIDE else []) + \
        [compare_slide()]
    if MISSING or None in slides:
        sys.exit("[STOP] missing files (no substitutes):\n  " + "\n  ".join(MISSING))
    for s in [{"title": TITLE}] + slides:
        if title_bottom(s["title"]) > TITLE_BOTTOM:
            sys.exit(f"[STOP] title wraps: {s['title']}")
        limit = 2 if s["title"] == N_TITLE else 1     # slide 2: two footnote lines (director 2026-12-13)
        if s.get("footnote") and footnote_lines(s["footnote"]) > limit:
            sys.exit(f"[STOP] footnote over {limit} line(s): {s['footnote']}")
    print(f"{len(slides) + 1} slides (title slide included); gel slide {'in' if GEL_SLIDE else 'held out'}")

    seen = [TITLE, SUBTITLE, N_TITLE, N_FOOT, COMPARE_TITLE] + [lab for _, lab in COLS] + \
        [t for t, _, _ in PANEL_SLIDES] + [f for _, _, f in PANEL_SLIDES] + \
        ([GEL_TITLE, GEL_FOOT] if GEL_SLIDE else [])
    approved = ([(seen, SOURCE_APPROVED)] if SOURCE_APPROVED else []) +         ([([SWAP_FOOT], SOURCE_SWAP_FOOT)] if SOURCE_SWAP_FOOT else [])
    build(slides, TITLE, SUBTITLE, OUT_PPTX, approved,
          export=not args.no_export)


if __name__ == "__main__":
    main()
