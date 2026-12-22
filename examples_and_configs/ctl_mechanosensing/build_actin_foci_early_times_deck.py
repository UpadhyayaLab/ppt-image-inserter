#!/usr/bin/env python
"""Build the actin foci early time points deck (FF 2026-12-09, via director "Figure 5 supplement description": "ok can
you pl3ease prepare all the key foci measures in a ppt? contact previous agent. and make artifact at the end."; slide
list, titles, notes, footnotes, file paths and cell lists: the director's brief and its updates of 2026-12-09).

Order (time runs forward; experiments never share an axis or a table):
  20240425 (2.5, 4, 6 min): summary table; six measures by time (12 kPa | 1.5 kPa); the six measures by stiffness at
      each time (3 x 2); foci detection overlays, one slide per gel (12 cells, 4 x 3)
  10 min, 20231221 and 20240109: six measures by stiffness (3 x 2), then one foci detection slide per gel
  15 min, 20240426, 20240531, 20240620: six measures by stiffness (3 x 2)
Plots are placed unchanged (aspect kept, never cropped); every plot of one kind (by time, by stiffness) has the same
size on every slide. Overlays keep their aspect inside equal grid cells. Only the PNGs named here are used.

Usage (--no-export to skip the PNG export):
    C:/Users/Upadhyaya_Lab/miniforge3/python.exe examples_and_configs/ctl_mechanosensing/build_actin_foci_early_times_deck.py
"""
import argparse
import csv
import re
import sys
from pathlib import Path

from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parent))
from deck_common import DECK_DIR, FIG_BOTTOM, FOOT_ONE_LINE_TOP, MARGIN, SLIDE_W, TITLE_BOTTOM, build, \
    footnote_lines, title_bottom  # noqa: E402

# ---- settings and slide text --------------------------------------------------------------------------------------
OUT_PPTX = f"{DECK_DIR}/actin_foci_early_times_20261209.pptx"
ROOT = "G:/FF/actin_foci"
RUN = "tests/foci_20261209"
E0425 = Path(f"{ROOT}/20240425_Fixed_CTLs_Gels_Actomyosin/{RUN}")
EXP10 = {e: Path(f"{ROOT}/{e}_Fixed_CTLs_Gels_bTub/{RUN}") for e in ["20231221", "20240109"]}
EXP15 = {e: Path(f"{ROOT}/{e}_Fixed_CTLs_Gels_Lamp1_GzB/{RUN}") for e in ["20240426", "20240531", "20240620"]}
OVERLAY = "progress_foci/foci_0123_point25/final_overlay/cell{n}_final_overlay.png"

# measure file stem, by-time slide title (slides 2-7); the 3 x 2 panels follow this order, row by row
MEASURES = [("actin_foci_count", "Foci number vs time"), ("actin_foci_area", "Foci area vs time"),
            ("foci_density", "Foci density vs time"),
            ("foci_area_fraction", "Fraction of synapse covered by foci vs time"),
            ("mean_focus_area", "Mean area per focus vs time"), ("synapse_area", "Synapse area vs time")]
TIMES = [("2p5min", "2.5 min"), ("4min", "4 min"), ("6min", "6 min")]
KPA = {"12kPa": "12 kPa", "6kPa": "6 kPa", "1p5kPa": "1.5 kPa"}
GELS_0425 = [("2p5min_Gel1_12kPa", [1, 2, 4, 6, 7, 8, 10, 11, 12, 13, 14, 15]), ("2p5min_Gel3_1p5kPa", None),
             ("4min_Gel1_12kPa", None), ("4min_Gel3_1p5kPa", None), ("6min_Gel1_12kPa", None),
             ("6min_Gel3_1p5kPa", None)]                   # None: cells 1 to 12
CELLS_10 = {("20231221", "6kPa"): [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13],
            ("20231221", "1p5kPa"): [2, 3, 5, 6, 7, 9, 10, 11, 13, 15, 16, 19],
            ("20240109", "1p5kPa"): [1, 3, 5, 8, 15, 16, 17, 18, 21, 22, 24, 27]}

TITLE_1 = "Actin foci at 2.5, 4 and 6 min (experiment 20240425)"
HEADER = ["", "Cells analyzed", "Median foci number", "Median foci area (μm²)", "Median synapse area (μm²)"]
NOTES_1 = ["4 min, 12 kPa: poor cell attachment noted in the lab log",
           "20240425 files: background subtraction not confirmed"]
FOOT_1 = "3SI CTLs on anti-CD3 + ICAM-1 gels; 12 kPa and 1.5 kPa; foci definition as in Supp Fig 6"
STATS = "Wilcoxon rank-sum test with Benjamini-Hochberg correction"
YRANGE = "Y-axis ranges differ between panels"
NOTE_0109 = "6 and 1.5 kPa gels: files from a backup copy, preprocessing not confirmed"
FOOT_DETECT = "F-actin, maximum projection over the synapse planes; red = detected foci"
BYSTIFF_TITLE = "12 kPa vs 1.5 kPa at {t}"
DETECT_0425 = "Foci detection: {t}, {kpa}"
DETECT_10 = "Foci detection: 10 min, {kpa} ({exp})"
MEASURES_10 = "10 min, experiment {exp} (different day)"
MEASURES_15 = "15 min, experiment {exp} (different day)"
CELL_LABEL = "cell {n}"
SOURCE = ('director "Figure 5 supplement description" 2026-12-09, brief and updates after FF\'s answers (FF: "ok can '
          'you pl3ease prepare all the key foci measures in a ppt?"): exact titles, notes, footnotes, panel labels '
          '"12 kPa | 1.5 kPa", cell number labels; table header = the brief\'s column names, first letter capitalized')

# Geometry, inches
GRID_TOP = TITLE_BOTTOM + 0.05
GRID_GAP = 0.3, 0.1                       # 3 x 2 plots: between columns, between rows
DET_COLS, DET_ROWS, DET_PT = 4, 3, 14     # overlays: 4 columns x 3 rows, label size
DET_COL_GAP, DET_ROW_GAP, DET_LABEL_GAP = 0.2, 0.1, 0.03
TABLE_PT = 20
# --------------------------------------------------------------------------------------------------------------------


def need(path):
    path = Path(path)
    if not path.exists():
        MISSING.append(str(path))
    return path


MISSING = []


def table_rows():
    rows = list(csv.DictReader(open(E0425 / "aggregate/foci_summary_20240425.csv", encoding="utf-8")))
    out = [HEADER]
    for t in ["2.5", "4", "6"]:
        for k in ["12", "1.5"]:
            r = [r for r in rows if r["time_min"] == t and r["kpa"] == k]
            assert len(r) == 1, f"{t} min, {k} kPa: {len(r)} rows in the summary csv"
            r = r[0]
            out.append([f"{t} min, {k} kPa", r["cells_with_result"], f"{float(r['actin_foci_count_median']):g}",
                        f"{float(r['actin_foci_area_median']):.2f}", f"{round(float(r['synapse_area_median']))}"])
    return out


def six_panels(title, figdir, suffix, footnote):
    """The six measures by stiffness, 3 columns x 2 rows, every panel the same size on every such slide."""
    size = (FIG_BOTTOM - GRID_TOP - GRID_GAP[1]) / 2
    left0 = (SLIDE_W - 3 * size - 2 * GRID_GAP[0]) / 2
    figures, positions = [], []
    for i, (m, _) in enumerate(MEASURES):
        p = need(figdir / f"{m}_bystiffness_{suffix}.png")
        figures.append(p)
        r, c = divmod(i, 3)
        positions.append({"left": left0 + c * (size + GRID_GAP[0]), "top": GRID_TOP + r * (size + GRID_GAP[1]),
                          "width": size, "height": size})   # 900 x 900 px plots (checked in main)
    return {"title": title, "figures": figures, "positions": positions, "labels": [], "label_pt": DET_PT,
            "footnote": footnote, "layout": "grid"}


def detection(title, gel_dir, cells):
    """12 overlays, 4 x 3, each kept at its aspect inside an equal cell, its cell number under it."""
    bottom = FOOT_ONE_LINE_TOP - 0.05             # one-line footnote
    label_h = DET_PT * 1.2 / 72
    cell_w = (SLIDE_W - 2 * MARGIN - (DET_COLS - 1) * DET_COL_GAP) / DET_COLS
    cell_h = (bottom - GRID_TOP - (DET_ROWS - 1) * DET_ROW_GAP) / DET_ROWS
    img_h = cell_h - label_h - DET_LABEL_GAP
    figures, positions, labels = [], [], []
    for i, n in enumerate(cells):
        p = need(gel_dir / OVERLAY.format(n=n))
        r, c = divmod(i, DET_COLS)
        x0, y0 = MARGIN + c * (cell_w + DET_COL_GAP), GRID_TOP + r * (cell_h + DET_ROW_GAP)
        if p.exists():
            w, h = Image.open(p).size
            width = min(cell_w, img_h * w / h)
            height = width * h / w
            left = x0 + (cell_w - width) / 2
            figures.append(p)
            positions.append({"left": left, "top": y0, "width": width, "height": height})
            labels.append((CELL_LABEL.format(n=n), {"left": left, "top": y0 + height + DET_LABEL_GAP,
                                                    "width": x0 + cell_w - left, "height": label_h}))
    return {"title": title, "figures": figures, "positions": positions, "labels": labels, "label_pt": DET_PT,
            "footnote": FOOT_DETECT, "layout": "grid"}


def gel_folders(root):
    """{stiffness key: folder} of the gel folders under root (everything but aggregate), one per stiffness."""
    out = {}
    for d in sorted(p for p in root.iterdir() if p.is_dir() and p.name != "aggregate"):
        k = re.search(r"_(12kPa|6kPa|1p5kPa)$", d.name)
        assert k and k.group(1) not in out, f"unexpected gel folder {d}"
        out[k.group(1)] = d
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--no-export", action="store_true")
    args = ap.parse_args()

    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    table = table_rows()
    slides = [{"title": TITLE_1, "layout": "table", "table": table, "table_pt": TABLE_PT,
               "table_box": {"left": 0.5, "top": 1.0, "width": SLIDE_W - 1.0, "height": 7 * 0.5,
                             "col_widths": [2.4, 2.0, 2.4, 2.6, 2.933]},
               "bullets": NOTES_1, "bullet_top": 4.75, "bullet_h": 1.5, "footnote": FOOT_1}]
    figs = E0425 / "aggregate/figures"
    foot_0425 = [STATS, YRANGE]
    for m, title in MEASURES:
        slides.append({"title": title, "figures": [need(figs / f"{m}_bytime_12kPa.png"),
                                                    need(figs / f"{m}_bytime_1p5kPa.png")],
                       "labels": [["12 kPa"], ["1.5 kPa"]], "footnote": foot_0425, "layout": "pair"})
    for suffix, t in TIMES:
        slides.append(six_panels(BYSTIFF_TITLE.format(t=t), figs, suffix, foot_0425))
    for gel, cells in GELS_0425:
        t, kpa = dict(TIMES)[gel.split("_")[0]], KPA[gel.split("_")[-1]]
        slides.append(detection(DETECT_0425.format(t=t, kpa=kpa), E0425 / gel, cells or list(range(1, 13))))
    for exp, root in EXP10.items():
        slides.append(six_panels(MEASURES_10.format(exp=exp), root / "aggregate/figures", "10min",
                                 [STATS, NOTE_0109] if exp == "20240109" else STATS))
        gels = gel_folders(root)
        for k in ["12kPa", "6kPa", "1p5kPa"]:
            slides.append(detection(DETECT_10.format(kpa=KPA[k], exp=exp), gels[k],
                                    CELLS_10.get((exp, k), list(range(1, 13)))))
    for exp, root in EXP15.items():
        slides.append(six_panels(MEASURES_15.format(exp=exp), root / "aggregate/figures", "15min", STATS))

    if MISSING:
        sys.exit("[STOP] missing files (no substitutes):\n  " + "\n  ".join(MISSING))
    plots = [f for s in slides if s["layout"] in ("pair", "grid") and "Foci detection" not in s["title"]
             for f in s["figures"]]
    sizes = {Image.open(f).size for f in plots}
    if sizes != {(900, 900)}:
        sys.exit(f"[STOP] plot sizes differ: {sizes}; the equal-size layout assumes 900 x 900")
    for s in slides:
        if title_bottom(s["title"]) > TITLE_BOTTOM:
            sys.exit(f"[STOP] title wraps: {s['title']}")
        if s.get("footnote") and footnote_lines(s["footnote"]) > (1 if s["footnote"] == FOOT_DETECT else 2):
            sys.exit(f"[STOP] footnote too long: {s['footnote']}")
        if "Foci detection" in s["title"] and len(s["figures"]) != 12:
            sys.exit(f"[STOP] {s['title']}: {len(s['figures'])} overlays")
    print(f"{len(slides)} slides; table rows:\n  " + "\n  ".join(" | ".join(r) for r in table))

    lines = [s["title"] for s in slides] + NOTES_1 + [FOOT_1, STATS, YRANGE, NOTE_0109, FOOT_DETECT, "12 kPa",
                                                      "1.5 kPa"] + \
        sorted({lab for s in slides if s["layout"] == "grid" for lab, _ in s["labels"]})
    build(slides, None, None, OUT_PPTX, [(lines, SOURCE)], export=not args.no_export)


if __name__ == "__main__":
    main()
