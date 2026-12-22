#!/usr/bin/env python
"""Build the actin foci CK666 vs DMSO deck (FF 2026-12-14 via director "Figure 5 supplement description": "we should
present foci metrics there too! comparing with dmso"; slide list, titles, footnote and table: the director's brief of
2026-12-14).

Four slides, no title slide. Slides 1-3: one measure, its plot for each of the three experiments side by side (never
pooled), the experiment date in bold above each plot centered over its axes, the footnote FOOT. Slide 4: one table
from the combined stats CSV (rows experiment x group, columns n cells and three medians), every value read from the
CSV. Plots drawn by ctl-mechanosensing-00 (900 x 900, placed at native aspect, equal size, tops aligned).
Layout: panel_row from build_actin_foci_time_course_deck.py, sized as panels() in build_actin_foci_replicates_deck.py
(one label line, no "(shown in figure)"); slide building: deck_common.py.

Checks (any failure stops with [STOP]): every plot 900 x 900; after the build, each picture's image in the saved deck
has the same sha256 as its source PNG, no shape extends past the slide, and every table cell equals the value
re-read from the CSV.

Usage (--no-export to skip the PNG export):
    C:/Users/Upadhyaya_Lab/miniforge3/python.exe examples_and_configs/ctl_mechanosensing/build_actin_foci_ck666_deck.py
"""
import argparse
import csv
import hashlib
import sys
from pathlib import Path

from PIL import Image
from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parent))
from deck_common import DECK_DIR, FIG_BOTTOM, LABEL_PT, MARGIN, SLIDE_W, TITLE_BOTTOM, build, footnote_lines, \
    title_bottom  # noqa: E402
from build_actin_foci_time_course_deck import GRID_GAP, GRID_TOP, LABEL_GAP, MISSING, TABLE_PT, need, \
    panel_row  # noqa: E402

# ---- settings and slide text --------------------------------------------------------------------------------------
OUT_PPTX = f"{DECK_DIR}/actin_foci_CK666_vs_DMSO_20261214.pptx"
ROOT = "R:/FF/fixed_centrosome_polarization_inhibitors/ck666_foci_20261214"   # <exp>/<plot>.png, combined CSV on top
# the combined stats CSV (the top folder also holds ck666_foci_yranges_aashli_cells.csv, not for the deck)
STATS_CSV = f"{ROOT}/ck666_foci_stats_all_aashli_cells.csv"
# n per experiment in GROUPS order (director 2026-12-14); [STOP] if the CSV differs
EXPECTED_N = {"20240711": [168, 99, 164, 116], "20240815": [133, 110, 149, 163], "20241114": [111, 83, 95, 106]}
EXPS = ["20240711", "20240815", "20241114"]   # panel order, left to right; never pooled
PLOT_SLIDES = [("Number of actin foci: DMSO vs CK666", "actin_foci_count_aashli_cells.png"),
               ("Foci density: DMSO vs CK666", "foci_density_aashli_cells.png"),
               ("Synapse area: DMSO vs CK666", "synapse_area_aashli_cells.png")]
FOOT = ("Aashli's original cells. Wilcoxon rank-sum test, Benjamini-Hochberg correction over the four comparisons "
        "shown.")
TABLE_TITLE = "Cells and medians"
GROUPS = ["1.5 kPa DMSO", "1.5 kPa CK666", "12 kPa DMSO", "12 kPa CK666"]   # table row order within an experiment
# table columns after the row label: (header, CSV measure or None for n, format of the median)
COLUMNS = [("n cells", None, None),
           ("Median number of actin foci", "actin_foci_count", "{:g}"),
           ("Median foci density (foci/\u03bcm\u00b2)", "foci_density", "{:.2f}"),
           ("Median synapse area (\u03bcm\u00b2)", "synapse_area", "{:.0f}")]
TABLE_COLS = [3.4, 1.7, 2.5, 2.7, 2.5]    # inches; sum 12.8 of 13.03 between the margins
ROW_H = 0.4
CELL_SET = "aashli_cells"
# All slide text is the director's brief of 2026-12-14 (FF has not seen it): NOT APPROVED, listed as unapproved
# until SOURCE_TEXT is set on FF's OK.
SOURCE_TEXT = None
# --------------------------------------------------------------------------------------------------------------------


def sha256(data):
    return hashlib.sha256(data).hexdigest()


def plot_slide(title, name):
    """Three equal squares, one per experiment, tops aligned; date in bold above, centered over the plot's axes."""
    gap = GRID_GAP[0]
    label_h = LABEL_PT * 1.2 / 72
    size = min((SLIDE_W - 2 * MARGIN - 2 * gap) / 3, FIG_BOTTOM - GRID_TOP - label_h - LABEL_GAP)
    left0 = (SLIDE_W - 3 * size - 2 * gap) / 2
    files = [Path(need(f"{ROOT}/{e}/{name}")) for e in EXPS]
    if MISSING:
        sys.exit("[STOP] missing files (no substitutes):\n  " + "\n  ".join(MISSING))
    figures, positions, labels = panel_row(files, EXPS, GRID_TOP, size, left0, gap)
    return {"title": title, "figures": figures, "positions": positions, "labels": labels, "label_pt": LABEL_PT,
            "footnote": [FOOT], "layout": "grid"}


def stats_csv():
    if STATS_CSV:
        return Path(need(STATS_CSV))
    found = sorted(Path(ROOT).glob("*.csv"))
    if len(found) != 1:
        sys.exit(f"[STOP] expected one combined stats CSV in {ROOT}, found {[f.name for f in found]}")
    return found[0]


def read_stats(path):
    """{(exp, group, measure): (n, median)} from the CSV's group rows of CELL_SET."""
    out = {}
    for r in csv.DictReader(open(path, encoding="utf-8-sig")):
        if r["row"] == "group" and r["cell_set"] == CELL_SET:
            key = (r["replicate"], r["group"], r["measure"])
            if key in out:
                sys.exit(f"[STOP] {path.name}: two rows for {key}")
            out[key] = (int(r["n"]), float(r["median"]))
    return out


def table_rows(stats):
    """Header, then one row per experiment x group. One n per row: [STOP] if the three measures' n differ."""
    measures = [m for _, m, _ in COLUMNS if m]
    rows = [[""] + [h for h, _, _ in COLUMNS]]
    for e in EXPS:
        for g in GROUPS:
            keys = [(e, g, m) for m in measures]
            if any(k not in stats for k in keys):
                sys.exit(f"[STOP] {e} {g}: missing from the CSV: {[k[2] for k in keys if k not in stats]}")
            ns = {stats[k][0] for k in keys}
            if len(ns) != 1:
                sys.exit(f"[STOP] {e} {g}: n differs between measures {ns}; one n column would be wrong")
            rows.append([f"{e}, {g}", str(ns.pop())] + [fmt.format(stats[(e, g, m)][1]) for _, m, fmt in COLUMNS if m])
    return rows


def table_slide(rows):
    return {"title": TABLE_TITLE, "layout": "table", "table": rows, "table_pt": TABLE_PT,
            "table_box": {"left": (SLIDE_W - sum(TABLE_COLS)) / 2, "top": TITLE_BOTTOM + 0.15,
                          "width": sum(TABLE_COLS), "height": len(rows) * ROW_H, "col_widths": TABLE_COLS},
            "bullets": [], "footnote": None}


def check_deck(slides, csv_path):
    """Checks on the saved deck: picture bytes = source PNGs, no shape past the slide, table = CSV re-read."""
    prs = Presentation(OUT_PPTX)
    W, H = prs.slide_width, prs.slide_height
    bad = []
    if len(prs.slides) != len(slides):
        bad.append(f"deck has {len(prs.slides)} slides, expected {len(slides)}")
    for k, (slide, spec) in enumerate(zip(prs.slides, slides), start=1):
        for sh in slide.shapes:
            if sh.left < 0 or sh.top < 0 or sh.left + sh.width > W or sh.top + sh.height > H:
                bad.append(f"slide {k}: shape '{sh.name}' extends past the slide")
        pics = sorted([sh for sh in slide.shapes if sh.shape_type == 13], key=lambda s: s.left)   # 13 = PICTURE
        want = spec.get("figures", [])
        if len(pics) != len(want):
            bad.append(f"slide {k}: {len(pics)} pictures, expected {len(want)}")
        for pic, f in zip(pics, want):
            if sha256(pic.image.blob) != sha256(Path(f).read_bytes()):
                bad.append(f"slide {k}: picture at {pic.left / 914400:.2f} in is not byte-identical to {f}")
            else:
                print(f"  slide {k}: picture at x={pic.left / 914400:.2f} in = {f} (sha256 {sha256(pic.image.blob)[:12]})")
        if spec["layout"] == "table":
            tables = [sh for sh in slide.shapes if sh.has_table]
            got = [[c.text for c in r.cells] for r in tables[0].table.rows] if len(tables) == 1 else None
            fresh = table_rows(read_stats(csv_path))
            if got != fresh:
                bad.append(f"slide {k}: table cells differ from the CSV re-read")
            else:
                print(f"  slide {k}: table {len(got) - 1} rows x {len(got[0])} columns = CSV re-read ({csv_path.name})")
    if bad:
        sys.exit("[STOP] deck checks failed:\n  " + "\n  ".join(bad))
    print(f"deck checks passed; {OUT_PPTX} sha256 {sha256(Path(OUT_PPTX).read_bytes())}")


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--no-export", action="store_true")
    args = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    csv_path = stats_csv()
    rows = table_rows(read_stats(csv_path))
    if EXPECTED_N:
        got = {e: [int(r[1]) for r in rows[1:] if r[0].startswith(f"{e}, ")] for e in EXPS}
        if got != EXPECTED_N:
            sys.exit(f"[STOP] n per experiment {got}, expected {EXPECTED_N}")
        print(f"n matches the expected counts: {got}")
    slides = [plot_slide(*s) for s in PLOT_SLIDES] + [table_slide(rows)]
    sizes = {f: Image.open(f).size for s in slides for f in s.get("figures", [])}
    if set(sizes.values()) != {(900, 900)}:
        sys.exit(f"[STOP] plots not all 900 x 900: { {str(f): v for f, v in sizes.items() if v != (900, 900)} }")
    for s in slides:
        if title_bottom(s["title"]) > TITLE_BOTTOM:
            sys.exit(f"[STOP] title wraps: {s['title']}")
        if s["footnote"] and footnote_lines(s["footnote"]) > 2:
            sys.exit(f"[STOP] footnote too long: {s['footnote']}")
        if s["layout"] == "grid" and max(p["top"] + p["height"] for p in s["positions"]) > FIG_BOTTOM:
            sys.exit(f"[STOP] {s['title']}: a plot reaches the footnote band")
    print(f"{len(slides)} slides; stats CSV {csv_path}")

    groups = []
    if SOURCE_TEXT:
        groups.append(([s["title"] for s in slides] + EXPS + [FOOT], SOURCE_TEXT))
    build(slides, None, None, OUT_PPTX, groups, export=False)
    check_deck(slides, csv_path)
    if not args.no_export:
        build_export()


def build_export():
    """Slide PNGs to <deck folder>/slide_png/<deck stem>/ (deck_common's export step, run after the checks)."""
    import subprocess
    from deck_common import EXPORT_SCRIPT, PY
    out = Path(OUT_PPTX).parent / "slide_png"
    subprocess.run([PY, str(EXPORT_SCRIPT), "--out", str(out), str(OUT_PPTX)], check=True)


if __name__ == "__main__":
    main()
