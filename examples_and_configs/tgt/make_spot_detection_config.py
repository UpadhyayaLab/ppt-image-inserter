"""Write the deck config for a spot-detection deck (one slide per page of cell crops) from the pages' csv.

The director 2026-12-02 (FF: "I want that deck asap"): every cell of every movie at its last frame, drawn by the
peak-to-mean implementer as pages of crops with a csv of one row per page. One slide per page: title from the csv,
one line under it with the FOV mean, the figure as large as fits, a footer. Wording: the director's drafts.

Usage:
  python examples_and_configs/tgt/make_spot_detection_config.py <pages.csv> <config.yaml> <output.pptx> <3X|6X>
      --subtitle "Confocal, August 2025 And September 2026"
Then build with build_cat_fmc_slides.py --config <config.yaml> (no --pairs).
"""
import argparse
import csv
import re
import sys
from datetime import date
from pathlib import Path

import yaml

# csv column for each field: the first name in each list that the csv has (set once the csv exists)
COLS = {"day": ["day"], "ctype": ["cell_type", "ctype", "type"], "well": ["well"], "pos": ["position", "pos", "fov"],
        "page": ["page", "page_k", "k"], "n_pages": ["n_pages", "pages", "n"], "mean": ["fov_mean_p10_spot_pct", "fov_mean", "fov_mean_pct"],
        "png": ["file", "png", "page_png", "path"]}

FOOTER = [   # the director's draft 2026-12-02; line 2 split before "Number:" (one line is 105 pt over at 14 pt)
    "Smoothed TGT image, last frame with a cell outline; gray scale set per cell. Red: cell outline; cyan: 0.5 μm "
    "inside it (pixels between left out).",
    "Yellow: spots above the cell's 10th percentile + {mad} MAD (MAD: median absolute deviation of TGT away from "
    "cells), at least about 0.05 μm².",
    "Number: % of cell area above the threshold.",
]
MEAN_LINE = "Mean over cells: {v:.1f}% of cell area above the threshold"   # the director's draft 2026-12-02


def pick(row, field):
    for name in COLS[field]:
        if name in row:
            return row[name]
    sys.exit(f"STOP: the csv has no column for {field} (tried {COLS[field]}); its columns: {list(row)}")


def day_text(day):
    """"20250821_confocal" -> "August 21 2025"."""
    m = re.match(r"(\d{4})(\d\d)(\d\d)", day)
    if not m:
        sys.exit(f"STOP: day {day!r} does not start with YYYYMMDD")
    d = date(int(m[1]), int(m[2]), int(m[3]))
    return f"{d:%B} {d.day} {d.year}"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("csv")
    ap.add_argument("config")
    ap.add_argument("output")
    ap.add_argument("mad", choices=["3X", "6X"])
    ap.add_argument("--subtitle", required=True)
    ap.add_argument("--mean-scale", type=float, required=True,
                    help="100 if the csv's FOV mean is a fraction, 1 if it is already a percentage")
    a = ap.parse_args()
    rows = list(csv.DictReader(open(a.csv, encoding="utf-8-sig")))
    if not rows:
        sys.exit(f"STOP: {a.csv} has no rows")
    base = Path(a.csv).parent
    footer = [ln.format(mad=a.mad) for ln in FOOTER]
    figs, missing = [], []
    for r in rows:
        png = Path(pick(r, "png"))
        png = png if png.is_absolute() else base / png
        if not png.is_file():
            missing.append(str(png))
        well = re.search(r"W\d+", pick(r, "well"))[0]
        title = (f"{day_text(pick(r, 'day'))}, {pick(r, 'ctype').upper()} {well} FOV{int(pick(r, 'pos'))} "
                 f"({int(pick(r, 'page'))} of {int(pick(r, 'n_pages'))})")
        figs.append({"title": title, "png": png.as_posix(),
                     "experiment": MEAN_LINE.format(v=float(pick(r, "mean")) * a.mean_scale), "footer": footer})
    if missing:
        sys.exit(f"STOP: {len(missing)} page png(s) not found, e.g. {missing[:3]}")
    cfg = {"output": a.output, "approved_text": "cat_fmc_approved_text.yaml", "details": [], "days": [],
           "title_page": {"title": "Spot Detection In Every Movie", "subtitle": a.subtitle},   # the director's draft
           "figures": figs}
    head = (f"# Spot detection deck, written by examples_and_configs/tgt/make_spot_detection_config.py from\n"
            f"# {a.csv} (the director 2026-12-02; wording: the director's drafts).\n"
            f"# Build: python examples_and_configs/tgt/build_cat_fmc_slides.py --config {a.config}\n")
    Path(a.config).write_text(head + yaml.safe_dump(cfg, allow_unicode=True, sort_keys=False, width=200),
                              encoding="utf-8")
    print(f"{a.config}: {len(figs)} page slides + title page; first title {figs[0]['title']!r}")


if __name__ == "__main__":
    main()
