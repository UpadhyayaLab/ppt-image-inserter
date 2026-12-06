#!/usr/bin/env python
"""Build the Granzyme B XZ MIP deck at one fixed contrast (FF 2026-12-06: "can we pls make a new ppt of granzyme b xz
mip? at fixed contrast.", "4 total slides. two per expt.", "make sure they are at physical_scale", "we should use csame
contrast in every slide period.", "let's go with 0-100"; slide text and settings: director "Figure 5 supplement
description"; then "can we show more? maybe just show the first 60 each or something?").

Six slides, no title slide: one gel per slide (first 60 cells), 20240531 first, 1.5 / 6 / 12 kPa. The sheet file names
carry the gel folder names, which mean different stiffnesses in the two experiments (mapping: director). Every sheet
has the same pixel size, so each is placed at the same size and position on every slide (aspect kept, as large as
fits between the title and the footnote, centered); the build stops if a sheet's size differs. Layout and sizes: deck_common.py.

Usage (--no-export to skip the PNG export):
    C:/Users/Upadhyaya_Lab/miniforge3/python.exe examples_and_configs/ctl_mechanosensing/build_gzb_xz_mip_deck.py
"""
import argparse
import sys
from pathlib import Path

from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parent))
from deck_common import DECK_DIR, FOOT_MAX_LINES, RUNS, build, figure_box, footnote_lines  # noqa: E402

# ---- settings and slide text --------------------------------------------------------------------------------------
OUT_PPTX = f"{DECK_DIR}/gzb_xz_mip_fixed_contrast.pptx"
SHEET_DIR = Path(RUNS) / "gzb_xz_mip_fixed_contrast_20261206/sheets_first60"
SHEET_SIZE = (8021, 3288)   # px, every sheet
SLIDES = [(f"Granzyme B XZ MIPs, {exp}, {kpa}", SHEET_DIR / f"sheet_{exp}_{gel}_first60_clim_0_100.png")
          for exp, kpa, gel in [("20240531", "1.5 kPa", "Gel3_3p0"), ("20240531", "6 kPa", "Gel1_8p0"),
                                ("20240531", "12 kPa", "Gel2_5p0"), ("20240620", "1.5 kPa", "Gel3_3p0"),
                                ("20240620", "6 kPa", "Gel2_5p0"), ("20240620", "12 kPa", "Gel1_8p0")]]
FOOT = ("Fixed contrast on every slide: 0 to 100 counts after background subtraction. First 60 cells of the gel. "
        "Scale bar: 5 μm (x and z).")
SOURCE = ('FF 2026-12-06: "can we pls make a new ppt of granzyme b xz mip? at fixed contrast."; director "Figure 5 '
          'supplement description": exact titles and footnote')
# --------------------------------------------------------------------------------------------------------------------


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--no-export", action="store_true")
    args = ap.parse_args()

    missing = [str(f) for _, f in SLIDES if not f.exists()]
    if missing:
        sys.exit("[ERROR] missing sheet(s):\n  " + "\n  ".join(missing))
    sizes = {f.name: Image.open(f).size for _, f in SLIDES}
    if set(sizes.values()) != {SHEET_SIZE}:
        sys.exit(f"[STOP] sheet sizes differ from {SHEET_SIZE}: {sizes}")
    if footnote_lines(FOOT) > FOOT_MAX_LINES:
        sys.exit(f"[STOP] the footnote needs {footnote_lines(FOOT)} lines; not shrinking")

    slides = [{"title": t, "figure": f, "bullets": [], "footnote": FOOT, "layout": "top"} for t, f in SLIDES]
    box = figure_box(slides[0])
    w, h = SHEET_SIZE
    width = min(box["width"], box["height"] * w / h)
    height = width * h / w
    top = box["top"] + (box["height"] - height) / 2   # batch_insert_images centers the sheet in the box
    print(f"sheet placed at {width:.2f} x {height:.2f} in on every slide, top {top:.2f} in (box {box['width']:.2f} x {box['height']:.2f} in at top {box['top']:.2f})")
    build(slides, None, None, OUT_PPTX, [([t for t, _ in SLIDES] + [FOOT], SOURCE)], export=not args.no_export)


if __name__ == "__main__":
    main()
