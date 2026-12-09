#!/usr/bin/env python
"""Build the live-cell granule XZ MIP montage deck (FF 2026-12-07, via director ctl-mechanosensing-7a: "I need an xz
mip ppt montage of all cells! with granule channel."; "we need to show all cells in that ppt. not just fixed number";
layout "ok - up to you. go for now").

One montage page per slide (ctl-mechanosensing-dd measured the text: two side by side is too small), every page dd
rendered, in cell order, one experiment per slide. Every page is placed at ONE shared scale, set by the largest page,
so a short last page is not enlarged; pages sit under the title. Title "Granule XZ MIP: <date>, <kPa>, <condition>",
footnote "Scale bar 5 μm" (dd's renders; the bar itself has no text). The build stops unless the number of pages
placed equals the number dd's handoff lists. Layout and sizes: deck_common.py.

Usage (--no-export to skip the PNG export):
    C:/Users/Upadhyaya_Lab/miniforge3/python.exe examples_and_configs/ctl_mechanosensing/build_live_xz_montage_deck.py
"""
import argparse
import re
import sys
from pathlib import Path

from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parent))
from deck_common import FOOT_ONE_LINE_TOP, MARGIN, SLIDE_W, build, title_bottom  # noqa: E402

# ---- settings and slide text --------------------------------------------------------------------------------------
OUT_PPTX = "K:/FF/PPT/PPT_autogeneration/CTL_live_cell_centrosome_granule/live_granule_xz_mip_montages_20261207.pptx"
LIVE = "G:/FF/centrosome_granule/CTL_live_cell"
GROUPS = [   # (title, montage folder, pages in dd's handoff)
    ("Granule XZ MIP: 2025-05-10, 1.5 kPa, no treatment",
     f"{LIVE}/20250510_Activated_CTLs_Centrin2/bg_sub_fovs/3p0/no_treatment/cells/frames/granule_xz_mip_20261207/"
     "bot_only_v2/montages", 6),
]
FOOT = "Scale bar 5 μm"
SOURCE = ('FF 2026-12-07 via ctl-mechanosensing-7a: layout and title form "ok - up to you. go for now"; footnote: '
          'ctl-mechanosensing-dd and 7a')
# --------------------------------------------------------------------------------------------------------------------


def pages(folder):
    """montage_cells_<first>_<last>.png in cell order."""
    found = [(int(m.group(1)), p) for p in Path(folder).glob("montage_cells_*.png")
             if (m := re.fullmatch(r"montage_cells_(\d+)_(\d+)\.png", p.name))]
    return [p for _, p in sorted(found)]


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--no-export", action="store_true")
    args = ap.parse_args()

    groups = [(t, pages(f), n) for t, f, n in GROUPS]
    bad = [f"{t}: {len(p)} page(s) found, handoff lists {n}" for t, p, n in groups if len(p) != n]
    if bad:
        sys.exit("[STOP] page count differs from the handoff:\n  " + "\n  ".join(bad))

    # One scale for every page: the largest page fills its box (width or height, whichever binds).
    sizes = {p: Image.open(p).size for _, ps, _ in groups for p in ps}
    top = max(title_bottom(t) for t, _, _ in groups)
    box_w, box_h = SLIDE_W - 2 * MARGIN, FOOT_ONE_LINE_TOP - top
    px_per_in = max(max(w / box_w, h / box_h) for w, h in sizes.values())

    slides = []
    for title, ps, _ in groups:
        for p in ps:
            w, h = sizes[p]
            # The box is exactly the page at the shared scale, so batch_insert_images places it unscaled.
            slides.append({"title": title, "figure": p, "bullets": [], "footnote": FOOT, "layout": "top",
                           "figure_top": top, "figure_bottom": top + h / px_per_in})
            if w / px_per_in > box_w + 1e-6:
                sys.exit(f"[STOP] {p.name} is wider than the slide at the shared scale")
    print(f"shared scale: {px_per_in:.1f} page px per inch; {len(slides)} slides")
    for title, ps, _ in groups:
        print(f"  {title}: {len(ps)} pages: {', '.join(p.stem.replace('montage_cells_', '') for p in ps)}")
    lines = [t for t, _, _ in groups] + [FOOT]
    build(slides, None, None, OUT_PPTX, [(lines, SOURCE)], export=not args.no_export)

    from pptx import Presentation   # check: every page placed, at the same scale
    prs = Presentation(OUT_PPTX)
    placed = [(pic._element._nvXxPr.cNvPr.get("descr"), pic.width) for s in prs.slides for pic in s.shapes
              if pic.shape_type == 13]
    want = [str(s["figure"]).replace("\\", "/") for s in slides]
    got = [d.replace("\\", "/") for d, _ in placed]
    scales = {round(sizes[Path(d)][0] / (w / 914400), 1) for d, w in placed}
    print(f"check: {len(got)} pages placed, {len(want)} expected, same order: {got == want}; "
          f"px/in on slides: {sorted(scales)}")
    if got != want:
        sys.exit("[ERROR] placed pages differ from the expected pages")


if __name__ == "__main__":
    main()
