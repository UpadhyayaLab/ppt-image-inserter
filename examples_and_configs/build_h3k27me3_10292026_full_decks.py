#!/usr/bin/env python
"""
One montage deck per 10/29/2026 H3K27me3 set (FF 2026-10-31: "separate full deck into
montages + results"): the comparison montages, then the mesh overview and pair slides. The results
stay in their own deck. --with-results instead builds one deck with the results after the
montages, the results deck being the base.

Assembles the finished decks and draws nothing itself, so it never reads the compile:
rebuild a source deck, then rerun this. Per-cell mesh rows and side views stay in their own
decks, as on 10/26. The source decks are not changed.

Usage (base miniforge python):
    python examples_and_configs/build_h3k27me3_10292026_full_decks.py [noco|cilio|all|<12/14 marker>|dec14] [--with-results]
"""

import io
import sys
from copy import deepcopy
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Inches

sys.path.insert(0, str(Path(__file__).resolve().parent))
from build_h3k27me3_10292026_compare_decks import OUT_ROOT, m, set_names, settings  # noqa: E402
from build_h3k27me3_10292026_mesh_decks import OUT as MESH_OUT  # noqa: E402

RESULTS = {"noco": f"{OUT_ROOT}/Noco/H3K27me3_20261029/Effects of Noco, H3K27me3, 10292026.pptx",
           "cilio": f"{OUT_ROOT}/CilioD/H3K27me3_20261029/Effects of CilioD, H3K27me3, 10292026.pptx"}
OUT = {"noco": f"{OUT_ROOT}/Noco/H3K27me3_20261029/Noco, Jurkats, H3K27me3, 20261029.pptx",
       "cilio": f"{OUT_ROOT}/CilioD/H3K27me3_20261029/CilioD, Jurkats, H3K27me3, 20261029.pptx"}
MONTAGES = {"noco": f"{OUT_ROOT}/Noco/H3K27me3_20261029/Noco, Jurkats, H3K27me3, montages, 20261029.pptx",
            "cilio": f"{OUT_ROOT}/CilioD/H3K27me3_20261029/CilioD, Jurkats, H3K27me3, montages, 20261029.pptx"}
TITLE_SLIDES = 1                         # slides kept ahead of the montages: both results decks have one
# 12/14 markers: paths from settings(name)["outs"]; no mesh section (Blender renders come later, FF 2026-12-18).
ROWS_MARK = "mesh views"                 # per-cell mesh slides, left out


def title_of(slide) -> str:
    """The slide's title: its first text box with text."""
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text_frame.text.strip():
            return shape.text_frame.text
    return ""


def copy_slide(src, prs, black: bool = True) -> None:
    """Append a black copy of src: pictures through the package, other shapes as they are. black=False keeps the
    master's white background, for a results slide made by plot_slide (--insert-results, 2026-12-29)."""
    dst = prs.slides.add_slide(prs.slide_layouts[6])
    if black:
        m.set_slide_background(dst, m.BLACK)
    for shape in src.shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            pic = dst.shapes.add_picture(io.BytesIO(shape.image.blob), shape.left, shape.top,
                                         shape.width, shape.height)
            pic.crop_left, pic.crop_right = shape.crop_left, shape.crop_right
            pic.crop_top, pic.crop_bottom = shape.crop_top, shape.crop_bottom
        else:
            el = deepcopy(shape._element)
            dst.shapes._spTree.append(el)
            ids = [int(i) for i in dst.shapes._spTree.xpath(".//p:cNvPr/@id")]
            el.xpath(".//p:cNvPr")[0].set("id", str(max(ids) + 1))


def montage_order(compare, meshes) -> list:
    """The comparison montages, then the mesh slides without the per-cell rows."""
    return compare + [s for s in meshes if ROWS_MARK not in title_of(s)]


def paths(name: str) -> tuple:
    """(results deck, review deck, montages-only deck, mesh deck or None) of a set."""
    if name in OUT:
        return RESULTS[name], OUT[name], MONTAGES[name], MESH_OUT[name]
    outs = settings(name)["outs"]
    return outs["results"], outs["review"], outs["montages"], None


def build(name: str, with_results: bool, side_views: bool = False) -> int:
    """side_views (12/14 only): the review deck is the compare deck then the side-view deck, no results
    (montage session 2026-12-19: results, actin QC and thick lines held), saved under the review name."""
    results, review, montages, mesh = paths(name)
    out = Path(review if with_results or side_views else montages)
    lock = out.parent / f"~${out.name}"
    if lock.exists():
        print(f"[full {name}] {out.name} is open in PowerPoint: not built")
        return 0
    if with_results:
        prs = Presentation(results)
    else:
        prs = Presentation()
        prs.slide_width, prs.slide_height = Inches(m.SLIDE_W), Inches(m.SLIDE_H)
    n_results = len(prs.slides)
    compare = list(Presentation(settings(name)["out"]).slides)
    if side_views:
        meshes = list(Presentation(settings(name)["outs"]["side_views"]).slides)
        print(f"[full {name}] side-view section: {len(meshes)} slides")
    elif mesh is None:
        print(f"[full {name}] no mesh section")
        meshes = []
    elif Path(mesh).exists():
        meshes = list(Presentation(mesh).slides)
    else:                       # CilioD renders land last; rerun then
        print(f"[full {name}] no mesh deck yet: {mesh}")
        meshes = []
    added = montage_order(compare, meshes)
    for slide in added:
        copy_slide(slide, prs)
    # Added at the end; move them to just after the title slide.
    lst = prs.slides._sldIdLst
    els = list(lst)
    for el in els:
        lst.remove(el)
    k = TITLE_SLIDES if with_results else 0
    for el in els[:k] + els[n_results:] + els[k:n_results]:
        lst.append(el)
    if out.exists():
        m.backup_presentation(str(out))
    prs.save(str(out))
    print(f"[{name}] {len(prs.slides)} slides: {k} title, {len(added)} montage and mesh, "
          f"{n_results - k} results -> {out}")
    if with_results and name not in OUT:     # 12/14: slide 1 notes cleared, title checked (FF: "clear speaker notes")
        import build_h3k27me3_10292026_montage_decks as mont
        import make_dec14_results_configs as gen
        mont.finish_title_slide(str(out), gen.title_of(name))
    return len(prs.slides)


if __name__ == "__main__":
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    which = args[0] if args else "all"
    names = list(OUT) if which == "all" else set_names(which)
    side = "--with-side-views" in sys.argv
    if side and ("--with-results" in sys.argv or any(n in OUT for n in names)):
        sys.exit("--with-side-views is for 12/14 markers, without --with-results")
    sys.exit(0 if all(build(n, "--with-results" in sys.argv, side) for n in names) else 1)
