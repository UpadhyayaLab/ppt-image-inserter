#!/usr/bin/env python
"""
Lamin-style slice deck for the 10/29/2026 H3K27me3 sets, one cell per slide (plan
agreed with the TCell session, 2026-10-31; FF: "slices to best identify deepest
invagination", cell-id order). Top row: deepest invagination overall. Bottom row:
centrosome side. Each row: H3K27me3 | Hoechst | merge | trace along the envelope.
Every kept cell of both sets; a Partial cell (FF's mesh QC) says so in the slide title.

Tiles come from analyze (save_invag_side_views in TCell-3D-Morphodynamics):
<prog_fixed_cells>/<well>/H3K27me3/side_views/Cell_<id>_{deepest,centside}_tile_{h3k27me3,hoechst,merge}.png
and _profile.png. The kept cells and the printed numbers come from the compile.
All image tiles sit at one PPI deck-wide, so they keep one physical scale.

Usage (base miniforge python):
    python examples_and_configs/build_h3k27me3_10292026_side_view_deck.py [noco|cilio|all|<12/14 marker>|dec14]
    python examples_and_configs/build_h3k27me3_10292026_side_view_deck.py <h3k27me3|nfat|h3k9me3> --exp 20261219
        12/19 antibody wells: no centrosome, so the deepest row only.
"""

import csv
import math
import os
import sys
from functools import lru_cache
from pathlib import Path

import h5py
from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

sys.path.insert(0, str(Path(__file__).resolve().parent))
from build_h3k27me3_10292026_compare_decks import report_text, configure, m, set_names, settings, side_view_dir  # noqa: E402
from insert_noco_10262026_montage_slides import CYAN, GRAY, RED, WHITE  # noqa: E402

OUT_ROOT = "K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous"
OUT = {"noco": f"{OUT_ROOT}/Noco/H3K27me3_20261029/Noco_Jurkats_H3K27me3_side_views_10292026.pptx",
       "cilio": f"{OUT_ROOT}/CilioD/H3K27me3_20261029/CilioD_Jurkats_H3K27me3_side_views_10292026.pptx"}
PARTIAL_CSV = "C:/Users/Upadhyaya_Lab/Code/TCell-3D-Morphodynamics/config/partial_exclusions.csv"
# Compile field -> the name used in this deck
FIELDS = {"chull_max_D": "chull_max_D", "chull_max_D_by_cent": "chull_max_D_by_cent",
          "H3K27me3_deepest_region_periph_ratio_025um": "ratio_deepest_025um",
          "H3K27me3_deepest_region_by_cent_periph_ratio_025um": "ratio_centside_025um"}
FOOTER = ("Bars = 5 μm. Arrowhead = deepest point of that row's region. Relative level as in the results "
          "panels. n/a = no value. Partial = mesh QC mark.")

TILE_PX_W = 1108       # 18 μm at 61.5 px/μm (TCell session)
TILE_GAP = 0.10
TRACE_W = 2.95         # in; the trace's 24 pt ticks stay ~18 pt at this width
TRACE_LEGEND_W = 3.9   # in, 12/14 trace legend box; the Merge header ends ~4.4 in further left
TILE_W = (m.SLIDE_W - 2 * m.MARGIN - TRACE_W - 3 * TILE_GAP) / 3
TILE_PPI = TILE_PX_W / TILE_W
HEAD_TOP = 0.60
HEAD_FONT_PT = 20
ROW_TOPS = (0.98, 4.00)
ROW_H = 3.00
ROW_LABEL_H = 0.32
ROW_LABEL_FONT_PT = 18
FOOT_TOP = 7.03
FOOT_FONT_PT = 16
TILES = ("h3k27me3", "hoechst", "merge")
TILE_HEADS = ("H3K27me3", "Hoechst", "Merge")


def out_path(name: str) -> str:
    return OUT[name] if name in OUT else settings(name)["outs"]["side_views"]


def fields(exp: dict) -> dict:
    """Compile field -> deck name; a 12/14 set reads its own mark's fields."""
    if "field" not in exp:
        return FIELDS
    mark = exp["field"]
    if not exp.get("centrosome", True):     # 12/19 antibody wells: no centrosome, the deepest invagination only
        return {"chull_max_D": "chull_max_D", f"{mark}_deepest_region_periph_ratio_025um": "ratio_deepest_025um"}
    return {"chull_max_D": "chull_max_D", "chull_max_D_by_cent": "chull_max_D_by_cent",
            f"{mark}_deepest_region_periph_ratio_025um": "ratio_deepest_025um",
            f"{mark}_deepest_region_by_cent_periph_ratio_025um": "ratio_centside_025um"}


def tiles(exp: dict) -> tuple:
    """(tile file names, column headers): mark, Hoechst, merge."""
    if "side_tile" not in exp:
        return TILES, TILE_HEADS
    return (exp["side_tile"], "hoechst", "merge"), (exp.get("chan_mark", exp["mark"]), "Hoechst", "Merge")


def partial_cells() -> set:
    """{(well, cell id)} of FF's Partial cells; the CSV's header comments start with #."""
    with open(PARTIAL_CSV, encoding="utf-8-sig", newline="") as fh:
        return {(r["source_folder"], r["cell_id"])
                for r in csv.DictReader(line for line in fh if not line.startswith("#"))}


@lru_cache(maxsize=None)
def compile_rows(name: str) -> dict:
    """{well: rows in cell-id order} of a set's kept cells: all_data_cell_found per condition,
    its cells in cell_tracing.csv order."""
    exp = settings(name)
    field_names = fields(exp)
    compile_dir = Path(exp["root"]) / exp["compile"]
    wells = {cond: well for well, _, cond, _ in exp["wells"]}
    with open(m._winlong(compile_dir / "cell_tracing.csv"), encoding="utf-8-sig", newline="") as fh:
        tracing = list(csv.DictReader(fh))
    out = {}
    with h5py.File(m._winlong(compile_dir / "all_data.mat"), "r") as f:
        conds = f["all_data_cell_found"]
        for idx in sorted({int(r["condition_idx"]) for r in tracing}):
            ids = [r for r in tracing if int(r["condition_idx"]) == idx]
            group = f[conds[idx - 1, 0]]
            values = {field: group[field][()].ravel() for field in field_names}
            for field, v in values.items():
                if len(v) != len(ids):
                    sys.exit(f"[ERROR] {ids[0]['condition_name']} {field}: {len(v)} values, {len(ids)} cells")
            rows = [{"cell_id": str(int(float(r["local_cell_idx"]))),
                     **{field_names[field]: repr(float(v[k])) for field, v in values.items()}}
                    for k, r in enumerate(ids)]
            out[wells[ids[0]["condition_name"]]] = sorted(rows, key=lambda r: int(r["cell_id"]))
    return out


def side_cells(name: str, well: str) -> list:
    """The well's kept cells in cell-id order, with the numbers this deck prints."""
    return compile_rows(name).get(well, [])


def fmt(value: str) -> str:
    """A CSV number to 2 decimals, or n/a when it is NaN or empty."""
    v = float(value) if value else math.nan
    return "n/a" if math.isnan(v) else f"{v:.2f}"


def row_labels(cell: dict) -> tuple:
    """(top, bottom) row text. When the deepest point is in the Cent.-Prox. Reg., both rows
    show the same slices, so the bottom row says so; its level is that region's own. A set without a centrosome
    (12/19 antibody wells) has no bottom row: None."""
    top = (f"Deepest invagination: {fmt(cell['chull_max_D'])} μm deep, "
           f"relative level {fmt(cell['ratio_deepest_025um'])}")
    if "chull_max_D_by_cent" not in cell:
        return (top, None)
    same = cell["chull_max_D"] == cell["chull_max_D_by_cent"]
    return (top,
            f"Cent.-Prox. Reg.{' (same slice)' if same else ''}: "
            f"{fmt(cell['chull_max_D_by_cent'])} μm deep, "
            f"relative level {fmt(cell['ratio_centside_025um'])}")


def add_headers(slide, exp: dict, top: float = HEAD_TOP, left: float = None, trace: bool = True) -> None:
    """Column names over the tiles; the trace's names in its two line colors (not with trace=False)."""
    x = m.MARGIN if left is None else left
    heads = tiles(exp)[1]
    for head in heads:
        m.add_textbox(slide, head, x, top, TILE_W, 0.36, font_pt=HEAD_FONT_PT,
                      color=WHITE, bold=True)
        x += TILE_W + TILE_GAP
    if not trace:
        return
    if "chan_mark" in exp:
        # 12/14: "Centrin + <M>  Hoechst" is wider than the trace column; the box ends at the right margin
        # and grows left into the gap after the Merge header, right-aligned, same font.
        w = TRACE_LEGEND_W
        x = m.SLIDE_W - m.MARGIN - w
    else:
        w = TRACE_W
    box = m.add_textbox(slide, heads[0], x, HEAD_TOP, w, 0.36, font_pt=HEAD_FONT_PT,
                        color=RED, bold=True)
    if "chan_mark" in exp:
        box.text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
    run = box.text_frame.paragraphs[0].add_run()
    run.text = "  Hoechst"
    run.font.size = Pt(HEAD_FONT_PT)
    run.font.bold = True
    run.font.color.rgb = CYAN


def add_channel_legend(slide, exp: dict) -> None:
    """--channel-legend: the trace legend's channel names in their colors ("Centrin + <M>" red, "Hoechst" cyan),
    left-aligned at the left of the mark legend line, for slides without the trace (director 2026-12-20)."""
    box = m.add_textbox(slide, tiles(exp)[1][0], m.MARGIN, ROW_TOPS[0], TRACE_LEGEND_W + 2, 0.36,
                        font_pt=HEAD_FONT_PT, color=RED, bold=True)
    box.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
    run = box.text_frame.paragraphs[0].add_run()
    run.text = "  Hoechst"
    run.font.size = Pt(HEAD_FONT_PT)
    run.font.bold = True
    run.font.color.rgb = CYAN


def add_mark_legend(slide, legend: list) -> None:
    """--legend entries [(label, (r, g, b))] in one right-aligned line under the trace legend, each in its
    mark's color (FF's legend rule); used with --deepest-only, where the top row's label line is free."""
    from pptx.dml.color import RGBColor
    (lab0, rgb0), rest = legend[0], legend[1:]
    box = m.add_textbox(slide, lab0, m.MARGIN, ROW_TOPS[0], m.SLIDE_W - 2 * m.MARGIN, 0.36,
                        font_pt=HEAD_FONT_PT, color=RGBColor(*rgb0), bold=True)
    box.text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
    for lab, rgb in rest:
        run = box.text_frame.paragraphs[0].add_run()
        run.text = f"   {lab}"
        run.font.size = Pt(HEAD_FONT_PT)
        run.font.bold = True
        run.font.color.rgb = RGBColor(*rgb)


def outline_filled(tile_dir: Path, cid: str, names: tuple, rgb: tuple, width: int = 1) -> list:
    """Per tile: (pixels of exactly rgb, those whose whole (2 width + 1)-square neighbourhood is rgb). An outline
    `width` px wide has no such filled pixel; the pipeline's old filled arrowhead (same magenta) has hundreds
    (406 per Nup153 GcA3 side tile at width 4, 2026-12-20)."""
    import numpy as np
    from scipy import ndimage
    out = []
    for name in names:
        path = tile_dir / f"Cell_{cid}_deepest_tile_{name}.png"
        with m.Image.open(m._winlong(path)) as im:
            hit = (np.asarray(im.convert("RGB")) == np.array(rgb, np.uint8)).all(2)
        k = 2 * width + 1
        out.append((int(hit.sum()), int(ndimage.binary_erosion(hit, np.ones((k, k), bool)).sum())))
    return out


def arrow_pixels(tile_dir: Path, cid: str, names: tuple, rgb: tuple) -> int:
    """Pixels of exactly rgb in the cell's three deepest tiles (0 when a tile is missing)."""
    import numpy as np
    n = 0
    for name in names:
        path = tile_dir / f"Cell_{cid}_deepest_tile_{name}.png"
        if os.path.isfile(m._winlong(path)):
            with m.Image.open(m._winlong(path)) as im:
                n += int((np.asarray(im.convert("RGB")) == np.array(rgb, np.uint8)).all(2).sum())
    return n


def add_row(slide, side_dir: Path, stem: str, top: float, label: str, names: tuple = TILES,
            tile_dir: Path = None, left: float = None, trace_on: bool = True, tile_top: float = None) -> list:
    """One row: label over the tiles, tiles centered in the row, trace at the right.
    tile_dir (--tile-dir): the tiles come from there, the trace still from side_dir. label None: no label;
    left: tiles' left edge (default the margin); trace_on False: no trace; tile_top: the tiles' top edge.
    Returns the files that are missing."""
    left = m.MARGIN if left is None else left
    if label is not None:
        box = m.add_textbox(slide, label, left, top, 3 * TILE_W + 2 * TILE_GAP, ROW_LABEL_H,
                            font_pt=ROW_LABEL_FONT_PT, color=WHITE, bold=True)
        box.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
    missing = []
    area_h = ROW_H - ROW_LABEL_H
    for j, name in enumerate(names):
        path = (tile_dir or side_dir) / f"{stem}_tile_{name}.png"
        if not os.path.isfile(m._winlong(path)):
            missing.append(path.name)
            continue
        with m.Image.open(m._winlong(path)) as im:
            h_in = im.size[1] / TILE_PPI
        slide.shapes.add_picture(m._winlong(path), Inches(left + j * (TILE_W + TILE_GAP)),
                                 Inches(top + ROW_LABEL_H + (area_h - h_in) / 2 if tile_top is None else tile_top),
                                 width=Inches(TILE_W))
    if not trace_on:
        return missing
    trace = side_dir / f"{stem}_profile.png"
    if os.path.isfile(m._winlong(trace)):
        slide.shapes.add_picture(m._winlong(trace), Inches(m.SLIDE_W - m.MARGIN - TRACE_W),
                                 Inches(top + (ROW_H - TRACE_W) / 2), width=Inches(TRACE_W))
    else:
        missing.append(trace.name)
    return missing


def build(name: str, prelim: bool = False, cells_opt: tuple = None, tile_dir: str = None,
          deepest_only: bool = False, out_opt: str = None, title_tag: str = "", legend: list = None,
          arrow_legend: tuple = None, no_arrow: list = None, no_trace: bool = False, no_row_label: bool = False,
          footer: str = None, outline_width: int = 1, channel_legend: bool = False) -> int:
    """prelim (12/14 only): ", PRELIMINARY" ends every slide title, the montage sheets deck's tail form
    (montage session 2026-12-19: on the page before passing figure-reviewer).
    Options, all off by default (director, 2026-12-20, five-cell mask-outline deck):
    cells_opt (well, [ids]): that well's cells only, in that order; tile_dir: the three tiles from there;
    deepest_only: the deepest row only, centered vertically; out_opt: output path; title_tag: text after
    the cell id in each title; legend [(label, (r, g, b))]: mark legend line (add_mark_legend);
    arrow_legend (label, (r, g, b)): appended to that line on slides whose tiles have pixels of exactly that
    color; no_arrow: the cell ids the image maker named as having no arrowhead (any other absence stops);
    no_trace: no envelope trace, no trace legend, the three tiles centered horizontally; no_row_label (with
    deepest_only): no row line, headers + tiles centered as a block between the legend line and the footer;
    footer: footer text instead of FOOTER. With legend, each legend color must form a 1 px outline in every
    tile (no filled 3 x 3 block, e.g. the pipeline's old magenta arrowhead), else the build stops."""
    no_arrow_seen = []
    exp = settings(name)
    configure(exp)
    if not exp.get("centrosome", True) and not deepest_only:   # 12/19 antibody wells: no centrosome-side row
        print(f"[{name}] no centrosome in this set: deepest row only (--deepest-only)")
        deepest_only = True
    partial = partial_cells()
    prs = Presentation()
    prs.slide_width = Inches(m.SLIDE_W)
    prs.slide_height = Inches(m.SLIDE_H)
    n, missing = 0, []
    if cells_opt and cells_opt[0] not in [w for w, _, _, _ in exp["wells"]]:
        sys.exit(f"[ERROR] --cells well {cells_opt[0]} is not in {name}")
    for well, label, _, _ in exp["wells"]:
        cells = side_cells(name, well)
        if cells_opt:
            if well != cells_opt[0]:
                continue
            by_id = {c["cell_id"]: c for c in cells}
            absent = [c for c in cells_opt[1] if c not in by_id]
            if absent:
                sys.exit(f"[ERROR] --cells {absent} not among the kept cells of {well}")
            cells = [by_id[c] for c in cells_opt[1]]
        side_dir = side_view_dir(well)
        print(f"  {label}: {len(cells)} cells, {sum((well, c['cell_id']) in partial for c in cells)} Partial")
        for cell in cells:
            cid = cell["cell_id"]
            tag = ", Partial" if (well, cid) in partial else ""
            slide = m.new_slide(prs, f"{label}, cell {cid}{tag}{title_tag}" + (", PRELIMINARY" if prelim else ""),
                                None)
            tdir = Path(tile_dir) if tile_dir else side_dir
            left = (m.SLIDE_W - 3 * TILE_W - 2 * TILE_GAP) / 2 if no_trace else m.MARGIN
            head_top, tile_top = HEAD_TOP, None
            if deepest_only and no_row_label:
                hs = []
                for nm in tiles(exp)[0]:
                    with m.Image.open(m._winlong(tdir / f"Cell_{cid}_deepest_tile_{nm}.png")) as im:
                        hs.append(im.size[1] / TILE_PPI)
                block = 0.40 + max(hs)                     # headers (0.36 + 0.04 gap) over the tiles
                lo = ROW_TOPS[0] + 0.36                    # under the legend line
                head_top = lo + (FOOT_TOP - lo - block) / 2
                tile_top = head_top + 0.40
            add_headers(slide, exp, head_top, left, not no_trace)
            if channel_legend:
                add_channel_legend(slide, exp)
            for lab, rgb in legend or []:
                st = outline_filled(tdir, cid, tiles(exp)[0], rgb, outline_width)
                print(f"  cell {cid}: {lab} {rgb} px per tile {[c for c, _ in st]}, filled "
                      f"{2 * outline_width + 1}-squares {[f for _, f in st]}")
                if any(f for _, f in st):
                    sys.exit(f"[STOP] cell {cid}: color {rgb} ({lab}) forms filled blocks in a tile "
                             f"(old arrowhead?): {st}")
            slide_legend = list(legend or [])
            if arrow_legend:
                # the arrowhead entry only where the tiles carry its color; absence only for named cells
                n_arrow = arrow_pixels(Path(tile_dir) if tile_dir else side_dir, cid, tiles(exp)[0], arrow_legend[1])
                print(f"  cell {cid}: {n_arrow} arrowhead px")
                if (n_arrow == 0) != (cid in (no_arrow or [])):
                    sys.exit(f"[STOP] cell {cid}: {n_arrow} arrowhead px, but --no-arrow is {no_arrow}")
                if n_arrow:
                    slide_legend.append(arrow_legend)
                else:
                    no_arrow_seen.append(cid)
            if slide_legend:
                add_mark_legend(slide, slide_legend)
            rows = zip(("deepest", "centside"), ROW_TOPS, row_labels(cell))
            if deepest_only:
                rows = [("deepest", ROW_TOPS[0] + (FOOT_TOP - ROW_TOPS[0] - ROW_H) / 2,
                         None if no_row_label else row_labels(cell)[0])]
            for region, top, text in rows:
                missing += add_row(slide, side_dir, f"Cell_{cid}_{region}", top, text, tiles(exp)[0],
                                   Path(tile_dir) if tile_dir else None, left, not no_trace, tile_top)
            foot = m.add_textbox(slide, footer or FOOTER, m.MARGIN, FOOT_TOP, m.SLIDE_W - 2 * m.MARGIN, 0.36,
                                 font_pt=FOOT_FONT_PT, color=GRAY)
            foot.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
            n += 1
    if no_arrow_seen:
        print(f"[FOR FF] no arrowhead, outline only: cells {no_arrow_seen}")
    if missing:
        print(f"[MISSING] {len(missing)} file(s): {missing}")
    out = Path(out_opt or out_path(name))
    if out.exists():
        m.backup_presentation(str(out))
    out.parent.mkdir(parents=True, exist_ok=True)     # a DEC14_OUT_DIR folder may be new
    prs.save(str(out))
    print(f"[side views {name}] {n} slides, tile PPI {TILE_PPI:.1f} -> {out}")
    if name not in OUT:
        report_text(out)
    return 0 if n and not missing else 1


def white_run(path, level: int = 255) -> int:
    """Longest horizontal run of pixels with all channels >= level (the burned-in 5 μm bar; the bicubic
    upsample softens its ends, so the tiles' bar is measured at 128)."""
    import numpy as np
    with m.Image.open(m._winlong(path)) as im:
        wh = (np.asarray(im.convert("RGB")) >= level).all(2)
    best = 0
    for row in wh:
        e = np.flatnonzero(np.diff(np.r_[0, row.astype(int), 0]))
        if e.size:
            best = max(best, int((e[1::2] - e[0::2]).max()))
    return best


def check(name: str, deck: str, cells_opt: tuple, tile_dir: str, title_tag: str, prelim: bool, legend: list,
          arrow_legend: tuple, no_arrow: list, footer: str, px_per_um: float, outline_width: int = 1,
          marks_csv: str = None, arrow_max_px: float = 30, channel_legend: bool = False) -> int:
    """--check: the outline deck built with these options (--deepest-only --no-trace --no-row-label). Per slide:
    title and cell id; the three tiles in order, pixels identical to --tile-dir; px/in on both axes; the npc
    tile's bar (longest white run) equal to the pipeline tile's; legend runs and colors; each legend color a
    1 px outline in every tile; arrowhead present/absent against --no-arrow; no magenta arrowhead implied;
    no trace, no row line; footer; tiles centered; then lint and unapproved lines. Exit 1 on any failure.
    marks_csv (the image maker's images.csv, side_<tile> rows): per tile the outline and arrowhead pixel counts
    equal its n_outline_px / n_arrow_px, the arrowhead is one object whose nearest pixel lies within
    arrow_max_px of (deepest_row_px, deepest_col_px) (1-based), and the npc bar measured at 128 equals bar_px."""
    import csv
    import io
    import numpy as np
    from scipy import ndimage
    mk = {}
    if marks_csv:
        with open(marks_csv, encoding="utf-8") as fh:
            for r in csv.DictReader(fh):
                if r["view"].startswith("side_"):
                    mk[(r["cell"], r["view"][5:])] = r
    exp = settings(name)
    configure(exp)
    partial = partial_cells()
    well, ids = cells_opt
    label = {w: lab for w, lab, _, _ in exp["wells"]}[well]
    side_dir, tdir = side_view_dir(well), Path(tile_dir)
    names = tiles(exp)[0]
    prs = Presentation(deck)
    slides = list(prs.slides)
    fail = []
    E = 914400
    print(f"deck {deck}: {len(slides)} slides (expect {len(ids)})")
    if len(slides) != len(ids):
        fail.append(f"{len(slides)} slides")
    outline_rgbs = {rgb for _, rgb in legend}
    for k, (s, cid) in enumerate(zip(slides, ids), 1):
        bad = []
        tag = ", Partial" if (well, cid) in partial else ""
        want_title = f"{label}, cell {cid}{tag}{title_tag}" + (", PRELIMINARY" if prelim else "")
        texts = [sh for sh in s.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
        if not texts or texts[0].text_frame.text.strip() != want_title:
            bad.append("title")
        pics = [sh for sh in s.shapes if sh.shape_type == 13]
        want = [f"Cell_{cid}_deepest_tile_{nm}.png" for nm in names]
        got = [sh._element.xpath(".//p:cNvPr/@descr")[0] for sh in pics]
        if got != want:
            bad.append(f"pictures {got}")
        ppis = []
        for sh, fn in zip(pics, want):
            src = np.asarray(m.Image.open(m._winlong(tdir / fn)).convert("RGB"))
            img = np.asarray(m.Image.open(io.BytesIO(sh.image.blob)).convert("RGB"))
            if not np.array_equal(src, img):
                bad.append(f"pixels {fn}")
            ppis += [img.shape[1] / (sh.width / E), img.shape[0] / (sh.height / E)]
        if not ppis or max(abs(q - TILE_PPI) for q in ppis) > TILE_PPI * 1e-3:
            bad.append(f"px/in {ppis}")
        if mk:
            bar_new, bar_old = white_run(tdir / want[0], 128), int(float(mk[(cid, names[0])]["bar_px"]))
            bar_src = "csv"
        else:
            bar_new, bar_old, bar_src = white_run(tdir / want[0]), white_run(side_dir / want[0]), "pipeline"
        if bar_new != bar_old:
            bad.append(f"bar {bar_new} px vs {bar_src} {bar_old} px")
        marks = {rgb: outline_filled(tdir, cid, names, rgb, outline_width) for rgb in outline_rgbs | {arrow_legend[1]}}
        arrow_d = []
        for j, nm in enumerate(names):
            if not mk:
                break
            r = mk[(cid, nm)]
            for rgb, col in [(rgb, "n_outline_px") for rgb in outline_rgbs] + [(arrow_legend[1], "n_arrow_px")]:
                if marks[rgb][j][0] != int(r[col]):
                    bad.append(f"{nm} {col}: {marks[rgb][j][0]} px vs csv {r[col]}")
            hit = (np.asarray(m.Image.open(m._winlong(tdir / want[j])).convert("RGB"))
                   == np.array(arrow_legend[1], np.uint8)).all(2)
            if hit.any():
                yy, xx = np.nonzero(hit)
                d = float(np.hypot(yy - (float(r["deepest_row_px"]) - 1), xx - (float(r["deepest_col_px"]) - 1)).min())
                arrow_d.append(round(d, 1))
                if ndimage.label(hit)[1] != 1 or d > arrow_max_px:
                    bad.append(f"{nm} arrowhead {ndimage.label(hit)[1]} object(s), {d:.1f} px from the csv point")
        for rgb in outline_rgbs:
            if any(c == 0 or f for c, f in marks[rgb]):
                bad.append(f"outline {rgb} {marks[rgb]}")
        n_arrow = sum(c for c, _ in marks[arrow_legend[1]])
        if (n_arrow == 0) != (cid in no_arrow):
            bad.append(f"arrowhead {n_arrow} px vs --no-arrow")
        want_runs = [(lab, rgb) for lab, rgb in legend] + ([arrow_legend] if n_arrow else [])
        leg = [[(r.text.strip(), tuple(r.font.color.rgb)) for r in sh.text_frame.paragraphs[0].runs]
               for sh in texts if sh.top / E == ROW_TOPS[0]]
        chan_want = [(tiles(exp)[1][0], (255, 0, 0)), ("Hoechst", (0, 255, 255))]
        chan = [b for b in leg if b == chan_want]
        runs = next((b for b in leg if b != chan_want), [])
        if runs != want_runs:
            bad.append(f"legend {runs}")
        if channel_legend and len(chan) != 1:
            bad.append(f"channel legend {leg}")
        if not channel_legend and chan:
            bad.append("channel legend present without --channel-legend")
        mag_runs = [r.text for sh in s.shapes if sh.has_text_frame for pg in sh.text_frame.paragraphs
                    for r in pg.runs if r.font.color and r.font.color.type is not None
                    and tuple(r.font.color.rgb) == (255, 0, 255)]
        all_text = " ".join(sh.text_frame.text for sh in texts)
        if "magenta" in all_text.lower() or any(t.strip() not in [lab for lab, _ in legend] for t in mag_runs):
            bad.append(f"magenta implied: {mag_runs}")
        if "Deepest invagination" in all_text or "relative level" in all_text:
            bad.append("row line present")
        if texts[-1].text_frame.text.strip() != footer:
            bad.append("footer")
        mid_x = [(sh.left + sh.width / 2) / E for sh in pics]
        heads = [sh for sh in texts if sh.text_frame.text.strip() in tiles(exp)[1]]
        top = min(sh.top for sh in heads) / E if heads else 0
        bot = max(sh.top + sh.height for sh in pics) / E if pics else 0
        lo = ROW_TOPS[0] + 0.36
        centered = (pics and abs((pics[0].left + pics[-1].left + pics[-1].width) / 2 / E - m.SLIDE_W / 2) < 0.005
                    and abs((top + bot) / 2 - (lo + FOOT_TOP) / 2) < 0.005)
        if not centered:
            bad.append(f"centering x {mid_x}, block {top:.3f}-{bot:.3f}")
        print(f"slide {k}: cell {cid} | outline px per tile {[c for c, _ in marks[min(outline_rgbs)]]} filled "
              f"{[f for _, f in marks[min(outline_rgbs)]]} | arrowhead {'present' if n_arrow else 'ABSENT'} "
              f"({n_arrow} px, nearest px to csv point {arrow_d}) | legend {[r[0] for r in runs]} | channel legend "
              f"{chan[0] if chan else 'none'} | bar {bar_new} px "
              f"= {bar_new / px_per_um:.3f} μm ({bar_src} {bar_old}) | {TILE_PPI / px_per_um:.2f} μm/in | block {top:.3f}-{bot:.3f} in | "
              + ("OK" if not bad else "FAIL: " + "; ".join(bad)))
        fail += [f"slide {k}: {b}" for b in bad]
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
    report_text(deck)
    print("FAIL: " + " | ".join(fail) if fail else "ALL CHECKS PASS")
    return 1 if fail else 0


if __name__ == "__main__":
    import argparse
    p = argparse.ArgumentParser(description="One-cell-per-slide side-view deck; options off by default.")
    p.add_argument("which", nargs="?", default="all")
    p.add_argument("--prelim", action="store_true")
    p.add_argument("--cells", help="WELL:id,id,... one well's cells, in slide order")
    p.add_argument("--tile-dir", help="folder holding Cell_<id>_deepest_tile_*.png (trace stays the pipeline's)")
    p.add_argument("--deepest-only", action="store_true", help="deepest row only, centered vertically")
    p.add_argument("--out", help="output .pptx")
    p.add_argument("--title-tag", default="", help='text after the cell id, e.g. ", mask outline"')
    p.add_argument("--legend", action="append", default=[], help='"label=R,G,B" (repeat; in order)')
    p.add_argument("--arrow-legend", help='"label=R,G,B": entry added only on slides whose tiles have that color')
    p.add_argument("--no-arrow", default="", help="id,id,... cells named as having no arrowhead")
    p.add_argument("--no-trace", action="store_true", help="no envelope trace; tiles centered horizontally")
    p.add_argument("--no-row-label", action="store_true", help="no row line (with --deepest-only)")
    p.add_argument("--footer", help="footer text instead of the default")
    p.add_argument("--check", action="store_true", help="check the --out deck built with these options")
    p.add_argument("--px-per-um", type=float, default=61.5, help="tiles' pixels per μm (check printout)")
    p.add_argument("--outline-width", type=int, default=1, help="outline width in px (filled-block guard)")
    p.add_argument("--marks-csv", help="image maker's images.csv (check: mark counts, arrowhead point, bar)")
    p.add_argument("--channel-legend", action="store_true",
                   help='"Centrin + <M>  Hoechst" in red/cyan at the left of the legend line')
    import build_h3k27me3_10292026_compare_decks as cmp
    a = p.parse_args(cmp.use_exp(sys.argv[1:]))     # "--exp 20261219": the 12/19 sets; off by default
    if a.no_row_label and not a.deepest_only:
        sys.exit("[ERROR] --no-row-label needs --deepest-only")
    arrow_legend = None
    if a.arrow_legend:
        lab, rgb = a.arrow_legend.rsplit("=", 1)
        arrow_legend = (lab, tuple(int(v) for v in rgb.split(",")))
    no_arrow = [s.strip() for s in a.no_arrow.split(",") if s.strip()]
    cells_opt = None
    if a.cells:
        well, ids = a.cells.split(":")
        cells_opt = (well, [s.strip() for s in ids.split(",")])
    legend = [(lab, tuple(int(v) for v in rgb.split(","))) for lab, rgb in (e.rsplit("=", 1) for e in a.legend)]
    names = set_names(a.which)
    if (cells_opt or a.out or a.tile_dir) and len(names) != 1:
        sys.exit("[ERROR] --cells / --out / --tile-dir need one set")
    if a.check:
        sys.exit(check(names[0], a.out, cells_opt, a.tile_dir, a.title_tag, a.prelim, legend, arrow_legend,
                       no_arrow, a.footer, a.px_per_um, a.outline_width, a.marks_csv, channel_legend=a.channel_legend))
    sys.exit(max(build(n, a.prelim, cells_opt, a.tile_dir, a.deepest_only, a.out, a.title_tag, legend,
                       arrow_legend, no_arrow, a.no_trace, a.no_row_label, a.footer, a.outline_width,
                       a.channel_legend)
                 for n in names))
