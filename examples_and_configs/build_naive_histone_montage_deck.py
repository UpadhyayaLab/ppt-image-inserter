#!/usr/bin/env python
"""
Naive CTL histone-mark montage deck (FF 2026-12-09): DNA | mark | merge at the broadest (max-area) XY slice of
each nucleus, every experiment and condition of the naive series, never pooled. One condition per slide, the first
12 kept cells by id (FF: "one condition per slide will be easier. say 12 nuclei per condition").

Tile style = the MRTF-A gels deck's 3-panel tiles: this script calls build_mrtfa_gels_deck.gel_tiles (tile crop,
cell id, 5 μm bar) and insert_noco_10262026_montage_slides.build_packed_deck (page layout). One build_packed_deck
call per experiment, so one scale per experiment. Tiles are the TCell pipeline's <mark>_nuc_3p_bz renders under
<condition>/combined/prog_fixed_cells/physical_scale_images/; nothing is rendered here. The render plane equals
chromatin-analysis's broadest_slice plane (same mask, same max-area rule; script-checked on 36 cells of 0318).

Kept cells = each condition's chromatin_features.csv passed through chromatin-analysis apply_cell_qc
(configs/excluded_cells.csv + configs/border_cells.csv), the cell set the analysis uses.
Condition folders and labels come from each experiment's chromatin-analysis compile config.

Usage (base miniforge python):
    python examples_and_configs/build_naive_histone_montage_deck.py <config.yaml> [--only <key>] [--out <deck.pptx>]
--only: one experiment, written to <output_dir>/<key>_histone_mark_montages.pptx unless --out is given.
--rep-options: candidate options per condition (config rep_options). --rep-picks: one slide per experiment with FF's
picked nucleus per condition (config rep_picks; with --only, that experiment alone, same output path).
"""

import argparse
import re
import sys
from pathlib import Path

import pandas as pd
import yaml
from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parent))
CHROMATIN = Path("C:/Users/Upadhyaya_Lab/Code/chromatin-analysis")
sys.path.insert(0, str(CHROMATIN / "src"))

import chromatin_analysis  # noqa: E402,F401  native-runtime shim (chromatin-analysis CLAUDE.md)
from chromatin_analysis.feature_analysis.cell_qc import apply_cell_qc  # noqa: E402
import build_mrtfa_gels_deck as mr  # noqa: E402
import insert_noco_10262026_montage_slides as m  # noqa: E402
sys.path.insert(0, str(HERE / "cellpose_qc"))
from combine_with_nuc_decks import add_section_slide  # noqa: E402  divider style of the montage QC decks
from ppt_image_inserter.backup import backup_presentation  # noqa: E402
from ppt_image_inserter.text_lint import lint_presentation  # noqa: E402
from ppt_image_inserter.approved_text import deck_strings, load_approved, unapproved  # noqa: E402

KEY = "cond"  # one block per slide; its heading is set per slide


def read_compile(path: Path) -> dict:
    """{condition name: (features folder, label)} from a chromatin-analysis compile config, in config order."""
    text = path.read_text(encoding="utf-8")
    strs = dict(re.findall(r"^\s*(\w+)\s*=\s*'([^']*)';", text, re.MULTILINE))
    folders = {}
    for cond, parts in re.findall(r"config\.experiments\(1\)\.conditions\.(\w+)\s*=\s*\[([^\]]*)\];", text):
        folders[cond] = "".join(strs[t] if t in strs else t.strip("'")
                                for t in re.findall(r"'[^']*'|\w+", parts))

    def cell_list(field: str) -> list:
        return re.findall(r"'([^']+)'", re.search(rf"config\.{field} = \{{(.*?)\}};", text, re.DOTALL).group(1))

    names, labels = cell_list("condition_names"), cell_list("condition_labels")
    return {n: (Path(folders[n]), lab) for n, lab in zip(names, labels)}


def kept_ids(features_dir: Path) -> set:
    """Cell ids of one condition that pass the analysis's cell QC."""
    df = pd.read_csv(features_dir / "chromatin_features.csv", usecols=["cell_id"])
    df["source"] = features_dir.parents[1].name  # the condition folder, as load_dataset sets it
    kept, _ = apply_cell_qc(df, verbose=False)
    return set(kept["cell_id"].astype(int))


PANEL_GAP = 16  # px of black between DNA | mark | merge after trimming


def largest_blob(panel, level):
    """Bool mask of the largest connected blob of panel (RGB) above level, or None."""
    import numpy as np
    from scipy import ndimage
    lab, n = ndimage.label(panel.max(axis=-1) > level)
    if not n:
        return None
    return lab == 1 + int(np.bincount(lab.ravel())[1:].argmax())


def blank_burned_id(a, id_only: bool = False):
    """Blank the burned-in cell id of a TCell 3-panel render (RGB array, edited in place and returned).
    id_only False (default) = the model's behavior: the full-width bottom mr.SPLIT_ID_BOX[1] rows, as gel_tiles does.
    That erases the bottom of nuclei reaching those rows (figure-reviewer 2026-12-09: 109 of 672 DNA panels lost
    >= 100 px). id_only True (FF 2026-12-09: "Yes, fix it"): the renderer draws only one glyph, the id, white text at
    the bottom-right of the DNA panel (visualize_cytoplasmic_channel_with_nucleus_panels.m, ps_render_panel_3p);
    blank, in that panel's bottom strip only, the non-black pieces not connected to the panel's nucleus blob."""
    import numpy as np
    from scipy import ndimage
    h, w = a.shape[:2]
    s = h - mr.SPLIT_ID_BOX[1]
    if not id_only:
        a[s:, :] = 0
        return a
    t = w // 3
    p1 = a[:, :t]
    blob = largest_blob(p1, mr.BLOB_LEVEL)
    lab, n = ndimage.label(p1.max(axis=-1) > 15)  # 15 = content_crop's black level; faint render background stays apart
    keep = np.isin(lab, np.unique(lab[blob])) if blob is not None else np.zeros(lab.shape, bool)
    strip = np.zeros(lab.shape, bool)
    strip[s:, :] = True
    p1[strip & (lab > 0) & ~keep] = 0
    return a


def tight_3p_tile(path: Path, id_only: bool = False):
    """A TCell 3-panel tile with the black between its panels removed (FF 2026-12-09: "make the nuclei larger").
    The render is three equal-width panels (DNA | mark | merge, same geometry; checked on 0318 tiles). The burned-in
    id is blanked (blank_burned_id; id_only as there), then all three panels are cropped to ONE box, the union of each
    panel's largest blob above mr.BLOB_LEVEL (so panels stay registered and far neighbor fragments drop out), and
    joined with PANEL_GAP px. Pixels and colors are untouched."""
    import numpy as np
    from scipy import ndimage
    from PIL import Image
    with Image.open(m._winlong(path)) as im:
        a = np.asarray(im.convert("RGB")).copy()
    h, w = a.shape[:2]
    blank_burned_id(a, id_only)
    t = w // 3
    panels = [a[:, k * t:(k + 1) * t] for k in range(3)]
    boxes = []
    for p in panels:
        lab, n = ndimage.label(p.max(axis=-1) > mr.BLOB_LEVEL)
        if n:
            ys, xs = np.nonzero(lab == 1 + int(np.bincount(lab.ravel())[1:].argmax()))
            boxes.append((ys.min(), ys.max(), xs.min(), xs.max()))
    if not boxes:
        return None
    pad = 4
    y0, y1 = max(0, min(b[0] for b in boxes) - pad), min(h, max(b[1] for b in boxes) + 1 + pad)
    x0, x1 = max(0, min(b[2] for b in boxes) - pad), min(t, max(b[3] for b in boxes) + 1 + pad)
    gap = np.zeros((y1 - y0, PANEL_GAP, 3), dtype=a.dtype)
    parts = []
    for k, p in enumerate(panels):
        parts += ([gap] if k else []) + [p[y0:y1, x0:x1]]
    return Image.fromarray(np.hstack(parts))


def condition_tiles(prog: Path, family: str, keep: set, n: int, id_only: bool = False) -> list:
    """[(id label, tile)] for the first n kept cells by id, as mr.gel_tiles selects and labels them, with the
    3-panel gap trimmed (tight_3p_tile)."""
    files = m.percell_files(prog / "physical_scale_images" / family / "cells")
    out = []
    for cid in sorted(c for c in files if c in keep):
        t = tight_3p_tile(files[cid], id_only)
        if t is None:
            print(f"WARNING {prog}: cell {cid} tile empty, left out")
            continue
        out.append((str(cid), m.with_scalebar(t, m.XZ_PPU)))
        if len(out) == n:
            break
    missing = sorted(keep - set(files))
    if missing:
        print(f"WARNING {prog}: {len(missing)} kept cells have no {family} tile, e.g. {missing[:5]}")
    return out


REP_PAD_PX = 70  # black strip added under each rep-option tile, where its label line sits


def ordinal(k: int) -> str:
    return f"{k}{'th' if 10 <= k % 100 <= 20 else {1: 'st', 2: 'nd', 3: 'rd'}.get(k % 10, 'th')}"


def candidate_tiles(prog: Path, family: str, keep: set, rows, n: int, id_only: bool = False,
                    second_line: bool = False):
    """Rep-image options (FF 2026-12-09): [(id label, tile)] for the condition's flagged candidates in rank order;
    a candidate with no rendered tile is replaced by the next cell by rank. rows = this condition's rows of the
    candidates csv (one per kept nucleus). Returns (tiles, label lines, notes). Each tile gets REP_PAD_PX of black
    below its scalebar strip for its label line."""
    import numpy as np
    from PIL import Image
    files = m.percell_files(prog / "physical_scale_images" / family / "cells")
    order = rows.sort_values(["candidate", "rank"], ascending=[False, True])
    tiles, labels, notes = [], [], []
    for r in order.itertuples():
        cid = int(r.cell_id)
        if cid not in keep:
            notes.append(f"cell {cid} in the csv is not kept by apply_cell_qc; skipped")
            continue
        t = tight_3p_tile(files[cid], id_only) if cid in files else None
        if t is None:
            if r.candidate:
                notes.append(f"candidate {cid} (rank {r.rank}) has no rendered tile; next by rank used")
            continue
        t = m.with_scalebar(t, m.XZ_PPU)
        lab = (f"{cid}: dense {r.dense:.2f} ({ordinal(int(round(r.pct_dense)))} percentile), "
               f"sparse {r.sparse:.2f} ({ordinal(int(round(r.pct_sparse)))} percentile)")
        if second_line:  # FF 2026-12-09 (relayed): "volume 47th, aspect ratio 99th percentile"
            lab += (f"\nvolume {ordinal(int(round(r.pct_volume)))}, "
                    f"aspect ratio {ordinal(int(round(r.pct_aspect_ratio)))} percentile")
        padded = Image.new("RGB", (t.width, t.height + REP_PAD_PX * (lab.count("\n") + 1)), (0, 0, 0))
        padded.paste(t, (0, 0))
        tiles.append((str(cid), padded))
        labels.append(lab)
        if len(tiles) == n:
            break
    return tiles, labels, notes


def add_experiment(exp: dict, cfg: dict, sink: dict, rep: dict = None) -> int:
    """One slide per condition of one experiment, appended to sink's deck. rep (opt-in, config rep_options with the
    candidates csv loaded as rep["table"]): the condition's flagged candidates with a label line each and a medians
    line, instead of the first cells_per_condition kept cells."""
    n_cells = cfg["cells_per_condition"]
    conds = read_compile(Path(cfg["compile_configs"]) / exp["compile"])
    missing = [c for c in exp["conditions"] if c not in conds]
    if missing:
        raise SystemExit(f"{exp['key']}: conditions not in {exp['compile']}: {missing}")
    left_out = [c for c in conds if c not in exp["conditions"]]
    if left_out:
        print(f"WARNING {exp['key']}: compile conditions not in the deck config: {left_out}")
    mark = exp["mark"]
    family = f"{mark}_nuc_3p_bz"
    pages, titles, headings, tile_labels, medians = [], [], [], [], []
    id_only = bool(cfg.get("blank_id_only", False))
    for c in exp["conditions"]:
        folder, label = conds[c]
        keep = kept_ids(folder)
        prog = folder.parent / "prog_fixed_cells"
        if rep:
            # Match by SOURCE FOLDER, not label text (csv "Glass 48 h" vs compile "Glass 48hr").
            rows = rep["table"][rep["table"]["source"] == folder.parents[1].name]
            if rows.empty:
                raise SystemExit(f"{exp['key']} {c}: no rows for {folder.parents[1].name} in the candidates csv")
            tiles, labs, notes = candidate_tiles(prog, family, keep, rows, rep["n_candidates"], id_only,
                                                 bool(rep.get("second_line", False)))
            for note in notes:
                print(f"NOTE {exp['key']} {c}: {note}")
            r0 = rows.iloc[0]
            tile_labels.append(labs)
            medians.append(f"Condition medians: dense {r0.median_dense:.2f}, sparse {r0.median_sparse:.2f}; "
                           f"n = {int(r0.n)}")
        else:
            tiles = condition_tiles(prog, family, keep, n_cells, id_only)
        print(f"{exp['key']} {c}: {len(keep)} kept, {len(tiles)} tiles, ids {[t for t, _ in tiles]}")
        pages.append({KEY: tiles})
        titles.append(f"Naive CTLs, {exp['date']}, broadest slice")
        headings.append({KEY: label})
    m.CONDITIONS = [(KEY, KEY)]
    # FF 2026-12-09: "'DNA  H3K27me3  Merge' should be in appropriate colors cyan red white". The merge panels'
    # colors: pipeline cyan [0 1 1] and red [1 0 0] (xz_channel_color.m) = m.CYAN, m.RED.
    channels = [("DNA", m.CYAN), (mark, m.RED), ("Merge", m.WHITE)]
    first = len(sink["prs"].slides)
    # Footer without the kept-nuclei count (FF 2026-12-09: "remove part on kept nuclei").
    footer = f"Left to right: DNA, {mark}, merge. Bars = 5 μm."
    per_row = rep["cells_per_row"] if rep else cfg["cells_per_row"]
    if rep:
        widen_for_labels(pages, titles, headings, tile_labels, channels, per_row)
    n = m.build_packed_deck(None, exp["key"], titles, pages, headings, m.XZ_PPU, footer, channels=channels,
                            slide_bar=False, sink=sink, per_shelf=per_row, one_row=True)
    if rep:
        add_rep_text(list(sink["prs"].slides)[first:], pages, tile_labels, medians, per_row)
    # Condition header (FF 2026-12-09: "timept labels such as 'Glass 6hr' should be twice font size"): 2 x
    # m.HULL_LABEL_FONT_PT. In its own row it would overlap the top tiles on 12 of 56 slides, so it moves, on every
    # slide, into the free right part of the title row (title ends <= 9.6 in; longest label 2.57 in at 36 pt).
    scale = cfg.get("header_font_scale", 1)
    if scale != 1:
        for slide, hd in zip(list(sink["prs"].slides)[first:], headings):
            for shape in slide.shapes:
                if (shape.has_text_frame and shape.text_frame.text == hd[KEY]
                        and abs(shape.top - Inches(m.GRID_TOP)) < Inches(0.01)):
                    left = 9.6
                    shape.left, shape.top = Inches(left), Inches(m.TITLE_TOP)
                    shape.width, shape.height = Inches(m.SLIDE_W - m.MARGIN - left), Inches(m.TITLE_HEIGHT)
                    para = shape.text_frame.paragraphs[0]
                    para.alignment = PP_ALIGN.RIGHT
                    for run in para.runs:
                        run.font.size = Pt(m.HULL_LABEL_FONT_PT * scale)
    return n


def add_picks_slides(exps: list, cfg: dict, sink: dict, picks: dict) -> int:
    """Representative-image slides (opt-in --rep-picks; FF 2026-12-09: "we need rep images showing these. we can use
    montage style exactly!", then "can you make slides now"): ONE slide for the experiment with FF's picked nucleus
    per condition, same tiles, colors, scale bar and display as the montage decks. Layout copies the "Representative
    nuclei (0708): flattening" slide (naive_..._nuc_chrom_main_20261105.pptx slide 5): time in rows, substrate in
    columns. picks["grid"][key] = rows of condition names (null = empty cell), picks["cells"][key] = {condition:
    cell id}. Each tile's label is its compile-config condition label, set in a black strip above the tile at the
    montage's condition-heading size (m.HULL_LABEL_FONT_PT), so it covers no nucleus.
    All slides (one per experiment in exps) are laid out in ONE build_packed_deck call, so they share one scale, the
    largest at which every nucleus fits (FF 2026-12-09: "equal across slides")."""
    pages = [_picks_page(exp, cfg, picks) for exp in exps]
    per_row = {p[0] for p in pages}
    if len(per_row) != 1:
        raise SystemExit(f"rep picks: grids differ in width {per_row}; one layout needs one width")
    per_row = per_row.pop()
    titles = [f"Naive CTLs, {exp['date']}, broadest slice" for exp in exps]
    headings = [{KEY: exp["mark"]} for exp in exps]
    m.CONDITIONS = [(KEY, KEY)]
    page_channels = [[("DNA", m.CYAN), (exp["mark"], m.RED), ("Merge", m.WHITE)] for exp in exps]
    pt = m.HULL_LABEL_FONT_PT
    # Black strip above each tile for its label; the strip's height in px depends on the layout's scale, so lay the
    # slides out in a scratch deck, read the scale, and repeat until the strip holds the label box.
    pad = 0
    for _ in range(6):
        laid = [{KEY: [(lab, im if not lab or not pad else _pad_top(im, pad)) for lab, im in tiles]}
                for _, tiles in pages]
        scratch = Presentation()
        scratch.slide_width, scratch.slide_height = Inches(m.SLIDE_W), Inches(m.SLIDE_H)
        m.build_packed_deck(None, "scratch", titles, laid, headings, m.XZ_PPU, "", page_channels=page_channels,
                            slide_bar=False, sink={"prs": scratch, "tags": []}, per_shelf=per_row, one_row=True,
                            label_pt=pt)
        lab0, im0 = next((lab, im) for lab, im in laid[0][KEY] if lab)
        pic = next(sh for sh in scratch.slides[0].shapes if sh.shape_type == 13 and sh.width > Inches(0.05))
        ppi = im0.width / (pic.width / 914400)
        need = int((m.TILE_LABEL_H * pt / m.TILE_LABEL_PT if pt > m.TILE_LABEL_PT else m.TILE_LABEL_H) * ppi) + 1
        if pad >= need:
            break
        pad = need
    else:
        print("WARNING add_picks_slides: label strip still short after 6 passes")
    first = len(sink["prs"].slides)
    n = m.build_packed_deck(None, "rep_picks", titles, laid, headings, m.XZ_PPU, "", page_channels=page_channels,
                            slide_bar=False, sink=sink, per_shelf=per_row, one_row=True, label_pt=pt)
    slides = list(sink["prs"].slides)[first:]
    # The footer names each slide's mark, so it is added per slide, where and as build_packed_deck draws a footer
    # (slide_bar=False: left MARGIN + 0.2, footer row, STRIP_FOOT_FONT_PT, gray, left-aligned).
    y = m.SLIDE_H - m.HULL_FOOT_H + 0.17
    for slide, exp in zip(slides, exps):
        m.add_textbox(slide, f"Left to right: DNA, {exp['mark']}, merge. Bars = 5 μm.", m.MARGIN + 0.2, y - 0.17,
                      m.SLIDE_W - 2 * m.MARGIN - 0.3, m.HULL_FOOT_H - 0.05, font_pt=m.STRIP_FOOT_FONT_PT,
                      color=m.GRAY).text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
    _move_header(slides, headings, cfg.get("header_font_scale", 1))
    return n


def _picks_page(exp: dict, cfg: dict, picks: dict):
    """(grid width, [(condition label, tile)]) for one experiment's picks, grid order, empty cells as 1-px tiles."""
    from PIL import Image
    key = exp["key"]
    conds = read_compile(Path(cfg["compile_configs"]) / exp["compile"])
    grid, cells = picks["grid"][key], picks["cells"][key]
    named = [c for row in grid for c in row if c]
    if sorted(named) != sorted(cells) or sorted(named) != sorted(exp["conditions"]):
        raise SystemExit(f"{key}: grid {named}, picks {list(cells)} and conditions {exp['conditions']} differ")
    family = f"{exp['mark']}_nuc_3p_bz"
    id_only = bool(cfg.get("blank_id_only", False))
    per_row = max(len(row) for row in grid)
    tiles = []
    for row in grid:
        for c in list(row) + [None] * (per_row - len(row)):
            if c is None:
                tiles.append(("", Image.new("RGB", (1, 1), (0, 0, 0))))
                continue
            folder, label = conds[c]
            cid = int(cells[c])
            if cid not in kept_ids(folder):
                raise SystemExit(f"{key} {c}: picked cell {cid} is not kept by apply_cell_qc")
            files = m.percell_files(folder.parent / "prog_fixed_cells" / "physical_scale_images" / family / "cells")
            t = tight_3p_tile(files[cid], id_only) if cid in files else None
            if t is None:
                raise SystemExit(f"{key} {c}: picked cell {cid} has no rendered {family} tile")
            tiles.append((label, m.with_scalebar(t, m.XZ_PPU)))
            print(f"{key} {c}: cell {cid} ({label}), tile {files[cid].name}")
    return per_row, tiles


def _pad_top(im, px: int):
    """The tile with px of black added above it (room for its label)."""
    from PIL import Image
    out = Image.new("RGB", (im.width, im.height + px), (0, 0, 0))
    out.paste(im, (0, px))
    return out


def _move_header(slides, headings, scale) -> None:
    """The header moved into the right of the title row at scale x m.HULL_LABEL_FONT_PT (as in add_experiment)."""
    if scale == 1:
        return
    for slide, hd in zip(slides, headings):
        for shape in slide.shapes:
            if (shape.has_text_frame and shape.text_frame.text == hd[KEY]
                    and abs(shape.top - Inches(m.GRID_TOP)) < Inches(0.01)):
                left = 9.6
                shape.left, shape.top = Inches(left), Inches(m.TITLE_TOP)
                shape.width, shape.height = Inches(m.SLIDE_W - m.MARGIN - left), Inches(m.TITLE_HEIGHT)
                para = shape.text_frame.paragraphs[0]
                para.alignment = PP_ALIGN.RIGHT
                for run in para.runs:
                    run.font.size = Pt(m.HULL_LABEL_FONT_PT * scale)


def label_width_in(text: str, pt: float) -> float:
    """Width of text in Calibri (the deck's text font) at pt, in inches."""
    from PIL import ImageFont
    return ImageFont.truetype("calibri.ttf", 200).getlength(text) / 200 * pt / 72


def widen_for_labels(pages, titles, headings, tile_labels, channels, per_row: int, passes: int = 6) -> None:
    """Pad rep-option tiles with black on the right until each one-line label fits under its tile. The layout's
    scale (px per inch) depends on the tile widths, so lay the pages out in a scratch deck, read the scale, pad, and
    repeat until every label fits. Pixels of the nucleus are untouched; only black margin is added."""
    from PIL import Image
    for _ in range(passes):
        scratch = Presentation()
        scratch.slide_width, scratch.slide_height = Inches(m.SLIDE_W), Inches(m.SLIDE_H)
        m.build_packed_deck(None, "scratch", titles, pages, headings, m.XZ_PPU, "", channels=channels,
                            slide_bar=False, sink={"prs": scratch, "tags": []}, per_shelf=per_row, one_row=True)
        pic = next(sh for sh in scratch.slides[0].shapes if sh.shape_type == 13)
        ppi = pages[0][KEY][0][1].width / (pic.width / 914400)
        grew = False
        for page, labs in zip(pages, tile_labels):
            for k, ((lab_id, im), lab) in enumerate(zip(page[KEY], labs)):
                need = int((max(label_width_in(x, m.TILE_LABEL_PT) for x in lab.split("\n")) + 0.15) * ppi) + 1
                if im.width < need:
                    wide = Image.new("RGB", (need, im.height), (0, 0, 0))
                    wide.paste(im, (0, 0))
                    page[KEY][k] = (lab_id, wide)
                    grew = True
        if not grew:
            return
    print("WARNING widen_for_labels: labels still wider than tiles after", passes, "passes")


def add_rep_text(slides, pages, tile_labels, medians, per_row: int) -> None:
    """Rep-option text: each tile's label line in the black strip under it (pictures are added in tile order), and
    the condition medians line in the footer row, right-aligned, in the footer's gray and size."""
    for slide, page, labs, med in zip(slides, pages, tile_labels, medians):
        pics = [sh for sh in slide.shapes if sh.shape_type == 13]
        for pic, (_, im), lab in zip(pics, page[KEY], labs):
            h_in = pic.height / 914400
            pad = h_in * REP_PAD_PX * (lab.count("\n") + 1) / im.height  # the strip's height on the slide
            box = m.add_textbox(slide, lab, pic.left / 914400 - 0.04, pic.top / 914400 + h_in - pad,
                                pic.width / 914400 + 0.08, pad,
                                font_pt=m.TILE_LABEL_PT, color=m.WHITE, bold=False)
            for para in box.text_frame.paragraphs:  # add_textbox styles line 1 only
                para.alignment = PP_ALIGN.LEFT
                for run in para.runs:
                    run.font.size, run.font.bold, run.font.color.rgb = Pt(m.TILE_LABEL_PT), False, m.WHITE
        # Right-aligned in the footer row (footer text ends <= 5.6 in; this line is ~5.2 in at 18 pt), where it
        # covers no tile or label.
        y = m.SLIDE_H - m.HULL_FOOT_H + 0.17
        m.add_textbox(slide, med, 7.0, y - 0.17, m.SLIDE_W - m.MARGIN - 7.0, m.HULL_FOOT_H - 0.05,
                      font_pt=m.STRIP_FOOT_FONT_PT, color=m.GRAY).text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT


def add_divider(prs, mark: str, dates: list) -> None:
    """Section divider before one mark (FF 2026-12-09: "you should add slides with just H3K27me3 e.g. and listing the
    experiment dates these are divider slides"). Style = cellpose_qc/combine_with_nuc_decks.add_section_slide (black,
    white bold 36 pt, centered), called as is; the dates go under it, one per line, white, not bold."""
    add_section_slide(prs, mark)
    box = m.add_textbox(prs.slides[-1], "\n".join(dates), 0.5, m.SLIDE_H / 2 + 0.7, m.SLIDE_W - 1.0, 1.6,
                        font_pt=28, color=m.WHITE, bold=False)
    for para in box.text_frame.paragraphs:  # add_textbox styles line 1 only
        para.alignment = PP_ALIGN.CENTER
        for run in para.runs:
            run.font.size, run.font.bold, run.font.color.rgb = Pt(28), False, m.WHITE


def build(cfg: dict, out: Path, only=None, rep: dict = None, picks: dict = None) -> int:
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(m.SLIDE_W), Inches(m.SLIDE_H)
    sink = {"prs": prs, "tags": []}
    n = 0
    by_key = {e["key"]: e for e in cfg["experiments"]}
    if picks:  # rep-image slides, one per experiment, in rep_picks order
        n += add_picks_slides([by_key[k] for k in ([only] if only else picks["experiments"])], cfg, sink, picks)
    elif only:
        n += add_experiment(by_key[only], cfg, sink, rep)
    elif cfg.get("sections"):
        # Combined deck grouped by mark, a divider before each (FF 2026-12-09).
        for sec in cfg["sections"]:
            add_divider(prs, sec["mark"], [by_key[k]["date"] for k in sec["experiments"]])
            n += 1
            for k in sec["experiments"]:
                n += add_experiment(by_key[k], cfg, sink, rep)
    else:
        for exp in cfg["experiments"]:
            n += add_experiment(exp, cfg, sink, rep)
    problems = lint_presentation(prs)
    print(f"lint: {len(problems)} problem(s)")
    for p in problems:
        print(f"  {p}")
    lines = sorted({t for _, t in deck_strings(prs)})
    if cfg.get("approved_text"):
        bad = sorted(set(unapproved(deck_strings(prs), load_approved(Path(cfg["_dir"]) / cfg["approved_text"]))))
    else:
        bad = lines
    print(f"unapproved text: {len(bad)} distinct line(s)")
    for b in bad:
        print(f"  {b}")
    if out.exists():
        backup_presentation(str(out))
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    print(f"{n} slides -> {out}")
    return n


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("config", type=Path)
    ap.add_argument("--only", help="one experiment key")
    ap.add_argument("--out", type=Path)
    ap.add_argument("--rep-options", action="store_true",
                    help="representative-image options deck (config rep_options): flagged candidates per condition")
    ap.add_argument("--rep-picks", action="store_true",
                    help="representative-image slides (config rep_picks): FF's picked nucleus per condition")
    a = ap.parse_args()
    cfg = yaml.safe_load(a.config.read_text(encoding="utf-8"))
    cfg["_dir"] = str(a.config.resolve().parent)
    rep = picks = None
    if a.rep_picks:
        picks = cfg["rep_picks"]
        out = a.out or Path(picks["output_dir"]) / picks["output_name"]
    elif a.rep_options:
        rep = dict(cfg["rep_options"])
        rep["table"] = pd.read_csv(rep["candidates_csv"])
        stem = f"{a.only}_rep_image_options.pptx" if a.only else rep["output_name"]
        out = a.out or Path(rep["output_dir"]) / stem
    else:
        out = a.out or (Path(cfg["output_dir"]) / f"{a.only}_histone_mark_montages.pptx" if a.only
                        else Path(cfg["output"]))
    build(cfg, out, a.only, rep, picks)
    return 0


if __name__ == "__main__":
    sys.exit(main())
