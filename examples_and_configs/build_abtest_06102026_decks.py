#!/usr/bin/env python
"""
Results and montage decks for the 06/10/2026 Jurkat antibody test (CD3+ cells on PLL, H3K27me3, H3K27ac, H3),
in the format of the 10/29/2026 Noco H3K27me3 decks (FF 2026-11-21).

Results deck: the slide list of config_Noco_H3K27me3_10292026_fixed_cells.yaml ("Effects of Noco, H3K27me3,
10292026.pptx"), same order and template, run once per compile. The experiment has three compiles, one per mark,
each comparing the wells that carry that mark; wells are never pooled:
    H3K27me3: A1 (H3K27me3 + H3K27ac) vs A2 (H3K27me3)
    H3K27ac:  A1 (H3K27me3 + H3K27ac) vs B1 (H3K27ac)
    H3:       B2 alone
Left out of the 10/29 list: every centrosome slide (no centrin channel in this experiment), the near / away from
centrosome profiles, and the statistics-table placeholder. "Partial cells left out" is dropped from subtitles: no
mesh review marked Partial cells here (no partial_exclusions_applied.csv in the compiles).
Each slide's subtitle names the comparison with the compile's own condition labels.

Montage deck (FF 2026-12-15, redone in the 10/29 Noco montage format): montage_deck() below, built with
insert_noco_10262026_montage_slides.build_packed_deck as build_h3k27me3_10292026_compare_decks.py does. Top views
per mark (the wells stained for it side by side, one scale), the side view (4 wells 2 x 2), then every A1
H3K27me3 + H3K27ac option FF has not ruled out (merge only, 3 panels, 4 panels with DNA; tiles from MONTAGE_ROOT,
render_abtest_merges.m). Kept cells only, black slides, channel names in their colors, tiles as large as the scale
allows (best cells-per-row per view). Lint and approved-text check on every build.

Results deck: the generated config is written next to the reusable configs and run through batch_insert_images.py
(title_size 32, lint and approved-text check on every build).

Usage (base miniforge python, from PowerShell):
    python examples_and_configs/build_abtest_06102026_decks.py [results|montages|all] [--compile-date YYYYMMDD]
"""

import argparse
import os
import re
import subprocess
import sys
from pathlib import Path

import yaml

HERE = Path(__file__).resolve().parent
CFG_DIR = HERE / "configs" / "fixed" / "Jurkats" / "histone_mods"
APPROVED = CFG_DIR / "abtest_06102026_approved_text.yaml"

EXP = "L:/FF/Nucleus_H3K27me3/06102026_jurkatsCD3plus_onPLL_testingAntibodiesH3K27me3H3K27ac_"
OUT_DIR = "K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Histone Mods_RNAPII/H3K27_AbTest_20260610"
TEMPLATE = "K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Noco/Effects of Noco, Fixed Cells_MT_template.pptx"
# Proposed to FF 2026-11-21; not approved yet (listed by the approved-text check until it is).
TITLE_SLIDE = "Jurkat antibody test, H3K27me3, H3K27ac and H3, June 10, 2026"
# The compiles were rerun 2026-11-21 without the actin-below-FOV filter (FF's choice, session "H3K27me3 06102026:
# Cellpose crop + QC deck"); 20261120 is the earlier run.
COMPILE_DATE = "20261121"

# (mark, compile folder stem, grid_panels subfolder, comparison shown in the subtitle = the compile's labels)
COMPILES = [
    ("H3K27me3", "Jurkats_H3K27_AbTest_H3K27me3", "A1_vs_A2", "H3K27me3 + H3K27ac vs H3K27me3"),
    ("H3K27ac", "Jurkats_H3K27_AbTest_H3K27ac", "A1_vs_B1", "H3K27me3 + H3K27ac vs H3K27ac"),
    ("H3", "Jurkats_H3K27_AbTest_H3", "B2_H3", "H3"),
]

SURF = "Within 0.25 μm of the nuclear surface"
# The 10/29 results slides kept here, in its order: (path under the compile, title, extra subtitle line or None).
# {M} = mark; G = grid_panels/<pair>; C = <mark>_loc_wrto_invag (the curated set).
RESULTS = [
    ("C/09a_cell_counts_filter_breakdown.png", "Cell counts per QC filter", None),
    ("G/deepest_invag_volume.png", "Deepest invagination volume", None),
    ("G/deepest_invag_fraction_chull_volume.png", "Deepest invag: frac of convex hull volume", None),
    ("G/{M}_MFI.png", "{M} MFI", None),
    ("G/{M}_deepest_region_periph_ratio_025um.png", "{M} levels near deepest invagination", None),
    # No prefix = the DNA channel (generate_geom_density_seed_depth_study.m local_stored_fields).
    ("G/deepest_region_periph_ratio_025um.png", "DNA levels near deepest invagination", None),
    ("C/02_chan_hulldist_{M}.png", "Density vs hull-boundary distance", None),
    ("C/04a_{M}_correlation_hulldist.png", "Per-cell correlation vs hull distance", SURF),
    ("C/02_chan_mincurv_{M}.png", "Density vs min curvature", None),
    ("G/nuc_aspect_ratio.png", "Nuclear aspect ratio", None),
    ("G/nuc_solidity.png", "Nuclear solidity", None),
    ("G/nuc_volume_mesh.png", "Nuclear volume", None),
    ("G/nuc_SA_mesh.png", "Nuclear surface area", None),
    ("G/actin_bottom_mask_area.png", "Synapse Area", None),
    ("G/actin_bottom_MFI.png", "Actin MFI at synapse", None),
    ("G/actin_bottom_inner_outer_ratio.png", "Actin inner/outer synapse ratio", None),
    ("C/02_chan_meancurv_{M}.png", "Density vs mean curvature", None),
    ("C/03a_{M}_enrichment_hulldist_gt0.5um.png", "Enrichment in deep invaginations (hull distance > 0.5 μm)", SURF),
    ("C/03b_{M}_enrichment_hulldist_gt1.0um.png", "Enrichment in deep invaginations (hull distance > 1.0 μm)", SURF),
    ("C/03c_{M}_enrichment_minCurvature_lt0.png", "Enrichment on concave surface (min curv < 0)", SURF),
    ("C/03d_{M}_enrichment_minCurvature_ltm0.25.png", "Enrichment on strongly concave surface (min curv < −0.25)", SURF),
    ("C/03e_{M}_enrichment_meanCurvature.png", "Enrichment on concave surface (mean curv < 0)", SURF),
    ("C/04b_{M}_correlation_minCurvature.png", "Per-cell correlation vs min curvature", SURF),
    ("C/04c_{M}_correlation_meanCurvature.png", "Per-cell correlation vs mean curvature", SURF),
    ("C/06_chan_normalangle_{M}.png", "Density vs surface orientation", None),
]

# Montages: (family, legend). Legends follow the 10/29 wording; colors checked on the A1 montages 2026-11-21.
WELLS = {
    "A1": ("H3K27me3 + H3K27ac", "A1_H3K27me3_H3K27ac_"),
    "A2": ("H3K27me3", "A2_H3K27me3_"),
    "B1": ("H3K27ac", "B1_H3K27ac_"),
    "B2": ("H3", "B2_H3_"),
}
TOP = "Top view, broadest nuclear slice: {m} (red), DNA (cyan)"
# Montages with a readable cell number above each tile, and the A1 merge families (2026-11-21 overnight run,
# TCell-3D-Morphodynamics dev/runs/run_abtest_montages_20261121.m: relabel_abtest_montages + render_abtest_merges).
MONTAGE_ROOT = f"{EXP}/montage_render_20261121"
# A1 H3K27me3 + H3K27ac merge options (decision page https://claude.ai/artifact/LBwr6KzxdzLpj26bocwDp6 had no answer at
# render time, so every option is in the deck, one section per panel layout). Wording from that page's buttons.
MERGE_COLORS = [("mg", "magenta / green", "H3K27me3 magenta, H3K27ac green"),
                ("gm", "green / magenta", "H3K27me3 green, H3K27ac magenta")]
# FF 2026-12-15: "cyan H3K27ac is a poor choice" (red / cyan dropped); "magenta/green with DNA gray" (the layout with
# DNA: magenta / green only, DNA gray; tiles mergednagray_mg_<c>, render_abtest_merges.m dna_gray)
MERGE_CONTRAST = [("cell", "per cell", "Contrast per cell"),
                  ("fixed", "fixed per mark", "Contrast fixed per mark across the well")]
MERGE_LAYOUTS = [("merge", "Merge only", None),
                 ("three", "3 panels", "Panels: H3K27me3, H3K27ac, merge"),
                 ("four", "4 panels with DNA", "Panels: H3K27me3, H3K27ac, DNA, merge with DNA gray")]
def merge_plan(colors=None, contrast=None, layouts=None):
    """(well, family, title stem, legend) per merge option, in slide order: layout, then colors, then contrast.
    colors / contrast / layouts: FF's picks (keys as above); None = every option."""
    plan = []
    for lay, lay_txt, panels in MERGE_LAYOUTS:
        if layouts and lay not in layouts:
            continue
        for ck, c_txt, c_key in MERGE_COLORS:
            if (colors and ck not in colors) or (lay == "four" and ck != "mg"):
                continue
            for k, k_txt, k_key in MERGE_CONTRAST:
                if contrast and k not in contrast:
                    continue
                legend = ". ".join(x for x in (panels, c_key, k_key) if x)
                plan.append(("A1", f"{lay}_{ck}_{k}", f"{lay_txt}, {c_txt}, {k_txt}", legend))
    return plan


MERGES = merge_plan()
# A1 merge-slide titles and bottom lines, FF 2026-12-15 ("ok", relayed by the director session "Cellpose processing
# for Jurkat CD3+ data"): what the slide shows; the colors are in the channel names, the contrast in the bottom line.
MERGE_TITLES = {"merge": "H3K27me3 and H3K27ac merged, broadest slice",
                "three": "H3K27me3, H3K27ac and merge, broadest slice",
                "four": "H3K27me3, H3K27ac, DNA and merge, broadest slice"}
MERGE_FOOT = {"cell": "Per-cell contrast. Bars = 5 μm.",
              "fixed": "Contrast fixed per mark across the well. Bars = 5 μm."}

COMMON = {
    "presentation": TEMPLATE,
    "template_slide": 1,
    "backup_dir": f"{OUT_DIR}/backups",
    "preserve_slides": [0, 1],
    "title_slide_text": TITLE_SLIDE,
    "auto_position": False,
    "position": {"left": 0.3, "top": 1.17, "width": 12.73, "height": 6.15},
    "title_size": 32,
    "label_side": "left",
    "add_label": False,
    "remove_template_slide": True,
    "approved_text": str(APPROVED).replace("\\", "/"),
}


def long_path(p) -> str:
    """Extended-length form: the well folders run past Windows' 260-character limit."""
    s = str(p).replace("/", "\\")
    return "\\\\?\\" + s if sys.platform == "win32" and not s.startswith("\\\\?\\") else s


def results_images(date: str):
    images, missing = [], []
    for mark, stem, pair, comparison in COMPILES:
        root = Path(f"{EXP}/results_compilation/{stem}_{date}")
        for rel, title, extra in RESULTS:
            rel = rel.replace("{M}", mark)
            rel = re.sub(r"^G/", f"grid_panels/{pair}/", rel)
            rel = re.sub(r"^C/", f"{mark}_loc_wrto_invag/", rel)
            path = root / rel
            if not path.exists():
                missing.append(str(path))
                continue
            sub = comparison if extra is None else f"{comparison}. {extra}"
            images.append({"path": str(path).replace("\\", "/"), "title": title.replace("{M}", mark),
                           "subtitle": sub})
    return images, missing


# Montage deck in the 10/29 Noco format (FF 2026-12-15: "check what we did for noco ppt from 10/29 expt. follow
# that guide ... maintain physical scale montages. try to make them as large as possible under that constaint. black
# bgs. channel names in colored text"): insert_noco_10262026_montage_slides.build_packed_deck as
# build_h3k27me3_10292026_compare_decks.py calls it. Black slides, the wells 2 x 2 in fixed places, 12 kept cells
# per well per slide cut to their content, one physical scale per view (the largest that fits its fullest block),
# a 5 μm bar under each tile, channel names in their colors upper left. A1's two-mark slides fill the slide.
MONTAGE_OUT = f"{OUT_DIR}/H3K27 antibody test, montages, 06102026.pptx"
MERGE_RGB = {"mg": ((0xFF, 0x00, 0xFF), (0x00, 0xFF, 0x00)),     # (H3K27me3, H3K27ac), render_abtest_merges.m
             "gm": ((0x00, 0xFF, 0x00), (0xFF, 0x00, 0xFF))}
TOP_ID_BOX = (60, 50)   # px blanked bottom right: the run's top views burn the cell id there (10/29 XY_ID_BOX)
BLOB_LEVEL = 15         # top-view crop follows the nucleus, not stray specks (10/29 XY_BLOB_LEVEL)
XZ_MIN_BLOB = 40        # side-view crop ignores specks under this many px (10/29)
STRIP_GAP = 14          # px of black between one cell's panels (10/29 SAMPLE_GAP)
PER_PAGE = 12           # at most this many cells per well per slide (10/29: 3 rows of 4)
# Title box centered on the slide (FF 2026-12-15: "titles should be centered"), clear of the channel names on the left
# and as far from the right edge: slide width - 2 x (margin + channel-name box) (insert_noco_... SLIDE_W, MARGIN, CHAN_W)
TITLE_W = 13.333 - 2 * (0.10 + 3.30)
STRIP_PER_PAGE = 6      # A1 panel strips: 3 rows of 2


def kept_cells(date: str) -> dict:
    """{well folder: cell ids the compiles kept}: local_cell_idx of each compile's cell_tracing.csv."""
    import csv
    kept = {}
    for _, stem, _, _ in COMPILES:
        path = Path(f"{EXP}/results_compilation/{stem}_{date}/cell_tracing.csv")
        with open(long_path(path), encoding="utf-8-sig", newline="") as fh:
            for r in csv.DictReader(fh):
                kept.setdefault(r["replicate_folder"], set()).add(int(float(r["local_cell_idx"])))
    return kept


def content_box(a, level: int = BLOB_LEVEL):
    """(x0, y0, x1, y1) of the largest blob above level, + 4 px (the 10/29 xy_tile crop)."""
    import numpy as np
    from scipy import ndimage
    lab, n = ndimage.label(a.max(axis=-1) > level)
    if not n:
        return 0, 0, a.shape[1], a.shape[0]
    ys, xs = np.nonzero(lab == 1 + int(np.bincount(lab.ravel())[1:].argmax()))
    return (max(0, xs.min() - 4), max(0, ys.min() - 4),
            min(a.shape[1], xs.max() + 5), min(a.shape[0], ys.max() + 5))


def a1_strip(cells: Path, names: list, cid: int, m):
    """One A1 cell as panels side by side (black gaps), every panel cut to the LAST panel's nucleus box
    (the panels share one render geometry), one 5 μm bar under the strip."""
    import numpy as np
    from PIL import Image
    ims = []
    for name in names:
        hits = [f for f in os.listdir(long_path(cells / name / "cells")) if f.startswith(f"Cell_{cid}_z")]
        with Image.open(long_path(cells / name / "cells" / hits[0])) as im:
            ims.append(np.asarray(im.convert("RGB")))
    x0, y0, x1, y1 = content_box(ims[-1])
    ims = [Image.fromarray(a[y0:y1, x0:x1]) for a in ims]
    strip = Image.new("RGB", (sum(i.width for i in ims) + STRIP_GAP * (len(ims) - 1), ims[0].height), (0, 0, 0))
    for k, im in enumerate(ims):
        strip.paste(im, (k * (im.width + STRIP_GAP), 0))
    return m.with_scalebar(strip, m.XZ_PPU)


def montage_deck(date: str) -> int:
    """Build the montage deck; returns the number of problems found (missing tiles)."""
    sys.path.insert(0, str(HERE))
    sys.path.insert(0, str(HERE.parent))
    from ppt_image_inserter import lint_presentation
    from ppt_image_inserter.approved_text import deck_strings, load_approved, unapproved
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.util import Inches

    import insert_noco_10262026_montage_slides as m

    out = Path(MONTAGE_OUT)
    if out.with_name("~$" + out.name).exists():
        print(f"[STOP] {out.name} is open in PowerPoint. Close it and rerun.")
        return 1
    kept = kept_cells(date)
    print(f"Kept cells from the {date} compiles: " + "; ".join(f"{w}: {len(c)}" for w, c in sorted(kept.items())))
    m.EXP_ROOT = Path(EXP)
    m.kept_ids = lambda folder: kept.get(folder, set())
    m.TITLE_FONT_PT = 32                     # repo rule: 32 pt titles
    wells = [(WELLS[w][1], WELLS[w][0]) for w in ("A1", "A2", "B1", "B2")]
    rgb = lambda c: RGBColor(*c)
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(m.SLIDE_W), Inches(m.SLIDE_H)
    sink = {"prs": prs, "tags": []}
    missing = []

    def pages_of(tiles: dict, n: int) -> list:
        """At most n cells per well per slide, each well split evenly over its slides (15 -> 8 + 7, not 12 + 3)."""
        per = {lab: -(-len(t) // max(1, -(-len(t) // n))) if t else n for lab, t in tiles.items()}
        k = max([-(-len(t) // n) for t in tiles.values()] + [1])
        return [{lab: t[i * per[lab]:(i + 1) * per[lab]] for lab, t in tiles.items()} for i in range(k)]

    def title_room(titles: list) -> None:
        """Title area of one 32 pt line, or two when a title is wider than its box (Calibri Bold, the deck font)."""
        from PIL import ImageFont
        font = ImageFont.truetype("C:/Windows/Fonts/calibrib.ttf", 320)
        two = any(font.getlength(t) / 720 > TITLE_W - 0.2 for t in titles)
        m.TITLE_HEIGHT, m.GRID_TOP = (1.12, 1.22) if two else (0.62, 0.72)

    def best_shelf(pages: list, one_row: bool) -> int:
        """Cells per row that gives the largest tiles (lowest PPI) for these pages."""
        n = max(len(t) for pg in pages for t in pg.values())
        return min(range(1, n + 1), key=lambda k: m.packed_ppi(pages, per_shelf=k, one_row=one_row))

    def numbered(title: str, pages: list) -> list:
        return [title] if len(pages) == 1 else [f"{title} {i + 1}/{len(pages)}" for i in range(len(pages))]

    # 1. Top views, one slide per mark with only the wells stained for it, side by side (one_row), every mark at
    #    the one scale the fullest of them needs (min_ppi).
    tops = []    # (wells shown, pages, titles, legend)
    for mark, keys in (("H3K27me3", ("A1", "A2")), ("H3K27ac", ("A1", "B1")), ("H3", ("B2",))):
        tiles = {}
        for key in keys:
            label, folder = WELLS[key]
            files = m.percell_files(Path(EXP) / "prog_fixed_cells" / folder / "physical_scale_images"
                                    / f"{mark}_nuc_bz" / "cells")
            tiles[label] = [("", m.with_scalebar(m.xy_tile(files[c], id_box=TOP_ID_BOX, blob_level=BLOB_LEVEL),
                                                 m.XZ_PPU)) for c in sorted(files) if c in kept[folder]]
            if not tiles[label]:
                missing.append(f"{mark} top view, {label}")
        p = pages_of(tiles, PER_PAGE)
        tops.append(([(WELLS[k][1], WELLS[k][0]) for k in keys], p, numbered(f"{mark}, broadest slice", p),
                     [(mark, m.RED), ("DNA", m.CYAN)]))
    title_room([t for _, _, ts, _ in tops for t in ts])
    top_ppi, shelf = 0.0, {}
    for k, (shown, p, _, _) in enumerate(tops):
        m.CONDITIONS = shown
        shelf[k] = best_shelf(p, True)
        top_ppi = max(top_ppi, m.packed_ppi(p, per_shelf=shelf[k], one_row=True))
    for k, (shown, p, titles, legend) in enumerate(tops):
        m.CONDITIONS = shown
        m.build_packed_deck(out, "top", titles, p, {}, m.XZ_PPU, "Per-cell contrast. Bars = 5 μm.",
                            channels=legend, slide_bar=False, sink=sink, one_row=True, min_ppi=top_ppi,
                            per_shelf=shelf[k])

    # 2. Side view, every well (each well's own results file for its coverslip cut).
    tiles = {}
    for key in ("A1", "A2", "B1", "B2"):
        label, folder = WELLS[key]
        m.CONDITIONS = [(folder, label)]
        m.RESULTS_MAT = f"Jurkats_H3K27_AbTest_20260610_{key}_results.mat"
        tiles.update(m.xz_tiles("actin_nuc_xz_nolines", {folder: "prog_fixed_cells"}, kept_only=True,
                                min_blob=XZ_MIN_BLOB))
        if not tiles.get(label):
            missing.append(f"side view, {label}")
    m.CONDITIONS = wells
    p = pages_of(tiles, PER_PAGE)
    title_room(numbered("Nuclear flattening, side view", p))
    m.build_packed_deck(out, "side", numbered("Nuclear flattening, side view", p), p, {}, m.XZ_PPU,
                        "Per-cell contrast. Bars = 5 μm.", channels=[("Actin", m.ORANGE), ("DNA", m.CYAN)],
                        slide_bar=False, sink=sink, per_shelf=best_shelf(p, False))

    # 3. A1, H3K27me3 + H3K27ac together: every merge option FF has not ruled out, one scale per layout.
    label, folder = WELLS["A1"]
    m.CONDITIONS = [(folder, label)]
    cells = Path(MONTAGE_ROOT) / folder
    ids = sorted(kept[folder])
    for lay, _, _ in MERGE_LAYOUTS:
        opts = []    # (pages, legend, contrast key) per option, in MERGES order
        for _, fam, _, _ in [x for x in MERGES if x[1].startswith(lay + "_")]:
            _, col, con = fam.split("_")
            m3, ac = (rgb(c) for c in MERGE_RGB[col])
            names = {"merge": [f"merge_{col}_{con}"],
                     "three": [f"gray_H3K27me3_{con}", f"gray_H3K27ac_{con}", f"merge_{col}_{con}"],
                     "four": [f"gray_H3K27me3_{con}", f"gray_H3K27ac_{con}", f"gray_DNA_{con}",
                              f"mergednagray_{col}_{con}"]}[lay]
            n = PER_PAGE if lay == "merge" else STRIP_PER_PAGE
            opts.append((pages_of({label: [("", a1_strip(cells, names, c, m)) for c in ids]}, n),
                         [("H3K27me3", m3), ("H3K27ac", ac)] + ([("DNA", m.WHITE)] if lay == "four" else []), con))
        if not opts:
            continue
        # one scale and one grid for the whole layout; each option its own call for its own bottom line
        every = [pg for o in opts for pg in o[0]]
        title_room(numbered(MERGE_TITLES[lay], opts[0][0]))
        shelf = best_shelf(every, True)
        ppi = m.packed_ppi(every, per_shelf=shelf, one_row=True)
        for pages, legend, con in opts:
            m.build_packed_deck(out, lay, numbered(MERGE_TITLES[lay], pages), pages, {}, m.XZ_PPU,
                                MERGE_FOOT[con], channels=legend, slide_bar=False, sink=sink, one_row=True,
                                per_shelf=shelf, min_ppi=ppi)
    # Title box centered on the slide (TITLE_W), wrapping inside it instead of running over the channel names
    # (python-pptx boxes default to no wrap).
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame and shape.top == Inches(m.TITLE_TOP) and shape.left > Inches(m.MARGIN):
                shape.left, shape.width = Inches(m.MARGIN + m.CHAN_W), Inches(TITLE_W)
                shape.text_frame.word_wrap = True
    if out.exists():
        m.backup_presentation(str(out))
    prs.save(str(out))
    lint = lint_presentation(prs)
    unok = unapproved(deck_strings(prs), load_approved(APPROVED))
    print(f"[montages] {len(prs.slides)} slides -> {out}")
    print(f"Clean-text check: {len(lint)} problem(s)")
    for line in lint:
        print(f"  {line}")
    print(f"Approved-text check ({APPROVED.name}): {len(unok)} line(s) not approved")
    if missing:
        print(f"[MISSING] {len(missing)}: " + "; ".join(missing))
    return len(missing)


def build(deck: str, date: str) -> int:
    if deck == "results":
        images, missing = results_images(date)
        cfg = dict(COMMON, output_path=f"{OUT_DIR}/H3K27 antibody test, results, 06102026.pptx",
                   trim_whitespace=True, images=images)
    else:
        return 1 if montage_deck(date) else 0
    lock = Path(cfg["output_path"]).with_name("~$" + Path(cfg["output_path"]).name)
    if lock.exists():
        print(f"[STOP] {lock.name} exists: the deck is open in PowerPoint. Close it and rerun.")
        return 2
    cfg_path = CFG_DIR / f"config_abtest_06102026_{deck}_GENERATED.yaml"
    head = (f"# GENERATED by examples_and_configs/build_abtest_06102026_decks.py ({deck}); edit the builder, "
            f"not this file.\n")
    cfg_path.write_text(head + yaml.safe_dump(cfg, allow_unicode=True, sort_keys=False), encoding="utf-8")
    Path(OUT_DIR).mkdir(parents=True, exist_ok=True)
    rc = subprocess.run([sys.executable, str(HERE / "batch_insert_images.py"), str(cfg_path)], check=False).returncode
    print(f"[{deck}] {len(images)} slides requested")
    if missing:
        print(f"[MISSING] {len(missing)} panel(s):")
        for m in missing:
            print(f"  {m}")
    return rc or (1 if missing else 0)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("deck", nargs="?", default="all", choices=["results", "montages", "all"])
    ap.add_argument("--compile-date", default=COMPILE_DATE)
    # FF's merge picks (comma-separated keys); omitted = every option
    ap.add_argument("--colors", help="mg,gm")
    ap.add_argument("--contrast", help="cell,fixed")
    ap.add_argument("--layouts", help="merge,three,four")
    args = ap.parse_args()
    MERGES[:] = merge_plan(*(s.split(",") if s else None for s in (args.colors, args.contrast, args.layouts)))
    decks = ["results", "montages"] if args.deck == "all" else [args.deck]
    sys.exit(max(build(d, args.compile_date) for d in decks))
