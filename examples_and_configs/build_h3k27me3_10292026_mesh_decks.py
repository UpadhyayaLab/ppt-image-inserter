#!/usr/bin/env python
"""
Blender nuclear-mesh montages for the 10/29/2026 H3K27me3 sets (FF 2026-10-31), in the
10/26 hull format: first the overview slides, 15 cells per condition per slide, one view
at a time, then compact pair slides (hull and H3K27me3 of each cell joined, 12 cells per
condition per slide), then per-cell rows with the three views side by side. Cell-id order.

Tiles (microscopy-nodes-blender-vis session), one px/μm for the whole run:
<TILES>/<prefix>/{hull,h3k27me3,cent_proximal}/<prefix>_cell_<id>[_EXCLUDED|_PARTIAL]_<view>.png,
and the same under <DEEPEST>/<prefix>/deepest_by_cent/ (FF 2026-11-01: the centrosome-side pass only).
A condition's tiles count only once its noco_strips_record.json exists (the last file
written), so a folder still being copied is never read; until then its hull tiles come from
the finished gallery, its other views are left out and its heading says so. Rerun when it lands. _EXCLUDED cells are hidden here (FF:
"render everything and just don't show it"), as are cells FF excluded after their render
(excluded_cells()). Partial cells, by tile tag or by partial_exclusions.csv, are hidden too
(FF 2026-10-31: "leave 'partial' out of mesh montages but not others"), so the means beside
the hull slides leave them out.

Cells come from the tile names, depth from the compile. No by-centrosome voxel ratio is printed.

December sets (director 2026-12-22, FF: "contact Render assistance agent - it will help you produce blender rendeers
to put into these as we did for 1029 decks"): SETS below, one entry per deck. A well's tiles are read only once its
noco_strips_record.json exists (no gallery fallback). Kept cells and depth come from the set's compile; wells and
headings from build_cilio_btub_20261219_montages.py (the decks' montage builder). Titles carry the set's date as
October's sent slides (", Oct 29" there), footers are October's sent forms (HULL_FOOT_NEW, PAIR_FOOT_NEW).
bTub decks (FF): Hull Surf. Dist. and Deepest region near centrosome only, plus October's two regions slides.
H3K27me3 deck (FF, 2026-12-22): number = depth over the full nucleus, footers without "Dot = centrosome",
"Deepest Invag. region" sheets. Each set's "place" says where its slides go in the deck (the deck builder's job).

Usage (base miniforge python):
    python examples_and_configs/build_h3k27me3_10292026_mesh_decks.py [noco|cilio|all|btub1219|btub_7v12|h3k1219]
"""

import os
import re
import sys
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import numpy as np
from pptx import Presentation
from pptx.util import Inches, Pt

sys.path.insert(0, str(Path(__file__).resolve().parent))
from build_h3k27me3_10292026_compare_decks import EXP19_DECKS, EXP19_OUT, EXP19_ROOT, EXPS, OUT_ROOT, PROG  # noqa: E402
from build_h3k27me3_10292026_compare_decks import configure, excluded_cells, m  # noqa: E402
from build_h3k27me3_10292026_side_view_deck import partial_cells, side_cells  # noqa: E402
from insert_noco_10262026_montage_slides import GRAY, WHITE  # noqa: E402

RAW = Path("L:/FF/blender_renderings/_raw")
TILES = RAW / "h3k1029_final_tiles_20261101"
DEEPEST = RAW / "h3k1029_final_deepest_20261101"
HULL_ONLY = RAW / "h3k1029_hull_gallery_20261031"   # same hull pixels, finished earlier
BARS = RAW / "h3k1029_tiles_20261031" / "_colorbars"   # still valid for the final tiles
PREFIX = {"noco": ["noco1029_pll", "noco1029_dmso", "noco1029_5um", "noco1029_10um"],
          "cilio": ["cilio1029_pll", "cilio1029_dmso", "cilio1029_cilio"]}
OUT = {"noco": f"{OUT_ROOT}/Noco/H3K27me3_20261029/Noco_Jurkats_H3K27me3_meshes_10292026.pptx",
       "cilio": f"{OUT_ROOT}/CilioD/H3K27me3_20261029/CilioD_Jurkats_H3K27me3_meshes_10292026.pptx"}
PPU = 56               # px/μm of every tile (the run's --ppu)
TILE_BAR_THICK = 40    # px; overview and pair tiles shrink the most on the slide
MESH_LABEL_PT = 15     # tile numbers and side notes, readable at FF's fit-to-width view
PAIR_LABEL_PT = 16     # the pair tiles shrink more than the overview tiles
SMALL_BAR_PT = 16      # colorbar text in the right column
m.SIDE_NOTE_W = 1.9   # in; fits the hull side notes at MESH_LABEL_PT, clear of the colorbar
PER_PAGE = m.PACK_SHELVES * m.HULL_PER_SHELF
WORKERS = 8
HIDDEN = excluded_cells() | {(well, int(cid)) for well, cid in partial_cells()}
# {condition label: cell ids} of the set's compile (December sets, set in build()): a tile shows only if its cell is
# kept, so a recompile that drops a cell drops its tiles with no hand edit (director 2026-12-23). None = tile names
# only (the October sets).
KEPT = None
TICKS = ["≥2", "1", "0"]
HULL_BAR = (BARS / "hull_invag_depth_colorbar_light.png", "Hull Surf.\nDist. (μm)")
H3K_BAR = (BARS / "h3k27me3_crimson_teal_colorbar_light.png", "Relative\nH3K27me3")
# Nup153 and NFAT density tiles: the same crimson_teal LUT, [0, 2] pinned at 1 (Render assistance 2026-12-23), so the
# same ramp PNG; title the montage session's (2026-12-23, provisional, not FF-confirmed).
NPC_BAR = (H3K_BAR[0], "Relative\nNup153")
NFAT_BAR = (H3K_BAR[0], "Relative\nNFAT")
# (view, slide title, colorbar or None, footer: one line, so about 130 characters at most)
VIEWS = [("hull", "Hull Surf. Dist.", HULL_BAR,
          "Number = Invag. Depth in Cent.-Prox. Reg. (μm). Nucleus rotated to show it. "
          "Dot = centrosome. Bars = 5 μm."),
         ("h3k27me3", "Relative H3K27me3 density", H3K_BAR,
          "Density within 0.25 μm of the nuclear surface, per face / the cell's area-weighted mean. "
          "Dot = centrosome. Bars = 5 μm."),
         ("cent_proximal", "Cent.-Prox. Reg.", None,
          "Yellow = Cent.-Prox. Reg., cyan = away. "
          "Dot = centrosome. Bars = 5 μm."),
         ("deepest_by_cent", "Deepest region near centrosome", None,
          "Yellow = deepest region near the centrosome, green = away. "
          "Dot = centrosome. Bars = 5 μm.")]
# Colored legend, upper left, for the views with no colorbar (FF 2026-11-01). Green as rendered.
VIEW_LEGEND = {"deepest_by_cent": [("Deepest region", m.YELLOW), ("Away", m.RGBColor(0x00, 0xB8, 0x00))]}
OCT_VIEWS = [v for v, _, _, _ in VIEWS]   # the October sets' views, before the December ones below
PAIR_TITLE = "Hull Surf. Dist. (left), Relative H3K27me3 (right)"
PAIR_FOOT = "Number = Invag. Depth in Cent.-Prox. Reg. (μm). Dot = centrosome. Bars = 5 μm."
PAIR_PER_SHELF = 4
PAIR_PER_PAGE = m.PACK_SHELVES * PAIR_PER_SHELF
PAIR_GAP = 16         # px between the two meshes of a pair
ROW_HEADS = ("Hull Surf. Dist.", "Relative H3K27me3", "Cent.-Prox. Reg.")
ROW_VIEWS = [v for v, _, _, _ in VIEWS[:3]]   # the deepest-region tiles stay on the overview slides
# H3K27me3 wells, no centrosome (FF 2026-12-22: "Yes: "Deepest Invag. region, Dec 19""; tiles in folder "deepest", no
# dot). Footer: the montage session's, provisional. Legend as October's deepest-region sheets.
VIEWS.append(("deepest", "Deepest Invag. region", None,
              "Yellow = region around the deepest invagination, green = away. Bars = 5 μm."))
VIEW_LEGEND["deepest"] = VIEW_LEGEND["deepest_by_cent"]
# Density sheets for decks 6 and 7 (FF 2026-12-23 "renders of npc density over srface as we did for h3k27me3", "for nfat
# we need to visualize dist in perinuclear region too"): deck 5's H3K27me3 sheets with the mark and shell swapped.
# Wording and placement: FF 2026-12-23 "4. ok" (sheets as H3K27me3's, mark swapped, before the deepest-region
# sheets, no pair slides); definitions confirmed from code by Render assistance (NFAT) and by the montage session
# (boundary_face_density.m:32-47, NPC).
# Before "deepest", so a part runs hull, density, deepest, as deck 5.
VIEWS[-1:-1] = [("npc", "Relative Nup153 density", NPC_BAR,
           "Density at the nuclear envelope, per face / the cell's area-weighted mean. Bars = 5 μm."),
          ("nfat_inperinuc025", "Relative NFAT density, inside the nucleus", NFAT_BAR,
           "Density within 0.25 μm inside the nuclear surface, per face / the cell's area-weighted mean. Bars = 5 μm."),
          ("nfat_perinuc05", "Relative NFAT density, outside the nucleus", NFAT_BAR,
           "Density within 0.5 μm outside the nuclear surface, per face / the cell's area-weighted mean. Bars = 5 μm.")]
# FF 2026-12-22 "Depth over the full nucleus": the H3K27me3 deck's number is chull_max_D; footers October's with only
# the untrue parts changed (the montage session's, provisional).
H3K12_FOOTERS = {
    "hull": ("Number = invagination depth over the full nucleus (μm); each nucleus rotated to best show the deepest "
             "invagination. Bars = 5 μm."),
    "pairs": "Number = invagination depth over the full nucleus (μm). Bars = 5 μm.",
    "h3k27me3": ("Density within 0.25 μm of the nuclear surface, per face / the cell's area-weighted mean. "
                 "Bars = 5 μm."),
}
# October's two regions slides in the bTub decks (FF 2026-12-22: "Reuse the Oct 29 sheets", "Add the experiment"):
# (title, second line, picture), as October's plot_slide.
REGION_DIR = Path("L:/FF/Nucleus_centrosome/nocodazole_fixed/10292026_jurkats_noco_h3k27me3640LP45_p549LP45_"
                  "egfpcentrin2488LP45_h405LP40_/tests/region_sheets_20261101")
REGIONS_1029 = [(f"The regions measured, CD3 DMSO cell {c} (Oct 29 experiment)", "Cyan = away. Bars = 5 μm.",
                 REGION_DIR / f"cell_{c}_regions.png") for c in (10, 34)]
ROWS_PER_SLIDE = 3
ROW_TOP = 1.10
ROW_H = 1.95
ROW_LABEL_W = 1.05
ROW_GAP = 0.08
ROW_BAR_W = 1.20
ROW_FOOT = "Yellow = Cent.-Prox. Reg., cyan = away. Dot = centrosome. Bar = 5 μm."

# December tiles ("Render assistance", 2026-12-22): <root>/<prefix>/<view>/<prefix>_cell_<id>_<view>.png, 56 px/μm.
BTUB12 = RAW / "btub12_final_tiles_20261222"
H3K12 = RAW / "h3k12_final_tiles_20261222"


def dec_exp(wells: list, compile_dir: str, results: str, root: str = EXP19_ROOT, prog: str = PROG) -> dict:
    """configure()'s fields for a December set; (well, heading, ...) from the montage builder."""
    return {"root": str(root), "results": results, "compile": compile_dir,
            "wells": [(w[0], w[1], "", prog) for w in wells]}


def d14_exp(wells: str, compile_dir: str, results: str) -> dict:
    """Decks 5 and 6 (Dec 14): the montage builder's wells, centrosome excluded from the nucleus."""
    import build_cilio_btub_20261219_montages as mb
    return dec_exp(getattr(mb, wells), compile_dir, results, mb.D14_ROOT, mb.D14_PROG)


def btub1219_exp() -> dict:
    import build_cilio_btub_20261219_montages as mb
    return dec_exp(mb.WELLS, mb.COMPILE, "Jurkats_Cilio_bTub_20261219_results.mat")


# Deck 4's numbers and kept cells: its cross-day recompile (director 2026-12-22: done).
H3K_7V12_COMPILE = "L:/FF/Nucleus_centrosome/crossday_compilations/results_crossday_H3K27me3_DMSO_7_vs_12min_20261222"
# Deck B's numbers and kept cells: the two-well compile its results slides come from (montage session 2026-12-22).
B_COMPILE = "L:/FF/Nucleus_centrosome/crossday_compilations/results_crossday_bTub_DMSO7_vs_DMSO12_20261222"


def btub_7v12_exp() -> dict:
    import build_cilio_btub_20261219_montages as mb
    return dec_exp(mb.X_WELLS, B_COMPILE, mb.X_WELLS[0][3])


def h3k_7v12_exp() -> dict:
    """Deck 4: GbB1 (Dec 19, 7 min) and GdA2 (Dec 20, 12 min), headings in deck B's two-row form (provisional)."""
    import build_cilio_btub_20261219_montages as mb
    if not H3K_7V12_COMPILE:
        sys.exit("[ERROR] h3k_7v12: cross-day compile folder not set (recompile not run yet)")
    wells = [(mb.H_WELLS[0][0], "CD3 DMSO 7 min\vDec 19"), ("GdA2_h3k27me3_dmso_12min_", "CD3 DMSO 12 min\vDec 20")]
    return dec_exp(wells, H3K_7V12_COMPILE, mb.H_RESULTS)


def h3k1219_exp() -> dict:
    import build_cilio_btub_20261219_montages as mb
    return dec_exp(mb.H_WELLS, mb.H_COMPILE, mb.H_RESULTS)


# One entry per mesh deck: exp() for configure(), tile prefixes in condition order, tile roots (hull_only None = no
# gallery fallback), output, views (keys of VIEWS), pair and per-cell-row slides, depth field (None = October's
# cent_depths), title date, October's sent footers. The October entries are the constants above, unchanged.
SETS = {name: {"exp": (lambda n=name: EXPS[n]), "prefixes": PREFIX[name], "tiles": TILES, "deepest": DEEPEST,
               "hull_only": HULL_ONLY, "out": OUT[name], "views": OCT_VIEWS, "pairs": True,
               "rows": True, "depth": None, "date": None, "sent_footers": False} for name in ("noco", "cilio")}
# "place": (slides, "after" | "before", deck slide title) in deck order; slides at one anchor go in list order.
# Montage session 2026-12-22: Hull Surf. Dist. right after the nuclear flattening montage; FF 2026-12-22 "Before depth
# near centrosome": the regions slides, then the deepest-region sheets, right before that results slide.
BTUB_PLACE = [("hull", "after", "Nuclear flattening, side view"),
              ("regions", "before", "Invagination depth near centrosome"),
              ("deepest_by_cent", "before", "Invagination depth near centrosome")]
# Output names provisional, in the parts folders as the montage parts.
SETS["btub1219"] = {"exp": btub1219_exp, "prefixes": ["btub1219_dmso", "btub1219_cilio"], "tiles": BTUB12,
                    "deepest": BTUB12, "hull_only": None,
                    "out": f"{EXP19_OUT}/parts/CilioD, Jurkats, bTub, mesh slides, 20261219, v2.pptx",
                    "views": ["hull", "deepest_by_cent"], "pairs": False, "rows": False,
                    "depth": "chull_max_D_by_cent", "date": "Dec 19", "sent_footers": True,
                    "regions": REGIONS_1029, "place": BTUB_PLACE}
# No date in B's titles: its two-row headings carry the dates (montage session 2026-12-22).
SETS["btub_7v12"] = {**SETS["btub1219"], "exp": btub_7v12_exp, "prefixes": ["btub1219_dmso", "btub1220_dmso"],
                     "out": "K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_crossday_20261222/"
                            "bTub_DMSO_7_vs_12min/parts/bTub, DMSO, 7 vs 12 min, mesh slides, 20261219 and 20261220.pptx",
                     "date": None}
# H3K27me3 wells (FF: "Yes, change the tool"): hull, relative H3K27me3, pairs, deepest tile (folder "deepest", no dot).
# Place (montage session 2026-12-22): hull and pairs after the nuclear flattening montage; density sheets after the
# broadest-slice montage and its single-channel slides; deepest-region sheets after them, before the MFI results.
SETS["h3k1219"] = {"exp": h3k1219_exp, "prefixes": ["h3k1219_dmso", "h3k1219_cilio"], "tiles": H3K12,
                   "deepest": H3K12, "hull_only": None,
                   "out": f"{EXP19_DECKS}/H3K27me3_20261219/parts/CilioD, Jurkats, H3K27me3, mesh slides, 20261219.pptx",
                   "views": ["hull", "h3k27me3", "deepest"], "pairs": True, "rows": False, "depth": "chull_max_D",
                   "date": "Dec 19", "footers": H3K12_FOOTERS,
                   "place": [("hull", "after", "Nuclear flattening, side view"), ("pairs", "after", "hull"),
                             ("h3k27me3", "before", "H3K27me3 and DNA MFI"),
                             ("deepest", "before", "H3K27me3 and DNA MFI")]}
# "layout": (one_row, per page, per row, pairs per page, pairs per row, balanced). Two-condition decks (montage session
# 2026-12-22, provisional): full-height halves, each well spread evenly over the pages; October's 2 x 2 is the default.
LAYOUT_1029 = (False, PER_PAGE, m.HULL_PER_SHELF, PAIR_PER_PAGE, PAIR_PER_SHELF, False)
SETS["btub1219"]["layout"] = SETS["h3k1219"]["layout"] = SETS["btub_7v12"]["layout"] = (True, 12, 3, 12, 2, True)
# Deck 4 (H3K27me3 DMSO 7 vs 12 min): deck 3's sheets, no date in titles (deck B's convention). The Dec 20 prefix is a
# placeholder in the btub1220_dmso form: its render is not ordered yet.
SETS["h3k_7v12"] = {**SETS["h3k1219"], "exp": h3k_7v12_exp, "prefixes": ["h3k1219_dmso", "h3k1220_dmso"],
                    "out": "K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_crossday_20261222/"
                           "H3K27me3_DMSO_7_vs_12min/parts/H3K27me3, DMSO, 7 vs 12 min, mesh slides, "
                           "20261219 and 20261220.pptx",
                    "date": None}
# Decks 5 and 6, Dec 14 (director 2026-12-22; FF: deck 5 "all" four families, deck 6 hull and deepest): split by time
# point (FF): "groups" = condition indexes per run of pages (7 min pair, then 12 min pair), page numbers running on.
D14_PARTS = "K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_noco_cilio_20261214"
SETS["h3k1214"] = {**SETS["h3k1219"], "groups": [(0, 1), (2, 3)], "date": "Dec 14",
                   "exp": lambda: d14_exp("D14_WELLS", "results_compilation/H3K27me3_centexclnuc_20261223",
                                          "Jurkats_Noco_H3K27me3_20261214_results.mat"),
                   "prefixes": [f"h3k1214_{c}" for c in ("control_7min", "noco10um_7min", "control_12min",
                                                         "noco10um_12min")],
                   "tiles": RAW / "h3k1214_final_tiles_20261222", "deepest": RAW / "h3k1214_final_tiles_20261222",
                   "out": f"{D14_PARTS}/H3K27me3_noco_7_and_12min/parts/Noco, Jurkats, H3K27me3, 7 and 12 min, "
                          "mesh slides, 20261214.pptx"}
SETS["nup1214"] = {**SETS["h3k1214"], "views": ["hull", "npc", "deepest"], "pairs": False,
                   "exp": lambda: d14_exp("D6_WELLS", "results_compilation/NPC_centexclnuc_20261223",
                                          "Jurkats_Noco_NPC_20261214_results.mat"),
                   "prefixes": [p.replace("h3k1214", "nup1214") for p in SETS["h3k1214"]["prefixes"]],
                   "tiles": RAW / "nup1214_npc_tiles_20261223", "deepest": RAW / "nup1214_npc_tiles_20261223",
                   "out": f"{D14_PARTS}/Nup153_noco_7_and_12min/parts/Noco, Jurkats, Nup153, 7 and 12 min, "
                          "mesh slides, 20261214.pptx",
                   # Density sheets directly before the deepest-region sheets (director 2026-12-23); hull and
                   # deepest tiles of the 12/23 root are pixel-identical to the 12/22 ones (Render assistance).
                   "place": [("hull", "after", "Nuclear flattening, side view"),
                             ("npc", "before", "Nup153 and DNA around the Deepest Invag., 10% region"),
                             ("deepest", "before", "Nup153 and DNA around the Deepest Invag., 10% region")]}
# Decks 7-9, 5 μM nocodazole (montage session 2026-12-22, provisional; tiles planned: build nothing before each well's
# end report): hull and deepest sheets, no dot, prog_fixed_cells; deck C's footers. Places as decks 5 and 6: hull after
# the flattening montage, deepest before the MFI slide (every one of these decks has one). Cross-day: two-row headings,
# a tile root per prefix, no date in titles (decks 8 and 10; deck 7 B's ", cross-day" set became deck 10 on 12/28).
# Deck 9: the 4-per-row one-well key.
M14, M19 = RAW / "markers1214_final_tiles_20261222", RAW / "markers1219_final_tiles_20261222"
XD_COMPILES = "L:/FF/Nucleus_centrosome/crossday_compilations"
PPT_XD = "K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_crossday_20261222"


def marker_set(tiles: dict, wells: list, compile_dir: str, out: str, date, mfi: str, layout=None) -> dict:
    """A deck 7-9 set: tiles {prefix: root} in condition order, wells [(folder, heading)], compile (absolute or in
    the Dec 14 experiment), deck-builder anchor mfi for the deepest sheets."""
    def exp():
        import build_cilio_btub_20261219_montages as mb
        return dec_exp(wells, compile_dir, "", mb.D14_ROOT, PROG)
    return {"exp": exp, "prefixes": list(tiles), "tiles": tiles, "deepest": tiles, "hull_only": None, "out": out,
            "views": ["hull", "deepest"], "pairs": False, "rows": False, "depth": "chull_max_D", "date": date,
            "footers": H3K12_FOOTERS, "layout": layout or SETS["h3k1219"]["layout"],
            "place": [("hull", "after", "Nuclear flattening, side view"), ("deepest", "before", mfi)]}


SETS["nfat1214"] = marker_set({"nfat1214_noco5um_7min": M14, "nfat1214_noco5um_12min": M14},
                              [("GaB2_nfat_noco5um_7min_", "CD3 Noco 5μM 7 min"),
                               ("GcB2_nfat_noco5um_12min_", "CD3 Noco 5μM 12 min")],
                              "results_compilation/NFAT_20261223", f"{D14_PARTS}/NFAT_noco5_7_and_12min/parts/Noco, "
                              "Jurkats, NFAT, 7 and 12 min, mesh slides, 20261214.pptx", "Dec 14", "NFAT and DNA MFI, Dec 14")
SETS["nfat_xd"] = marker_set({"nfat1219_none_7min": M19, "nfat1214_noco5um_7min": M14},
                             [("GbB3_nfat_none_7min_", "CD3 untreated 7 min\vDec 19"),
                              ("GaB2_nfat_noco5um_7min_", "CD3 Noco 5μM 7 min\vDec 14")],
                             f"{XD_COMPILES}/results_crossday_NFAT_untreated_vs_noco5_7min_20261223",
                             f"{PPT_XD}/NFAT_untreated_vs_noco5_7min/parts/NFAT, untreated vs Noco, 7 min, mesh "
                             "slides, 20261214 and 20261219.pptx", None, "NFAT and DNA MFI")   # deck 10 since 12/28
# Deck 7 density sheets (FF 2026-12-23 "for nfat we need to visualize dist in perinuclear region too", "4. ok"):
# inside and outside shells between hull and deepest, every view from the 12/23 shell tiles (Render assistance).
N14S, N19S = RAW / "nfat1214_shell_tiles_20261223", RAW / "nfat1219_shell_tiles_20261223"
for _k, _roots in (("nfat1214", {"nfat1214_noco5um_7min": N14S, "nfat1214_noco5um_12min": N14S}),
                   ("nfat_xd", {"nfat1219_none_7min": N19S, "nfat1214_noco5um_7min": N14S})):
    assert list(_roots) == SETS[_k]["prefixes"]
    _mfi = SETS[_k]["place"][-1][2]
    SETS[_k].update({"tiles": _roots, "deepest": _roots,
                     "views": ["hull", "nfat_inperinuc025", "nfat_perinuc05", "deepest"],
                     "place": [("hull", "after", "Nuclear flattening, side view"), ("nfat_inperinuc025", "before", _mfi),
                               ("nfat_perinuc05", "before", _mfi), ("deepest", "before", _mfi)]})
SETS["h3k9_xd"] = marker_set({"h3k9me3_1219_none_7min": M19, "h3k9me3_1214_noco5um_7min": M14},
                             [("GbA3_h3k9me3_none_7min_", "CD3 untreated 7 min\vDec 19"),
                              ("GaA2_h3k9me3_noco5um_7min_", "CD3 Noco 5μM 7 min\vDec 14")],
                             f"{XD_COMPILES}/results_crossday_H3K9me3_untreated_vs_noco5_7min_20261223",
                             f"{PPT_XD}/H3K9me3_untreated_vs_noco5_7min/parts/H3K9me3, untreated vs Noco, 7 min, mesh "
                             "slides, 20261214 and 20261219.pptx", None, "H3K9me3 and DNA MFI")
SETS["h3k27ac1214"] = marker_set({"h3k27ac_1214_noco5um_12min": M14}, [("GcA2_h3k27ac_noco5um_12min_",
                                 "CD3 Noco 5μM 12 min")], "results_compilation/H3K27ac_20261223",
                                 f"{D14_PARTS}/H3K27ac_noco5_12min/parts/Noco, Jurkats, H3K27ac, 12 min, mesh slides, "
                                 "20261214.pptx", "Dec 14", "H3K27ac and DNA MFI, Dec 14", (True, 16, 4, 12, 2, True))


def mesh_set(s) -> dict:
    """A SETS entry; callers that pass a set name (build_noco_two_experiment_montages) get the October one."""
    return SETS[s] if isinstance(s, str) else s


def split(seqs: dict, cap: int, balanced: bool) -> list:
    """Pages of at most cap items per condition; balanced: each condition spread evenly over the pages."""
    n = max(-(-len(t) // cap) for t in seqs.values())
    return [{lab: t[k * per:(k + 1) * per] for lab, t in seqs.items()
             for per in [-(-len(t) // n) if balanced else cap]} for k in range(n)]


def tile_dir(s: dict, prefix: str, view: str):
    """The view's finished folder, or None; see the module docstring for what counts as finished."""
    root = s["deepest"] if view == "deepest_by_cent" else s["tiles"]
    root = root[prefix] if isinstance(root, dict) else root     # a cross-day set: {prefix: tile root}
    if os.path.isfile(m._winlong(root / prefix / "noco_strips_record.json")):
        return root / prefix / view
    return s["hull_only"] / prefix / view if s["hull_only"] else None


def tile_files(s: dict, prefix: str, view: str) -> dict:
    """{cell id: path} of the shown cells; _EXCLUDED and _PARTIAL cells are left out."""
    d = tile_dir(s, prefix, view)
    if d is None or not os.path.isdir(m._winlong(d)):
        return {}
    pat = re.compile(rf"^{re.escape(prefix)}_cell_(\d+)(_EXCLUDED|_PARTIAL)?_{view}\.png$")
    hits = [pat.match(name) for name in os.listdir(m._winlong(d))]
    well = dict(zip(s["prefixes"], (w for w, _ in m.CONDITIONS)))[prefix]
    files = {int(h.group(1)): d / h.group(0)
             for h in hits if h and not h.group(2) and (well, int(h.group(1))) not in HIDDEN}
    if KEPT is not None:
        lab = dict(zip(s["prefixes"], (lab for _, lab in m.CONDITIONS)))[prefix]
        kept = KEPT[lab]
        gone, missing = sorted(set(files) - kept), sorted(kept - set(files))
        if gone or missing:
            print(f"  [kept] {prefix} {view}: tiles of cells not in the compile, not shown: {gone}; "
                  f"compile cells with no tile: {missing}")
        files = {c: p for c, p in files.items() if c in kept}
    return files


def load(path: Path):
    with m.Image.open(m._winlong(path)) as im:
        return im.convert("RGB")


def set_bar(bar: tuple) -> None:
    """Point the 10/26 module's colorbar at this view's bar."""
    m.COLORBAR_LIGHT, m.CBAR_TITLE = bar
    m.CBAR_TICKS = TICKS


def overview(s, sink: dict, depth: dict, pool) -> None:
    """One view at a time: 15 cells per condition per slide, in the 10/26 hull format."""
    s = mesh_set(s)
    one_row, cap, per_row, _, _, bal = s.get("layout", LAYOUT_1029)
    labels = [lab for _, lab in m.CONDITIONS]
    for view, title, bar, footer in (v for v in VIEWS if v[0] in s["views"]):
        footer = sent_footers(s).get(view, footer)
        tiles, vals = {}, {}
        for prefix, lab in zip(s["prefixes"], labels):
            files = tile_files(s, prefix, view)
            cids = sorted(files)
            ims = pool.map(lambda c: m.with_scalebar(m.content_crop(load(files[c])), PPU, thick=TILE_BAR_THICK),
                           cids)
            vals[lab] = [depth[lab].get(c, float("nan")) for c in cids]
            tiles[lab] = [(f"{v:.1f}" if view == "hull" else "", im)
                          for v, im in zip(vals[lab], ims)]
        heads = {lab: lab if tiles[lab] else f"{lab}: rendering" for lab in labels}
        runs = []
        for conds in cond_groups(s):
            pages = split({lab: tiles[lab] for _, lab in conds}, cap, bal)
            notes = None
            if view == "hull":      # mean depth beside each montage (FF 2026-10-27)
                notes = [{lab: f"μ={np.nanmean(vals[lab]):.2f} μm (all)\nμ={np.nanmean(v):.2f} μm (shown)"
                          for lab, v in p.items() if v} for p in split({lab: vals[lab] for _, lab in conds}, cap, bal)]
            runs.append((conds, pages, notes))
        if bar:
            set_bar(bar)
        print(f"  {view}: " + ", ".join(f"{lab} {len(t)}" for lab, t in tiles.items()))
        packed_runs(runs, view, title, heads, footer, channels=VIEW_LEGEND.get(view), colorbar=bool(bar),
                    slide_bar=False, sink=sink, per_shelf=per_row, label_pt=MESH_LABEL_PT, one_row=one_row,
                    same_start=one_row)


def cond_groups(s: dict) -> list:
    """The set's runs of conditions ("groups" of indexes; none = all conditions on every slide)."""
    return [[m.CONDITIONS[i] for i in g] for g in s.get("groups", [range(len(m.CONDITIONS))])]


def packed_runs(runs: list, tag: str, title: str, heads: dict, footer: str, **kw) -> None:
    """build_packed_deck for each (conditions, pages, side notes) run, m.CONDITIONS set to the run's conditions; page
    numbers run on across runs; one PPI for all of them."""
    every, n, k0, ppi = m.CONDITIONS, sum(len(p) for _, p, _ in runs), 0, 0.0
    try:
        for conds, pages, notes in runs:
            m.CONDITIONS = conds
            ppi = max(ppi, m.packed_ppi(pages, kw["colorbar"], notes, kw["per_shelf"], one_row=kw["one_row"]))
        for conds, pages, notes in runs:
            m.CONDITIONS = conds
            m.build_packed_deck(None, tag, [f"{title} {k0 + k + 1}/{n}" for k in range(len(pages))], pages, heads,
                                PPU, footer, side_notes=notes, min_ppi=ppi, **kw)
            k0 += len(pages)
    finally:
        m.CONDITIONS = every


def crop_views(files: list) -> list:
    """Views of one cell, cropped to one box, so they stay in register."""
    ims = [load(p) for p in files]
    mask = np.maximum.reduce([np.asarray(im).max(axis=-1) for im in ims]) > 15
    ys, xs = np.nonzero(mask)
    box = (max(0, xs.min() - 4), max(0, ys.min() - 4), xs.max() + 5, ys.max() + 5)
    return [im.crop(box) for im in ims]


def row_tiles(files: list) -> tuple:
    """The three views of one cell, each with its own 5 μm bar."""
    return tuple(m.with_scalebar(im, PPU) for im in crop_views(files))


def pair_tile(files: list):
    """Two views of one cell joined side by side, with one 5 μm bar."""
    a, b = crop_views(files)
    joined = m.Image.new("RGB", (a.width + PAIR_GAP + b.width, a.height))
    joined.paste(a, (0, 0))
    joined.paste(b, (a.width + PAIR_GAP, 0))
    return m.with_scalebar(joined, PPU, thick=TILE_BAR_THICK)


def pairs(s, sink: dict, depth: dict, pool) -> None:
    """Compact slides: hull and H3K27me3 of each cell as one tile, all conditions on a slide."""
    s = mesh_set(s)
    labels = [lab for _, lab in m.CONDITIONS]
    tiles = {}
    for prefix, lab in zip(s["prefixes"], labels):
        hull, h3k = tile_files(s, prefix, "hull"), tile_files(s, prefix, "h3k27me3")
        cids = sorted(set(hull) & set(h3k))
        ims = pool.map(lambda c: pair_tile([hull[c], h3k[c]]), cids)
        tiles[lab] = [(f"{depth[lab].get(c, float('nan')):.1f}", im) for c, im in zip(cids, ims)]
    one_row, _, _, cap, per_row, bal = s.get("layout", LAYOUT_1029)
    runs = [(conds, split({lab: tiles[lab] for _, lab in conds}, cap, bal), None) for conds in cond_groups(s)]
    if not any(p for _, p, _ in runs):
        return
    heads = {lab: lab if tiles[lab] else f"{lab}: rendering" for lab in labels}

    def two_bars(slide) -> None:
        add_small_bar(slide, HULL_BAR, 1.10)
        add_small_bar(slide, H3K_BAR, 3.60)

    print("  pairs: " + ", ".join(f"{lab} {len(t)}" for lab, t in tiles.items()))
    packed_runs(runs, "pairs", PAIR_TITLE, heads, sent_footers(s).get("pairs", PAIR_FOOT), colorbar=two_bars,
                slide_bar=False, sink=sink, per_shelf=per_row, label_pt=PAIR_LABEL_PT, one_row=one_row,
                same_start=one_row)


def add_small_bar(slide, bar: tuple, top: float) -> None:
    """A colorbar in the right column of a per-cell slide; ramp from Blender, labels here."""
    path, title = bar
    left = m.SLIDE_W - m.MARGIN - ROW_BAR_W
    m.add_textbox(slide, title.replace("\n", " "), left - 0.05, top, ROW_BAR_W + 0.10, 0.76,
                  font_pt=SMALL_BAR_PT, color=WHITE, bold=True).text_frame.word_wrap = True
    h = 1.55
    y0 = top + 0.80
    slide.shapes.add_picture(m.colorbar_ramp(path), Inches(left + 0.05), Inches(y0),
                             width=Inches(0.28), height=Inches(h))
    for k, tick in enumerate(TICKS):
        m.add_textbox(slide, tick, left + 0.32, y0 + h * k / 2 - 0.17, 0.6, 0.34,
                      font_pt=SMALL_BAR_PT,
                      color=WHITE, bold=True)


def cell_rows(s, prs, pool) -> int:
    """Per-cell rows for the conditions with all three views on disk."""
    s = mesh_set(s)
    labels = [lab for _, lab in m.CONDITIONS]
    conds = []
    for prefix, lab in zip(s["prefixes"], labels):
        files = {v: tile_files(s, prefix, v) for v in ROW_VIEWS}
        cids = sorted(set.intersection(*(set(f) for f in files.values())))
        if not cids:
            continue
        rows = pool.map(lambda c: (c, row_tiles([files[v][c] for v in ROW_VIEWS])), cids)
        conds.append((lab, list(rows)))
    if not conds:
        return 0
    col_w = (m.SLIDE_W - 2 * m.MARGIN - ROW_LABEL_W - ROW_BAR_W - 3 * ROW_GAP) / 3
    every = [t for _, rows in conds for _, ts in rows for t in ts]
    ppi = max(max(t.width for t in every) / col_w, max(t.height for t in every) / (ROW_H - 0.05))
    n = 0
    for lab, rows in conds:
        pages = [rows[i:i + ROWS_PER_SLIDE] for i in range(0, len(rows), ROWS_PER_SLIDE)]
        for k, page in enumerate(pages, start=1):
            slide = m.new_slide(prs, f"{lab}, mesh views {k}/{len(pages)}", None)
            for j, head in enumerate(ROW_HEADS):
                m.add_textbox(slide, head, m.MARGIN + ROW_LABEL_W + j * (col_w + ROW_GAP), 0.66, col_w, 0.36,
                              font_pt=18, color=WHITE, bold=True)
            for i, (cid, tiles) in enumerate(page):
                top = ROW_TOP + i * ROW_H
                m.add_textbox(slide, f"cell {cid}", m.MARGIN, top + ROW_H / 2 - 0.18, ROW_LABEL_W, 0.36,
                              font_pt=16, color=WHITE, bold=True)
                for j, t in enumerate(tiles):
                    x = m.MARGIN + ROW_LABEL_W + j * (col_w + ROW_GAP) + (col_w - t.width / ppi) / 2
                    buf = m.io.BytesIO()
                    t.save(buf, format="PNG")
                    buf.seek(0)
                    slide.shapes.add_picture(buf, Inches(x), Inches(top + (ROW_H - t.height / ppi) / 2),
                                             width=Inches(t.width / ppi))
            add_small_bar(slide, HULL_BAR, 1.10)
            add_small_bar(slide, H3K_BAR, 3.60)
            m.add_textbox(slide, ROW_FOOT, m.MARGIN, 7.08, m.SLIDE_W - 2 * m.MARGIN, 0.36, font_pt=14, color=GRAY)
            n += 1
    print(f"  rows: " + ", ".join(f"{lab} {len(r)}" for lab, r in conds) + f", PPI {ppi:.1f}")
    return n


def cent_depths(name: str) -> dict:
    """{condition label: {cell id: Invag. Depth in Cent.-Prox. Reg.}}."""
    return {lab: {int(c["cell_id"]): float(c["chull_max_D_by_cent"]) for c in side_cells(name, w)}
            for w, lab, _, _ in EXPS[name]["wells"]}


def sent_footers(s: dict) -> dict:
    """{view or "pairs": footer} of October's sent slides (build_noco_shared_deck_two_experiments swaps them in
    there); {} = the VIEWS / PAIR_FOOT wording, as the October mesh decks."""
    if not s.get("sent_footers"):
        return dict(s.get("footers", {}))
    import build_noco_shared_deck_two_experiments as n
    return {"hull": n.HULL_FOOT_NEW, "pairs": n.PAIR_FOOT_NEW, **s.get("footers", {})}


def compile_depths(exp: dict, field: str) -> dict:
    """{heading: {cell id: field}} from a December set's compile; condition -> well by the well folder of
    cell_tracing.csv's results_mat_path."""
    import csv
    import h5py
    compile_dir = Path(exp["root"]) / exp["compile"]
    with open(m._winlong(compile_dir / "cell_tracing.csv"), encoding="utf-8-sig", newline="") as fh:
        tracing = list(csv.DictReader(fh))
    labels = {w: lab for w, lab, _, _ in exp["wells"]}
    out = {lab: {} for lab in labels.values()}
    with h5py.File(m._winlong(compile_dir / "all_data.mat"), "r") as f:
        conds = f["all_data_cell_found"]
        for idx in sorted({int(r["condition_idx"]) for r in tracing}):
            rows = [r for r in tracing if int(r["condition_idx"]) == idx]
            wells = {Path(r["results_mat_path"].replace("\\", "/")).parent.name for r in rows}
            if len(wells) != 1:
                sys.exit(f"[ERROR] {rows[0]['condition_name']}: wells {sorted(wells)}")
            well = wells.pop()
            v = f[conds[idx - 1, 0]][field][()].ravel()
            if len(v) != len(rows):
                sys.exit(f"[ERROR] {rows[0]['condition_name']} {field}: {len(v)} values, {len(rows)} cells")
            if well in labels:
                out[labels[well]] = {int(float(r["local_cell_idx"])): float(x) for r, x in zip(rows, v)}
    return out


def build(name: str) -> int:
    s = SETS[name]
    exp = s["exp"]()
    configure(exp)
    m.STRIP_FOOT_FONT_PT = 15   # one line under the montage
    depth = cent_depths(name) if s["depth"] is None else compile_depths(exp, s["depth"])
    global KEPT
    KEPT = None if s["depth"] is None else {lab: set(cells) for lab, cells in depth.items()}
    prs = Presentation()
    prs.slide_width = Inches(m.SLIDE_W)
    prs.slide_height = Inches(m.SLIDE_H)
    sink = {"prs": prs, "tags": []}
    rows = 0
    plain, label_h = m.new_slide, m.LABEL_H
    if s["date"]:       # the date before any k/n page number, as October's sent slides
        import build_noco_two_experiment_montages as two
        two.date_now = s["date"]
        m.new_slide = two.dated_slide
    two_rows = any("\v" in lab for _, lab in m.CONDITIONS)
    if two_rows:        # deck B's two-row headings (condition over date): as its montage slides
        import build_cilio_btub_20261219_montages as mb
        m.LABEL_H = m.LABEL_H + mb.HEADING_LINE_IN
    try:
        with ThreadPoolExecutor(WORKERS) as pool:
            overview(s, sink, depth, pool)
            if s["pairs"]:
                pairs(s, sink, depth, pool)
            if s["rows"]:
                rows = cell_rows(s, prs, pool)
    finally:
        m.new_slide, m.LABEL_H = plain, label_h
    if two_rows:
        for slide in prs.slides:
            mb.format_line_breaks(slide)
    out = Path(s["out"])
    if out.exists():
        m.backup_presentation(str(out))
    prs.save(str(out))
    print(f"[meshes {name}] {len(prs.slides)} slides ({rows} per-cell) -> {out}")
    return len(prs.slides)


if __name__ == "__main__":
    which = sys.argv[1] if len(sys.argv) > 1 else "all"
    names = list(EXPS) if which == "all" else [which]
    if any(n not in SETS for n in names):
        sys.exit(f"[ERROR] sets: all, {', '.join(SETS)}")
    sys.exit(0 if all(build(n) for n in names) else 1)
