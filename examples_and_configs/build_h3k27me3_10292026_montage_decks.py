#!/usr/bin/env python
"""
PRELIMINARY montage decks for the 10/29/2026 H3K27me3 Jurkat sets (Noco, Ciliobrevin), and
the same format for the 12/14/2026 eGFP-Centrin2 noco/cilio set, one deck per marker.

One slide per pipeline montage chunk (prog_fixed_cells/<well>/physical_scale_images/
<family>/montages/montage_cells_<a>_<b>.png), conditions in compile order. Chunk names
change with the cell count, so the slide list is globbed at build time and handed to
batch_insert_images.py as a temporary config.

Every well reads prog_fixed_cells/ (the temporary copies from the actin-mask rerun
lacked cells, bug hunt 2026-10-31). A well with no montages gets a "missing" slide
instead of a silent gap.

12/14 decks: wells and labels are set per marker in DEC14_MARKERS and their order is checked
against the W table of the marker's 12/14 compilation config (DEC14_COMPILATION); the image
families are October's with the mark swapped (dec14_families). --wells keeps only the wells
whose folder starts with one of the given prefixes (e.g. the GaA1 pilot). --export also
writes the slide PNGs.

Usage:
    python build_h3k27me3_10292026_montage_decks.py [noco|cilio|all]
    python build_h3k27me3_10292026_montage_decks.py <marker>|dec14 [--export] [--reviewed] [--stage] [--one-scale] [--wells GaA1 ...]
        [--sheet-root <folder> | <well prefix>=<folder> ...] [--tile-root ...same...] [--sheets-only] [--sheets]
        12/14 "all cells by well": per-cell tiles, 6 per slide (FF 2026-12-19); --sheets: the pipeline's 16-cell
        sheets as before (--stage, --one-scale and --sheet-root are sheet-layout options);
        --sheets-only: build the all-cells deck only, not the single-channels deck
        marker: nup153, h3k27me3, nfat, h3k9me3, h3k27ac; dec14 = all five
        --sheet-root / --tile-root: re-rendered montage sheets / per-cell images in place of prog_fixed_cells
        (prefix=prog_fixed_cells keeps a well on the pipeline's); in the tile layout --tile-root is used for the
        top view only (side views from prog); --sheets-only: no single-channels deck
        tile layout crop: top views through a fixed window (default); --crop-cut: the side-by-side cut; --crop-all:
        rule c (box around every above-level pixel, oversized tiles on their own slide)
        [--prog-root <folder>] [--out-dir <folder, "{name}" = marker name>]: a re-analysis's output folder in place of
        prog_fixed_cells, and the deck folder (default .../Centrin2_noco_cilio_20261214/<Name>_20261214)
"""

import glob
import os
import re
import subprocess
import sys
import tempfile
from pathlib import Path

import yaml

HERE = Path(__file__).resolve().parent
PROG = "prog_fixed_cells"
TEMPLATE = "K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Noco/Effects of Noco, Fixed Cells_MT_template.pptx"
PRELIM = "PRELIMINARY: no figure review yet"

# (family, legend). "{side}" is the experiment's side-view colors: the two sets render
# actin and centrin in swapped colors (checked on the montages, 2026-10-31).
FAMILIES = [
    ("actin_cent_xz_nolines", "Side view: {side}"),
    ("H3K27me3_nuc_bz", "Top view, broadest nuclear slice: H3K27me3 (red), DNA (cyan)"),
]

EXPS = {
    "noco": {
        "root": "L:/FF/Nucleus_centrosome/nocodazole_fixed/10292026_jurkats_noco_h3k27me3640LP45_p549LP45_egfpcentrin2488LP45_h405LP40_",
        "out_dir": "K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Noco/H3K27me3_20261029",
        "out": "Noco_Jurkats_H3K27me3_montages_10292026.pptx",
        "side": "actin (yellow), centrin (magenta)",
        # (condition label, well folder, source root under the experiment; None = show as
        # missing).
        "wells": [("PLL DMSO", "G1A4_h3k27me3_PLL_dmso_", PROG),
                  ("CD3 DMSO", "G1A1_h3k27me3_aCD3_dmso_", PROG),
                  ("CD3 Noco 5 μM", "G1B1_h3k27me3_aCD3_5uM_", PROG),
                  ("CD3 Noco 10 μM", "G1B2_h3k27me3_aCD3_10uM_", PROG)],
        # A template is needed for the preserved title slide; its text is replaced, as in the results deck.
        "preserve": [0, 1],
        "title": "Effects of Noco, H3K27me3, October 29, 2026",
    },
    "cilio": {
        "root": "L:/FF/Nucleus_centrosome/ciliobrevin_fixed/10292026_jurkats_ciliobrevin_h3k27me3640LP45_p549LP45_egfpcentrin2488LP45_h405LP40_",
        "out_dir": "K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/CilioD/H3K27me3_20261029",
        "out": "CilioD_Jurkats_H3K27me3_montages_10292026.pptx",
        "side": "actin (magenta), centrin (yellow)",
        "wells": [("PLL DMSO", "G0A4_h3k27me3_PLL_dmso_", PROG),
                  ("CD3 DMSO", "G0A1_h3k27me3_aCD3_dmso_001", PROG),
                  ("CD3 Cilio 50 μM", "G0B2_h3k27me3_aCD3_cilio_", PROG)],
        # No Nocodazole title slide in the CilioD deck (same as its results deck).
        "preserve": [1],
    },
}

# 12/14/2026 eGFP-Centrin2 set: antibody and eGFP-Centrin2 share the 488 channel.
DEC14_ROOT = ("L:/FF/Nucleus_centrosome/12142026_egfpCentrin2jurkats_nocoAndCilio_aCD3_7and12min_"
              "p561LP45_abAndCentrin488LP45_h405LP40_")
DEC14_STAGE = DEC14_ROOT + "/montages_relabeled"   # relabeled sheets: <well>/<family>/montages (2026-12-18)
DEC14_OUT = "K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_noco_cilio_20261214"
DEC14_COMPILATION = ("C:/Users/Upadhyaya_Lab/Code/TCell-3D-Morphodynamics/config/compilation/fixed/"
                     "Jurkats/Noco/Jurkats_Noco_*_20261214_compilation.m")
DEC14_APPROVED = HERE / "configs/fixed/Jurkats/Centrin2_noco_cilio_20261214_montages_approved_text.yaml"
# --prog-root / --out-dir (montage session 2026-12-19: a re-analysis into a new output folder, its decks into a
# separate subfolder; today's are kept). DEC14_PROG: the pipeline output folder, under DEC14_ROOT or absolute (e.g.
# prog_fixed_cells_centexclnuc); every sheet, per-cell image and nucleus file is read from it. DEC14_DECK_DIR: the
# deck folder, "{name}" = the marker's slide name; None = DEC14_OUT/<Name>_20261214. Slide PNGs of a deck in another
# folder go to DEC14_ROOT/deck_png_<date>/<that folder's name>/<deck name>, so today's PNGs are not overwritten.
DEC14_PROG = PROG
DEC14_DECK_DIR = None
# --exp <set> (off by default = the 12/14 set; montage session 2026-12-21: "Parameterize the 12/14 builder; do not
# fork"): another experiment in the same formats. dec14_path_args sets these globals from DEC14_SETS[<set>].
DEC14_DATE = "20261214"                                   # date in the deck file names
DEC14_DIR_NAME = "{name}_20261214"                        # deck folder under DEC14_OUT ("{name}" = marker name)
DEC14_TITLE = "Effects of Noco, {name}, December 14, 2026"  # title slide
DEC14_EXP = None
# --tag "<text>" (off by default; montage session 2026-12-21, a partial deck while the run is still writing): appended
# as ", <text>" to the single-channels deck name and its title slide, so a partial deck never overwrites the final one.
DEC14_TAG = ""
DEC14_NAME_TAG = None   # --name-tag <text> (off by default): the file-name tag in place of --tag's (stable partial names)
# --pair <family suffix> <fixed family> <lo> <hi> (off by default, repeatable; montage session 2026-12-21, FF's ruling "b"
# on the 12/19 tubulin contrast: the October paired form, insert_noco_10262026_montage_slides.pair_fixed_with_auto):
# {suffix: {"fam": fixed family, "lo": lo, "hi": hi}}. add_three_panel_slides puts each cell's fixed-contrast slide
# right before its per-cell twin (same cells, same title); only the legend's marker entry ("<mark> contrast lo–hi" /
# "<mark> per-cell contrast", October's MT_XY_FIXED / MT_PER_CELL form) and the fixed slide's footer (TP_FIX_FOOT)
# differ. A family with no fixed images gets per-cell slides only, with a printed note. No window or family is
# assumed: both come from the arguments.
DEC14_PAIR = {}
# --tile-pair <side|top> <fixed family> <lo> <hi> (off by default, repeatable; montage session 2026-12-21, "same rules
# as the single channels --pair"): {view: {"fam", "lo", "hi"}}. add_tile_slides puts each page's fixed-contrast slide
# right before its per-cell twin (same cells, same title, same crop: the fixed tile reuses its per-cell twin's box, as
# October's xz_tile box_path did, since fixed-contrast MT is too dim to crop on). Only the key's per-cell run
# ("<mark> per-cell contrast" -> "<mark> contrast lo–hi") differs. A view without --tile-pair, or a page with a cell
# lacking its fixed image, gets per-cell slides only, with a printed note. No window or family is assumed.
DEC14_TILE_PAIR = {}
# --bottom-from-cells (off by default; montage session 2026-12-21, partial decks while a well's run is going): a well
# with no results .mat takes each cell's actin bottom slice from its per-cell record, cell_results/run_*/cell_*.mat
# (results_this_cell.cell_id / .actin_bottom_slice_num; GbA2: all 32 records equal its results .mat, and the side-view
# cut is the same for all 31 shown cells, checked 2026-12-21)
DEC14_BOTTOM_FROM_CELLS = False
# --crop-signal (off by default; montage session 2026-12-21, 12/19 MT single channels, ruling b): whole_cell
# three-panel tiles cut to the signal extent in place of the whole panel (tp_tile crop_signal): one box per cell, the
# same on its DNA, mark and merge panels, crop only; the deck's one scale then follows the cut tiles (tp_fit_scale).
DEC14_CROP_SIGNAL = False


def dec14_name_tag():
    """The tag in deck file names: --name-tag when given, else --tag (the title-slide tag)."""
    return DEC14_TAG if DEC14_NAME_TAG is None else DEC14_NAME_TAG


def dec14_deck_dir(name):
    """The marker's deck folder: --out-dir, else DEC14_OUT/<the marker entry's "dir_name", else DEC14_DIR_NAME>."""
    spec = next((sp for sp in DEC14_MARKERS.values() if sp["name"] == name), {})
    return (DEC14_DECK_DIR or DEC14_OUT + "/" + spec.get("dir_name", DEC14_DIR_NAME)).format(name=name)


def dec14_path_args(argv):
    """Pop "--prog-root <folder>" and "--out-dir <folder>" from argv, set DEC14_PROG / DEC14_DECK_DIR; return the
    rest (the builder, build_dec14_single_channels_deck.py and check_dec14_single_channels_deck.py all take them)."""
    global DEC14_PROG, DEC14_DECK_DIR, DEC14_TAG, DEC14_BOTTOM_FROM_CELLS, DEC14_NAME_TAG, DEC14_CROP_SIGNAL
    argv = list(argv)
    if "--crop-signal" in argv:
        argv.remove("--crop-signal")
        DEC14_CROP_SIGNAL = True
        print(f"--crop-signal: whole_cell three-panel tiles cut to the signal (any channel > {TS_LEVEL}, DNA-panel id "
              f"corner blanked) plus {round(1.5 * TP_PPU)} px (1.5 μm)")
    if "--bottom-from-cells" in argv:
        argv.remove("--bottom-from-cells")
        DEC14_BOTTOM_FROM_CELLS = True
        print("--bottom-from-cells: a well without a results .mat takes the actin bottom slice from its per-cell records")
    while "--pair" in argv:
        i = argv.index("--pair")
        a = argv[i + 1:i + 5]
        if len(a) != 4 or any(x.startswith("--") for x in a) or a[0] not in DEC14_3P_TITLE:
            raise SystemExit(f"[ERROR] --pair needs <family suffix: {' | '.join(DEC14_3P_TITLE)}> <fixed family> <lo> <hi>")
        DEC14_PAIR[a[0]] = {"fam": a[1], "lo": a[2], "hi": a[3]}
        print(f"--pair {a[0]}: fixed family {a[1]}, window {a[2]}\u2013{a[3]}")
        del argv[i:i + 5]
    while "--tile-pair" in argv:
        i = argv.index("--tile-pair")
        a = argv[i + 1:i + 5]
        if len(a) != 4 or any(x.startswith("--") for x in a) or a[0] not in ("side", "top"):
            raise SystemExit("[ERROR] --tile-pair needs <side | top> <fixed family> <lo> <hi>")
        DEC14_TILE_PAIR[a[0]] = {"fam": a[1], "lo": a[2], "hi": a[3]}
        print(f"--tile-pair {a[0]}: fixed family {a[1]}, window {a[2]}\u2013{a[3]}")
        del argv[i:i + 5]
    if "--name-tag" in argv:
        i = argv.index("--name-tag")
        if i + 1 >= len(argv) or argv[i + 1].startswith("--"):
            raise SystemExit("[ERROR] --name-tag needs one text")
        DEC14_NAME_TAG = argv[i + 1]
        del argv[i:i + 2]
    if "--tag" in argv:
        i = argv.index("--tag")
        if i + 1 >= len(argv) or argv[i + 1].startswith("--"):
            raise SystemExit("[ERROR] --tag needs one text")
        DEC14_TAG = argv[i + 1]
        del argv[i:i + 2]
    if "--exp" in argv:
        i = argv.index("--exp")
        if i + 1 >= len(argv) or argv[i + 1] not in DEC14_SETS:
            raise SystemExit(f"[ERROR] --exp needs one of {sorted(DEC14_SETS)}")
        dec14_use_set(argv[i + 1])
        del argv[i:i + 2]
    # --only-well <well prefix> (off by default, repeatable; --exp sets only; montage session 2026-12-21): keep only
    # those wells of every marker, so a well whose run has not ended (its folder may hold partial images) is neither
    # shown, nor counted in a fit scale, nor checked
    only = []
    while "--only-well" in argv:
        i = argv.index("--only-well")
        if i + 1 >= len(argv) or argv[i + 1].startswith("--"):
            raise SystemExit("[ERROR] --only-well needs one well prefix")
        only.append(argv[i + 1])
        del argv[i:i + 2]
    if only:
        if DEC14_EXP is None:
            raise SystemExit("[ERROR] --only-well is for --exp sets (the 12/14 wells are checked against a compilation)")
        for mk, sp in DEC14_MARKERS.items():
            sp["wells"] = [(lab, w) for lab, w in sp["wells"] if w.startswith(tuple(only))]
            print(f"--only-well {only}: {mk} wells {[w for _, w in sp['wells']]}")
    for flag in ("--prog-root", "--out-dir"):
        if flag in argv:
            i = argv.index(flag)
            if i + 1 >= len(argv) or argv[i + 1].startswith("--"):
                raise SystemExit(f"[ERROR] {flag} needs one folder")
            if flag == "--prog-root":
                DEC14_PROG = argv[i + 1]
            else:
                DEC14_DECK_DIR = argv[i + 1]
            del argv[i:i + 2]
    return argv


def dec14_png_dir(deck):
    from datetime import date
    base = Path(DEC14_ROOT) / f"deck_png_{date.today():%Y%m%d}"
    return (base / Path(deck).parent.name if DEC14_DECK_DIR else base) / Path(deck).stem
# Well-folder tag -> name on the slides, the mark's pipeline name (image family prefix) and (slide label, well
# folder) list, in FF's deck order. Labels are written here as October's were (EXPS above, "10 μM" with a space); the
# well order is checked against the marker's compilation config at build time.
DEC14_MARKERS = {
    # ts_um_per_in: the all-cells tile scale per view, held (montage session ruling, 2026-12-19, option 2: "hold today's
    # top-view scale per marker ... side views unchanged"); a tile too big for a 6-per-slide slot gets its own slide
    "nup153": {"name": "Nup153", "mark": "NPC", "three_panel": True, "ts_um_per_in": {"side": 9.0, "top": 9.5}, "wells": [
        ("CD3 DMSO 7 min", "GaA1_nup153_control_7min_"),
        ("CD3 Noco 10 μM 7 min", "GaA3_nup153_noco10um_7min_"),
        ("CD3 DMSO 12 min", "GcA1_nup153_control_12min_"),
        ("CD3 Noco 10 μM 12 min", "GcA3_nup153_noco10um_12min_")]},
    "h3k27me3": {"name": "H3K27me3", "mark": "H3K27me3", "three_panel": True, "ts_um_per_in": {"side": 9.0, "top": 7.5},
                 "wells": [
        ("CD3 DMSO 7 min", "GaB1_h3k27me3_control_7min_"),
        ("CD3 Noco 10 μM 7 min", "GaB3_h3k27me3_noco10um_7min_"),
        ("CD3 DMSO 12 min", "GcB1_h3k27me3_control_12min_"),
        ("CD3 Noco 10 μM 12 min", "GcB3_h3k27me3_noco10um_12min_")]},
    # whole_cell (FF 2026-12-19, "yes" to the whole-cell crop): NFAT reaches the cytoplasm, so its three-panel
    # slides show the pipeline's per-cell image as written, not cut to the nucleus window
    "nfat": {"name": "NFAT", "mark": "NFAT", "three_panel": True, "whole_cell": True,
             "ts_um_per_in": {"side": 7.5, "top": 12.0}, "wells": [
        ("CD3 Noco 5 μM 7 min", "GaB2_nfat_noco5um_7min_"),
        ("CD3 Noco 5 μM 12 min", "GcB2_nfat_noco5um_12min_")]},
    # One well, no control (montage session 2026-12-19): all cells by well + single channels, as H3K27me3 (nuclear
    # marks: nucleus window, not whole_cell). "mark" = the dataset configs' channel name (Jurkats_Noco_<mark>_20261214)
    # top: H3K27me3's top-view scale (director 2026-12-19, confirmed by the montage session: in-nucleus marks shown
    # the same way); side: none held, ts_scale fits every tile
    "h3k9me3": {"name": "H3K9me3", "mark": "H3K9me3", "three_panel": True, "ts_um_per_in": {"top": 7.5}, "wells": [
        ("CD3 Noco 5 μM 7 min", "GaA2_h3k9me3_noco5um_7min_")]},
    # top: H3K9me3's held top-view scale (montage session 2026-12-20: "same formats and held scale as H3K9me3")
    # tp_grow_low: single-channel windows grow until no edge holds DNA above 10% (montage session 2026-12-20,
    # ruling 2: H3K27ac only; slide 7 cell 10's dim lobe was cut off)
    "h3k27ac": {"name": "H3K27ac", "mark": "H3K27ac", "three_panel": True, "ts_um_per_in": {"top": 7.5},
                "tp_grow_low": 0.10, "wells": [
        ("CD3 Noco 5 μM 12 min", "GcA2_h3k27ac_noco5um_12min_")]},
}
# Other sets for --exp (dec14_use_set). Per set: root, deck parent folder, deck folder name, date, title, compilation
# config glob (None: it has no W table, the wells' order is DEC14_MARKERS' own and is not checked), approved-text file
# (None: none yet, every line is listed as unapproved) and the set's markers. Marker keys as DEC14_MARKERS, plus
# mark_label (default TP_MARK_LABEL) and mark_rgb (default red).
DEC14_SETS = {
    "20261219": {
        "root": "L:/FF/Nucleus_centrosome/ciliobrevin_fixed/12192026_cilioTreatmentJurkats_",
        # montage session 2026-12-21: marker decks beside Cellpose_qc, in a bTub_20261219 subfolder
        "out": "K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_cilio_20261219",
        "dir_name": "bTub_20261219",
        "date": "20261219",
        # PROVISIONAL, unapproved (the 12/14 form with the set's drug; FF to give the condition wording)
        "title": "Effects of Ciliobrevin, {name}, December 19, 2026",
        # Jurkats_Cilio_bTub_20261219_compilation.m has no W table (montage session 2026-12-21: its own order,
        # 'CD3 DMSO' then 'CD3 Cilio'; the order check does not run)
        "compilation": None,
        "approved": None,
        "markers": {
            # No centrin in this set (FF 2026-12-21: "i do not think there is centrin anywhere"): the label is the
            # channel alone. "MT" in magenta: the October noco decks (Noco, Jurkats, 20261026.pptx slides 3-6, "MT"
            # FF00FF), insert_noco_10262026_montage_slides.TILE_PANELS["MT_nuc_3p_bz"], and the pipeline's MT merge
            # (fixed_cells.m: save_channel_nuc_combos_physical(..., 'MT', 'magenta', ...)) agree (montage session
            # 2026-12-21). whole_cell: montage session ruling 2026-12-21 (b), the NFAT precedent; MT is cytoplasmic.
            # Labels PROVISIONAL, unapproved (FF to give the dose and wording).
            "btub": {"name": "MT", "mark": "MT", "three_panel": True, "whole_cell": True,
                     "mark_label": "{name}", "mark_rgb": (0xFF, 0x00, 0xFF),
                     # montage session ruling 2026-12-21: one deck scale, the largest magnification at which every
                     # tile fits ("max", no 8.0 cap); the cell block centred in the free area (tp_center)
                     "tp_fit": "max", "tp_center": True,
                     # "All cells by well" (FF via the montage session 2026-12-21: "yes but lower priority"; off for
                     # every 12/14 marker): side view from MT_xz_nolines (MT alone, magenta: TCell-3D
                     # save_physical_xz_families.m 77-86) in place of actin_cent_xz_nolines; the actin bottom slice
                     # from this set's results file (Jurkats_Cilio_bTub_20261219_dataset.m:78, params.results_filename,
                     # written by fixed_cells.m when the well's run ends). ts_side_key: the side-view key's runs after
                     # "Side view: ", [(text, (r, g, b))]; None = not chosen yet (options sent to the montage session
                     # 2026-12-21), and the tile deck stops until it is set.
                     # ts_side_key / ts_top_mark: montage session rulings 2026-12-21 (after form a, "MT" alone): both
                     # views state the per-cell contrast, "Side view: " white + "MT per-cell contrast" magenta, and
                     # "Top view, broadest nuclear slice: " white + "MT per-cell contrast" magenta + "  DNA" cyan
                     # (MT_xz_nolines and MT_nuc_bz are both per-cell: xz_channel_clim.m 46-49, fixed_cells.m 740);
                     # --tile-pair's fixed slides say "MT contrast lo–hi" in its place (UNAPPROVED)
                     "ts_side": "MT_xz_nolines", "ts_side_key": [("MT per-cell contrast", (0xFF, 0x00, 0xFF))],
                     "ts_top_mark": "MT per-cell contrast",
                     # ts_top_window "all_signal" (montage session ruling 2026-12-21; off for every other marker): the
                     # top-view window is one size for both wells, the smallest that holds every above-level pixel
                     # (TS_LEVEL, id corner blanked) of every cell shown, centered as before on the cut's box; the
                     # 12/14 window was sized for nuclear marks and cut faint MT ray tips (reviewer, DMSO cells 1, 4)
                     "ts_top_window": "all_signal",
                     "results_mat": "Jurkats_Cilio_bTub_20261219_results.mat",
                     # exclude_csv (off for every 12/14 marker; montage session 2026-12-21): leave out the cells that
                     # TCell-3D config/excluded_cells.csv lists for this set (dataset = results_mat's stem, source_folder
                     # = well), the exclusion list the compare decks use (build_h3k27me3_10292026_compare_decks
                     # .excluded_cells); FF 2026-12-21 approved removing GbA2 crop 08_29 (= Cell_29, no nucleus)
                     "exclude_csv": True, "wells": [
                # montage session ruling 2026-12-21 (a, the 12/14 deck form, both wells; "CD3" PROVISIONAL, FF to
                # confirm): FF "cilio dose should be 50 μM"
                ("CD3 DMSO 7 min", "GbA1_btub_dmso_7min_"),
                ("CD3 Ciliobrevin 50 μM 7 min", "GbA2_btub_cilio_7min_")]},
            # The antibody wells (montage session 2026-12-21: "their image decks follow the 12/14 formats for the same
            # markers, without any centrosome family"): the 12/14 entries of the same markers (three_panel,
            # whole_cell for NFAT, held tile scales unchanged) with these differences: no centrin, so the marker
            # label is the name alone (red, as 12/14); results file Jurkats_Cilio_<mark>_20261219_results.mat
            # (Jurkats_Cilio_20261219_dataset_common.m:58); exclude_csv as btub. Wells and labels as "Standing go
            # await instructions"' compare-deck entries (build_h3k27me3_10292026_compare_decks.py:150-154);
            # labels PROVISIONAL, unapproved. ts_side None: the 12/14 side view actin_cent_xz_nolines needs centrin
            # (fixed_cells.m:1536, params.include_cent), so it is not written here; the replacement family is not
            # ruled yet and the "all cells by well" deck stops until it is. title None (NFAT, H3K9me3: no ciliobrevin
            # well): the title-slide line is not ruled yet and those decks stop until it is. dir_name: the 12/14 form
            # "{name}_20261214" with this set's date (the set's "bTub_20261219" is the MT decks' folder).
            # Montage session rulings 2026-12-21 (UNAPPROVED wording): ts_side "<mark>_nuc_xz" (DNA cyan + the mark
            # red, both per-cell: TCell-3D save_mark_channel_images.m:60-64, xz_channel_clim.m 37-39 / 46-49); the
            # side-view key: montage session ruling 2026-12-21, key B ("Side view, per-cell contrast: " white,
            # "<mark>" red, "  DNA" cyan; top keys keep the 12/14 form); side view re-fitted (no held
            # side value: ts_scale, largest that fits), top view the 12/14 value; titles: NFAT and H3K9me3 their own
            # line, H3K27me3 the set's title.
            "h3k27me3": {"name": "H3K27me3", "mark": "H3K27me3", "three_panel": True, "dir_name": "{name}_20261219", "mark_label": "{name}",
                         # montage session ruling 2026-12-21 (12/19 only; 12/14 H3K27me3 keeps 8.0): single channels at
                         # the largest single scale that fits, centered block, as the MT deck (FF: "Larger tiles, full
                         # slide"); one scale for both wells, refit when GbB4 is in
                         "tp_fit": "max", "tp_center": True,
                         # tp_crop_signal (off by default; montage session ruling b 2026-12-21, after a reviewer found a
                         # bright H3K27me3 object cut at the DNA-only window's edge): the window from DNA and mark
                         # signal together plus 1.5 μm, the --crop-signal rule (tp_tile crop_signal)
                         "tp_crop_signal": True,
                         # tp_fit_step (default 0.5; montage session ruling 2026-12-21, 12/19 H3K27me3 only): the
                         # μm per inch step of the fitted scale
                         "tp_fit_step": 0.1,
                         # tp_per_slide (default TP_PER_SLIDE = 2; montage session ruling 2026-12-21, 12/19 H3K27me3
                         # only): cells per single channels slide; 1 = every cell on its own slide (taken up at the
                         # next rebuild of that deck, none forced for it)
                         "tp_per_slide": 1,
                         # tp_title_drop_all (default False; montage session ruling b 2026-12-21): one title form per
                         # deck, a phrase dropped for one family is dropped for all
                         "tp_title_drop_all": True,
                         "ts_um_per_in": {"top": 7.5}, "ts_side": "H3K27me3_nuc_xz",
                     "ts_side_head": "Side view, per-cell contrast: ", "ts_side_key": [("H3K27me3", (0xFF, 0x00, 0x00)), ("DNA", (0x00, 0xFF, 0xFF))],
                         "results_mat": "Jurkats_Cilio_H3K27me3_20261219_results.mat", "exclude_csv": True, "wells": [
                ("CD3 DMSO 7 min", "GbB1_h3k27me3_dmso_7min_"),
                ("CD3 Ciliobrevin 50 μM 7 min", "GbB4_h3k27me3_cilio_7min_")]},
            "nfat": {"name": "NFAT", "mark": "NFAT", "three_panel": True, "dir_name": "{name}_20261219", "whole_cell": True, "mark_label": "{name}",
                     # top view: the 12/14 form, 12.0 μm/in held, window centered on the nucleus (montage session
                     # ruling c 2026-12-21, after the all-signal window measured crop background)
                     # single channels: the 12/14 form (whole panel, one cell per slide, fixed scale; montage session
                     # ruling c 2026-12-21: the level-15 signal box equals the pipeline's crop rectangle here),
                     # one fitted scale for the whole deck, no signal crop, no cell on its own scale (director
                     # 2026-12-21, cell 26 did not fit at 8.0: "physical_scale period")
                     "tp_fit": "max", "tp_fit_step": 0.1,
                     "ts_um_per_in": {"top": 12.0}, "ts_side": "NFAT_nuc_xz",
                     "ts_side_head": "Side view, per-cell contrast: ", "ts_side_key": [("NFAT", (0xFF, 0x00, 0x00)), ("DNA", (0x00, 0xFF, 0xFF))],
                     "title": "NFAT, December 19, 2026",
                     "results_mat": "Jurkats_Cilio_NFAT_20261219_results.mat", "exclude_csv": True, "wells": [
                ("CD3 7 min", "GbB3_nfat_none_7min_")]},
            "h3k9me3": {"name": "H3K9me3", "mark": "H3K9me3", "three_panel": True, "dir_name": "{name}_20261219", "mark_label": "{name}",
                     # single channels in the 12/19 H3K27me3 form (montage session 2026-12-21: "Larger tiles, full
                     # slide"; NFAT and H3K9me3 agreed): signal-extent window, fitted scale at 0.1 steps, centered,
                     # one cell per slide, one title form per deck
                     "tp_crop_signal": True, "tp_fit": "max", "tp_fit_step": 0.1, "tp_center": True, "tp_per_slide": 1,
                     # no ", three panels" in either family's titles, as on H3K27me3's final deck (director 2026-12-21)
                     "tp_title_drop_all": "always",
                        "ts_um_per_in": {"top": 7.5}, "ts_side": "H3K9me3_nuc_xz",
                     "ts_side_head": "Side view, per-cell contrast: ", "ts_side_key": [("H3K9me3", (0xFF, 0x00, 0x00)), ("DNA", (0x00, 0xFF, 0xFF))],
                        "title": "H3K9me3, December 19, 2026",
                        "results_mat": "Jurkats_Cilio_H3K9me3_20261219_results.mat", "exclude_csv": True, "wells": [
                ("CD3 7 min", "GbA3_h3k9me3_none_7min_")]},
        },
    },
}


def dec14_use_set(key):
    """Point the 12/14 globals at DEC14_SETS[key] (--exp)."""
    global DEC14_ROOT, DEC14_OUT, DEC14_DIR_NAME, DEC14_DATE, DEC14_TITLE, DEC14_COMPILATION, DEC14_APPROVED
    global DEC14_MARKERS, DEC14_EXP
    s = DEC14_SETS[key]
    DEC14_ROOT, DEC14_OUT, DEC14_DIR_NAME = s["root"], s["out"], s["dir_name"]
    DEC14_DATE, DEC14_TITLE, DEC14_COMPILATION, DEC14_APPROVED = s["date"], s["title"], s["compilation"], s["approved"]
    DEC14_MARKERS, DEC14_EXP = s["markers"], key
    print(f"--exp {key}: root {DEC14_ROOT}; decks under {DEC14_OUT}/{DEC14_DIR_NAME}; markers {sorted(DEC14_MARKERS)}")


def dec14_title(name):
    """The title slide line: DEC14_TITLE, plus ", <DEC14_TAG>" when --tag is given. A marker entry with its own
    "title" uses that instead; "title": None (not ruled yet) stops the build."""
    spec = next((sp for sp in DEC14_MARKERS.values() if sp["name"] == name), {})
    if "title" in spec and spec["title"] is None:
        raise SystemExit(f"[ERROR] {name}: title-slide line not ruled yet for --exp {DEC14_EXP}; deck not built")
    return spec.get("title", DEC14_TITLE).format(name=name) + (f", {DEC14_TAG}" if DEC14_TAG else "")


def tp_crop_sig(spec):
    """tp_tile's crop_signal for a marker: --crop-signal for whole_cell markers (12/19 MT), or the marker's own
    "tp_crop_signal" (default False; 12/19 H3K27me3, montage session ruling b 2026-12-21)."""
    return (DEC14_CROP_SIGNAL and spec.get("whole_cell", False)) or spec.get("tp_crop_signal", False)


def tp_fit_scale(marker, tile_root=None, step=0.5):
    """tp_fit markers (montage session ruling a, 2026-12-21, 12/19 MT: "one scale for the whole deck ... Use 8.0 μm/in
    if every 12/19 tile fits; if not, the largest magnification at which every tile fits, the same for both wells"):
    the smallest μm per inch, TP_UM_PER_IN or above in `step` steps, at which every three-panel tile of the marker's
    analyzed wells, both families, fits the slide (the room add_three_panel_slides allows). Prints the cells that
    need more than TP_UM_PER_IN. spec["tp_fit"] == "max" (option, not in use): no 8.0 floor, the smallest μm per inch in
    `step` steps at which every tile fits (the largest magnification), which may be below TP_UM_PER_IN."""
    import insert_noco_10262026_montage_slides as m
    spec = DEC14_MARKERS[marker]
    step = spec.get("tp_fit_step", step)          # a marker's own step (12/19 H3K27me3: 0.1)
    whole = spec.get("whole_cell", False)
    tw = m.SLIDE_W - 2 * m.MARGIN if whole else m.SLIDE_W - 2 * m.MARGIN - TP_ID_W
    fh = (TP_BOTTOM - TP_TOP) - (TP_ID_ROW if whole else 0)
    need = []
    for suf in ("_nuc_3p", "_nuc_3p_bz"):
        for _, well in spec["wells"]:
            if not os.path.isdir(long_path(Path(DEC14_ROOT) / DEC14_PROG / well)):
                continue
            for fam in [spec["mark"] + suf] + ([DEC14_PAIR[suf]["fam"]] if suf in DEC14_PAIR else []):
                if fam != spec["mark"] + suf:                 # --pair: the fixed tiles count too, when present
                    try:
                        found = tp_cells(well, fam, tile_root)
                    except (OSError, SystemExit):
                        continue
                else:
                    found = tp_cells(well, fam, tile_root)
                twins = {}
                if DEC14_CROP_SIGNAL and suf in DEC14_PAIR:   # --crop-signal + --pair: the box covers both images
                    other = DEC14_PAIR[suf]["fam"] if fam == spec["mark"] + suf else spec["mark"] + suf
                    try:
                        twins = tp_cells(well, other, tile_root)
                    except (OSError, SystemExit):
                        twins = {}
                for cid, pth in found.items():
                    t = tp_tile(pth, whole, spec.get("tp_grow_low"), crop_signal=tp_crop_sig(spec),
                                crop_also=twins.get(cid))
                    u = max(t.width / tw, t.height / fh) / TP_PPU
                    need.append((u, fam, well, cid, t.width, t.height))
    import math
    upi = TP_UM_PER_IN
    big = sorted(x for x in need if x[0] > TP_UM_PER_IN)
    if big:
        upi = math.ceil(big[-1][0] / step) * step
    if spec.get("tp_fit") == "max" and need:
        upi = round(math.ceil(round(max(x[0] for x in need) / step, 9)) * step, 6)   # 0.1 steps: no float tail
    print(f"[fit scale] {marker}: {len(need)} tiles; one scale {upi} μm/in (5 μm bar {5 / upi:.3f} in); "
          f"{len(big)} tile(s) need more than {TP_UM_PER_IN}:")
    for u, fam, well, cid, w, h in big:
        print(f"  {fam} {well} cell {cid}: {w} x {h} px, needs {u:.2f} μm/in (room {tw:.2f} x {fh:.2f} in)")
    return upi


def tp_mark_label(spec):
    """The marker channel's label: TP_MARK_LABEL ("Centrin + {name}", 12/14) unless the marker gives its own."""
    return spec.get("mark_label", TP_MARK_LABEL).format(name=spec["name"])
# One W row of a compilation config: 'name', 'well folder', 'label', COLOR, time, 'treatment'
W_ROW = re.compile(r"^\s*'([^']+)',\s*'([^']+)',\s*'([^']+)',\s*(\[[^\]]*\]|\w+),\s*(\d+),\s*'([^']+)'", re.M)
# A color variable of that file, e.g. BLUE = [0 0 1];
COLOR_VAR = re.compile(r"\b([A-Z_][A-Z0-9_]*)\s*=\s*\[([^\]]*)\]")
COLOR_SCALED = re.compile(r"\b([A-Z_][A-Z0-9_]*)\s*=\s*([0-9.]+)\s*\*\s*([A-Z_][A-Z0-9_]*)\s*;")


def dec14_families(spec):
    """October's two families with the mark swapped. Side-view colors as October noco (12/14 dataset_common
    params.actin_xz_colors: actin yellow, 488 magenta); the 488 channel is centrin plus the antibody. Top view: mark
    red, DNA cyan (TCell-3D plotting code, checked on the NPC smoke 2026-12-18)."""
    side = ("actin_cent_xz_nolines", f"Side view: actin (yellow), centrin + {spec['name']} (magenta)")
    if "ts_side" in spec and spec["ts_side"] is None:   # not ruled yet: add_tile_slides stops
        side = (None, "")
    elif spec.get("ts_side"):   # a marker's own side-view family (12/19 MT); the text is the tile key's (ts_key)
        side = (spec["ts_side"], "Side view: " + "".join(t for t, _ in spec.get("ts_side_key") or []))
    fams = [side,
            # FF 2026-12-19 ("indicate that the centrosome was also there"): the red channel is the 488 channel too
            (f"{spec['mark']}_nuc_bz", f"Top view, broadest nuclear slice: Centrin + {spec['name']} (red), DNA (cyan)")]
    if spec.get("three_panel"):
        # FF 2026-12-19 ("I want to see images of DNA, npc, merge"; "I want to see these for h3k27me3 too";
        # "do both slices"): TCell-3D visualize_struct_in_nuc_channel_panels (save_mark_channel_images.m):
        # <mark>_nuc_3p without override_z = deepest-invagination slice (falls back to the middle slice when
        # no invagination is found); <mark>_nuc_3p_bz with ps_broadest_z = largest nucleus-mask area.
        # Panels: Hoechst gray | mark gray | merge (mark red, Hoechst green+blue = cyan); one 5 μm bar per cell.
        pass   # laid out per cell by add_three_panel_slides after the sheet slides (FF 2026-12-19), not as sheets
    return fams


# Three-panel family (12/14): legend and title prefix (title: FF 2026-12-19 for Nup153, by extension for others)
DEC14_3P_LEGEND = "Panels: DNA (gray), {name} (gray), merge with {name} (red) and DNA (cyan)"
# _3p: FF's approved form (Nup153; by extension for other marks); _3p_bz: montage session ruling (b), 2026-12-19.
# FF 2026-12-19 ("the plane displayed must be indicated in each slide"): _3p names its plane with the compare deck's
# phrase. _3p is the deepest-invagination slice, or the middle slice when none is found: checked per cell against
# nucleus/deepest_invag_slice by add_three_panel_slides, which marks and reports every cell that is not that slice.
# A title too long for one line at 22 pt drops ", three panels" for the whole family (montage session 2026-12-19).
DEC14_3P_TITLE = {"_nuc_3p": "{name} and DNA, three panels, slice through deepest invagination, ",
                  "_nuc_3p_bz": "{name} and DNA, three panels, broadest slice, "}


def dec14_conditions(marker):
    """The marker's wells from its 12/14 compilation config (W table), in plot order.

    Stable, importable reader (also used by the 12/14 compare decks). Returns a list of dicts:
    name (condition name), well (folder), label (\u00b5 written as \u03bc), color (r, g, b in 0-1), time (min),
    treatment. Exactly one Jurkats_Noco_*_20261214_compilation.m must list wells with _<marker>_.
    """
    if DEC14_COMPILATION is None:
        raise SystemExit(f"[ERROR] {marker}: set --exp {DEC14_EXP} has no compilation config with a W table")
    hits = []
    for path in sorted(glob.glob(DEC14_COMPILATION)):
        text = Path(path).read_text(encoding="utf-8")
        rows = [r for r in W_ROW.findall(text) if f"_{marker}_" in r[1].lower()]
        if rows:
            hits.append((path, text, rows))
    if len(hits) != 1:
        raise SystemExit(f"[ERROR] {marker}: wells found in {len(hits)} compilation configs "
                         f"({[Path(p).name for p, _, _ in hits]}); need exactly one")
    path, text, rows = hits[0]
    colors = {k: v for k, v in COLOR_VAR.findall(text)}
    # NAME = <number> * OTHER; (e.g. NFAT's PINK_DARK = 0.5 * LIGHT_RED, 2026-12-19), as MATLAB evaluates it
    for k, f, other in COLOR_SCALED.findall(text):
        if other in colors:
            colors[k] = " ".join(f"{float(f) * float(x):.6g}" for x in colors[other].replace(",", " ").split())
    out = []
    for name, well, label, color, time, treatment in rows:
        rgb = color.strip("[]") if color.startswith("[") else colors.get(color)
        if rgb is None:
            raise SystemExit(f"[ERROR] {Path(path).name}: color {color} of {well} is not defined in that file")
        out.append({"name": name, "well": well, "label": label.replace("\u00b5", "\u03bc"),
                    "color": tuple(float(x) for x in rgb.replace(",", " ").split()),
                    "time": int(time), "treatment": treatment})
    print(f"{marker}: wells from {Path(path).name}")
    return out


def dec14_wells(marker):
    """(label, well folder) rows of the marker's 12/14 compilation config, in its order."""
    return [(c["label"], c["well"]) for c in dec14_conditions(marker)]


def dec14_exp(marker, well_prefixes=None, stage=False, one_scale=False, sheet_root=None):
    """The EXPS-style entry for one 12/14 marker deck. Sheets come from the pipeline. Only with stage=True
    (--stage; for FF's choice, montage session 2026-12-19: no relabeled sheets by default) does a well use the
    relabeled stage folder (DEC14_STAGE) when it holds both families with the pipeline's sheet names; a
    partial stage folder then stops the build.
    sheet_root (--sheet-root, as tp_root_arg): a folder, or {well prefix: folder}, holding
    <well>/physical_scale_images/<fam>/montages in place of prog_fixed_cells (a re-render, e.g. the NFAT
    whole-cell-contrast sheets; montage session 2026-12-19). A well read from such a folder must have every family
    there, or the build stops."""
    spec = DEC14_MARKERS[marker]
    if DEC14_COMPILATION is None:
        print(f"[NOTE] {marker}: --exp {DEC14_EXP} has no compilation W table; well order check NOT run "
              f"(order as set: {[w for _, w in spec['wells']]})")
        order = [w for _, w in spec["wells"]]
    else:
        order = [w for _, w in dec14_wells(marker)]
    if [w for _, w in spec["wells"]] != order:
        raise SystemExit(f"[ERROR] {marker}: wells in DEC14_MARKERS {[w for _, w in spec['wells']]} differ from "
                         f"the compilation config's {order}")
    on_disk = set(os.listdir(DEC14_ROOT))
    wells = []
    for label, well in spec["wells"]:
        if well_prefixes and not well.startswith(tuple(well_prefixes)):
            continue
        if well not in on_disk:
            print(f"[WARNING] {marker}: well folder {well} (from the compilation config) is not in {DEC14_ROOT}")
        wells.append((label, well, well_root(sheet_root, well) or DEC14_PROG))
    if not wells:
        raise SystemExit(f"[ERROR] {marker}: no wells left after --wells {well_prefixes}")
    if stage and DEC14_PROG != PROG:
        raise SystemExit(f"[ERROR] {marker}: the stage sheets were relabeled from {PROG}; not with --prog-root")
    name = spec["name"]
    families = dec14_families(spec)
    for _, well, src in wells:
        if src == DEC14_PROG:
            continue
        if stage:
            raise SystemExit(f"[ERROR] {marker}: --stage and --sheet-root both given for {well}; deck not built")
        lack = [fam for fam, _ in families
                if not chunks(Path(DEC14_ROOT) / src / well / "physical_scale_images" / fam / "montages")]
        if lack:
            raise SystemExit(f"[ERROR] {marker}: sheet root {src} has no montages for {well} {lack}; deck not built")
    # one_scale (--one-scale, for FF's choice only): an example deck in its own folder; the real decks are untouched
    out_dir = f"{DEC14_OUT}/decision_examples_20261219" if one_scale else dec14_deck_dir(name)
    # FF 2026-12-19 ("ok lean up the names"): "<Marker>, all cells by well, 20261214.pptx"
    out = (f"{name}, all cells by well, {DEC14_DATE}" + (", one scale example" if one_scale else "")
           + (f", {dec14_name_tag()}" if dec14_name_tag() else "") + ".pptx")   # --tag (partial decks), as the single channels
    stage_wells = {well for _, well, _ in wells if stage and dec14_stage_ok(marker, well, families)}
    for label, well, src in wells:
        print(f"{marker}: {well} ({label}) uses " + ("stage sheets" if well in stage_wells else "pipeline sheets"
                                                     if src == PROG else f"sheets from {src}"))
    if DEC14_PROG != PROG or DEC14_DECK_DIR:
        print(f"{marker}: prog root {DEC14_PROG}; decks to {out_dir}")
    return {
        "marker": marker,
        "root": DEC14_ROOT,
        "out_dir": out_dir,
        "out": out,
        "one_scale": one_scale,
        "families": families,
        "title_prefix": ({spec["mark"] + suf: t.format(name=name) for suf, t in DEC14_3P_TITLE.items()}
                         if spec.get("three_panel") else {}),
        "stage_wells": stage_wells,
        "wells": wells,
        "preserve": [0, 1],
        "title": dec14_title(name),
        "approved_text": str(DEC14_APPROVED) if DEC14_APPROVED else None,
        "title_size": 32,   # repo CLAUDE.md: fixed 32 pt titles for every new deck
        "sep": ", ",
        # A figure review has run, so the tail is shortened (montage session 2026-12-18); not in the
        # approved-text file until FF approves it
        "prelim": "PRELIMINARY",
    }


def dec14_stage_ok(marker, well, families):
    """True if the relabeled stage folder of this well holds every family with exactly the pipeline's sheet
    names; False if the well has no stage folder; SystemExit on anything in between (never mix within a well)."""
    if not os.path.isdir(long_path(Path(DEC14_STAGE) / well)):
        return False
    for fam, _ in families:
        pipe = [p.name for _, _, p in chunks(Path(DEC14_ROOT) / DEC14_PROG / well / "physical_scale_images" / fam / "montages")]
        stage = [p.name for _, _, p in chunks(Path(DEC14_STAGE) / well / fam / "montages")]
        if not stage or stage != pipe:
            raise SystemExit(f"[ERROR] {marker}: partial stage folder for {well} {fam}: stage {stage} vs pipeline "
                             f"{pipe}; deck not built")
    return True


def long_path(p):
    """Extended-length form: the well folders run past Windows' 260-character limit."""
    s = str(p).replace("/", "\\")
    return "\\\\?\\" + s if sys.platform == "win32" and not s.startswith("\\\\?\\") else s


def montage_dir(exp, src, well, fam):
    """The well's montage folder for one image family: the relabeled stage folder for 12/14 wells that have one,
    else the pipeline's."""
    if well in exp.get("stage_wells", ()):
        return Path(DEC14_STAGE) / well / fam / "montages"
    return Path(exp["root"]) / src / well / "physical_scale_images" / fam / "montages"


def chunks(montage_dir):
    """Montage chunk paths sorted by first cell id, or [] when the folder is missing."""
    try:
        names = os.listdir(long_path(montage_dir))
    except OSError:
        return []
    found = []
    for n in names:
        m = re.fullmatch(r"montage_cells_(\d+)_(\d+)\.png", n)
        if m:
            found.append((int(m.group(1)), int(m.group(2)), Path(montage_dir) / n))
    return sorted(found)


def missing_png(out_dir):
    """A plain 'montages missing' image for wells with nothing on disk."""
    from PIL import Image, ImageDraw, ImageFont
    path = Path(out_dir) / "montages_missing_placeholder.png"
    if not path.exists():
        img = Image.new("RGB", (1600, 800), "white")
        d = ImageDraw.Draw(img)
        d.rectangle([20, 20, 1580, 780], outline=(150, 150, 150), width=6)
        d.text((800, 340), "Montages missing", font=ImageFont.truetype("arialbd.ttf", 64),
               fill="black", anchor="mm")
        d.text((800, 450), "No montage sheets on disk for this well",
               font=ImageFont.truetype("arial.ttf", 40), fill=(90, 90, 90), anchor="mm")
        img.save(path)
    return str(path)


def build(name, well_prefixes=None, reviewed=False, stage=False, one_scale=False, sheet_root=None, tile_root=None,
          sheets_only=False, sheets=False):
    """reviewed (12/14 only): the deck has passed figure-reviewer, so the PRELIMINARY tail is dropped
    (FF 2026-12-18). sheet_root: see dec14_exp; tile_root: see tp_cells; sheets_only: skip the single-channels
    deck. 12/14 "all cells by well" layout: per-cell tiles, 6 per slide (build_tiles_deck; FF 2026-12-19, "Also
    fewer per slide"), unless sheets=True (--sheets), --stage or --one-scale: the pipeline's 16-cell sheets."""
    exp = EXPS[name] if name in EXPS else dec14_exp(name, well_prefixes, stage, one_scale, sheet_root)
    os.makedirs(exp["out_dir"], exist_ok=True)
    if name in DEC14_MARKERS and not (sheets or stage or one_scale):
        if sheet_root:
            raise SystemExit("[ERROR] --sheet-root is for the sheet layout (--sheets); tiles take --tile-root")
        rc = build_tiles_deck(name, exp, well_prefixes, not reviewed, tile_root)
        if DEC14_MARKERS[name].get("three_panel") and rc == 0 and not sheets_only:
            rc = max(rc, build_single_channels(name, exp, str(Path(exp["out_dir"]) / exp["out"]), well_prefixes,
                                               not reviewed, tile_root))
        return rc
    # 12/14: commas instead of October's middle dots (FF 2026-12-18)
    sep = exp.get("sep", " · ")
    tail = [] if reviewed else [exp.get("prelim", PRELIM)]
    images = []
    for fam, fam_label in exp.get("families", FAMILIES):
        fam_label = fam_label.format(side=exp.get("side", ""))
        for cond, well, src in exp["wells"]:
            mdir = montage_dir(exp, src, well, fam) if src else None
            found = chunks(mdir) if src else []
            if not found:
                print(f"[MISSING] {name} {cond} {fam}: {mdir}")
                images.append({"path": missing_png(exp["out_dir"]), "title": f"{cond}: montages missing",
                               "subtitle": sep.join([fam_label] + tail)})
                continue
            prefix = exp.get("title_prefix", {}).get(fam, "")
            for a, b, p in found:
                images.append({"path": long_path(p), "title": f"{prefix}{cond}, cells {a}–{b}",
                               "subtitle": sep.join([fam_label, "bar = 5 μm"] + tail)})
    if name in DEC14_MARKERS:
        for fam, _ in exp["families"]:
            if not any(chunks(montage_dir(exp, src, well, fam))
                       for _, well, src in exp["wells"]):
                raise SystemExit(f"[ERROR] {name}: no well has montages for family {fam}; deck not built")
    # Every slide image comes from this experiment's root (or is the generated "missing" placeholder)
    root = long_path(exp["root"]).lower()
    stray = [im["path"] for im in images
             if not im["path"].lower().startswith(root) and Path(im["path"]).name != "montages_missing_placeholder.png"]
    if stray:
        raise SystemExit(f"[ERROR] {name}: {len(stray)} image(s) outside {exp['root']}, e.g. {stray[0]}")
    cfg = {
        "presentation": TEMPLATE,
        "output_path": f"{exp['out_dir']}/{exp['out']}",
        "template_slide": 1,
        "backup_dir": f"{exp['out_dir']}/backups",
        "preserve_slides": exp["preserve"],
        "title_slide_text": exp.get("title"),
        "auto_position": False,
        "position": {"left": 0.3, "top": 1.17, "width": 12.73, "height": 6.15},
        "trim_whitespace": False,
        "add_label": False,
        "remove_template_slide": True,
        "images": images,
    }
    for key in ("approved_text", "title_size"):   # 12/14 only; October's config stays as it was
        if exp.get(key):
            cfg[key] = exp[key]
    with tempfile.NamedTemporaryFile("w", suffix=".yaml", delete=False, encoding="utf-8") as f:
        yaml.safe_dump(cfg, f, allow_unicode=True, sort_keys=False)
        cfg_path = f.name
    try:
        rc = subprocess.run([sys.executable, str(HERE / "batch_insert_images.py"), cfg_path]).returncode
    finally:
        os.remove(cfg_path)
    if name in DEC14_MARKERS:
        if exp.get("one_scale"):
            rc = max(rc, apply_one_scale(cfg["output_path"], cfg["position"]))
        rc = max(rc, finish_title_slide(cfg["output_path"], exp["title"]))
        split_unapproved(cfg["output_path"], exp)
        if DEC14_MARKERS[name].get("three_panel") and not exp.get("one_scale") and rc == 0 and not sheets_only:
            rc = max(rc, build_single_channels(name, exp, cfg["output_path"], well_prefixes, not reviewed,
                                               tile_root))
    return rc


def single_channels_path(marker):
    """FF 2026-12-19 ("make these their own dec[k]"): "<Marker>, single channels, 20261214.pptx"."""
    name = DEC14_MARKERS[marker]["name"]
    return Path(dec14_deck_dir(name)) / f"{name}, single channels, {DEC14_DATE}{', ' + dec14_name_tag() if dec14_name_tag() else ''}.pptx"


def build_single_channels(marker, exp, sheets_deck, wells=None, prelim=True, tile_root=None):
    """The three-panel slides as their own deck: the sheets deck's title slide, then add_three_panel_slides.
    A marker without an "all cells by well" deck yet (H3K9me3, 2026-12-19) gets its title slide as build_tiles_deck
    makes it: the template's title slide with exp["title"]; its deck folder is created.
    An existing deck is backed up first. tile_root: see tp_cells. Returns 0, or 1 from the title-slide check."""
    sys.path.insert(0, str(HERE.parent))
    from pptx import Presentation
    from ppt_image_inserter import backup_presentation
    out = single_channels_path(marker)
    if out.exists():
        backup_presentation(str(out), backup_base=str(out.parent / "backups"))
    if not Path(sheets_deck).exists():
        import shutil
        sys.path.insert(0, str(HERE))
        from ppt_image_inserter import delete_slides
        from batch_insert_images import set_title_slide_text
        print(f"[single channels] no {Path(sheets_deck).name}: title slide from the template")
        out.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(TEMPLATE, out)
        delete_slides(str(out), range(1, len(Presentation(str(out)).slides)), backup=False)   # backed up above
        set_title_slide_text(str(out), exp["title"])
        sheets_deck = str(out)
    prs = Presentation(sheets_deck)
    ids = prs.slides._sldIdLst
    for sld in list(ids)[1:]:                      # keep only the title slide
        prs.part.drop_rel(sld.rId)
        ids.remove(sld)
    upi = tp_fit_scale(marker, tile_root) if DEC14_MARKERS[marker].get("tp_fit") else None
    shown = add_three_panel_slides(prs, marker, wells=wells, prelim=prelim, tile_root=tile_root, um_per_in=upi)
    prs.save(str(out))
    print(f"[single channels] {len(shown)} slides after the title slide -> {out}")
    rc = finish_title_slide(str(out), exp["title"])
    split_unapproved(str(out), exp)
    return rc


def apply_one_scale(deck, box):
    """FF's choice (12/14 only, example decks): every sheet of a view placed at that view's smallest fit scale in
    the deck, so a sheet with fewer rows is not enlarged. A view is the subtitle's text before the first ":" or ","
    ("Side view", "Top view, broadest nuclear slice"). Each picture stays centered across the box, top-aligned as
    October's height-bound sheets are. Returns 0, or 1 with a [FAIL] line."""
    from pptx import Presentation
    from pptx.util import Emu
    from PIL import Image
    import io
    EMU = 914400
    try:
        prs = Presentation(deck)
        pics = []
        for slide in prs.slides:
            texts = [sh.text_frame.text for sh in slide.shapes if sh.has_text_frame]
            sub = next((t.split("\n")[1] for t in texts if "\n" in t), "")
            view = re.split(r"[:,]", sub)[0].strip()
            for sh in slide.shapes:
                if sh.shape_type == 13 and view:
                    w, h = Image.open(io.BytesIO(sh.image.blob)).size
                    pics.append((view, sh, w, h))
        scale = {}
        for view, _, w, h in pics:
            fit = min(box["width"] / w, box["height"] / h)   # inches per sheet px
            scale[view] = min(scale.get(view, fit), fit)
        for view, sh, w, h in pics:
            W, H = w * scale[view], h * scale[view]
            sh.width, sh.height = Emu(round(W * EMU)), Emu(round(H * EMU))
            sh.left = Emu(round((box["left"] + (box["width"] - W) / 2) * EMU))
            sh.top = Emu(round(box["top"] * EMU))
        prs.save(deck)
        print("One scale per view: " + ", ".join(f"{v} {1500 / 13.333 * s:.3f} slide px per sheet px"
                                                  for v, s in scale.items()))
        return 0
    except Exception as e:   # noqa: BLE001  report, never hide
        print(f"[FAIL] one-scale placement of {deck}: {e}")
        return 1


# Three-panel slides (FF 2026-12-19: "we always need colored text for the chanels", "fewer per slide", "black bg",
# "6"): laid out from the per-cell DNA | mark | merge images, 6 cells per slide (2 columns of 3), black slide,
# channel names in their merge colors (compare-deck engine), one physical scale per family across every well.
TP_PER_SLIDE = 2                       # FF 2026-12-19 ("yes. physical_scale period"): 2 cells per slide, one per row
TP_TOP, TP_BOTTOM = 1.25, 7.05          # inches: tile area below the condition heading, above the footer
TP_ID_W, TP_ROW_GAP = 0.7, 0.27         # id column: cell id, "z NNN" and "middle"/"slice" at 14 pt (0.56 in max)
TP_ID_ROW = 0.38                        # whole_cell: height of the id + z row above the panel labels
TP_TITLE_W = 13.333 - 2 * 0.10 - 0.10   # title box inner width, inches (box at MARGIN, 0.05 in text margins)
# ONE physical scale for every cell of both markers, both families, all wells (FF 2026-12-19, replacing per-cell
# scaling). 8.0 μm per slide inch: median nucleus 222 px on the 1920 px slide; a cell whose window does not fit a
# half-slide row at this scale gets a slide to itself, at the same scale (21 of 614 tiles, 2026-12-19).
TP_UM_PER_IN = 8.0
TP_FOOT = "Per-cell contrast. Bars = 5 μm."   # the compare decks' wording
TP_FIX_FOOT = "Bars = 5 μm."                    # --pair fixed slides: TS_FOOT's wording (UNAPPROVED here)
TP_PPU = 20.8                          # px/μm of TCell-3D physical_scale_images (100-DPI capture of 20 px/μm)
TP_MARK_LABEL = "Centrin + {name}"     # legend and marker-panel label, red (FF 2026-12-19)


def tp_text_w(text, pt=14):
    """Width in inches of one line of bold Calibri (the template font) at pt."""
    from PIL import ImageFont
    return ImageFont.truetype("C:/Windows/Fonts/calibrib.ttf", pt * 10).getlength(text) / 10 / 72


def tp_label_fits(text, pitch):
    """True if the marker label, centred over the middle panel, clears the "DNA" and "Merge" labels beside it
    (centres one panel pitch apart) by 0.08 in."""
    return max(tp_text_w(text) + tp_text_w(o) for o in ("DNA", "Merge")) / 2 + 0.08 <= pitch


def tp_root_arg(args):
    """Command-line tile root: none -> None; one folder -> that folder for every well; "<well prefix>=<folder>" items
    -> {prefix: folder} (prefix=prog_fixed_cells, or a well left out, reads the pipeline's own images)."""
    if not args:
        return None
    if len(args) == 1 and "=" not in args[0]:
        return args[0]
    out = {}
    for a in args:
        p, _, r = a.partition("=")
        if not r:
            raise SystemExit(f"[ERROR] tile root {a!r}: use <well prefix>=<folder>")
        out[p] = None if r == "prog_fixed_cells" else r
    return out


def well_root(root, well):
    """The folder a tp_root_arg value gives this well (None = the pipeline's prog_fixed_cells)."""
    if isinstance(root, dict):
        return next((r for p, r in root.items() if well.startswith(p)), None)
    return root


DEC14_EXCL = {}   # {well: {cell id: reason}} read once per well (dec14_excluded)


def dec14_excluded(well):
    """{cell id: reason} that excluded_cells.csv lists for this well, for a marker with exclude_csv (12/19 MT); {}
    for every other marker and set. Printed once per well."""
    if well in DEC14_EXCL:
        return DEC14_EXCL[well]
    import csv
    out = {}
    for sp in DEC14_MARKERS.values():
        if sp.get("exclude_csv") and any(w == well for _, w in sp["wells"]):
            ds = Path(sp["results_mat"]).stem
            from build_h3k27me3_10292026_compare_decks import EXCLUDED_CSV
            with open(EXCLUDED_CSV, encoding="utf-8-sig", newline="") as fh:
                for r in csv.DictReader(line for line in fh if not line.startswith("#")):
                    if r["dataset"] == ds and r["source_folder"] == well:
                        out[int(float(r["cell_id"]))] = r["reason"]
            for cid, why in sorted(out.items()):
                print(f"[exclude] {well} cell {cid} left out ({why}; excluded_cells.csv, dataset {ds})")
    DEC14_EXCL[well] = out
    return out


def tp_cells(well, fam, tile_root=None):
    """{cell id: path} of the family's per-cell images; SystemExit unless exactly one image per cell.
    tile_root: a folder holding <well>/physical_scale_images/<fam>/cells in place of EXP/prog_fixed_cells (a test
    re-render, e.g. EXP/tests/nfat_3p_cellcontrast_20261219), or {well prefix: folder} per well (a well not listed
    reads prog_fixed_cells); default the pipeline's own images."""
    d = Path(well_root(tile_root, well) or Path(DEC14_ROOT) / DEC14_PROG) / well / "physical_scale_images" / fam / "cells"
    ids = {}
    for f in sorted(os.listdir(long_path(d))):
        mo = re.fullmatch(r"Cell_(\d+)_z\d+\.png", f)
        if mo:
            ids.setdefault(int(mo.group(1)), []).append(d / f)
    dup = {k: v for k, v in ids.items() if len(v) != 1}
    if not ids or dup:
        raise SystemExit(f"[ERROR] {well} {fam}: not one image per cell: {len(ids)} ids, duplicates {sorted(dup)}")
    ex = dec14_excluded(well)
    return {k: v[0] for k, v in sorted(ids.items()) if k not in ex}


def tp_z(path):
    """The slice index the pipeline wrote in the file name (Cell_<id>_z<NNN>.png, MATLAB 1-based)."""
    return int(re.fullmatch(r"Cell_\d+_z(\d+)(?:_arrow|_spots4p|_spots_inplane)?\.png", Path(path).name).group(1))


def tp_not_deepest(well, cells):
    """Cells of a _3p family whose slice is not the pipeline's deepest-invagination slice (montage session
    2026-12-19): no nucleus/deepest_invag_slice/Cell_<id>_nucleus_z<NNN>.png, or a different z. Returns
    {cell id: note}: "middle slice" when z equals the code's fallback round(nz/2), nz = the page count of
    nucleus/3D_seg/Cell_<id>_SegMask.tif; otherwise "" (the z beside the id is the only mark; reported)."""
    from PIL import Image
    base = Path(DEC14_ROOT) / DEC14_PROG / well / "nucleus"
    deep = {}
    for f in os.listdir(long_path(base / "deepest_invag_slice")):
        mo = re.fullmatch(r"Cell_(\d+)_nucleus_z(\d+)\.png", f)
        if mo:
            deep[int(mo.group(1))] = int(mo.group(2))
    out = {}
    for cid, pth in cells.items():
        z = tp_z(pth)
        if deep.get(cid) == z:
            continue
        with Image.open(long_path(base / "3D_seg" / f"Cell_{cid}_SegMask.tif")) as im:
            nz = im.n_frames
        out[cid] = "middle slice" if z == int(nz / 2 + 0.5) else ""
        print(f"[slice] {well} cell {cid}: z {z:03d}, deepest_invag_slice "
              f"{'z %03d' % deep[cid] if cid in deep else 'no file'}, nz {nz}, middle {int(nz / 2 + 0.5)}"
              f" -> {out[cid] or 'not the deepest-invagination slice, not the middle slice'}")
    return out


# The writer's arrowhead size in the PNG (montage session ruling 2026-12-20): paint_arrowhead with a_len 9 voxels
# draws 10 rows up to 9 columns wide, ~1.354 PNG px per voxel -> ~13.5 x 12.2 px; tolerance +-1.5 px. Found on all
# 308 cells of 12/14: 13-14 rows x 12-13 columns.
TP_ARROW_ROWS, TP_ARROW_COLS = (12, 15), (11, 14)
TP_ARROW_AMBIG_PX = 50          # a second arrowhead-sized object this close to the stored position: stop


def tp_arrow_candidates(a, pw, near):
    """Every object of pixels pure white in all three panels with the writer's arrowhead size
    (TP_ARROW_ROWS x TP_ARROW_COLS bounding box), nearest to near = (row, col) first: [(distance px, ys, xs)].
    Distance = from near to the object's nearest pixel."""
    import numpy as np
    from scipy import ndimage
    white = np.all([(a[:, q * pw:(q + 1) * pw] == 255).all(2) for q in range(3)], axis=0)
    lab, n = ndimage.label(white)
    out = []
    for i, sl in enumerate(ndimage.find_objects(lab), 1):
        ys, xs = np.nonzero(lab[sl] == i)
        ys, xs = ys + sl[0].start, xs + sl[1].start
        if (TP_ARROW_ROWS[0] <= np.ptp(ys) + 1 <= TP_ARROW_ROWS[1]
                and TP_ARROW_COLS[0] <= np.ptp(xs) + 1 <= TP_ARROW_COLS[1]):
            out.append((float(np.min(np.hypot(ys - near[0], xs - near[1]))), ys, xs))
    return sorted(out, key=lambda o: o[0])


def tp_arrow_box(a, pw, clear_px, near):
    """The arrowhead the pipeline's 3-panel writer paints (paint_arrowhead, 'arrow' option of
    visualize_cytoplasmic_channel_with_nucleus_panels), white in all three panels: of the pure-white objects of
    arrowhead size (tp_arrow_candidates), the one nearest near = (row, col), the writer's stored position
    (montage session ruling (b), 2026-12-20, after the largest white object was a saturated patch on 3 GaB1 cells).
    SystemExit if there is none, or a second one lies within TP_ARROW_AMBIG_PX of near. Returns (row0, row1, col0,
    col1) of the arrowhead plus the point it targets, clear_px beyond its tip in the direction it points (the
    writer's clearance, a_off voxels); arrowhead box (r0, r1, c0, c1); target (row, col)."""
    import numpy as np
    c = tp_arrow_candidates(a, pw, near)
    if not c:
        raise SystemExit(f"[STOP] no pure-white object of arrowhead size ({TP_ARROW_ROWS} rows x {TP_ARROW_COLS} "
                         f"columns)")
    if len(c) > 1 and c[1][0] <= TP_ARROW_AMBIG_PX:
        raise SystemExit(f"[STOP] two arrowhead-sized pure-white objects within {TP_ARROW_AMBIG_PX} px of the stored "
                         f"position ({c[0][0]:.1f} and {c[1][0]:.1f} px)")
    _, ys, xs = c[0]
    r0, r1 = ys.min(), ys.max()
    wide0, wide1 = (np.ptp(xs[ys == r0]), np.ptp(xs[ys == r1]))
    down = wide0 > wide1                                  # wide end on top: points down, the target is below
    tip = r1 if down else r0
    tc = xs[ys == tip].mean()
    tr = tip + clear_px if down else tip - clear_px
    return min(r0, tr), max(r1, tr), min(xs.min(), tc), max(xs.max(), tc), (r0, r1, xs.min(), xs.max()), (tr, tc)


def tp_tile(path, whole=False, grow_low=None, arrow_points=None, exclude=None, include=None, n_panels=3,
            crop_signal=False, crop_also=None, bar_h=6):
    """The per-cell DNA | mark | merge image cut to one window around its nucleus (FF 2026-12-19: the cells were
    far too small): the DNA-panel objects (smoothed, thresholded at 25% of its robust max, holes filled, specks
    dropped), their bounding box plus 1.5 μm, the same window on all three panels. Display cropping only, at
    native pixels (no resize, so the physical scale holds); marker signal outside the window is cut. Panels
    rejoined with an 8 px gap and a 104 px (5 μm) bar under the DNA panel. whole=True: no window, each panel as
    the pipeline wrote it (its whole-cell crop).
    grow_low (a marker's "tp_grow_low", default None = off; montage session 2026-12-20, H3K27ac only, after a dim
    nuclear lobe was cut off): then widen the window one side at a time, one pixel per step, until no edge row or
    column holds a smoothed DNA pixel above grow_low x the robust max. The window only grows; no pixel value
    changes. Prints the pixels added per side.
    arrow_points (default None = off; montage session 2026-12-20, centrosome x-y example): the image carries the
    writer's arrowhead (tp_arrow_box, found near the first point); the window then also grows to hold the arrowhead and every (row, col) point
    given (panel pixels, 0-based; the writer's stored centrosome position) plus the same 1.5 μm margin. Cropping
    only; prints the pixels added per side.
    exclude (default None = the fixed lower-right corner below; montage session 2026-12-20, centrosome slice decks):
    [(y0, y1, x0, x1)] DNA-panel boxes zeroed for detection in place of that corner (the writer's label, placed from
    its code by the caller), so they neither count as DNA objects nor pull a grow_low window. Detection only.
    include (default None = off; montage session 2026-12-20, label ruling (a)): [(y0, y1, x0, x1)] DNA-panel boxes
    (the writer's label, placed from its code by the caller); a box the final window already overlaps but does not
    hold is taken in whole by growing the window on that side (no margin, up to the image edge); a box the window
    does not overlap never pulls it. Cropping only; prints the boxes taken in.
    n_panels (default 3; montage session 2026-12-20, the four-panel spots example): the image holds n_panels equal
    panels side by side, all cut through the same window; detection (DNA, arrowhead) uses the first panels as for 3.
    crop_signal (default False = off; --crop-signal, montage session 2026-12-21 ruling b, 12/19 MT; also a marker's
    tp_crop_signal, 12/19 H3K27me3, where it replaces the DNA-object window): the panels are cut to one box in place
    of the whole panel (or the DNA window): every pixel above TS_LEVEL (15) in any channel of any
    panel, with the DNA panel's id corner (cmp.XY_ID_BOX, 60 x 50 px, lower right: the pipeline's cell-id digit)
    blanked for detection only, plus round(1.5 μm x TP_PPU) = 31 px, clipped to the panel. Same box on every panel;
    crop only. If the box reaches the corner the digit shows. out.info["tp_signal"] = the signal box (rows y0:y1,
    cols x0:x1, panel px, before the margin).
    crop_also (default None; with crop_signal, --pair, montage session 2026-12-21): the path of the cell's twin image
    (its fixed-contrast or per-cell image, same size): its signal counts too (same rule), so the fixed slide and its
    per-cell twin get the same box and neither has signal outside it.
    bar_h (default 6 = the bar as always drawn; montage session 2026-12-22, decks 7-9 XY three-panel slides: "about
    5 px tall on the 1920-px export"): the bar's height in native px; any other value is centred in the same
    26 px foot (at most 22 px), so the strip's size, and with it the slide layout, does not change."""
    import numpy as np
    from PIL import Image, ImageDraw, ImageFilter
    from scipy import ndimage
    im = Image.open(long_path(path)).convert("RGB")
    a = np.asarray(im)
    pw = a.shape[1] // n_panels
    # No pixel of any panel is altered (montage session 2026-12-19, after FF's crop-review precedent): the
    # pipeline's small cell-id digit stays visible where the window reaches the DNA panel's lower-right corner.
    dna = np.asarray(im.crop((0, 0, pw, a.shape[0])).convert("L").filter(ImageFilter.GaussianBlur(3)),
                     dtype=float)
    if exclude is None:
        dna[-20:, -60:] = 0                               # detection only: the corner with the pipeline's id text
    else:
        for ey0, ey1, ex0, ex1 in exclude:
            dna[max(ey0, 0):max(ey1, 0), max(ex0, 0):max(ex1, 0)] = 0
    hi = np.percentile(dna, 99.5)
    mask = ndimage.binary_fill_holes(dna > 0.25 * hi)
    lab, n = ndimage.label(mask)
    if n == 0:
        raise SystemExit(f"[ERROR] {path}: no DNA object found")
    # Every object at least 2% of the largest (dim lobes kept; noise specks, all under 1%, dropped). The object at
    # the image centre alone cut nuclei whose centre pixel fell in a dim lobe down to a speck (2026-12-19).
    areas = ndimage.sum(mask, lab, range(1, n + 1))
    keep = 1 + np.nonzero(areas >= 0.02 * areas.max())[0]
    ys, xs = np.nonzero(np.isin(lab, keep))
    m = round(1.5 * TP_PPU)
    y0, y1 = max(ys.min() - m, 0), min(ys.max() + m + 1, a.shape[0])
    x0, x1 = max(xs.min() - m, 0), min(xs.max() + m + 1, pw)
    if grow_low is not None and not whole:
        low = dna > grow_low * hi
        g0 = (x0, x1, y0, y1)
        grew = True
        while grew:
            grew = False
            if x0 > 0 and low[y0:y1, x0].any():
                x0, grew = x0 - 1, True
            if x1 < pw and low[y0:y1, x1 - 1].any():
                x1, grew = x1 + 1, True
            if y0 > 0 and low[y0, x0:x1].any():
                y0, grew = y0 - 1, True
            if y1 < a.shape[0] and low[y1 - 1, x0:x1].any():
                y1, grew = y1 + 1, True
        print(f"[window] {Path(path).parent.parent.name} {Path(path).name}: px added left {g0[0] - x0}, right "
              f"{x1 - g0[1]}, top {g0[2] - y0}, bottom {y1 - g0[3]} (grown until no edge holds DNA above {grow_low:.0%})")
    if arrow_points is not None and not whole:
        _, _, _, _, arr, _ = tp_arrow_box(a, pw, 0, arrow_points[0])   # the first point: the stored position
        r0, r1 = min([arr[0]] + [r for r, _ in arrow_points]), max([arr[1]] + [r for r, _ in arrow_points])
        c0, c1 = min([arr[2]] + [c for _, c in arrow_points]), max([arr[3]] + [c for _, c in arrow_points])
        g0 = (x0, x1, y0, y1)
        y0, y1 = max(min(y0, int(r0) - m), 0), min(max(y1, int(np.ceil(r1)) + m + 1), a.shape[0])
        x0, x1 = max(min(x0, int(c0) - m), 0), min(max(x1, int(np.ceil(c1)) + m + 1), pw)
        print(f"[window] {Path(path).name}: arrowhead rows {arr[0]}-{arr[1]}, cols {arr[2]}-{arr[3]}, points "
              f"{[(round(r, 1), round(c, 1)) for r, c in arrow_points]} (panel px); px added left {g0[0] - x0}, right {x1 - g0[1]}, "
              f"top {g0[2] - y0}, bottom {y1 - g0[3]}; window rows {y0}-{y1 - 1}, cols {x0}-{x1 - 1}")
    gap, foot = 8, 26
    bar = round(5 * TP_PPU)
    if include is not None and not whole:
        for iy0, iy1, ix0, ix1 in include:
            wx1 = min(x0 + max(x1 - x0, bar + 4), pw)                  # the window as drawn (bar-wide minimum)
            over = not (iy1 <= y0 or iy0 >= y1 or ix1 <= x0 or ix0 >= wx1)
            held = iy0 >= y0 and iy1 <= y1 and ix0 >= x0 and ix1 <= wx1
            if over and not held:
                g0 = (x0, x1, y0, y1)
                y0, y1 = max(min(y0, iy0), 0), min(max(y1, iy1), a.shape[0])
                x0, x1 = max(min(x0, ix0), 0), min(max(x1, ix1), pw)
                print(f"[label taken in] {Path(path).parent.parent.name} {Path(path).name}: box rows {iy0}-{iy1 - 1}, "
                      f"cols {ix0}-{ix1 - 1}; px added left {g0[0] - x0}, right {x1 - g0[1]}, top {g0[2] - y0}, "
                      f"bottom {y1 - g0[3]}")
    sig = None
    if crop_signal:   # callers pass it for whole_cell with --crop-signal, or a marker's tp_crop_signal
        import build_h3k27me3_10292026_compare_decks as cmp
        lit = np.zeros((a.shape[0], pw), bool)
        srcs = [a]
        if crop_also is not None:
            b2 = np.asarray(Image.open(long_path(crop_also)).convert("RGB"))
            if b2.shape != a.shape:
                raise SystemExit(f"[ERROR] {path}: {a.shape} but its twin {crop_also}: {b2.shape}; no common box")
            srcs.append(b2)
        for src in srcs:
            for q in range(n_panels):
                p = src[:, q * pw:(q + 1) * pw].max(axis=-1) > TS_LEVEL
                if q == 0:
                    p[a.shape[0] - cmp.XY_ID_BOX[1]:, pw - cmp.XY_ID_BOX[0]:] = False   # detection only: the id digit
                lit |= p
        ys, xs = np.nonzero(lit)
        if not len(xs):
            raise SystemExit(f"[ERROR] {path}: no pixel above {TS_LEVEL}; nothing to crop to")
        sig = (int(ys.min()), int(ys.max()) + 1, int(xs.min()), int(xs.max()) + 1)
        y0, y1 = max(sig[0] - m, 0), min(sig[1] + m, a.shape[0])
        x0, x1 = max(sig[2] - m, 0), min(sig[3] + m, pw)
        if x0 + max(x1 - x0, bar + 4) > pw:                   # the bar-wide minimum must stay inside the panel
            x0 = max(pw - max(x1 - x0, bar + 4), 0)
    elif whole:
        y0, y1, x0, x1 = 0, a.shape[0], 0, pw
    w = max(x1 - x0, bar + 4)
    out = Image.new("RGB", (n_panels * w + (n_panels - 1) * gap, (y1 - y0) + foot), (0, 0, 0))
    for q in range(n_panels):
        out.paste(im.crop((q * pw + x0, y0, q * pw + x0 + w, y1)), (q * (w + gap), 0))
    if bar_h == 6:
        yb = (y1 - y0) + foot - 14
    else:
        if not 1 <= bar_h <= foot - 4:
            raise SystemExit(f"[ERROR] bar_h {bar_h} px does not fit the {foot} px foot (1 to {foot - 4})")
        yb = (y1 - y0) + (foot - bar_h) // 2
    ImageDraw.Draw(out).rectangle([2, yb, 2 + bar - 1, yb + bar_h - 1], fill=(255, 255, 255))   # exactly bar px wide
    out.info["tp_window"] = (y0, y1, x0, x0 + w)      # panel px rows y0:y1, cols x0:x0+w (read by checks; not saved)
    if sig is not None:
        out.info["tp_signal"] = sig
    return out


def tp_legend(slide, chans, m):
    """Channel names in their merge colors, upper left on the second line (as the compare decks' legend)."""
    from pptx.util import Inches, Pt
    box = slide.shapes.add_textbox(Inches(m.MARGIN), Inches(0.55), Inches(m.CHAN_W), Inches(0.4))
    para = box.text_frame.paragraphs[0]
    for i, (nm, rgb) in enumerate(chans):
        run = para.add_run()
        run.text = nm if i == 0 else f"  {nm}"
        run.font.size = Pt(m.CHAN_FONT_PT)
        run.font.bold = True
        run.font.color.rgb = rgb


def tp_sym_w(text, pt, font):
    """Width in inches of text at pt whose first character (a symbol, then a space) is set in font (a file under
    C:/Windows/Fonts, e.g. seguisym.ttf) and the rest in bold Calibri; plain bold Calibri if font is None."""
    from PIL import ImageFont
    if not font:
        return tp_text_w(text, pt)
    return ImageFont.truetype(f"C:/Windows/Fonts/{font}", pt * 10).getlength(text[0]) / 10 / 72 + tp_text_w(text[1:], pt)


TP_SYM_FONTS = {"Segoe UI Symbol": "seguisym.ttf"}


def tp_extra_labels(panels, pw, gap, cx, m):
    """{panel index: label text} for the panels after Merge (index 3 on), each centred over its panel at 14 pt bold:
    one line if it clears the label left of it by 0.08 in (centres one pitch apart), else broken once at " (" onto
    two lines; SystemExit if it still does not clear, or runs past the slide's right margin."""
    out = {}
    pitch = pw + gap
    for q in range(3, len(panels)):
        prev = out.get(q - 1, panels[q - 1][0])
        wprev = max(tp_text_w(s) for s in prev.split("\n"))
        text = panels[q][0]
        for cand in (text, text.replace(" (", "\n(", 1)):
            wt = max(tp_text_w(s) for s in cand.split("\n"))
            right = cx + q * pitch + pw / 2 + wt / 2
            if (wprev + wt) / 2 + 0.08 <= pitch and right <= m.SLIDE_W - m.MARGIN:
                out[q] = cand
                break
        else:
            raise SystemExit(f"[STOP] panel label {text!r} does not fit over its panel (pitch {pitch:.2f} in) on one "
                             f"line or broken at ' ('; nothing built")
        print(f"[panel label] {out[q]!r}: {'two lines' if chr(10) in out[q] else 'one line'}, widest line "
              f"{max(tp_text_w(s) for s in out[q].split(chr(10))):.2f} in, pitch {pitch:.2f} in, right edge {right:.2f} in")
    return out


def tp_legend_right_w(items, pt):
    """Width in inches of tp_legend_right's text (items joined by two spaces), without the box's insets."""
    return (sum(tp_sym_w(t, pt, TP_SYM_FONTS.get(f) if f else None) for t, _, f in items)
            + (len(items) - 1) * tp_text_w("  ", pt))


def tp_legend_right(slide, items, m):
    """More legend entries in colored text, right-aligned on the legend line (tp_legend's line, its font): items
    [(text, rgb, symbol font or None)]; a symbol font sets the text's first character in that font."""
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Inches, Pt
    w = tp_legend_right_w(items, m.CHAN_FONT_PT) + 0.2       # + the box's 0.1 in insets
    box = slide.shapes.add_textbox(Inches(m.SLIDE_W - m.MARGIN - w), Inches(0.55), Inches(w), Inches(0.4))
    para = box.text_frame.paragraphs[0]
    para.alignment = PP_ALIGN.RIGHT
    for i, (text, rgb, font) in enumerate(items):
        parts = [(text[0], font), (text[1:], None)] if font else [(text, None)]
        if i:
            parts = [("  ", None)] + parts
        for s, fnt in parts:
            run = para.add_run()
            run.text = s
            run.font.size = Pt(m.CHAN_FONT_PT)
            run.font.bold = True
            run.font.color.rgb = rgb
            if fnt:
                run.font.name = fnt
    return box


def add_three_panel_slides(prs, marker, fam_suffixes=("_nuc_3p", "_nuc_3p_bz"), wells=None, prelim=True,
                           tile_root=None, cells=None, title_prefix=None, foot=None, dna_label="DNA", mark_rgb=None,
                           arrow_points=None, um_per_in=None, per_slide=None, windows_out=None, cell_upi=None,
                           cell_foot=None, cell_exclude=None, cell_include=None, extra_panels=None,
                           legend_right=None):
    """Append the three-panel slides of a 12/14 marker to prs: per family (deepest-invagination _3p, then
    broadest _3p_bz), per well in DEC14_MARKERS order, in cell-id order, 2 cells per slide (one per full-width row),
    every cell at the one scale TP_UM_PER_IN. A cell too tall or wide for a half-slide row gets a slide to itself
    at the same scale; cells too big for a full slide are listed and stop the build. Each cell id carries its
    "z NNN" (from the file name). Returns [(family, well, ids shown)].
    Defaults reproduce the single-channels decks. For one-off examples (montage session 2026-12-20, centrosome x-y
    slice): cells {well: {cell id: png}} in place of the pipeline's family folders (no deepest-slice notes);
    title_prefix the title prefix in place of DEC14_3P_TITLE ("{name}" filled); foot the footer in place of TP_FOOT; dna_label the
    DNA channel name; mark_rgb the marker channel's color (its merge color); arrow_points {(well, cell id): [(row, col)]}
    (see tp_tile); um_per_in the scale in place of TP_UM_PER_IN; per_slide cells per slide in place of
    TP_PER_SLIDE; windows_out a dict filled with {(well, cell id): (y0, y1, x0, x1)}, each tile's window.
    cell_upi {(well, cell id): μm/in} and cell_foot {(well, cell id): (footer, pt)} (montage session 2026-12-20,
    centrosome slice decks: named cells at their own scale, with their own footer on their own slide; per_slide 1
    only): defaults None = every cell at um_per_in under the one footer. cell_exclude {(well, cell id): boxes}: tp_tile's
    exclude per cell (default None = its fixed corner); cell_include likewise its include (default None = off).
    extra_panels [(label, rgb)] (default None = the three panels; montage session 2026-12-20, the four-panel spots
    example): panels the images hold right of Merge, each labelled over its panel; a label wider than its pitch beside
    the label left of it breaks once at " (" onto two lines, and stops the build if it still does not fit (or runs off
    the slide). legend_right [(text, rgb, font name or None)] (default None = none): more legend entries in colored
    text, right-aligned on the legend line; a text starting with a symbol and a space puts the symbol in its own run
    in that font (e.g. "Segoe UI Symbol" for a glyph Calibri lacks)."""
    import io
    import insert_noco_10262026_montage_slides as m
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Inches, Pt
    spec = DEC14_MARKERS[marker]
    name, mark = spec["name"], spec["mark"]
    # FF 2026-12-19 ("indicate that the centrosome was also there. it is not just nup153 etc"): the red channel is
    # the 488 channel, centrin plus the antibody
    mark_label = tp_mark_label(spec)
    mrgb = mark_rgb or (RGBColor(*spec["mark_rgb"]) if "mark_rgb" in spec else m.RED)
    chans = [(dna_label, m.CYAN), (mark_label, mrgb)]
    panels = [(dna_label, m.CYAN), (mark_label, mrgb), ("Merge", m.WHITE)] + list(extra_panels or [])
    npan = len(panels)
    upi = um_per_in or TP_UM_PER_IN
    nps = per_slide or spec.get("tp_per_slide") or TP_PER_SLIDE   # tp_per_slide: a marker's own (12/19 H3K27me3: 1)
    ppi = upi * TP_PPU                               # tile px per slide inch, the same for every cell
    tile_w = m.SLIDE_W - 2 * m.MARGIN - TP_ID_W
    row_h = (TP_BOTTOM - TP_TOP) / nps - TP_ROW_GAP
    full_h = TP_BOTTOM - TP_TOP
    shown = []
    cell_upi, cell_foot = cell_upi or {}, cell_foot or {}
    if (cell_upi or cell_foot) and nps != 1:
        raise SystemExit("[ERROR] cell_upi / cell_foot need one cell per slide")
    title_boxes, dropped = [], []        # tp_title_drop_all: every title box, and the families that dropped the phrase
    for suf in fam_suffixes:
        fam = mark + suf
        allw = cells if cells else {w: tp_cells(w, fam, tile_root) for _, w in spec["wells"]
                                    if os.path.isdir(long_path(Path(DEC14_ROOT) / DEC14_PROG / w))}
        title0 = (title_prefix or DEC14_3P_TITLE[suf]).format(name=name)
        n_own = 0
        # --pair (DEC14_PAIR, off by default): this family's fixed-contrast images, {well: {cell id: png}}
        pair = DEC14_PAIR.get(suf) if not cells else None
        fixw = {}
        if pair:
            for w in allw:
                try:
                    fixw[w] = tp_cells(w, pair["fam"], tile_root)
                except (OSError, SystemExit) as e:
                    print(f"[pair] {fam} {w}: no {pair['fam']} images ({str(e).strip()[:120]}); per-cell slides only")
            if not fixw:
                print(f"[pair] {fam}: no fixed-contrast images in any well; per-cell slides only")
        fam_pages, too_big = [], []
        # whole_cell (NFAT): one cell per slide, id and z in a row above the tile, no id column (montage session
        # 2026-12-19: one layout for the deck, so the widest cell fits at the common scale)
        whole = spec.get("whole_cell", False)
        tw = m.SLIDE_W - 2 * m.MARGIN if whole else tile_w
        fh = full_h - TP_ID_ROW if whole else full_h
        for label, well in spec["wells"]:
            if well not in allw or (wells and not well.startswith(tuple(wells))):
                continue
            tiles = {cid: tp_tile(pth, whole, spec.get("tp_grow_low"),
                                  None if arrow_points is None else arrow_points.get((well, cid), []),
                                  exclude=(cell_exclude or {}).get((well, cid)),
                                  include=(cell_include or {}).get((well, cid)), n_panels=npan,
                                  crop_signal=tp_crop_sig(spec) and not cells,
                                  crop_also=fixw.get(well, {}).get(cid) if DEC14_CROP_SIGNAL else None)
                     for cid, pth in allw[well].items()}
            notes = tp_not_deepest(well, allw[well]) if suf == "_nuc_3p" and not cells else {}
            ftiles = {}
            if well in fixw:
                for cid in tiles:
                    fp = fixw[well].get(cid)
                    if fp is None:
                        continue
                    if tp_z(fp) != tp_z(allw[well][cid]):
                        raise SystemExit(f"[ERROR] {pair['fam']} {well} cell {cid}: z {tp_z(fp)} but {fam} z "
                                         f"{tp_z(allw[well][cid])}; deck not built")
                    ftiles[cid] = tp_tile(fp, whole, spec.get("tp_grow_low"), None, n_panels=npan,
                                          crop_signal=tp_crop_sig(spec), crop_also=allw[well][cid] if DEC14_CROP_SIGNAL else None)
                    if DEC14_CROP_SIGNAL and ftiles[cid].info["tp_window"] != tiles[cid].info["tp_window"]:
                        raise SystemExit(f"[ERROR] {well} cell {cid}: fixed and per-cell crop boxes differ; deck not built")
                lack = sorted(set(tiles) - set(ftiles))
                more = sorted(set(fixw[well]) - set(tiles))
                print(f"[pair] {fam} {well}: {len(ftiles)} cell(s) paired with {pair['fam']}"
                      + (f"; per-cell only (no fixed image): {lack}" if lack else "")
                      + (f"; fixed image without a per-cell image, not shown: {more}" if more else ""))
            if windows_out is not None:
                windows_out.update({(well, cid): t.info["tp_window"] for cid, t in tiles.items()})
            if notes:
                print(f"[slice] {fam} {well}: {len(notes)} cell(s) not on the deepest-invagination slice")
            pages, page = [], []
            for cid, tile in tiles.items():
                cppi = cell_upi.get((well, cid), upi) * TP_PPU
                twid, thgt = tile.width, tile.height
                if cid in ftiles:                                # --pair: the page must hold both twins
                    twid, thgt = max(twid, ftiles[cid].width), max(thgt, ftiles[cid].height)
                if twid / cppi > tw or thgt / cppi > fh:
                    too_big.append(f"{fam} {well} cell {cid}: {twid / cppi:.2f} x {thgt / cppi:.2f} in "
                                   f"at {cppi / TP_PPU} μm/in, room {tw:.2f} x {fh:.2f} in")
                    continue
                if whole or thgt / cppi > row_h:                 # its own slide, same scale
                    if page:
                        pages.append(page)
                        page = []
                    pages.append([cid])
                    n_own += 1
                    continue
                page.append(cid)
                if len(page) == nps:
                    pages.append(page)
                    page = []
            if page:
                pages.append(page)
            fam_pages.append((label, well, tiles, notes, pages, ftiles))
        if too_big:
            raise SystemExit("[ERROR] cell(s) too big for a full slide at "
                             f"{upi} μm/in (or their own scale); deck not built:\n  " + "\n  ".join(too_big))
        tail = ", PRELIMINARY" if prelim else ""
        if any(tp_text_w(f"{title0}{lab} {len(p)}/{len(p)}{tail}", 22) > TP_TITLE_W for lab, _, _, _, p, _ in fam_pages):
            title0 = title0.replace(", three panels", "")
            print(f"[three-panel] {fam}: ', three panels' dropped from the titles (one line at 22 pt)")
            dropped.append(fam)
        if pair:
            pchans = [(dna_label, m.CYAN), (f"{mark_label} per-cell contrast", mrgb)]
            fchans = [(dna_label, m.CYAN), (f"{mark_label} contrast {pair['lo']}\u2013{pair['hi']}", mrgb)]
            for ch in (pchans, fchans):
                lw = tp_text_w("  ".join(c for c, _ in ch), m.CHAN_FONT_PT)
                if lw > m.CHAN_W - 0.2:
                    print(f"[WARN] legend wider than its box ({lw:.2f} > {m.CHAN_W - 0.2:.2f} in): {ch}")
        for label, well, tiles, notes, pages, ftiles in fam_pages:
            for k, page in enumerate(pages, 1):
                title = f"{title0}{label} {k}/{len(pages)}{tail}"
                if tp_text_w(title, 22) > TP_TITLE_W:
                    print(f"[WARN] title wider than one line at 22 pt ({tp_text_w(title, 22):.2f} in): {title}")
                # --pair: the fixed-contrast slide, then its per-cell twin (same cells, same title); otherwise one slide
                if pair and all(c in ftiles for c in page):
                    variants = [(ftiles, fchans, TP_FIX_FOOT, pair["fam"]), (tiles, pchans, None, fam)]
                elif pair:
                    variants = [(tiles, pchans, None, fam)]
                else:
                    variants = [(tiles, chans, None, fam)]
                for vtiles, vchans, vfoot, vfam in variants:
                    slide = prs.slides.add_slide(prs.slide_layouts[6])
                    m.set_slide_background(slide, m.BLACK)
                    title_boxes.append(m.add_textbox(slide, title, m.MARGIN, 0.08, m.SLIDE_W - 2 * m.MARGIN, 0.45,
                                                     font_pt=22, color=m.WHITE, bold=True))
                    tp_legend(slide, vchans, m)
                    if legend_right:
                        tp_legend_right(slide, legend_right, m)
                    m.add_textbox(slide, label, m.MARGIN, 0.55, m.SLIDE_W - 2 * m.MARGIN, 0.4,
                                  font_pt=20, color=m.WHITE, bold=True)
                    for j, cid in enumerate(page):
                        tile = vtiles[cid]
                        ppi = cell_upi.get((well, cid), upi) * TP_PPU    # = upi * TP_PPU unless cell_upi names the cell
                        w_in, h_in = tile.width / ppi, tile.height / ppi
                        cx = m.MARGIN + (m.SLIDE_W - 2 * m.MARGIN - w_in) / 2 if whole else \
                            m.MARGIN + TP_ID_W + (tile_w - w_in) / 2      # centred in the full-width row
                        cy = TP_TOP + TP_ID_ROW if whole else TP_TOP + j * (row_h + TP_ROW_GAP)
                        pw = (w_in - (npan - 1) * 8 / ppi) / npan
                        xlabels = tp_extra_labels(panels, pw, 8 / ppi, cx, m)   # {} without extra panels
                        if not tp_label_fits(panels[1][0], pw + 8 / ppi) or any("\n" in s for s in xlabels.values()):
                            # The two-line marker label needs one more label line above the tile: move the tile down
                            # by that line (it still fits its row; checked), never into the heading or the row above.
                            if h_in + m.TILE_LABEL_H > (fh if len(page) == 1 else row_h):
                                raise SystemExit(f"[ERROR] {fam} {well} cell {cid}: no room for a two-line label")
                            cy += m.TILE_LABEL_H
                        if spec.get("tp_center") and (whole or len(page) == 1):
                            # (12/19 H3K27me3, montage session ruling 2026-12-21: a cell alone on its slide in the
                            # id-column layout is centered the same way; whole_cell slides always hold one cell)
                            # tp_center (montage session 2026-12-21, 12/19 MT: "Center the three-panel block in the free
                            # area below the legend"): the cell's block (id/z row, panel labels, tile; all placed from cy)
                            # moves down by half the gap under the tile, so the free band is split above and below it
                            cy += max(0.0, (TP_BOTTOM - (cy + h_in)) / 2)
                        buf = io.BytesIO()
                        tile.save(buf, "PNG")
                        buf.seek(0)
                        slide.shapes.add_picture(buf, Inches(cx), Inches(cy), Inches(w_in), Inches(h_in))
                        # Cell id, then its slice as the file name gives it (FF 2026-12-19: "the plane displayed must be
                        # indicated"), then "middle slice" for a _3p cell on the code's fallback slice
                        ylab = cy + h_in / 2 - 0.36
                        xlab = cx                                  # whole: a row above the panel labels
                        two_lab = not tp_label_fits(panels[1][0], (w_in - (npan - 1) * 8 / ppi) / npan + 8 / ppi)
                        for text, pt, hgt in [(str(cid), 18, 0.38), (f"z {tp_z(allw[well][cid]):03d}", 14, 0.3)] + \
                                ([(notes[cid].replace(" ", "\n"), 14, 0.5)] if notes.get(cid) else []):
                            if whole:
                                wb = max(tp_text_w(s, pt) for s in text.split("\n")) + 0.12
                                yb = cy - 0.24 - m.TILE_LABEL_H * two_lab - 0.38 + (0.38 - hgt if pt == 14 else 0)
                                box = m.add_textbox(slide, text, xlab, yb, wb, hgt, font_pt=pt, color=m.WHITE, bold=True)
                                xlab += wb + 0.08
                            else:
                                box = m.add_textbox(slide, text, cx - TP_ID_W, ylab, TP_ID_W, hgt, font_pt=pt,
                                                    color=m.WHITE, bold=True)
                                ylab += hgt
                            for para in box.text_frame.paragraphs:
                                para.alignment = PP_ALIGN.LEFT
                                for run in para.runs:
                                    run.font.size, run.font.bold, run.font.color.rgb = Pt(pt), True, m.WHITE
                        pw = (w_in - (npan - 1) * 8 / ppi) / npan
                        for q, (pname, rgb) in enumerate(panels):
                            lw = max(pw, tp_text_w(pname) + 0.1)      # one line, centred over its panel
                            two = q == 1 and not tp_label_fits(pname, pw + 8 / ppi)
                            if two:                                    # never shrink below 14 pt: break the line
                                pname = pname.replace(" + ", " +\n", 1)
                                lw = max(pw, max(tp_text_w(s) for s in pname.split("\n")) + 0.1)
                            if q >= 3:                                 # an extra panel: as tp_extra_labels laid it out
                                pname = xlabels[q]
                                two = "\n" in pname
                                lw = max(pw, max(tp_text_w(s) for s in pname.split("\n")) + 0.1)
                            h = m.TILE_LABEL_H * (2 if two else 1)
                            box = m.add_textbox(slide, pname, cx + q * (pw + 8 / ppi) + (pw - lw) / 2,
                                                cy - 0.24 - (h - m.TILE_LABEL_H), lw, h, font_pt=14, color=rgb, bold=True)
                            for para in box.text_frame.paragraphs:
                                para.alignment = PP_ALIGN.CENTER
                                for run in para.runs:
                                    run.font.size, run.font.bold, run.font.color.rgb = Pt(14), True, rgb
                    ftext, fpt = cell_foot.get((well, page[0]), (vfoot or foot or TP_FOOT, m.STRIP_FOOT_FONT_PT))
                    box = m.add_textbox(slide, ftext, m.MARGIN + 0.1,
                                        m.SLIDE_H - m.HULL_FOOT_H + 0.02, m.SLIDE_W - 2 * m.MARGIN - 0.2,
                                        m.HULL_FOOT_H - 0.05, font_pt=fpt, color=m.GRAY)
                    box.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
                    shown.append((vfam, well, page))
        print(f"[three-panel] {fam}: one scale, {upi} μm/in, 5 μm bar {5 / upi:.3f} in; "
              f"{n_own} cell(s) on a slide of their own"
              + "".join(f"; {w} cell {c} at {u} μm/in (bar {5 / u:.3f} in)" for (w, c), u in cell_upi.items()))
    if (spec.get("tp_title_drop_all") and dropped) or spec.get("tp_title_drop_all") == "always":
        # tp_title_drop_all (default False; montage session ruling b 2026-12-21, 12/19 H3K27me3): one title form in the
        # deck, so a phrase dropped for one family is dropped from every family's titles (text only). "always"
        # (director 2026-12-21, 12/19 H3K9me3: H3K27me3's final title form): dropped even when every title fits
        n = 0
        for box in title_boxes:
            for run in box.text_frame.paragraphs[0].runs:
                if ", three panels" in run.text:
                    run.text, n = run.text.replace(", three panels", ""), n + 1
        print(f"[three-panel] ', three panels' dropped from every family's titles ({n} more titles; "
              f"dropped first for {dropped})")
    return shown


# "All cells by well" from per-cell tiles (montage session 2026-12-19, FF's pick: "we always need colored text for
# the chanels. period. Also I want fewer per slide", "and black bg"): the sheets' content and order (side-view block,
# then top-view block, per well, cell-id order), placed from physical_scale_images/<family>/cells, 6 per slide (3
# columns x 2 rows), black slide, channel key in colored text, cell id as slide text, a 5 μm bar drawn on the slide
# under each tile. Each tile is the pipeline's file, unaltered (picture bytes = file bytes); its black margin is
# hidden with PowerPoint's picture crop. Top views (montage session ruling, 2026-12-19, "B, the fixed window"): every
# tile through one fixed window the size of a 6-per-slide slot at the marker's held scale, centered on the nucleus (the
# centre of the "conditions side by side" cut's box, i.e. its largest object; used only for centring), clipped to the
# file where the window runs past its edge; no level decides what shows. Side views: the side-by-side cut (ruling B).
# --crop-all: rule c (box around every above-level pixel, own-slide paging); --crop-cut: the cut for top views too.
# One physical scale per view per deck: the marker's held value, else the smallest μm per inch, in 0.5 steps, at
# which every cut tile of the marker's wells fits its slot (ts_scale).
TS_COLS, TS_ROWS = 3, 2
TS_TOP, TS_BOTTOM = 1.0, 7.05               # inches: below the key line, above the footer
TS_GAP_X, TS_GAP_Y = 0.15, 0.10
TS_ID_H = 0.30                              # cell id row above each tile (16 pt)
TS_BAR_GAP, TS_BAR_H = 0.08, 0.06           # bar under the cropped picture's lower-left corner
TS_FOOT = "Bars = 5 μm."


def ts_view(fam):
    return "top" if fam.endswith("_nuc_bz") else "side"


def ts_key(fam, name, m, spec=None):
    """The view, then the channel names in their image colors (dec14_families: side view actin yellow, 488 magenta;
    top view mark red, DNA cyan). spec (default None = the 12/14 key): a marker with its own mark_label / mark_rgb
    (12/19 MT) names its channel so on the top view; one with ts_side gets "Side view: " and its ts_side_key runs
    (SystemExit while that is None)."""
    from pptx.dml.color import RGBColor
    spec = spec or {}
    lab = tp_mark_label(spec) if "mark_label" in spec else TP_MARK_LABEL.format(name=name)
    rgb = RGBColor(*spec["mark_rgb"]) if "mark_rgb" in spec else m.RED
    if ts_view(fam) == "top":
        # ts_top_mark: the marker's own top-view channel text (btub: "MT per-cell contrast", montage session 2026-12-21)
        return [("Top view, broadest nuclear slice: ", m.WHITE), (spec.get("ts_top_mark", lab), rgb), ("  DNA", m.CYAN)]
    if spec.get("ts_side"):
        if not spec.get("ts_side_key"):
            raise SystemExit(f"[ERROR] {spec['ts_side']}: side-view key (ts_side_key) not chosen; deck not built")
        # ts_side_head: the marker's own head run (12/19 antibody marks: "Side view, per-cell contrast: ", key B)
        return [(spec.get("ts_side_head", "Side view: "), m.WHITE)] + [(t if i == 0 else f"  {t}", RGBColor(*c))
                                            for i, (t, c) in enumerate(spec["ts_side_key"])]
    return [("Side view: ", m.WHITE), ("Actin", m.YELLOW), (f"  {lab}", m.MAGENTA)]


def ts_fixed_key(runs, spec, lo, hi):
    """The --tile-pair fixed slide's key: the per-cell key (ts_key) with its one "per-cell contrast" run replaced by
    "<mark> contrast lo–hi" (same color, same leading spaces; October's MT_XY_FIXED form). SystemExit unless exactly
    one run says "per-cell contrast"."""
    hit = [i for i, (t, _) in enumerate(runs) if "per-cell contrast" in t]
    if len(hit) != 1:
        raise SystemExit(f"[ERROR] --tile-pair: the per-cell key {[t for t, _ in runs]} needs exactly one "
                         "'per-cell contrast' run to pair; deck not built")
    t, c = runs[hit[0]]
    pad = t[:len(t) - len(t.lstrip())]
    return runs[:hit[0]] + [(f"{pad}{tp_mark_label(spec)} contrast {lo}\u2013{hi}", c)] + runs[hit[0] + 1:]


def ts_fixed_boxes(fam, fam_boxes, pfam, tile_root=None):
    """{well: {cell id: (fixed path, size, box)}} for a --tile-pair view: each cell's fixed image (tile_cells of the
    fixed family) with its per-cell twin's box (fam_boxes, as ts_boxes gives). A well whose fixed folder is missing
    gives {} with a printed note; a fixed image whose size differs from its twin's -> SystemExit (the box would not
    apply). Top-view windows (TS_WIN) are copied to the fixed paths. fam: the per-cell family; pfam must be of the
    same view (ts_view), or SystemExit."""
    if ts_view(pfam) != ts_view(fam):
        raise SystemExit(f"[ERROR] --tile-pair: {pfam} is a {ts_view(pfam)}-view family (ts_view), {fam} a "
                         f"{ts_view(fam)}-view one; not paired; deck not built")
    out = {}
    for well, cells in fam_boxes.items():
        root = well_root(tile_root, well) if ts_view(pfam) == "top" else None
        d = Path(root or Path(DEC14_ROOT) / DEC14_PROG) / well / "physical_scale_images" / pfam / "cells"
        if not os.path.isdir(long_path(d)):
            print(f"[tile-pair] {well} {pfam}: no fixed images ({d}); per-cell slides only")
            out[well] = {}
            continue
        fixed = tile_cells(well, pfam, tile_root)
        out[well] = {}
        for cid, (pth, size, box) in cells.items():
            if cid not in fixed:
                continue
            with ts_open(fixed[cid]) as im:
                fsize = im.size
            if fsize != size:
                raise SystemExit(f"[ERROR] {well} cell {cid}: {pfam} image {fsize} px, per-cell twin {size} px; "
                                 "the per-cell box does not apply; deck not built")
            if str(pth) in TS_WIN:
                TS_WIN[str(fixed[cid])] = TS_WIN[str(pth)]
            out[well][cid] = (fixed[cid], fsize, box)
        miss = sorted(set(cells) - set(out[well]))
        if miss:
            print(f"[tile-pair] {well} {pfam}: no fixed image for cells {miss}; their pages per-cell only")
    return out


def tile_cells(well, fam, tile_root=None):
    """{cell id: path} of a family's per-cell images (Cell_<id>_<anything>.png), as tp_cells for any family.
    tile_root (--tile-root) applies to top-view families only; side views always come from the prog folder
    (2026-12-19: NFAT top views from the whole-cell-contrast re-render, side views from prog_fixed_cells)."""
    root = well_root(tile_root, well) if ts_view(fam) == "top" else None
    d = Path(root or Path(DEC14_ROOT) / DEC14_PROG) / well / "physical_scale_images" / fam / "cells"
    ids = {}
    try:
        names = sorted(os.listdir(long_path(d)))
    except OSError:
        names = []
    for f in names:
        mo = re.fullmatch(r"Cell_(\d+)_[^.]*\.png", f)
        if mo:
            ids.setdefault(int(mo.group(1)), []).append(d / f)
    dup = {k: v for k, v in ids.items() if len(v) != 1}
    if not ids or dup:
        raise SystemExit(f"[ERROR] {well} {fam}: not one image per cell in {d}: {len(ids)} ids, duplicates "
                         f"{sorted(dup)}; deck not built")
    ex = dec14_excluded(well)
    return {k: v[0] for k, v in sorted(ids.items()) if k not in ex}


def ts_slot():
    """(slot width, row height, tallest tile) in inches."""
    import insert_noco_10262026_montage_slides as m
    slot_w = (m.SLIDE_W - 2 * m.MARGIN - (TS_COLS - 1) * TS_GAP_X) / TS_COLS
    row_h = (TS_BOTTOM - TS_TOP - (TS_ROWS - 1) * TS_GAP_Y) / TS_ROWS
    return slot_w, row_h, row_h - TS_ID_H - TS_BAR_GAP - TS_BAR_H


def ts_locate(a0, t):
    """(x0, y0, x1, y1) of image t inside image a0 (both H x W x 3 uint8): where t's non-black pixels equal a0's
    (t may have black-filled spots that a0 does not). Exact; SystemExit if t is not found."""
    import numpy as np
    from scipy.signal import fftconvolve
    g0 = a0.astype(float).sum(axis=-1)
    gt = t.astype(float).sum(axis=-1)
    mask = (gt > 0).astype(float)
    h, w = gt.shape
    if (h, w) == g0.shape:
        y, x = 0, 0
    else:
        ssd = (fftconvolve(g0 ** 2, mask[::-1, ::-1], "valid") - 2 * fftconvolve(g0, (gt * mask)[::-1, ::-1], "valid")
               + (gt ** 2).sum())
        y, x = np.unravel_index(int(np.argmin(ssd)), ssd.shape)
    nz = gt > 0
    if not np.array_equal(a0[y:y + h, x:x + w][nz], t[nz]):
        raise SystemExit("[ERROR] ts_locate: the cut tile is not part of its source image")
    return int(x), int(y), int(x + w), int(y + h)


def ts_box(marker, fam, path, well, cid, prog_dir):
    """The content box (x0, y0, x1, y1 px of the pipeline file) that the "conditions side by side" builder
    (build_h3k27me3_10292026_compare_decks.py, owner "Standing go await instructions") cuts for this tile: its
    m.xy_tile call for top views, its m.xz_tile call (cut at the cell's actin bottom slice from the well's
    results.mat) for side views. Those functions return the cut image; ts_locate finds where it sits in the file.
    With TS_CROP "all" (rule c) the box then grows to every pixel above the cut's level (see below).
    prog_dir: the folder holding <well>/<results.mat>."""
    assert TS_LEVEL == __import__("build_h3k27me3_10292026_compare_decks").XY_BLOB_LEVEL
    import numpy as np
    import scipy.io as sio
    import build_h3k27me3_10292026_compare_decks as cmp
    m = cmp.m
    with ts_open(path) as im:
        a0 = np.asarray(im.convert("RGB"))
    if ts_view(fam) == "top":
        cut = m.xy_tile(Path(path), id_box=cmp.XY_ID_BOX, blob_level=cmp.XY_BLOB_LEVEL)
    else:
        key = (str(prog_dir), well)
        if key not in TS_BOTTOMS:
            mark = DEC14_MARKERS[marker]["mark"]
            res = DEC14_MARKERS[marker].get("results_mat", f"Jurkats_Noco_{mark}_20261214_results.mat")
            if DEC14_BOTTOM_FROM_CELLS and not os.path.exists(long_path(Path(prog_dir) / well / res)):
                TS_BOTTOMS[key] = {}
                recs = sorted(Path(prog_dir).joinpath(well, "cell_results").glob("run_*/cell_*.mat"))
                for f in recs:
                    rc_ = sio.loadmat(long_path(f), squeeze_me=True, struct_as_record=False)["results_this_cell"]
                    TS_BOTTOMS[key][int(rc_.cell_id)] = float(rc_.actin_bottom_slice_num)
                print(f"[bottom] {well}: no {res}; actin bottom slice from {len(recs)} per-cell records "
                      f"(cells {sorted(TS_BOTTOMS[key])})")
            else:
                r = sio.loadmat(long_path(Path(prog_dir) / well / res),
                                squeeze_me=True, variable_names=["cell_id", "actin_bottom_slice_num"])
                TS_BOTTOMS[key] = dict(zip(np.asarray(r["cell_id"]).ravel().astype(int).tolist(),
                                           np.asarray(r["actin_bottom_slice_num"], float).ravel().tolist()))
        bottom = TS_BOTTOMS[key].get(cid, float("nan"))
        if np.isnan(bottom):
            raise SystemExit(f"[ERROR] {well} cell {cid}: no actin bottom slice in results.mat; deck not built")
        cut = m.xz_tile(Path(path), bottom, None, cmp.XZ_MIN_BLOB, cmp.XZ_MIN_PEAK.get((well, cid), 0))
        if cut is None:
            raise SystemExit(f"[ERROR] {well} cell {cid}: xz_tile found no content; deck not built")
    box = ts_locate(a0, np.asarray(cut.convert("RGB")))
    if TS_CROP in ("cut", "window"):   # window: ts_boxes turns a top view's cut box into its window
        return box
    # Rule c (montage session, 2026-12-19: "nothing above level may be hidden"): the box around ALL pixels above the
    # cut's level, not only its largest blob (top views) or its blobs of XZ_MIN_BLOB px and more (side views); the
    # cut's own id blanking keeps the burned-in digit out; same 4 px pad; side views keep the cut's coverslip edge.
    a = a0.copy()
    if ts_view(fam) == "top":
        a[a.shape[0] - cmp.XY_ID_BOX[1]:, a.shape[1] - cmp.XY_ID_BOX[0]:] = 0
        y_end = a.shape[0]
    else:
        m.blank_xz_ids(a)
        y_end = box[3]                                  # the coverslip cut (xz_tile's y_cut)
    ys, xs = np.nonzero(a[:y_end].max(axis=-1) > TS_LEVEL)
    pad = 4
    x0, y0, x1 = max(0, xs.min() - pad), max(0, ys.min() - pad), min(a.shape[1], xs.max() + 1 + pad)
    y1 = min(a.shape[0], ys.max() + 1 + pad) if ts_view(fam) == "top" else y_end
    return int(x0), int(y0), int(x1), int(y1)


TS_CROP = "window"   # "window": top views through the fixed window (ts_window; montage session ruling 2026-12-19),
#                      side views the cut; "all": rule c (every above-level pixel kept, --crop-all); "cut": the
#                      side-by-side cut as is (ruling B; --crop-cut)
TS_WIN = {}       # {tile path: (X0, Y0, X1, Y1)} the unclipped window, in file px (may run past the file's edges)
TS_WIN_U = {}     # {family: μm per inch} the scale each top-view family's window was sized at
TS_WIN_PX = {}    # {family: (w, h) px} ts_top_window "all_signal": the window size (else ts_window_px of the scale)
TS_LEVEL = 15     # the cut's level: xy_tile's mask and XY_BLOB_LEVEL, xz_tile's mask (both 15)


TS_BOTTOMS = {}   # {(prog folder, well): {cell id: actin bottom slice}}, read once per well


def ts_open(path):
    from PIL import Image
    return Image.open(long_path(path))


def ts_boxes(marker, fam, wells, tile_root=None):
    """{well: {cell id: (path, (W, H), box)}} for a family; wells: [(label, well)]."""
    out = {}
    for _, well in wells:
        prog = Path(DEC14_ROOT) / DEC14_PROG
        cells = tile_cells(well, fam, tile_root)
        out[well] = {}
        for cid, pth in cells.items():
            with ts_open(pth) as im:
                size = im.size
            out[well][cid] = (pth, size, ts_box(marker, fam, pth, well, cid, prog))
    if TS_CROP == "window" and ts_view(fam) == "top":
        TS_WIN_U.pop(fam, None)
        TS_WIN_PX.pop(fam, None)
        if DEC14_MARKERS[marker].get("ts_top_window") == "all_signal":
            TS_WIN_U[fam], TS_WIN_PX[fam] = ts_all_signal_window(marker, fam, out)
        else:
            TS_WIN_U[fam] = ts_um_per_in(marker, fam, out)[0]   # held scale; else every cut box fits a slot
        if not DEC14_MARKERS[marker].get("ts_um_per_in", {}).get("top"):   # report only: the cut boxes that set it
            print(f"[tiles] {fam}: scale set by " + "; ".join(f"{w} cell {c} ({x1 - x0} x {y1 - y0} px, needs "
                  f"{n:.2f} μm/in)" for n, w, c, (x0, y0, x1, y1) in ts_need_top(out)))
        for per_well in out.values():
            for cid, (pth, size, box) in per_well.items():
                per_well[cid] = (pth, size, ts_window(pth, size, box, TS_WIN_U[fam], TS_WIN_PX.get(fam)))
    return out


def ts_signal_box(path):
    """A top-view file's box (x0, y0, x1, y1, exclusive) around every pixel above TS_LEVEL in any channel, with the
    burned-in id corner (cmp.XY_ID_BOX) blanked, as rule c's box (ts_box) without its pad. None if no pixel is above."""
    import numpy as np
    import build_h3k27me3_10292026_compare_decks as cmp
    with ts_open(path) as im:
        a = np.asarray(im.convert("RGB")).copy()
    a[a.shape[0] - cmp.XY_ID_BOX[1]:, a.shape[1] - cmp.XY_ID_BOX[0]:] = 0
    ys, xs = np.nonzero(a.max(axis=-1) > TS_LEVEL)
    if not len(xs):
        return None
    return int(xs.min()), int(ys.min()), int(xs.max()) + 1, int(ys.max()) + 1


def ts_all_signal_window(marker, fam, out):
    """ts_top_window "all_signal": (μm per inch, (w, h) px) for a top-view family over out ({well: {id: (path, size,
    cut box)}}): the smallest window, centered on each cell's cut box as ts_window centers it, that holds each cell's
    ts_signal_box; the scale is the smallest 0.5 step at which it fits a slot. Prints the size, the cells that set
    each side, and how many cells had above-level signal outside the window the cut boxes alone would give."""
    import math
    slot_w, _, tile_h = ts_slot()
    half_w, half_h, sig = [], [], {}
    for w, per_well in out.items():
        for cid, (pth, size, cut) in per_well.items():
            sb = ts_signal_box(pth)
            sig[(w, cid)] = sb
            if sb is None:
                continue
            cx, cy = (cut[0] + cut[2]) / 2, (cut[1] + cut[3]) / 2
            half_w.append((max(cx - sb[0], sb[2] - cx), w, cid))
            half_h.append((max(cy - sb[1], sb[3] - cy), w, cid))
    ww, wh = math.ceil(2 * max(half_w)[0]), math.ceil(2 * max(half_h)[0])
    u = math.ceil(max(ww / TP_PPU / slot_w, wh / TP_PPU / tile_h) * 2) / 2
    u_old = ts_scale(out)                     # the window the cut boxes alone set (12/14 rule)
    ow, oh = ts_window_px(u_old)
    outside = []
    for (w, cid), sb in sig.items():
        if sb is None:
            continue
        pth, size, cut = out[w][cid]
        cx, cy = (cut[0] + cut[2]) / 2, (cut[1] + cut[3]) / 2
        X0, Y0 = int(round(cx - ow / 2)), int(round(cy - oh / 2))
        if sb[0] < X0 or sb[1] < Y0 or sb[2] > X0 + ow or sb[3] > Y0 + oh:
            outside.append((w[:4], cid))
    top = lambda lst: "; ".join(f"{w[:4]} cell {c} ({2 * h:.0f} px)" for h, w, c in sorted(lst, reverse=True)[:3])
    print(f"[tiles] {fam}: all-signal window {ww} x {wh} px = {ww / TP_PPU:.1f} x {wh / TP_PPU:.1f} μm (level > "
          f"{TS_LEVEL}, id corner blanked), {u} μm/in; width set by {top(half_w)}; height set by {top(half_h)}; "
          f"{len(outside)} of {len(sig)} cells had above-level signal outside the cut-box window ({ow} x {oh} px at "
          f"{u_old} μm/in): {outside}; cells with no pixel above level: {[k for k, v in sig.items() if v is None]}")
    return u, (ww, wh)


def ts_window_px(u):
    """(width, height) in file px of the fixed window: one 6-per-slide slot at u μm per slide inch."""
    slot_w, _, tile_h = ts_slot()
    return int(slot_w * u * TP_PPU), int(tile_h * u * TP_PPU)


def ts_window(pth, size, cut, u, win_px=None):
    """The fixed window (montage session ruling, 2026-12-19) for one top-view tile: ts_window_px(u), centered on the
    centre of the cut's box (its largest object, used only for centring). Returns the window clipped to the file
    (the part shown); the unclipped window goes to TS_WIN[pth] for placement."""
    ww, wh = win_px or ts_window_px(u)
    cx, cy = (cut[0] + cut[2]) / 2, (cut[1] + cut[3]) / 2
    X0, Y0 = int(round(cx - ww / 2)), int(round(cy - wh / 2))
    TS_WIN[str(pth)] = (X0, Y0, X0 + ww, Y0 + wh)
    W, H = size
    return max(0, X0), max(0, Y0), min(W, X0 + ww), min(H, Y0 + wh)


def ts_need_median(boxes):
    """Median over tiles of the μm per inch each tile alone needs to fit a slot (reported for markers without a held
    scale)."""
    import statistics
    slot_w, _, tile_h = ts_slot()
    return statistics.median(max((x1 - x0) / TP_PPU / slot_w, (y1 - y0) / TP_PPU / tile_h)
                             for per_well in boxes.values() for _, _, (x0, y0, x1, y1) in per_well.values())


def ts_need_top(boxes, n=3):
    """The n tiles that need the most μm per slide inch (the ones that set ts_scale): [(need, well, id, box)]."""
    slot_w, _, tile_h = ts_slot()
    need = [(max((x1 - x0) / TP_PPU / slot_w, (y1 - y0) / TP_PPU / tile_h), w, c, (x0, y0, x1, y1))
            for w, per_well in boxes.items() for c, (_, _, (x0, y0, x1, y1)) in per_well.items()]
    return sorted(need, reverse=True)[:n]


def ts_scale(boxes):
    """μm per slide inch for one view: the smallest multiple of 0.5 at which every cropped tile fits its slot."""
    import math
    slot_w, _, tile_h = ts_slot()
    need = max(max((x1 - x0) / TP_PPU / slot_w, (y1 - y0) / TP_PPU / tile_h)
               for per_well in boxes.values() for _, _, (x0, y0, x1, y1) in per_well.values())
    return math.ceil(need * 2) / 2


def ts_um_per_in(marker, fam, boxes):
    """(μm per slide inch, held?) for one view: the marker's held value (DEC14_MARKERS ts_um_per_in), else, for a
    marker without one, ts_scale over its tiles (every tile fits a slot), reported for the montage session to set."""
    held = DEC14_MARKERS[marker].get("ts_um_per_in", {}).get(ts_view(fam))
    if not held and TS_CROP == "window" and fam in TS_WIN_U:   # windows already sized: keep their scale
        return TS_WIN_U[fam], False
    return (held, True) if held else (ts_scale(boxes), False)


def ts_single_area():
    """(width, picture height) in inches a tile may take on its own slide: the slide between the margins, under the key
    line and id row, above the bar and the footer."""
    import insert_noco_10262026_montage_slides as m
    return m.SLIDE_W - 2 * m.MARGIN, TS_BOTTOM - TS_TOP - TS_ID_H - TS_BAR_GAP - TS_BAR_H


def ts_fits(box, ppi, w_in, h_in):
    x0, y0, x1, y1 = box
    return (x1 - x0) / ppi <= w_in + 1e-9 and (y1 - y0) / ppi <= h_in + 1e-9


def ts_pages(cells, ppi):
    """Pages of cell ids in id order (montage session ruling, 2026-12-19, option 2): up to 6 per page; a tile that does
    not fit a 6-per-slide slot at this scale gets a page of its own at its place in the order, so the pages around it
    may hold fewer. SystemExit if a tile does not fit even a whole slide (never rescaled)."""
    slot_w, _, tile_h = ts_slot()
    big_w, big_h = ts_single_area()
    per = TS_COLS * TS_ROWS
    pages, cur = [], []
    for cid, (pth, _, box) in cells.items():
        if ts_fits(box, ppi, slot_w, tile_h):
            cur.append(cid)
            if len(cur) == per:
                pages.append(cur)
                cur = []
            continue
        if not ts_fits(box, ppi, big_w, big_h):
            raise SystemExit(f"[ERROR] {pth}: cell {cid} does not fit a whole slide at {ppi / TP_PPU:g} μm/in "
                             f"({box[2] - box[0]} x {box[3] - box[1]} px); deck not built, not rescaled")
        if cur:
            pages.append(cur)
            cur = []
        pages.append([cid])
    if cur:
        pages.append(cur)
    return pages


def add_tile_slides(prs, marker, exp, prelim=True, tile_root=None):
    """Append the tile slides of a 12/14 marker's "all cells by well" deck to prs. The scale per view is set over
    all of the marker's analyzed wells, also when exp holds fewer (--wells). Returns [(family, well, ids)]."""
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Emu, Inches, Pt
    import insert_noco_10262026_montage_slides as m
    spec = DEC14_MARKERS[marker]
    name = spec["name"]
    if any(fam is None for fam, _ in exp["families"]):
        raise SystemExit(f"[ERROR] {marker}: side-view family (ts_side) not ruled yet for --exp {DEC14_EXP}; "
                         "deck not built")
    slot_w, row_h, tile_h = ts_slot()
    per = TS_COLS * TS_ROWS
    tail = ", PRELIMINARY" if prelim else ""
    all_wells = [(lab, w) for lab, w in spec["wells"] if os.path.isdir(long_path(Path(DEC14_ROOT) / DEC14_PROG / w))]
    scales, boxes = {}, {}
    for fam, _ in exp["families"]:
        boxes[fam] = ts_boxes(marker, fam, all_wells, tile_root)
        scales[fam], held = ts_um_per_in(marker, fam, boxes[fam])
        if not held:
            print(f"[tiles] {fam}: no held scale for {name}; {scales[fam]} μm/in fits every tile (median tile needs "
                  f"{ts_need_median(boxes[fam]):.1f}); for the montage session to set in DEC14_MARKERS ts_um_per_in")
            if TS_CROP != "window" or ts_view(fam) != "top":
                print(f"[tiles] {fam}: scale set by " + "; ".join(f"{w} cell {c} ({x1 - x0} x {y1 - y0} px, needs "
                      f"{n:.2f} μm/in)" for n, w, c, (x0, y0, x1, y1) in ts_need_top(boxes[fam])))
        for _, w in all_wells:
            print(f"[tiles] {fam} {w[:4]}: {next(iter(boxes[fam][w].values()))[0].parent}")
    fboxes = {}                                         # --tile-pair: {family: ts_fixed_boxes}
    for fam, _ in exp["families"]:
        pr = DEC14_TILE_PAIR.get(ts_view(fam))
        if pr:
            fboxes[fam] = ts_fixed_boxes(fam, boxes[fam], pr["fam"], tile_root)
            print(f"[tile-pair] {fam}: fixed {pr['fam']} ({pr['lo']}\u2013{pr['hi']}), "
                  f"{sum(map(len, fboxes[fam].values()))} fixed tiles; each reuses its per-cell twin's box, so the "
                  f"view's one scale ({scales[fam]} μm/in) counts them")
        elif DEC14_TILE_PAIR:
            print(f"[tile-pair] {fam}: no --tile-pair for the {ts_view(fam)} view; per-cell slides only")
    shown = []
    for fam, _ in exp["families"]:
        u = scales[fam]
        ppi = u * TP_PPU                                      # tile px per slide inch
        for label, well, _ in exp["wells"]:
            cells = boxes[fam][well]
            for page in ts_pages(cells, ppi):
                alone = len(page) == 1 and not ts_fits(cells[page[0]][2], ppi, slot_w, tile_h)
                fcells = fboxes.get(fam, {}).get(well)
                if fcells is not None and all(c in fcells for c in page):
                    pr = DEC14_TILE_PAIR[ts_view(fam)]
                    variants = [(fcells, ts_fixed_key(ts_key(fam, name, m, spec), spec, pr["lo"], pr["hi"]), pr["fam"]),
                                (cells, ts_key(fam, name, m, spec), fam)]
                else:
                    variants = [(cells, ts_key(fam, name, m, spec), fam)]
                for vcells, vkey, vfam in variants:
                    slide = prs.slides.add_slide(prs.slide_layouts[6])
                    m.set_slide_background(slide, m.BLACK)
                    # one cell on the page: "<condition>, cell 54, ..." (montage session ruling, 2026-12-19; the form of
                    # the one-cell-per-slide decks)
                    cells_txt = f"cell {page[0]}" if len(page) == 1 else f"cells {page[0]}–{page[-1]}"
                    m.add_textbox(slide, f"{label}, {cells_txt}{tail}", m.MARGIN, 0.08,
                                  m.SLIDE_W - 2 * m.MARGIN, 0.45, font_pt=22, color=m.WHITE, bold=True)
                    box = slide.shapes.add_textbox(Inches(m.MARGIN), Inches(0.55), Inches(m.SLIDE_W - 2 * m.MARGIN),
                                                   Inches(0.4))
                    para = box.text_frame.paragraphs[0]
                    for text, rgb in vkey:
                        run = para.add_run()
                        run.text = text
                        run.font.size, run.font.bold, run.font.color.rgb = Pt(m.CHAN_FONT_PT), True, rgb
                    for j, cid in enumerate(page):
                        r, c = divmod(j, TS_COLS)
                        pth, (W, H), (x0, y0, x1, y1) = vcells[cid]
                        w_in, h_in = (x1 - x0) / ppi, (y1 - y0) / ppi
                        if alone:                                 # an oversized tile: the whole slide area, same scale
                            area_w, area_h = ts_single_area()
                            x = m.MARGIN + (area_w - w_in) / 2
                            row_top, box_h = TS_TOP + TS_ID_H, area_h
                        else:
                            x = m.MARGIN + c * (slot_w + TS_GAP_X) + (slot_w - w_in) / 2
                            row_top, box_h = TS_TOP + r * (row_h + TS_GAP_Y) + TS_ID_H, tile_h
                        # side views: coverslips on one line (bottom-aligned); top views: centred in the slot
                        y = row_top + (box_h - h_in) if ts_view(fam) == "side" else row_top + (box_h - h_in) / 2
                        lx, ly, lh = x, y, h_in                   # where the id and bar go: the picture's box
                        win = TS_WIN.get(str(pth)) if TS_CROP == "window" and ts_view(fam) == "top" else None
                        if win:   # the fixed window, centered in the slot; a clipped picture keeps its place in it, so
                            X0, Y0, X1, Y1 = win                  # the nucleus centre sits at the slot centre; id and
                            lx = m.MARGIN + c * (slot_w + TS_GAP_X) + (slot_w - (X1 - X0) / ppi) / 2   # bar go at the
                            ly = row_top + (box_h - (Y1 - Y0) / ppi) / 2                                # window's edges,
                            lh = (Y1 - Y0) / ppi                                                        # level per row
                            x, y = lx + (x0 - X0) / ppi, ly + (y0 - Y0) / ppi
                        pic = slide.shapes.add_picture(long_path(pth), Inches(x), Inches(y))
                        pic.crop_left, pic.crop_right = x0 / W, 1 - x1 / W
                        pic.crop_top, pic.crop_bottom = y0 / H, 1 - y1 / H
                        pic.width, pic.height = Emu(round(w_in * 914400)), Emu(round(h_in * 914400))
                        idb = m.add_textbox(slide, str(cid), lx, ly - TS_ID_H, 1.0, TS_ID_H, font_pt=16, color=m.WHITE,
                                            bold=True)
                        idb.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
                        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(lx), Inches(ly + lh + TS_BAR_GAP),
                                                     Inches(5 / u), Inches(TS_BAR_H))
                        bar.fill.solid()
                        bar.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                        bar.line.fill.background()
                        bar.shadow.inherit = False
                    foot = m.add_textbox(slide, TS_FOOT, m.MARGIN + 0.1, m.SLIDE_H - m.HULL_FOOT_H + 0.02,
                                         m.SLIDE_W - 2 * m.MARGIN - 0.2, m.HULL_FOOT_H - 0.05,
                                         font_pt=m.STRIP_FOOT_FONT_PT, color=m.GRAY)
                    foot.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
                    shown.append((vfam, well, page))
        singles = [(w[:4], p[0]) for f, w, p in shown if f == fam and len(p) == 1
                   and not ts_fits(boxes[fam][w][p[0]][2], ppi, slot_w, tile_h)]
        src = ("held" if ts_view(fam) in DEC14_MARKERS[marker].get("ts_um_per_in", {})
               else f"fit over {len(boxes[fam])} well(s)")
        if TS_CROP == "window" and ts_view(fam) == "top":
            ww, wh = TS_WIN_PX.get(fam) or ts_window_px(u)
            print(f"[tiles] {fam}: fixed window {ww} x {wh} px = {ww / TP_PPU:.1f} x {wh / TP_PPU:.1f} μm, centered on "
                  f"the cut's box; {sum(1 for bw in boxes[fam].values() for p, (W, H), bx in bw.values() if bx != TS_WIN[str(p)])} "
                  f"tile(s) clipped at the file edge")
        print(f"[tiles] {fam}: one scale, {u} μm/in ({src}), 5 μm bar {5 / u:.3f} in; "
              f"{sum(1 for f, _, _ in shown if f == fam)} slides, {len(singles)} oversized-cell slides {singles}")
        if fam in fboxes:
            pf = DEC14_TILE_PAIR[ts_view(fam)]["fam"]
            print(f"[tile-pair] {fam}: {sum(1 for f, _, _ in shown if f == pf)} fixed slides ({pf}), each before "
                  "its per-cell twin")
    TS_SCALES.clear()
    TS_SCALES.update(scales)
    return shown


TS_SCALES = {}   # the last build's μm per inch per family (for the check script's report)


def build_tiles_deck(marker, exp, well_prefixes=None, prelim=True, tile_root=None):
    """The "<Marker>, all cells by well" deck from per-cell tiles: the template's title slide (title set as the
    sheet build sets it), then add_tile_slides. An existing deck is backed up first. Returns 0, or 1 from the
    title-slide check."""
    import shutil
    sys.path.insert(0, str(HERE.parent))
    sys.path.insert(0, str(HERE))
    from pptx import Presentation
    from ppt_image_inserter import backup_presentation, delete_slides, lint_presentation
    from batch_insert_images import set_title_slide_text
    out = Path(exp["out_dir"]) / exp["out"]
    if out.exists():
        backup_presentation(str(out), backup_base=str(out.parent / "backups"))
    shutil.copyfile(TEMPLATE, out)
    # Keep only the title slide; delete_slides also drops the template's 21 orphan slide parts, whose names new
    # slides would reuse (two slideN.xml in one zip; slide_utils, 2026-10-31). The deck was backed up above.
    delete_slides(str(out), range(1, len(Presentation(str(out)).slides)), backup=False)
    set_title_slide_text(str(out), exp["title"])
    prs = Presentation(str(out))
    shown = add_tile_slides(prs, marker, exp, prelim, tile_root)
    prs.save(str(out))
    print(f"[all cells, tiles] {len(shown)} slides after the title slide -> {out}")
    problems = lint_presentation(prs)
    print(f"Clean-text check: {len(problems)} problem(s)" + "".join(f"\n  {p}" for p in problems))
    rc = finish_title_slide(str(out), exp["title"])
    split_unapproved(str(out), exp)
    return rc


def split_unapproved(deck, exp):
    """Report only: the deck's unapproved lines split into (i) "<settled label>, cells a–b" titles, the form FF
    approved 2026-12-18 that the approved-text format cannot express, and (ii) everything else, listed."""
    sys.path.insert(0, str(HERE.parent))
    from pptx import Presentation
    from ppt_image_inserter.approved_text import deck_strings, is_approved, load_approved
    # no approved-text file yet (an --exp set): every line is listed as unapproved
    ok = load_approved(exp["approved_text"]) if exp["approved_text"] else {"exact": set(), "title_prefixes": set(), "title_labels": set()}
    labels = "|".join(re.escape(lab) for lab, _ in DEC14_MARKERS[exp["marker"]]["wells"])
    form = re.compile(rf"(?:{labels}), cells \d+–\d+")
    three = re.compile(rf"\S+ and DNA, (?:three panels, )?slice through deepest invagination, (?:{labels}) \d+/\d+"
                       rf"(?:, PRELIMINARY)?")
    three_bz = re.compile(rf"\S+ and DNA, (?:three panels, )?broadest slice, (?:{labels}) \d+/\d+(?:, PRELIMINARY)?")
    name = DEC14_MARKERS[exp["marker"]]["name"]
    lab = tp_mark_label(DEC14_MARKERS[exp["marker"]])
    tp_bits = {"DNA", name, "Merge", f"DNA  {name}", TP_FOOT, lab, f"DNA  {lab}", lab.replace(" + ", " +\n", 1),
               lab.split(" + ")[0] + " +"} | \
              {lab for lab, _ in DEC14_MARKERS[exp["marker"]]["wells"]}
    # Tile layout of "all cells by well" (montage session 2026-12-19): titles with the PRELIMINARY tail, key, footer
    tile_title = re.compile(rf"(?:{labels}), (?:cells \d+–\d+|cell \d+), PRELIMINARY")
    tp_bits |= {f"Side view: Actin  {lab}", f"Top view, broadest nuclear slice: {lab}  DNA", TS_FOOT}
    bad =[(where, t) for where, t in deck_strings(Presentation(deck)) if not is_approved(t, ok)]
    rest = [(where, t) for where, t in bad if not form.fullmatch(t)]
    # Legend lines that are approved except for the tail shortened to "PRELIMINARY" (montage session 2026-12-18)
    short = ", PRELIMINARY"
    tail = [(where, t) for where, t in rest
            if t.endswith(short) and is_approved(t + f": no figure review yet", ok)]
    # Three-panel titles (montage session 2026-12-19, for FF to confirm) and their legend
    tp = [(where, t) for where, t in rest if three.fullmatch(t)]
    tpb = [(where, t) for where, t in rest if three_bz.fullmatch(t)]
    ext = "FF-approved form" if exp["marker"] == "nup153" else "form by extension"
    tpl = [(where, t) for where, t in rest
           if t in tp_bits or t.isdigit() or re.fullmatch(r"z \d{3}", t) or t == "middle\nslice"]
    tt = [(where, t) for where, t in rest if tile_title.fullmatch(t)]
    other = [x for x in rest if x not in tail and x not in tp and x not in tpb and x not in tpl and x not in tt]
    if tt:
        print(f"Tile-layout titles (approved form + ', PRELIMINARY'): {len(tt)}")
    print(f"Unapproved {len(bad)}: {len(bad) - len(rest)} approved-form titles, {len(tail)} tail shortened to "
          f"PRELIMINARY (montage session, 2026-12-18), {len(tp)} three-panel titles ({ext}), {len(tpb)} three-panel "
          f"title, broadest slice (montage session ruling b), {len(tpl)} three-panel slide labels (channel names, cell ids, z, condition, footer), {len(other)} other")
    for where, t in other:
        print(f"  [OTHER] {where}: {t!r}")
    return len(bad), len(bad) - len(rest), other


def finish_title_slide(deck, title):
    """12/14 decks, after the build: clear slide 1's speaker notes (the template's talk notes; FF 2026-12-18:
    "clear speaker notes"), save, then check_title_slide. Notes on the other slides (image-source metadata)
    are left. Returns 0, or 1 with a [FAIL] line; the deck stays saved either way."""
    from pptx import Presentation
    try:
        prs = Presentation(deck)
        slide = prs.slides[0]
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip():
            slide.notes_slide.notes_text_frame.text = ""
            prs.save(deck)
            print("Slide 1 speaker notes cleared")
    except Exception as e:   # noqa: BLE001  report, never hide
        print(f"[FAIL] could not clear slide 1 notes of {deck}: {e}")
        return 1
    return check_title_slide(deck, title)


def check_tail_only(old_deck, new_deck, old_tail=PRELIM, new_tail=""):
    """After a --reviewed rebuild (FF 2026-12-18: no second reviewer pass): 0 if the decks differ only by the
    subtitle tail (", <old_tail>" dropped, or replaced by ", <new_tail>"), with the same pictures in the same
    order; else 1 and [FAIL] lines."""
    import hashlib
    from pptx import Presentation

    def content(deck):
        out = []
        for slide in Presentation(deck).slides:
            texts = [sh.text_frame.text for sh in slide.shapes if sh.has_text_frame]
            pics = [hashlib.md5(sh.image.blob).hexdigest() for sh in slide.shapes if sh.shape_type == 13]
            out.append((texts, pics))
        return out
    old, new = content(old_deck), content(new_deck)
    problems = []
    if len(old) != len(new):
        problems.append(f"slide count {len(old)} -> {len(new)}")
    for i, ((ot, op), (nt, np_)) in enumerate(zip(old, new), 1):
        if op != np_:
            problems.append(f"slide {i}: pictures differ")
        swap = f", {new_tail}" if new_tail else ""
        if [t.replace(f", {old_tail}", swap) for t in ot] != nt:
            problems.append(f"slide {i}: text differs beyond the tail: {ot!r} -> {nt!r}")
    for p in problems:
        print(f"[FAIL] reviewed rebuild of {Path(new_deck).name}: {p}")
    if not problems:
        print(f"Rebuild: only the PRELIMINARY tail changed ({len(new)} slides)")
    return 1 if problems else 0


def check_title_slide(deck, title):
    """1 (and a [FAIL] line per problem) unless slide 1 shows the deck's own title and has no speaker notes:
    batch_insert_images replaces the template's title only when the build had 0 errors, and the template's
    slide 1 carries talk notes."""
    from pptx import Presentation
    try:
        slide = Presentation(deck).slides[0]
        shown = slide.shapes.title.text_frame.text.strip()
        notes = slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide else ""
    except Exception as e:   # noqa: BLE001  report, never hide
        print(f"[FAIL] title slide of {deck} not readable: {e}")
        return 1
    rc = 0
    if shown != title:
        print(f"[FAIL] title slide of {Path(deck).name} shows {shown!r}, not {title!r}")
        rc = 1
    if notes:
        print(f"[FAIL] title slide of {Path(deck).name} still has speaker notes: {notes[:60]!r}")
        rc = 1
    if rc == 0:
        print(f"Title slide OK (no notes): {title}")
    return rc


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")   # μ in labels crashed prints on cp1252
    args = sys.argv[1:]
    export = "--export" in args
    reviewed = "--reviewed" in args   # 12/14: deck passed figure-reviewer; drop the PRELIMINARY tail
    stage = "--stage" in args         # 12/14: use relabeled stage sheets where complete (off by default)
    one_scale = "--one-scale" in args  # 12/14: example deck, one scale per view, own folder (off by default)
    sheets_only = "--sheets-only" in args   # 12/14: all-cells deck only, no single-channels deck
    sheets = "--sheets" in args             # 12/14: all-cells deck as the pipeline's 16-cell sheets (before 12/19 pm)
    for flag in ("--export", "--reviewed", "--stage", "--one-scale", "--sheets-only", "--sheets"):
        if flag in args:
            args.remove(flag)

    def take(flag):
        """Pop flag and its values (up to the next --flag); the values as tp_root_arg reads them."""
        if flag not in args:
            return None
        i = args.index(flag)
        j = next((k for k in range(i + 1, len(args)) if args[k].startswith("--")), len(args))
        vals = args[i + 1:j]
        del args[i:j]
        if not vals:
            sys.exit(f"[ERROR] {flag} needs <folder> or <well prefix>=<folder> ...")
        return tp_root_arg(vals)
    sheet_root = take("--sheet-root")   # 12/14: re-rendered montage sheets per well (see dec14_exp)
    tile_root = take("--tile-root")     # 12/14: re-rendered per-cell images per well (see tp_cells)
    for flag, mode in (("--crop-cut", "cut"), ("--crop-all", "all")):   # 12/14 tile layout: earlier crops (ts_box)
        if flag in args:
            args.remove(flag)
            TS_CROP = mode              # module level: sets the module's TS_CROP that ts_box reads
    args = dec14_path_args(args)   # 12/14: --prog-root, --out-dir
    prog_root, deck_dir = DEC14_PROG != PROG, DEC14_DECK_DIR
    prefixes = args[args.index("--wells") + 1:] if "--wells" in args else None
    which = args[0] if args and args[0] != "--wells" else "all"
    names = {"all": list(EXPS), "dec14": list(DEC14_MARKERS)}.get(which, [which])
    unknown = [n for n in names if n not in EXPS and n not in DEC14_MARKERS]
    if unknown:
        sys.exit(f"[ERROR] unknown deck {unknown}; use noco, cilio, all, dec14 or one of {list(DEC14_MARKERS)}")
    if reviewed and any(n in EXPS for n in names):
        sys.exit("[ERROR] --reviewed is for the 12/14 decks only")
    if (stage or one_scale) and any(n in EXPS for n in names):
        sys.exit("[ERROR] --stage and --one-scale are for the 12/14 decks only")
    if one_scale and reviewed:
        sys.exit("[ERROR] --one-scale builds an example deck; it does not take --reviewed")
    if (sheet_root or tile_root or sheets_only or prog_root or deck_dir or sheets) and any(n in EXPS for n in names):
        sys.exit("[ERROR] --sheet-root, --tile-root, --sheets-only, --sheets, --prog-root and --out-dir are for the "
                 "12/14 decks only")
    if deck_dir and len(names) > 1 and "{name}" not in deck_dir:
        sys.exit("[ERROR] --out-dir for several markers needs {name} in it")
    rcs = []
    for n in names:
        old_copy = None
        if reviewed:
            exp = dec14_exp(n, prefixes, stage)
            deck = Path(exp["out_dir"]) / exp["out"]
            if not deck.exists():
                sys.exit(f"[ERROR] --reviewed needs the reviewed deck on disk: {deck}")
            import shutil
            old_copy = Path(tempfile.mkdtemp()) / deck.name
            shutil.copy2(deck, old_copy)
        rcs.append(build(n, prefixes, reviewed, stage, one_scale, sheet_root, tile_root, sheets_only, sheets))
        if old_copy:
            rcs[-1] = max(rcs[-1], check_tail_only(old_copy, deck, exp.get("prelim", PRELIM)))
            os.remove(old_copy)
            os.rmdir(old_copy.parent)
        if export and rcs[-1] == 0 and n in DEC14_MARKERS:
            # Slide PNGs next to the data (build-decks skill): <root>/deck_png_<date>/<deck name>/
            from insert_channel_misalignment_slides import export_pngs
            exp = dec14_exp(n, prefixes, stage, one_scale)
            deck = Path(exp["out_dir"]) / exp["out"]
            export_pngs(deck, dec14_png_dir(deck))
            sc = single_channels_path(n)
            if DEC14_MARKERS[n].get("three_panel") and not one_scale and not sheets_only and sc.exists():
                export_pngs(sc, dec14_png_dir(sc))
    sys.exit(max(rcs))
