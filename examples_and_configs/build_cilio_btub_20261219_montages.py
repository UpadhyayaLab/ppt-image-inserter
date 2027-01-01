#!/usr/bin/env python
"""
Montage slides 3-8 of "CilioD, Jurkats, bTub, 20261219.pptx" (FF 2026-12-22, via the director): the 12/19
beta-tubulin wells, 7 min, MT in place of centrin, in the October layout. The October builders, parameterized:
- slides 3-4: as Noco slides 3 and 5 (insert_noco_10262026_montage_slides.build_compare_decks), MT fixed contrast,
  the windows of MT_fixedclim_contrast.csv (side view 10-3991, broadest slice 10-2551);
- slides 5-7: as CilioD slides 3-5 (the per-cell-contrast side views of build_h3k27me3_10292026_compare_decks
  add_slides, one page), Actin + MT, MT + DNA, Actin + DNA;
- slide 8: as CilioD slide 12 (build_synapse_deck).
12 kept cells per condition (PACK_SHELVES x PACK_PER_SHELF), cell-id order, kept = the compile's cell_tracing.csv.
Colors: params.actin_xz_colors of Jurkats_Cilio_bTub_20261219_dataset.m (actin yellow, MT magenta, DNA cyan).

Writes one part deck holding the 6 slides, for the builder to copy into the full deck.

Usage (base miniforge python):
    python examples_and_configs/build_cilio_btub_20261219_montages.py [--two-blocks]
--two-blocks: the two condition blocks side by side at full slide height (FF 2026-12-19, "Larger tiles, full slide",
build_h3k27me3_10292026_compare_decks.two_blocks for the 12/14 two-condition decks); same slides, cells and order.
Without it the October 2 x 2 grid, whose bottom row is empty with two conditions. Written to a "_two_blocks" file.

Cross-day deck (montage session 2026-12-22, FF: "tubulin DMSO 7 vs 12 min cross-day deck", "Two DMSO wells only",
"Same as the cilio bTub deck", "One common window"):
    python examples_and_configs/build_cilio_btub_20261219_montages.py --crossday-dmso [--slides 5-8]
        [--tracing <cell_tracing.csv>]
Two blocks, left Dec 19 GbA1 (DMSO 7 min), right Dec 20 GdA1 (DMSO 12 min), each well read from its own experiment
folder and results.mat; kept cells from --tracing (condition -> well by its replicate_folder; default the three-
condition cross-day compile). Titles without the date, headings on two rows (condition over date), the contrast
window as the italic footer on slides 3-4, no finding sentence. --slides 5-8 leaves out the two fixed-contrast slides.
The cilio bTub build above is unchanged without --crossday-dmso.

Ciliobrevin H3K27me3 deck, Dec 19 (montage session 2026-12-22, FF: "go on 1"):
    python examples_and_configs/build_cilio_btub_20261219_montages.py --h3k27me3
Three slides (deck slides 3, 4, 15), as October CilioD slides 5, 12 and 29: Nuclear flattening side view, Synapse,
H3K27me3 broadest slice; wells GbB1 (CD3 DMSO) and GbB4 (CD3 Cilio 50 μM), 7 min, kept cells from
results_compilation/H3K27me3_20261221; two blocks, headings and footers as the bTub deck, no finding sentence.

Deck 3 three-panel slides (director 2026-12-22, FF: "DNA, H3K27me3 and merge at both broadest and deepest invag slice"):
    python examples_and_configs/build_cilio_btub_20261219_montages.py --h3k27me3-3p
Six slides; titles "DNA, H3K27me3, merge: broadest slice, Dec 19 k/2" (and ": deepest invag. slice"); October CilioD slides 41-42's
layout (c.add_sample_slides, 6 cells per condition per slide, white cell id drawn by the deck) with the
H3K27me3_nuc_3p_bz tiles (DNA | H3K27me3 | merge at the broadest slice), each cut as on the 12/19 H3K27me3 single
channels deck (tp_tile crop_signal, with its 5 μm bar); first 12 kept cells per well, two blocks. Its own part file.
Montage session ruling (C), 2026-12-22, six slides in this order: broadest slice (H3K27me3_nuc_3p_bz) 1/2, 2/2; XY
slice at the deepest invagination (H3K27me3_nuc_3p), same form, 1/2, 2/2; then October 41-42's own code path with the
region "deepest" (c.side_view_samples: side-view tiles Cell_N_deepest_tile_*, arrowhead kept, white id and yellow
H3K27me3_S3_f025_rel from the 12/19 seed-depth table, slide 18's table), 1/2, 2/2.

Oct 29 ciliobrevin H3K27me3, the same XY three-panel slides (FF 2026-12-23, via the director: "add a few slides with the
single-channel + merge as we have in slides 25-28"; montage session: the three conditions of the source's slide 29):
    python examples_and_configs/build_cilio_btub_20261219_montages.py --h3k27me3-3p --oct29
Deck 3's four XY slides (broadest slice 1/2, 2/2; deepest invag. slice 1/2, 2/2), same functions and cut, pointed at
the 10/29 ciliobrevin H3K27me3 experiment (use_oct29: c.EXPS["cilio"] root, wells, results, compile), titles ", Oct 29";
no slice-through slides. Saved as OCT29_3P_OUT. Montage session ruling (b2), 2026-12-23: CD3 DMSO and CD3 Cilio 50μM
only, 4 cells per condition per slide in one column, 3 slides per family (titles 1/3, 2/3, 3/3), drawn at deck 3's scale
(OCT29_MIN_PPI: deck 3's PPI per family, forwarded to build_packed_deck as min_ppi); same first 12 kept cells.

Deck 4, H3K27me3 DMSO 7 vs 12 min (montage session 2026-12-22, FF: "ok on 1", "Same as the cilio H3K27me3 deck"):
    python examples_and_configs/build_cilio_btub_20261219_montages.py --h3k27me3-crossday [--three-panel]
        [--tracing <cell_tracing.csv>]
Deck 3's montage slides (Nuclear flattening, Synapse, H3K27me3 broadest slice), or with --three-panel its six
three-panel slides (four XY, two side views with the yellow number from H4_SD_CSV, the Dec 19 + Dec 20 seed-depth
table), for GbB1 (Dec 19, 7 min) and GdA2 (Dec 20, 12 min), each well from its own experiment folder and
results.mat, kept cells from the cross-day cell_tracing.csv (default H4_TRACING); deck B's two-day conventions: two-row
headings (condition over date), no date in the titles.

Deck 5, Dec 14 Noco H3K27me3, 7 and 12 min (montage session 2026-12-22, FF: "Both in one deck", "Marker montages as
October", "Flattening + synapse"; no centrin):
    python examples_and_configs/build_cilio_btub_20261219_montages.py --dec14-noco [--three-panel]
Four conditions (DMSO and Noco, 7 and 12 min) in October's 2 x 2 blocks, kept cells from the centexclnuc compile,
tiles from prog_fixed_cells_centexclnuc, titles with ", Dec 14", nothing centrosome-based. Montage part, 5 slides:
Nuclear flattening side view, Synapse, H3K27me3 and DNA side view 1/2, 2/2 (October Noco 43-44's strips), H3K27me3
broadest slice (October cut). --three-panel: part 2, 10 slides: the XY three-panel slides as deck 3, two conditions per
slide (FF: "Split by time point"), "...: broadest slice, Dec 14 1/4"-"4/4" then "...: deepest invag. slice" the same
(pages 1-2 = 7 min, 3-4 = 12 min); then the two "slice through Deepest Invag." slides (6 per condition, 2 x 2), yellow
H3K27me3_S3_f025_rel from D14_SD_CSV after checking it covers exactly the kept cells.

Deck 6, Dec 14 Noco Nup153, 7 and 12 min (montage session 2026-12-22, FF: "All four, one deck", "Same as deck 5",
"Nup153 in slide text only"):
    python examples_and_configs/build_cilio_btub_20261219_montages.py --dec14-nup153 [--three-panel [--sd <csv>]]
Deck 5's slides, layouts and checks with the NPC wells (GaA1, GaA3, GcA1, GcA3), the NPC centexclnuc compile and the
NPC tile families; "Nup153" for "H3K27me3" in titles, keys and footers (use_nup153). The slice-through slides need the
yellow numbers' table: by default the NPC_centexclnuc_20261223 study (use_nup153), or --sd <csv, relative to the
experiment folder>. The XY three-panel strips are cut to tp_tile's DNA-object window, not the signal box (TP_CROP_SIGNAL;
montage session 2026-12-22, provisional), saved as "..., v2.pptx".

Decks 7-9, Noco 5 μM wells (montage session 2026-12-22, FF: "also untreatedvs noco", "H3K9me3, cross-day vs untreated",
"H3K27ac, single well", "Same form as deck 5"):
    python examples_and_configs/build_cilio_btub_20261219_montages.py --dec14-set nfat|h3k27ac [--three-panel]
    python examples_and_configs/build_cilio_btub_20261219_montages.py --crossday-set nfat|h3k9me3 [--three-panel]
--dec14-set: deck 5's parts for deck 7 section A (NFAT, GaB2 7 min | GcB2 12 min) or deck 9 (H3K27ac, GcA2 12 min)
(D14_SETS: prog_fixed_cells, the marker's compile and per-day seed-depth study); the wells side by side, or one block
across the slide (use_blocks). --crossday-set: deck 4's parts for the NFAT untreated vs Noco deck (its own deck, no
", cross-day" suffix, its own parts folder) or deck 8 (H3K9me3), untreated Dec 19 vs Noco 5 μM Dec 14 (X_SETS). Every XY strip on the signal box.
--crossday-set ... --no-suffix --out-dir <folder> (2026-12-28): the same parts with titles without the set's suffix,
saved in <folder> (the NFAT untreated vs Noco deck, deck 8's titles).

--tracing <cell_tracing.csv> in every mode (montage session 2026-12-23): the kept cells from that file in place of the
mode's own compile, with the same well/condition check; --sd <csv> in --dec14-noco and --dec14-set as in
--dec14-nup153. Without them every mode reads what it read before.
"""

import functools
import re
import sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches

sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_h3k27me3_10292026_compare_decks as c  # noqa: E402
import build_noco_two_experiment_montages as b  # noqa: E402

from ppt_image_inserter.slide_utils import fast_image_lookup  # noqa: E402

m = c.m
XY_TILE = m.xy_tile
# Part files go to "parts" of the bTub folder (montage session 2026-12-22), never the deck folder itself.
OUT = Path(c.EXP19_OUT) / "parts" / "CilioD, Jurkats, bTub, montage slides 3-8, 20261219.pptx"
COMPILE = "results_compilation/bTub_20261221"
DATE = "Dec 19"
# October CilioD labels, with the time in the 12/14 decks' form ("CD3 DMSO 7 min", "H3K27me3, conditions side by
# side, 20261214.pptx"; FF 2026-12-22: "for sure indicate 7 min in the condition headings").
WELLS = [("GbA1_btub_dmso_7min_", "CD3 DMSO 7 min", "CD3_DMSO"),
         ("GbA2_btub_cilio_7min_", "CD3 Cilio 50μM 7 min", "CD3_Cilio")]
# Noco slides 3 and 5, treatment swapped. FF 2026-12-22: "exact contrast should not be mentioned in title. it can be
# in italics in corner": the window (prog_fixed_cells/MT_fixedclim_contrast.csv, ceiling_xz, _xy) is the slide's
# footer, italic, bottom left (montage session's reading, provisional), and the key reads "MT".
MT_XZ = ("MT_xz_nolines_fixedclim", "Cilio effects on MT, side view", [("MT", m.MAGENTA)])
MT_XY = ("MT_bz_fixedclim", "MT_nuc_bz", "Cilio effects on MT, broadest slice of nucleus", [("MT", m.MAGENTA)])
CONTRAST_FOOT = {MT_XZ[0]: "MT contrast 10–3991", MT_XY[0]: "MT contrast 10–2551"}
# FF 2026-12-22, slides 3 and 4: "Write in white text "Cilio D does not appear to impact MT levels."". White, upright,
# not bold, 18 pt (the condition headings' size), centered, on the footer's baseline (montage session, provisional).
STATEMENT = "Cilio D does not appear to impact MT levels."
STATEMENT_PT = m.HULL_LABEL_FONT_PT
# CilioD slides 3-5: October titles, MT in the centrin's place.
SIDE = [("actin_MT_xz_nolines", "Centrosome repositioning, side view", [("Actin", m.YELLOW), ("MT", m.MAGENTA)]),
        ("MT_nuc_xz", "Centrosome and nucleus, side view", [("MT", m.MAGENTA), ("DNA", m.CYAN)]),
        ("actin_nuc_xz_nolines", "Nuclear flattening, side view", [("Actin", m.YELLOW), ("DNA", m.CYAN)])]
ORDER = [MT_XZ[0], MT_XY[0]] + [f for f, _, _ in SIDE] + ["synapse"]

# Cross-day DMSO 7 vs 12 min deck (montage session 2026-12-22; titles and two-row headings provisional).
ROOT19 = Path(c.EXP19_ROOT)
ROOT20 = Path("L:/FF/Nucleus_centrosome/ciliobrevin_fixed/12202026_cilioTreatmentJurkats_")
X_OUT_DIR = Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_crossday_20261222/"
                 "bTub_DMSO_7_vs_12min/parts")
# Decks 2, 4, 7B, 8: the compile folder the deck's results and mesh slides read (montage session 2026-12-23).
X_TRACING = Path("L:/FF/Nucleus_centrosome/crossday_compilations/results_crossday_bTub_DMSO7_vs_DMSO12_20261222/"
                 "cell_tracing.csv")
# (well, heading: condition over date, experiment folder, results.mat)
X_WELLS = [("GbA1_btub_dmso_7min_", "CD3 DMSO 7 min\vDec 19", ROOT19, "Jurkats_Cilio_bTub_20261219_results.mat"),
           ("GdA1_btub_dmso_12min_", "CD3 DMSO 12 min\vDec 20", ROOT20, "Jurkats_Cilio_bTub_20261220_results.mat")]
X_MT_XZ = (MT_XZ[0], "MT at 7 vs 12 min, side view", MT_XZ[2])
X_MT_XY = (MT_XY[0], MT_XY[1], "MT at 7 vs 12 min, broadest slice of nucleus", MT_XY[3])
HEADING_LINE_IN = 0.30   # in, one more 18 pt line (18 pt x 1.2) for the second heading row
# Deck 4, H3K27me3 DMSO 7 vs 12 min (montage session 2026-12-22, FF: "ok on 1"; "Same as the cilio H3K27me3 deck"):
# deck 3's slides with deck B's two-day conventions (two-row headings, no date in titles).
H4_DIR = Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_crossday_20261222/"
              "H3K27me3_DMSO_7_vs_12min/parts")
H4_OUT = H4_DIR / "H3K27me3, DMSO, 7 vs 12 min, montage slides, 20261219 and 20261220.pptx"
H4_3P_OUT = H4_DIR / "H3K27me3, DMSO, 7 vs 12 min, three-panel slides, 20261219 and 20261220, v2.pptx"
# Deck 4's yellow number: the Dec 19 + Dec 20 seed-depth table (montage session 2026-12-22), keyed "<cond> (Dec NN)".
H4_SD_CSV = ("L:/FF/Nucleus_centrosome/crossday_compilations/tests/seed_depth_H3K27me3_DMSO7_vs_12_20261222/"
             "seed_depth/seed_depth_percell.csv")
H4_SD_COND = {"CD3 DMSO 7 min (Dec 19)": "CD3 DMSO 7 min\vDec 19", "CD3 DMSO 12 min (Dec 20)": "CD3 DMSO 12 min\vDec 20"}
H4_TRACING = Path("L:/FF/Nucleus_centrosome/crossday_compilations/"
                  "results_crossday_H3K27me3_DMSO_7_vs_12min_20261222/cell_tracing.csv")
H4_WELLS = [("GbB1_h3k27me3_dmso_7min_", "CD3 DMSO 7 min\vDec 19", ROOT19, "Jurkats_Cilio_H3K27me3_20261219_results.mat"),
            ("GdA2_h3k27me3_dmso_12min_", "CD3 DMSO 12 min\vDec 20", ROOT20, "Jurkats_Cilio_H3K27me3_20261220_results.mat")]

# Ciliobrevin H3K27me3 deck, Dec 19 (montage session 2026-12-22, FF: "go on 1"; montages "Nuclear flattening,
# Synapse, actin bottom slice, H3K27me3, broadest slice"): deck slides 3, 4 and 15, as October CilioD slides 5, 12
# and 29, in the bTub deck's two-block layout and headings. No centrin, no MT in these wells.
H_OUT = (Path(c.EXP19_DECKS) / "H3K27me3_20261219" / "parts"
         / "CilioD, Jurkats, H3K27me3, montage slides, 20261219.pptx")   # name agreed with the builder
H_ROOT = Path(c.EXP19_ROOT)
H_COMPILE = "results_compilation/H3K27me3_20261221"
H_RESULTS = "Jurkats_Cilio_H3K27me3_20261219_results.mat"
H_WELLS = [("GbB1_h3k27me3_dmso_7min_", "CD3 DMSO 7 min", "CD3_DMSO"),
           ("GbB4_h3k27me3_cilio_7min_", "CD3 Cilio 50μM 7 min", "CD3_Cilio50uM")]
# October slide 29 (c.XY_SLIDES; 12/19 colors as exp19_mark: H3K27me3 red, DNA cyan), October top-view cut
# (c.xy_tiles without a set name: largest blob above XY_BLOB_LEVEL, no 12/14 window).
H_XY = ("H3K27me3_nuc_bz", "H3K27me3, broadest slice of nucleus", [("H3K27me3", m.RED), ("DNA", m.CYAN)])
H_ORDER = ["actin_nuc_xz_nolines", "synapse", H_XY[0]]
# Three-panel slides (director 2026-12-22): family, title, footer. The broadest slice now; the deepest-invagination
# family waits on the montage session's choice of tiles.
H3P_OUT = H_OUT.with_name("CilioD, Jurkats, H3K27me3, three-panel slides, 20261219.pptx")
H3P_BZ = ("H3K27me3_nuc_3p_bz", "DNA, H3K27me3, merge: broadest slice",   # + ", Dec 19" (dated_slide); montage session 12/22
          "DNA, H3K27me3, merge. White = cell id. Per-cell contrast. Bars = 5 μm.")
H3P_DEEP = ("H3K27me3_nuc_3p", "DNA, H3K27me3, merge: deepest invag. slice",
            H3P_BZ[2])
H3P_SIDE_TITLE = "H3K27me3, slice through Deepest Invag."
assert c.SAMPLE_FOOT.count("Region Nadir") == 1
H3P_SIDE_FOOT = c.SAMPLE_FOOT.replace("Region Nadir", "Deepest Invag.")   # October's footer, that one swap
H3P_SIDE_TAG = "h3k_side_deepest"
H3P_ORDER = [H3P_BZ[0], H3P_DEEP[0], H3P_SIDE_TAG]
# The yellow number: slide 18's table (deck 3's seed-depth folder), its conditions named without "7 min".
H3P_SD_CSV = "tests/seed_depth_H3K27me3_20261221/seed_depth/seed_depth_percell_Dec_19,_2026.csv"
H3P_SD_METRIC = "H3K27me3_S3_f025_rel"
# The XY three-panel window: the signal box (tp_tile crop_signal, ruling b of 12/21, the 12/19 H3K27me3 cut), or for
# deck 6 the DNA-object window (montage session 2026-12-22, provisional: the dim Nup153 background outside the nucleus
# made the signal box most of the panel; FF 12/19: "the cells were far too small").
TP_CROP_SIGNAL = True
# XY three-panel bar height in native px (tp_tile bar_h; 6 = as always drawn). Decks 7-9 (montage session 2026-12-22:
# "about 5 px tall on the 1920-px export ... pick the native bar height per part"): set per part from its strips'
# export scale (5 μm bar = 24-26 px for NFAT, 34-37 px H3K9me3, 75-80 px H3K27ac on the 1920-px export).
TP_BAR_H = 6
H3P_SD_COND = {"CD3 DMSO": "CD3 DMSO 7 min", "CD3 Cilio 50\u00b5M": "CD3 Cilio 50μM 7 min"}   # table key: micro sign
OCT29_3P_OUT = Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Noco_CilioD_Dec2026_all_decks/"
                    "CilioD, Jurkats, 20261029, H3K27me3 single channels only.pptx")   # name: montage session 2026-12-23


OCT29_CONDITIONS = ("CD3 DMSO", "CD3 Cilio 50μM")              # ruling (b2): PLL DMSO not shown
OCT29_MIN_PPI = {"H3K27me3_nuc_3p_bz": 335.6, "H3K27me3_nuc_3p": 324.8}   # deck 3 3c5ef8ad slides 25-28, measured
MIN_PPI = {}        # {packed-deck tag: min_ppi} for use_two_blocks_fill; empty except --oct29
# --tracing <cell_tracing.csv> in the modes that read a fixed compile (configure, configure_h3k27me3, configure_dec14):
# the kept cells from that file, e.g. a recompile under a new folder name (montage session 2026-12-23). None: the
# mode's own compile, as before. The cross-day modes read --tracing themselves (configure_crossday).
TRACING = None
# Montage session 2026-12-23: backups of all-decks files go to the sibling folder, never a backups\ inside the deck folder.
OCT29_BACKUP_BASE = "K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Noco_CilioD_Dec2026_all_decks_backups"
BACKUP_BASE = None  # None: backups\ beside OUT (every other deck); --oct29: OCT29_BACKUP_BASE


def use_oct29() -> None:
    """Point deck 3's three-panel settings at the 10/29 ciliobrevin H3K27me3 experiment: c.EXPS["cilio"]'s root, wells
    and labels (all three, as the source deck's slide 29), results file and compile; date "Oct 29"."""
    global H_ROOT, H_WELLS, H_RESULTS, H_COMPILE, DATE, H3P_OUT
    e = c.EXPS["cilio"]
    H_ROOT, H_RESULTS, H_COMPILE = Path(e["root"]), e["results"], e["compile"]
    H_WELLS = [(w, lab, cond) for w, lab, cond, _ in e["wells"]]
    DATE = "Oct 29"
    H3P_OUT = OCT29_3P_OUT
    c.SIDE_PER_SLIDE, c.SAMPLE_SLIDES = 4, 3           # ruling (b2): 12 cells per well, 4 per slide, 3 slides
    MIN_PPI.update(OCT29_MIN_PPI)
    global BACKUP_BASE
    BACKUP_BASE = OCT29_BACKUP_BASE

# Deck 5, Dec 14 Noco H3K27me3, 7 and 12 min in one deck (montage session 2026-12-22, FF: "Both in one deck", "Marker
# montages as October", "Flattening + synapse", no centrin): four conditions in October's 2 x 2 blocks
# (build_packed_deck one_row=False, its default), nothing centrosome-based. Ruling: "build from
# results_compilation/H3K27me3_centexclnuc_20261220 and its tiles in prog_fixed_cells_centexclnuc"; yellow numbers
# from tests/seed_depth_20261220, S3 only. Names agreed with the builder (deck folder H3K27me3_noco_7_and_12min).
D14_ROOT = Path("L:/FF/Nucleus_centrosome/"
                "12142026_egfpCentrin2jurkats_nocoAndCilio_aCD3_7and12min_p561LP45_abAndCentrin488LP45_h405LP40_")
D14_PROG = "prog_fixed_cells_centexclnuc"
# FF's 28 exclusions (2026-12-23, director): the recompile and its study (were _20261220 and tests/seed_depth_20261220).
D14_COMPILE = "results_compilation/H3K27me3_centexclnuc_20261223"
D14_RESULTS = "Jurkats_Noco_H3K27me3_20261214_results.mat"
D14_DIR = Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_noco_cilio_20261214/"
               "H3K27me3_noco_7_and_12min/parts")
D14_OUT = D14_DIR / "Noco, Jurkats, H3K27me3, 7 and 12 min, montage slides, 20261214.pptx"
D14_3P_OUT = D14_DIR / "Noco, Jurkats, H3K27me3, 7 and 12 min, three-panel slides, 20261214.pptx"
D14_DATE = "Dec 14"
# (well, heading: October's Noco string plus the time (montage session ruling), compile condition)
D14_WELLS = [("GaB1_h3k27me3_control_7min_", "CD3 DMSO 7 min", "CD3_DMSO_7min"),
             ("GaB3_h3k27me3_noco10um_7min_", "CD3 Noco 10μM 7 min", "CD3_Noco10uM_7min"),
             ("GcB1_h3k27me3_control_12min_", "CD3 DMSO 12 min", "CD3_DMSO_12min"),
             ("GcB3_h3k27me3_noco10um_12min_", "CD3 Noco 10μM 12 min", "CD3_Noco10uM_12min")]
D14_SD_CSV = ("tests/seed_depth_H3K27me3_centexclnuc_20261223/seed_depth/"
              "seed_depth_percell_Dec_14,_2026.csv")   # relative to D14_ROOT
D14_SD_COND = {"DMSO 7 min": "CD3 DMSO 7 min", "Noco 7 min": "CD3 Noco 10μM 7 min",
               "DMSO 12 min": "CD3 DMSO 12 min", "Noco 12 min": "CD3 Noco 10μM 12 min"}
# October Noco 43-44 (c.add_slides, one page): DNA | H3K27me3 | merge strips of the H3K27me3 + DNA side view.
D14_SAMPLE_FOOT = f"Left to right: DNA, H3K27me3, merge. {c.CONTRAST_NOTE} Bars = 5 μm."
D14_ORDER = ["actin_nuc_xz_nolines", "synapse", c.H3K_XZ[0], H_XY[0]]
D14_XZ = c.H3K_XZ             # the mark + DNA side view family and title (add_mark_samples)
D14_MARK = {}                 # c.CURRENT additions (mark legend, side-view folder and tile name); none for H3K27me3

# Deck 6, Dec 14 Noco Nup153 (montage session 2026-12-22): deck 5 with the NPC wells, compile and tile families, and
# "Nup153" in place of "H3K27me3" in slide text (FF: "Nup153 in slide text only"; the figures stay as drawn). Tile
# colors checked 2026-12-22 (tests/deck6_nup153_inventory_20261222): NPC red, DNA cyan, as H3K27me3.
D6_DIR = Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_noco_cilio_20261214/"
              "Nup153_noco_7_and_12min/parts")
D6_WELLS = [("GaA1_nup153_control_7min_", "CD3 DMSO 7 min", "CD3_DMSO_7min"),
            ("GaA3_nup153_noco10um_7min_", "CD3 Noco 10μM 7 min", "CD3_Noco10uM_7min"),
            ("GcA1_nup153_control_12min_", "CD3 DMSO 12 min", "CD3_DMSO_12min"),
            ("GcA3_nup153_noco10um_12min_", "CD3 Noco 10μM 12 min", "CD3_Noco10uM_12min")]

# Deck 7 section A (NFAT) and deck 9 (H3K27ac), Dec 14 Noco 5 μM wells (montage session 2026-12-22, FF: "also untreatedvs
# noco", "H3K27ac, single well", "Same form as deck 5"): deck 5's slides from prog_fixed_cells and the marker's own
# compile (no centexclnuc for these wells), yellow numbers from its per-day seed-depth study, every XY strip on the
# signal box (FF: "Signal crop (whole cell, small)"). Fewer than four wells: blocks side by side (use_blocks).
PPT14 = Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_noco_cilio_20261214")
D14_SETS = {
    "nfat": {"mark": ("NFAT", "NFAT"), "out": PPT14 / "NFAT_noco5_7_and_12min" / "parts",
             "name": "Noco, Jurkats, NFAT, 7 and 12 min", "compile": "results_compilation/NFAT_20261223",   # FF's exclusions
             "results": "Jurkats_Noco_NFAT_20261214_results.mat",
             "wells": [("GaB2_nfat_noco5um_7min_", "CD3 Noco 5μM 7 min", "CD3_Noco5uM_7min"),
                       ("GcB2_nfat_noco5um_12min_", "CD3 Noco 5μM 12 min", "CD3_Noco5uM_12min")],
             "sd": "tests/seed_depth_NFAT_20261223/seed_depth/seed_depth_percell_Dec_14,_2026.csv", "bar_h": 22},
    "h3k27ac": {"mark": ("H3K27ac", "H3K27ac"), "out": PPT14 / "H3K27ac_noco5_12min" / "parts",
                "name": "Noco, Jurkats, H3K27ac, 12 min", "compile": "results_compilation/H3K27ac_20261223",   # FF's exclusions
                "results": "Jurkats_Noco_H3K27ac_20261214_results.mat",
                "wells": [("GcA2_h3k27ac_noco5um_12min_", "CD3 Noco 5μM 12 min", "CD3_Noco5uM_12min")],
                "sd": "tests/seed_depth_H3K27ac_20261223/seed_depth/seed_depth_percell_Dec_14,_2026.csv",
                "bar_h": 7}}
# The NFAT untreated vs Noco deck and deck 8 (H3K9me3): untreated Dec 19 vs Noco 5 μM Dec 14, 7 min, in deck 4's form
# (montage session 2026-12-22): two-row headings, untreated first; each set is its own deck, titles without a
# ", cross-day" suffix, written to its own parts folder; kept cells from the cross-day compile; yellow numbers from the cross-day study (its keys use the micro sign).
CXD = Path("L:/FF/Nucleus_centrosome/crossday_compilations")
X_SETS = {
    "nfat": {"mark": ("NFAT", "NFAT"), "suffix": None, "bar_h": 20,     # deck 10 (2026-12-28): deck 8's titles
             "out": Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_crossday_20261222/"
                         "NFAT_untreated_vs_noco5_7min/parts"),
             "name": "NFAT, untreated vs Noco, 7 min",
             "tracing": CXD / "results_crossday_NFAT_untreated_vs_noco5_7min_20261223" / "cell_tracing.csv",
             "sd": str(CXD / "tests/seed_depth_NFAT_untreated_vs_noco5_7min_20261223/seed_depth/seed_depth_percell.csv"),
             "wells": [("GbB3_nfat_none_7min_", "CD3 untreated 7 min\vDec 19", ROOT19,
                        "Jurkats_Cilio_NFAT_20261219_results.mat"),
                       ("GaB2_nfat_noco5um_7min_", "CD3 Noco 5μM 7 min\vDec 14", D14_ROOT,
                        "Jurkats_Noco_NFAT_20261214_results.mat")]},
    "h3k9me3": {"mark": ("H3K9me3", "H3K9me3"), "suffix": None, "name": "H3K9me3, untreated vs Noco, 7 min", "bar_h": 15,
                "out": Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_crossday_20261222/"
                            "H3K9me3_untreated_vs_noco5_7min/parts"),
                "tracing": CXD / "results_crossday_H3K9me3_untreated_vs_noco5_7min_20261223" / "cell_tracing.csv",
                "sd": str(CXD / "tests/seed_depth_H3K9me3_untreated_vs_noco5_7min_20261223/seed_depth/"
                                "seed_depth_percell.csv"),
                "wells": [("GbA3_h3k9me3_none_7min_", "CD3 untreated 7 min\vDec 19", ROOT19,
                           "Jurkats_Cilio_H3K9me3_20261219_results.mat"),
                          ("GaA2_h3k9me3_noco5um_7min_", "CD3 Noco 5μM 7 min\vDec 14", D14_ROOT,
                           "Jurkats_Noco_H3K9me3_20261214_results.mat")]}}
X_SD_KEYS = ("Untreated (Dec 19)", "Noco 5\u00b5M (Dec 14)")    # the study's conditions, in X_SETS well order


def use_mark(mark: str, fam: str) -> None:
    """The marker swapped into every slide text and tile family the H3K27me3 decks use: <mark> in slide text (title,
    key, footer), <fam> the pipeline's name (tile families <fam>_nuc_*, <fam>/side_views, tiles *_<fam lower>.png,
    seed-depth column <fam>_S3_f025_rel). Tile colors as H3K27me3: mark red, DNA cyan."""
    global D14_SAMPLE_FOOT, D14_ORDER, D14_XZ, D14_MARK, H_XY, H_ORDER
    global H3P_BZ, H3P_DEEP, H3P_SIDE_TITLE, H3P_SIDE_FOOT, H3P_ORDER, H3P_SD_METRIC
    sw = lambda s: s.replace("H3K27me3", mark)  # noqa: E731
    D14_SAMPLE_FOOT = sw(D14_SAMPLE_FOOT)
    D14_XZ = (f"{fam}_nuc_xz", sw(c.H3K_XZ[1]))
    D14_MARK = {"mark": mark, "side_sub": f"{fam}/side_views", "side_tile": fam.lower()}
    H_XY = (f"{fam}_nuc_bz", sw(H_XY[1]), [(mark, m.RED), ("DNA", m.CYAN)])
    D14_ORDER = ["actin_nuc_xz_nolines", "synapse", D14_XZ[0], H_XY[0]]
    H_ORDER = ["actin_nuc_xz_nolines", "synapse", H_XY[0]]
    H3P_BZ = (f"{fam}_nuc_3p_bz", sw(H3P_BZ[1]), sw(H3P_BZ[2]))
    H3P_DEEP = (f"{fam}_nuc_3p", sw(H3P_DEEP[1]), sw(H3P_DEEP[2]))
    H3P_SIDE_TITLE, H3P_SIDE_FOOT = sw(H3P_SIDE_TITLE), sw(H3P_SIDE_FOOT)
    H3P_ORDER = [H3P_BZ[0], H3P_DEEP[0], H3P_SIDE_TAG]
    H3P_SD_METRIC = f"{fam}_S3_f025_rel"


def use_nup153(sd_csv: str = None) -> None:
    """Point deck 5's settings at deck 6: NPC wells, compile, results file, tile families, and the marker swapped in
    every slide text deck 5 uses. sd_csv: the slice-through numbers' table (None: the study below)."""
    global D14_COMPILE, D14_RESULTS, D14_OUT, D14_3P_OUT, D14_WELLS, D14_SD_CSV, TP_CROP_SIGNAL
    # FF's 28 exclusions (2026-12-23, director): the recompile and its seed-depth study; --sd still overrides the study.
    D14_COMPILE = "results_compilation/NPC_centexclnuc_20261223"
    sd_csv = sd_csv or "tests/seed_depth_NPC_centexclnuc_20261223/seed_depth/seed_depth_percell_Dec_14,_2026.csv"
    D14_RESULTS = "Jurkats_Noco_NPC_20261214_results.mat"
    D14_OUT = D6_DIR / "Noco, Jurkats, Nup153, 7 and 12 min, montage slides, 20261214.pptx"
    D14_3P_OUT = D6_DIR / "Noco, Jurkats, Nup153, 7 and 12 min, three-panel slides, 20261214, v2.pptx"   # DNA window
    TP_CROP_SIGNAL = False
    D14_WELLS = D6_WELLS
    D14_SD_CSV = sd_csv
    use_mark("Nup153", "NPC")


def use_dec14_set(key: str) -> None:
    """Point deck 5's settings at a D14_SETS entry: wells, compile, results file, seed-depth table (its conditions
    are the headings without "CD3 "), part names, and the marker swapped."""
    global D14_PROG, D14_COMPILE, D14_RESULTS, D14_OUT, D14_3P_OUT, D14_WELLS, D14_SD_CSV, D14_SD_COND, TP_BAR_H
    s = D14_SETS[key]
    TP_BAR_H = s["bar_h"]
    D14_PROG = c.PROG
    D14_COMPILE, D14_RESULTS, D14_WELLS, D14_SD_CSV = s["compile"], s["results"], s["wells"], s["sd"]
    D14_SD_COND = {lab.removeprefix("CD3 "): lab for _, lab, _ in D14_WELLS}
    D14_OUT = s["out"] / f"{s['name']}, montage slides, 20261214.pptx"
    D14_3P_OUT = s["out"] / f"{s['name']}, three-panel slides, 20261214.pptx"
    use_mark(*s["mark"])


def use_blocks(fill_tags: set) -> None:
    """Fewer than four wells: every block side by side at full height (one_row, same_start), as decks 3 and 4. Cells
    per row = whichever gives the largest tiles (lowest m.packed_ppi): of 3, 2, 1 for the strip slides (fill_tags, as
    use_two_blocks_fill), else of 4, 3, 2 (c.cells_per_row); one well: one block across the slide, of 6, 4, 3, 2."""
    packed = m.build_packed_deck

    def deck(out, tag, title, pages, *args, **kw):
        gap = kw.get("col_gap", 0.06)
        opts = (3, 2, 1) if tag in fill_tags else (4, 3, 2) if len(m.CONDITIONS) > 1 else (6, 4, 3, 2)
        ppi = {k: m.packed_ppi(pages, per_shelf=k, col_gap=gap, one_row=True) for k in opts}
        best = min(opts, key=lambda k: (ppi[k], -k))
        print(f"[{tag}] cells per row: " + ", ".join(f"{k} -> {v:.1f} PPI" for k, v in ppi.items()) + f"; using {best}")
        kw.update(one_row=True, same_start=True, per_shelf=best)
        n0 = len(kw["sink"]["prs"].slides) if kw.get("sink") else 0
        n = packed(out, tag, title, pages, *args, **kw)
        if tag == H3P_SIDE_TAG and kw.get("sink"):
            values_beside_strips(list(kw["sink"]["prs"].slides)[n0:])
        return n
    m.build_packed_deck = deck


VALUE_GAP_IN = 0.06   # in, from a merge panel's right edge to its yellow number's ink


def values_beside_strips(slides) -> None:
    """Slice-through slides of the use_blocks layouts (montage session 2026-12-22: the yellow number "visibly nearer
    its own strip than the next cell's white id"): each number moves from the right end of its strip's black value gap
    (c.SIDE_VALUE_GAP) to VALUE_GAP_IN right of its merge panel (the picture's last column with signal), left-aligned,
    same top as the id. The picture, the id and the layout are unchanged."""
    import io
    from pptx.enum.text import PP_ALIGN
    pic = None
    for slide in slides:
        for sh in slide.shapes:
            if sh.shape_type == 13:
                pic = sh
                continue
            if not (sh.has_text_frame and pic is not None and sh.text_frame.paragraphs[0].runs):
                continue
            font = sh.text_frame.paragraphs[0].runs[0].font
            if font.color is None or font.color.type is None or font.color.rgb != m.YELLOW:
                continue
            with m.Image.open(io.BytesIO(pic.image.blob)) as im:
                cols = c.np.nonzero(c.np.asarray(im.convert("RGB")).max(axis=(0, 2)) > 10)[0]
                frac = (cols.max() + 1) / im.width
            inset = sh.text_frame.margin_left
            sh.left = int(pic.left + pic.width * frac + Inches(VALUE_GAP_IN) - inset)
            sh.width = Inches(0.8)
            sh.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT



def configure_h3k27me3() -> dict:
    """The two H3K27me3 wells: tiles from prog_fixed_cells, kept cells from the H3K27me3 compile's cell_tracing.csv
    (condition -> well, checked against its results_mat_path)."""
    import csv
    m.EXP_ROOT = H_ROOT
    m.CONDITIONS = [(w, lab) for w, lab, _ in H_WELLS]
    m.RESULTS_MAT = H_RESULTS
    m.COMPILE_TRACING = Path(TRACING) if TRACING else m.EXP_ROOT / H_COMPILE / "cell_tracing.csv"
    m.COMPILE_WELLS = {cond: w for w, _, cond in H_WELLS}
    with open(m.COMPILE_TRACING, encoding="utf-8-sig", newline="") as fh:
        seen = {(r["condition_name"], Path(r["results_mat_path"].replace("\\", "/")).parent.name)
                for r in csv.DictReader(fh)}
    assert seen == set(m.COMPILE_WELLS.items()), f"compile conditions/wells {seen} != {m.COMPILE_WELLS}"
    m.COMPARE_SOURCES = {w: c.PROG for w, _, _ in H_WELLS}
    m.COMPARE_SLIDES = []            # build_compare_decks then builds the synapse slide only
    m.COMPARE_XY = []
    m.COMPARE_LOW = {}
    m.COMPARE_ALL_CELLS = set()
    m.TILE_NOTES = {}
    m.STRIP_FOOT_FONT_PT = 15
    m.new_slide = b.dated_slide
    b.date_now = DATE
    m.xy_tile = functools.partial(XY_TILE, id_box=c.XY_ID_BOX)
    return dict(m.COMPARE_SOURCES)


def configure_dec14() -> dict:
    """Deck 5's four wells: tiles from D14_PROG, kept cells from D14_COMPILE's cell_tracing.csv (condition -> well,
    checked against its results_mat_path), October titles with ", Dec 14"."""
    import csv
    m.EXP_ROOT = D14_ROOT
    m.CONDITIONS = [(w, lab) for w, lab, _ in D14_WELLS]
    m.RESULTS_MAT = D14_RESULTS
    m.COMPILE_TRACING = Path(TRACING) if TRACING else m.EXP_ROOT / D14_COMPILE / "cell_tracing.csv"
    m.COMPILE_WELLS = {cond: w for w, _, cond in D14_WELLS}
    with open(m.COMPILE_TRACING, encoding="utf-8-sig", newline="") as fh:
        seen = {(r["condition_name"], Path(r["results_mat_path"].replace("\\", "/")).parent.name,
                 Path(r["results_mat_path"].replace("\\", "/")).parent.parent.name) for r in csv.DictReader(fh)}
    assert seen == {(cd, w, D14_PROG) for cd, w in m.COMPILE_WELLS.items()}, f"compile conditions/wells {seen}"
    c.CURRENT.clear()
    c.CURRENT["prog"] = D14_PROG      # c.side_view_dir; legend and side tiles keep the October "H3K27me3" defaults
    c.CURRENT.update(D14_MARK)        # deck 6: "Nup153" legend, NPC side-view folder and tiles
    m.COMPARE_SOURCES = {w: D14_PROG for w, _, _ in D14_WELLS}
    m.COMPARE_SLIDES = []            # build_compare_decks then builds the synapse slide only
    m.COMPARE_XY = []
    m.COMPARE_LOW = {}
    m.COMPARE_ALL_CELLS = set()
    m.TILE_NOTES = {}
    m.STRIP_FOOT_FONT_PT = 15
    m.new_slide = b.dated_slide
    b.date_now = D14_DATE
    m.xy_tile = functools.partial(XY_TILE, id_box=c.XY_ID_BOX)
    return dict(m.COMPARE_SOURCES)


def check_dec14_seed_depth(sd_csv: str = None, sd_cond: dict = None, wells: list = None) -> None:
    """The seed-depth table covers exactly the kept cells of each well (montage session: else stop). Default deck 5's
    table and wells; sd_csv relative to D14_ROOT or absolute, sd_cond its condition -> heading, wells [(well, heading)]."""
    import csv
    sd_csv, sd_cond = sd_csv or D14_SD_CSV, sd_cond or D14_SD_COND
    with open(D14_ROOT / sd_csv, encoding="utf-8-sig", newline="") as fh:
        rows = list(csv.DictReader(fh))
    for w, lab in wells or [(w, lab) for w, lab, _ in D14_WELLS]:
        ids = {int(float(r["cell_id"])) for r in rows if sd_cond[r["condition"]] == lab}
        kept = m.kept_ids(w)
        assert ids == kept, f"seed-depth table vs kept cells, {lab}: only table {sorted(ids - kept)}, " \
                            f"only kept {sorted(kept - ids)}"
        print(f"  seed depth {lab}: {len(ids)} cells = kept cells")


def renumbered(first: int, total: int):
    """m.new_slide with a title's " k/n" page number read as " (first + k - 1)/total" (deck 5's XY three-panel slides:
    montage session 2026-12-22, pages 1-2 the 7 min pair, 3-4 the 12 min pair, one 1/4-4/4 series per family)."""
    plain = m.new_slide

    def new_slide(prs, title: str, channels):
        head, k, _ = re.fullmatch(r"(.*) (\d+)/(\d+)", title).groups()
        return plain(prs, f"{head} {first + int(k) - 1}/{total}", channels)
    return plain, new_slide


def add_dec14_three_panel(sink: dict) -> None:
    """Deck 5 part 2: the XY three-panel slides as deck 3 (add_three_panel, two blocks with use_two_blocks_fill), one
    time point per slide pair (FF 2026-12-22: "Split by time point"), then the slice-through slides in October's 2 x 2
    (add_side_deepest, all four conditions). One scale per family over its four slides: a first pass records the PPI
    use_two_blocks_fill gives each pair (building nothing), the second builds both pairs at the larger of the two
    (build_packed_deck's min_ppi), so the 7 and 12 min pages compare at one scale. Fewer than four wells (decks 7 and
    9): deck 3's form, the wells side by side on every slide (use_blocks)."""
    if len(m.CONDITIONS) < 4:
        use_blocks({H3P_BZ[0], H3P_DEEP[0], H3P_SIDE_TAG})
        add_three_panel(*H3P_BZ, sink)
        add_three_panel(*H3P_DEEP, sink)
        check_dec14_seed_depth()
        add_side_deepest(sink, D14_SD_CSV, D14_SD_COND)
        return
    conds, packed = list(m.CONDITIONS), m.build_packed_deck
    pairs = [conds[:2], conds[2:]]        # 7 min: DMSO, Noco; 12 min: DMSO, Noco
    hold = {}

    def record(out, tag, title, pages, *args, **kw):
        gap = kw.get("col_gap", 0.06)
        ppi = min(m.packed_ppi(pages, per_shelf=k, col_gap=gap, one_row=True) for k in (3, 2, 1))
        hold[tag] = max(hold.get(tag, 0.0), ppi)
        return 0

    def held(out, tag, title, pages, *args, **kw):
        kw["min_ppi"] = hold[tag]
        return packed(out, tag, title, pages, *args, **kw)

    try:
        for base, target in ((record, None), (held, sink)):
            m.build_packed_deck = base
            use_two_blocks_fill()
            for fam in (H3P_BZ, H3P_DEEP):
                for k, pair in enumerate(pairs):
                    m.CONDITIONS = pair
                    plain, m.new_slide = renumbered(2 * k + 1, 4)
                    try:
                        add_three_panel(*fam, target if target is not None else {"tags": []})
                    finally:
                        m.new_slide = plain
            if target is None:
                print("[three-panel] one PPI per family (7 and 12 min pages): "
                      + ", ".join(f"{t} {v:.1f}" for t, v in hold.items()))
    finally:
        m.CONDITIONS, m.build_packed_deck = conds, packed
    if D14_SD_CSV is None:            # deck 6 until its numbers' table is confirmed: the XY slides only
        print("[three-panel] no seed-depth table given: slice-through slides not built")
        return
    check_dec14_seed_depth()
    add_side_deepest(sink, D14_SD_CSV, D14_SD_COND)


def add_mark_samples(sources: dict, sink: dict) -> None:
    """October Noco 43-44 (c.add_slides one page): c.xz_samples strips of the H3K27me3 + DNA side view,
    c.SAMPLE_PER_SLIDE cells per condition on each of c.SAMPLE_SLIDES slides."""
    combo, title = D14_XZ[:2]
    tiles = m.xz_tiles(combo, sources, kept_only=True, results_sources=sources,
                       min_blob=c.XZ_MIN_BLOB, min_peak=c.XZ_MIN_PEAK)
    for lab, t in tiles.items():
        print(f"  {combo} {lab}: {len(t)} kept cells")
    c.add_sample_slides(OUT, combo, title, c.xz_samples(tiles), m.XZ_PPU, D14_SAMPLE_FOOT, sink, c.SIDE_LABEL_PT)


def add_top_view(sources: dict, sink: dict) -> None:
    """October CilioD slide 29 (c.add_slides, one page): H3K27me3 broadest slice, per-cell contrast, 12 kept cells
    per condition."""
    combo, title, channels = H_XY
    tiles = c.xy_tiles(combo, sources)
    for lab, t in tiles.items():
        print(f"  {combo} {lab}: {len(t)} kept cells")
    pages = c.paged(tiles, False)
    m.build_packed_deck(OUT, combo, [title], pages, c.not_rendered(combo, tiles, sink), m.XZ_PPU,
                        f"{c.CONTRAST_NOTE} Bars = 5 μm. ", channels=channels, slide_bar=False, sink=sink)


def three_panel_strip(path):
    """One cell's DNA | H3K27me3 | merge strip: tp_tile(crop_signal=True), the 12/19 H3K27me3 single channels cut.
    Where the cut holds the pipeline's id digit (lower right of the DNA panel), the id box (c.XY_ID_BOX) inside the
    cut is blanked (montage session 2026-12-22: one id per cell, the deck's). Returns (strip, note)."""
    import build_h3k27me3_10292026_montage_decks as tp
    t = tp.tp_tile(path, crop_signal=TP_CROP_SIGNAL, bar_h=TP_BAR_H)
    y0, y1, x0, x1 = t.info["tp_window"]
    with m.Image.open(m._winlong(path)) as im:
        h, pw = im.height, im.width // 3
        a = c.np.asarray(im.convert("RGB"))[h - c.XY_ID_BOX[1]:, pw - c.XY_ID_BOX[0]:pw].astype(int)
    note = ""
    if y1 > h - c.XY_ID_BOX[1] and x1 > pw - c.XY_ID_BOX[0]:
        ys, xs = c.np.nonzero((a.min(axis=-1) > 180) & (a.max(axis=-1) - a.min(axis=-1) < 30))
        digit = len(ys) and (h - c.XY_ID_BOX[1] + ys.min() < y1 and pw - c.XY_ID_BOX[0] + xs.min() < x1)
        if digit:
            from PIL import ImageDraw
            ImageDraw.Draw(t).rectangle([pw - c.XY_ID_BOX[0] - x0, h - c.XY_ID_BOX[1] - y0,
                                         x1 - x0 - 1, y1 - y0 - 1], fill=(0, 0, 0))
        note = ("; id digit inside the cut: corner blanked" if digit else
                f"; reaches the id corner box, digit outside the cut (digit rows from "
                f"{h - c.XY_ID_BOX[1] + ys.min() if len(ys) else 'none'})")
    return t, f"window rows {y0}-{y1 - 1}, cols {x0}-{x1 - 1} of {h} x {pw}{note}"


def add_three_panel(fam: str, title: str, footer: str, sink: dict) -> None:
    """October CilioD 41-42's layout (c.add_sample_slides, 2 slides, 6 cells per condition each), with one
    DNA | H3K27me3 | merge strip per cell from <fam> (three_panel_strip). First 12 kept cells per well, cell-id order."""
    import build_h3k27me3_10292026_montage_decks as tp
    tiles = {}
    for w, lab in m.CONDITIONS:
        files = m.percell_files(m.EXP_ROOT / m.COMPARE_SOURCES[w] / w / "physical_scale_images" / fam / "cells")
        strips = []
        for cid in sorted(m.kept_ids(w))[:c.SIDE_PER_SLIDE * c.SAMPLE_SLIDES]:
            t, note = three_panel_strip(files[cid])
            print(f"  {fam} {lab} cell {cid}: {note}")
            strips.append((str(cid), t))
        tiles[lab] = strips
    c.add_sample_slides(OUT, fam, title, tiles, tp.TP_PPU, footer, sink, c.SIDE_LABEL_PT, c.SIDE_PER_SLIDE)


def add_side_deepest(sink: dict, sd_csv: str = H3P_SD_CSV, sd_cond: dict = H3P_SD_COND, cross: bool = False) -> None:
    """October CilioD 41-42 (c.add_slides one_page: c.side_view_samples, c.add_sample_slides) with the region
    "deepest": DNA | H3K27me3 | merge of the side view through the deepest point, the arrowhead enlarged and yellow,
    white id and yellow H3K27me3_S3_f025_rel as slide text, 6 cells per condition per slide.
    sd_csv, sd_cond: the seed-depth table and its condition -> heading map. cross: wells of two experiments, each
    well's side views under its own prog folder (m.COMPARE_SOURCES, absolute)."""
    c.SIDE_METRIC, c.SEED_DEPTH_CSV = H3P_SD_METRIC, sd_csv
    read, side_dir = c.seed_depth_values, c.side_view_dir

    def by_label(field):
        vals = read(field)
        assert {k for k, _ in vals} <= set(sd_cond), {k for k, _ in vals}
        return {(sd_cond[k], cid): v for (k, cid), v in vals.items()}
    c.seed_depth_values = by_label
    if cross:
        c.side_view_dir = lambda well: Path(m.COMPARE_SOURCES[well]) / well / c.CURRENT.get("side_sub", c.SIDE_VIEW_SUB)
    try:
        tiles = c.side_view_samples("deepest")
    finally:
        c.seed_depth_values, c.side_view_dir = read, side_dir
    for lab, t in tiles.items():
        print(f"  {H3P_SIDE_TAG} {lab}: " + ", ".join(f"{cid} ({v})" for (cid, v), _ in t))
    c.add_sample_slides(OUT, H3P_SIDE_TAG, H3P_SIDE_TITLE, tiles, c.SIDE_VIEW_PPU, H3P_SIDE_FOOT, sink,
                        c.SIDE_LABEL_PT, c.SIDE_PER_SLIDE, c.SIDE_PER_SHELF, c.SIDE_COL_GAP)


def configure() -> dict:
    m.EXP_ROOT = Path(c.EXP19_ROOT)
    m.CONDITIONS = [(w, lab) for w, lab, _ in WELLS]
    m.RESULTS_MAT = "Jurkats_Cilio_bTub_20261219_results.mat"
    m.COMPILE_TRACING = Path(TRACING) if TRACING else m.EXP_ROOT / COMPILE / "cell_tracing.csv"
    m.COMPILE_WELLS = {cond: w for w, _, cond in WELLS}
    m.COMPARE_SOURCES = {w: c.PROG for w, _, _ in WELLS}
    m.COMPARE_SLIDES = [MT_XZ]
    m.COMPARE_XY = [MT_XY]
    m.COMPARE_LOW = {}
    m.COMPARE_ALL_CELLS = set()
    m.TILE_NOTES = {}
    m.STRIP_FOOT_FONT_PT = 15        # as build_cilio_shared_deck_10292026.build_montages
    m.new_slide = b.dated_slide
    b.date_now = DATE
    # The 12/19 top views burn the cell id up to 40 px from the right and 37 px from the bottom (Cell_10_z067.png,
    # GbA1 MT_bz_fixedclim), outside xy_tile's default box (40 x 30): blank the top-view box of the compare
    # builder (XY_ID_BOX, 60 x 50) instead.
    m.xy_tile = functools.partial(XY_TILE, id_box=c.XY_ID_BOX)
    return dict(m.COMPARE_SOURCES)


def configure_crossday(tracing: Path, fixed_contrast: bool, wells: list = None) -> dict:
    """The two DMSO wells of two experiments: each well's prog folder as an absolute source (EXP_ROOT / absolute =
    absolute), its own results.mat (xz_tiles per well), kept cells from the cross-day cell_tracing.csv.
    wells: X_WELLS (bTub, default) or H4_WELLS (deck 4, H3K27me3)."""
    import csv
    wells = X_WELLS if wells is None else wells
    m.EXP_ROOT = ROOT19
    m.CONDITIONS = [(w, lab) for w, lab, _, _ in wells]
    m.COMPILE_TRACING = tracing
    with open(tracing, encoding="utf-8-sig", newline="") as fh:
        m.COMPILE_WELLS = {r["condition_name"]: Path(r["replicate_folder"].replace("\\", "/")).name
                           for r in csv.DictReader(fh)}
    print(f"kept cells from {tracing}: {m.COMPILE_WELLS}")
    if fixed_contrast:
        # The corner notes are read from both days' MT_fixedclim_contrast.csv, which must hold one window (FF:
        # "One common window"; Dec 20 rendered at Dec 19's).
        wins = []
        for root in (ROOT19, ROOT20):
            with open(root / c.PROG / "MT_fixedclim_contrast.csv", encoding="utf-8-sig", newline="") as fh:
                rows = list(csv.DictReader(fh))
            assert len(rows) == 1, (root, rows)
            wins.append(tuple(float(rows[0][k]) for k in ("floor", "ceiling_xz", "ceiling_xy")))
        assert all(abs(x - y) < 1e-6 for x, y in zip(*wins)), f"the two days' MT windows differ: {wins}"
        lo, xz, xy = (round(v) for v in wins[0])
        CONTRAST_FOOT[MT_XZ[0]] = f"MT contrast {lo}–{xz}"
        CONTRAST_FOOT[MT_XY[0]] = f"MT contrast {lo}–{xy}"
        print(f"MT windows (both days): {wins[0]} -> {CONTRAST_FOOT}")
    m.COMPARE_SOURCES = {w: str(root / c.PROG) for w, _, root, _ in wells}
    m.COMPARE_SLIDES = [X_MT_XZ] if fixed_contrast else []
    m.COMPARE_XY = [X_MT_XY] if fixed_contrast else []
    m.COMPARE_LOW = {}
    m.COMPARE_ALL_CELLS = set()
    m.TILE_NOTES = {}
    m.STRIP_FOOT_FONT_PT = 15
    m.xy_tile = functools.partial(XY_TILE, id_box=c.XY_ID_BOX)
    m.LABEL_H = m.LABEL_H + HEADING_LINE_IN
    results = {w: mat for w, _, _, mat in wells}
    xz_tiles = m.xz_tiles

    def per_well(combo, sources, *args, **kw):
        conds, mat, out = m.CONDITIONS, m.RESULTS_MAT, {}
        try:
            for cond in conds:
                m.CONDITIONS, m.RESULTS_MAT = [cond], results[cond[0]]
                out.update(xz_tiles(combo, sources, *args, **kw))
        finally:
            m.CONDITIONS, m.RESULTS_MAT = conds, mat
        return out
    m.xz_tiles = per_well
    return dict(m.COMPARE_SOURCES)


def format_line_breaks(slide) -> None:
    """A heading with a line break holds one run per row; python-pptx's add_textbox formats only the first, so the
    later runs take the first's font (size, bold, color)."""
    for sh in slide.shapes:
        if not sh.has_text_frame or "\v" not in sh.text_frame.text:
            continue
        for para in sh.text_frame.paragraphs:
            first = para.runs[0].font
            for run in para.runs[1:]:
                run.font.size, run.font.bold = first.size, first.bold
                run.font.italic = first.italic
                run.font.color.rgb = first.color.rgb


def add_side_views(sources: dict, sink: dict) -> None:
    """CilioD slides 3-5 (add_slides, one page, October): per-cell contrast, 12 kept cells per condition."""
    for combo, title, channels in SIDE:
        tiles = m.xz_tiles(combo, sources, kept_only=True, results_sources=sources,
                           min_blob=c.XZ_MIN_BLOB, min_peak=c.XZ_MIN_PEAK)
        for lab, t in tiles.items():
            print(f"  {combo} {lab}: {len(t)} kept cells")
        pages = c.paged(tiles, False)
        m.build_packed_deck(OUT, combo, [title], pages, c.not_rendered(combo, tiles, sink), m.XZ_PPU,
                            f"{c.CONTRAST_NOTE} Bars = 5 μm. ", channels=channels, slide_bar=False, sink=sink)


def use_two_blocks() -> None:
    """Every packed slide in the two-block layout, as the 12/14 two-condition decks (cells_per_row, same_start)."""
    packed = m.build_packed_deck

    def two_block_deck(out, tag, title, pages, *args, **kw):
        kw.update(one_row=True, same_start=True, per_shelf=c.cells_per_row("btub", pages))
        return packed(out, tag, title, pages, *args, **kw)
    m.build_packed_deck = two_block_deck


def use_two_blocks_fill() -> None:
    """Two blocks as use_two_blocks, cells per row = whichever of 3, 2 or 1 gives the largest tiles (lowest
    m.packed_ppi at the slide's col_gap); the three-panel strips are wide, so 1 per row fills the block height
    (montage session 2026-12-22: "draws the strips larger within the same layout"). build_packed_deck's own per_shelf."""
    packed = m.build_packed_deck

    def fill_deck(out, tag, title, pages, *args, **kw):
        gap = kw.get("col_gap", 0.06)
        best = min((3, 2, 1), key=lambda k: (m.packed_ppi(pages, per_shelf=k, col_gap=gap, one_row=True), -k))
        print(f"[{tag}] cells per row: " + ", ".join(
            f"{k} -> {m.packed_ppi(pages, per_shelf=k, col_gap=gap, one_row=True):.1f} PPI" for k in (3, 2, 1))
            + f"; using {best}")
        kw.update(one_row=True, same_start=True, per_shelf=best)
        if tag in MIN_PPI:
            kw["min_ppi"] = MIN_PPI[tag]
        return packed(out, tag, title, pages, *args, **kw)
    m.build_packed_deck = fill_deck


def use_contrast_footer() -> None:
    """The two fixed-contrast slides get their window as the footer (build_compare_decks passes none)."""
    packed = m.build_packed_deck

    def with_footer(out, tag, title, pages, headings, ppu, footer, *args, **kw):
        return packed(out, tag, title, pages, headings, ppu, CONTRAST_FOOT.get(tag, footer), *args, **kw)
    m.build_packed_deck = with_footer


def finish_contrast_slides(slide, statement: bool = True) -> None:
    """Italic contrast footer, and (cilio bTub deck) FF's sentence centered on the footer's baseline."""
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Pt
    foot = [sh for sh in slide.shapes if sh.has_text_frame and sh.text_frame.text in CONTRAST_FOOT.values()]
    assert len(foot) == 1, [sh.text_frame.text for sh in slide.shapes if sh.has_text_frame]
    foot = foot[0]
    for run in foot.text_frame.paragraphs[0].runs:
        run.font.italic = True
    if not statement:
        return
    # same text-frame insets and top anchor; raise the box by the difference in ascent so the baselines match
    # (Calibri ascent 0.75 em at 1.2 line spacing: (18 - 15) pt x 0.75 x 1.2)
    rise = Pt((STATEMENT_PT - m.STRIP_FOOT_FONT_PT) * 0.75 * 1.2)
    box = slide.shapes.add_textbox(0, foot.top - rise, Inches(m.SLIDE_W), foot.height + rise)
    tf = box.text_frame
    tf.margin_left, tf.margin_right = foot.text_frame.margin_left, foot.text_frame.margin_right
    tf.margin_top, tf.margin_bottom = foot.text_frame.margin_top, foot.text_frame.margin_bottom
    tf.word_wrap = False
    tf.text = STATEMENT
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    run = para.runs[0]
    run.font.size = Pt(STATEMENT_PT)
    run.font.bold = False
    run.font.italic = False
    run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)


def main() -> int:
    global OUT, ORDER, SIDE, TRACING, D14_SD_CSV
    if "--tracing" in sys.argv[:-1]:      # the fixed-compile modes (configure*); the cross-day modes read it below
        TRACING = sys.argv[sys.argv.index("--tracing") + 1]
    cross = "--crossday-dmso" in sys.argv
    h3k = "--h3k27me3" in sys.argv
    if {"--dec14-noco", "--dec14-nup153", "--dec14-set"} & set(sys.argv):
        # deck 5 (--dec14-noco) or deck 6 (--dec14-nup153): montage part (5 slides), or with --three-panel part 2
        # (10 slides; deck 6 without --sd: the 8 XY slides); --dec14-set nfat|h3k27ac: decks 7 (section A) and 9,
        # montage part 5 slides, three-panel part 6
        three = "--three-panel" in sys.argv
        opt = {a: sys.argv[i + 1] for i, a in enumerate(sys.argv[:-1]) if a in ("--sd", "--dec14-set")}
        if "--dec14-nup153" in sys.argv:
            use_nup153(opt.get("--sd"))
        if "--dec14-set" in sys.argv:
            use_dec14_set(opt["--dec14-set"])
            if not three:                 # the three-panel part sets its own (add_dec14_three_panel)
                use_blocks({D14_XZ[0]})
        if "--sd" in opt and "--dec14-nup153" not in sys.argv:     # --dec14-noco / --dec14-set: the study's table
            D14_SD_CSV = opt["--sd"]
        OUT, ORDER = (D14_3P_OUT, H3P_ORDER) if three else (D14_OUT, D14_ORDER)
        SIDE = [s for s in SIDE if s[0] == "actin_nuc_xz_nolines"]     # Nuclear flattening only
        if (OUT.parent / f"~${OUT.name}").exists():
            print(f"{OUT.name} is open in PowerPoint: not built")
            return 1
        sources = configure_dec14()
        prs = Presentation()
        fast_image_lookup(prs)
        prs.slide_width = Inches(m.SLIDE_W)
        prs.slide_height = Inches(m.SLIDE_H)
        sink = {"prs": prs, "tags": []}
        if three:
            add_dec14_three_panel(sink)
            return save_ordered(prs, sink, cross=False,
                                n_want=6 if len(D14_WELLS) < 4 else 10 if D14_SD_CSV else 8)
        m.build_compare_decks(sink)      # synapse only (COMPARE_SLIDES, COMPARE_XY empty)
        add_side_views(sources, sink)
        add_mark_samples(sources, sink)
        add_top_view(sources, sink)
        return save_ordered(prs, sink, cross=False, n_want=5)
    if "--h3k27me3-crossday" in sys.argv or "--crossday-set" in sys.argv:
        # deck 4 (--h3k27me3-crossday), deck 7 section B or deck 8 (--crossday-set nfat|h3k9me3): montage part, or
        # with --three-panel the three-panel part
        opt = {a: sys.argv[i + 1] for i, a in enumerate(sys.argv[:-1])
               if a in ("--tracing", "--crossday-set", "--sd", "--out-dir")}
        three = "--three-panel" in sys.argv
        wells, tracing, sd, sd_cond, suffix = H4_WELLS, opt.get("--tracing", H4_TRACING), H4_SD_CSV, H4_SD_COND, None
        OUT = H4_3P_OUT if three else H4_OUT
        if "--crossday-set" in sys.argv:
            s = X_SETS[opt["--crossday-set"]]
            use_mark(*s["mark"])
            c.CURRENT.update(D14_MARK)    # the mark's key, side-view folder and tiles (deck 4: H3K27me3 defaults)
            globals()["TP_BAR_H"] = s["bar_h"]
            # --tracing / --sd re-point the compile and the study by parameter (director 2026-12-23: the _20261223
            # recompiles); without them, the set's own
            # --no-suffix: titles without the set's suffix (deck 8's titles); --out-dir: the part's folder (the NFAT
            # untreated vs Noco deck of 2026-12-28, director: "titles follow deck 8's precedent")
            wells, suffix = s["wells"], (None if "--no-suffix" in sys.argv else s["suffix"])
            tracing, sd = opt.get("--tracing", s["tracing"]), opt.get("--sd", s["sd"])
            print(f"[crossday {opt['--crossday-set']}] compile {tracing}; study {sd}")
            sd_cond = dict(zip(X_SD_KEYS, (lab for _, lab, _, _ in wells)))
            OUT = Path(opt.get("--out-dir", s["out"])) / \
                f"{s['name']}, {'three-panel' if three else 'montage'} slides, 20261219 and 20261214.pptx"
        ORDER = H3P_ORDER if three else H_ORDER
        SIDE = [s for s in SIDE if s[0] == "actin_nuc_xz_nolines"]     # Nuclear flattening only
        if "--crossday-set" not in sys.argv:
            use_two_blocks_fill() if three else use_two_blocks()
        else:     # the same layout choice, with the numbers beside their strips (values_beside_strips)
            use_blocks({H3P_BZ[0], H3P_DEEP[0], H3P_SIDE_TAG} if three else set())
        if (OUT.parent / f"~${OUT.name}").exists():
            print(f"{OUT.name} is open in PowerPoint: not built")
            return 1
        sources = configure_crossday(Path(tracing), False, wells)
        if suffix:                    # ", cross-day" before any k/n page number (dated_slide)
            m.new_slide, b.date_now = b.dated_slide, suffix
        prs = Presentation()
        fast_image_lookup(prs)
        prs.slide_width = Inches(m.SLIDE_W)
        prs.slide_height = Inches(m.SLIDE_H)
        sink = {"prs": prs, "tags": []}
        if three:
            add_three_panel(*H3P_BZ, sink)
            add_three_panel(*H3P_DEEP, sink)
            if "--crossday-set" in sys.argv:
                check_dec14_seed_depth(sd, sd_cond, [(w, lab) for w, lab, _, _ in wells])
            add_side_deepest(sink, sd, sd_cond, cross=True)
            return save_ordered(prs, sink, cross=True, n_want=6)
        m.build_compare_decks(sink)      # synapse only (COMPARE_SLIDES, COMPARE_XY empty)
        add_side_views(sources, sink)
        add_top_view(sources, sink)
        return save_ordered(prs, sink, cross=True, n_want=3)
    if "--h3k27me3-3p" in sys.argv:
        oct29 = "--oct29" in sys.argv
        if oct29:
            use_oct29()
        OUT, ORDER = H3P_OUT, H3P_ORDER
        use_two_blocks_fill()
        if (OUT.parent / f"~${OUT.name}").exists():
            print(f"{OUT.name} is open in PowerPoint: not built")
            return 1
        configure_h3k27me3()
        if oct29:
            m.CONDITIONS = [(w, lab) for w, lab in m.CONDITIONS if lab in OCT29_CONDITIONS]
        prs = Presentation()
        fast_image_lookup(prs)
        prs.slide_width = Inches(m.SLIDE_W)
        prs.slide_height = Inches(m.SLIDE_H)
        sink = {"prs": prs, "tags": []}
        add_three_panel(*H3P_BZ, sink)
        add_three_panel(*H3P_DEEP, sink)
        if oct29:
            return save_ordered(prs, sink, cross=False, n_want=6)
        add_side_deepest(sink)
        return save_ordered(prs, sink, cross=False, n_want=6)
    if h3k:
        OUT, ORDER = H_OUT, H_ORDER
        SIDE = [s for s in SIDE if s[0] == "actin_nuc_xz_nolines"]     # Nuclear flattening only
        use_two_blocks()
        if (OUT.parent / f"~${OUT.name}").exists():
            print(f"{OUT.name} is open in PowerPoint: not built")
            return 1
        sources = configure_h3k27me3()
        prs = Presentation()
        fast_image_lookup(prs)
        prs.slide_width = Inches(m.SLIDE_W)
        prs.slide_height = Inches(m.SLIDE_H)
        sink = {"prs": prs, "tags": []}
        m.build_compare_decks(sink)      # synapse only (COMPARE_SLIDES, COMPARE_XY empty)
        add_side_views(sources, sink)
        add_top_view(sources, sink)
        return save_ordered(prs, sink, cross=False, n_want=3)
    # --bar-note (12/22 ruling): the italic corner note on slides 3-4 also says "Bars = 5 μm."
    bar_note = "--bar-note" in sys.argv
    if cross:
        opt = {a: sys.argv[i + 1] for i, a in enumerate(sys.argv[:-1]) if a in ("--slides", "--tracing")}
        fixed_contrast = opt.get("--slides", "3-8") == "3-8"
        assert opt.get("--slides", "3-8") in ("3-8", "5-8"), opt
        span = "3-8" if fixed_contrast else "5-8"
        OUT = X_OUT_DIR / f"bTub, DMSO, 7 vs 12 min, montage slides {span}, 20261219 and 20261220{', v2' if bar_note else ''}.pptx"
        use_two_blocks()
    elif "--two-blocks" in sys.argv:
        # 12/22 rebuild (FF's three changes) under a new name; the first two-block part stays as it was.
        OUT = OUT.with_name(OUT.stem + ("_two_blocks_v3.pptx" if bar_note else "_two_blocks_v2.pptx"))
        use_two_blocks()
    use_contrast_footer()
    if (OUT.parent / f"~${OUT.name}").exists():
        print(f"{OUT.name} is open in PowerPoint: not built")
        return 1
    sources = configure_crossday(Path(opt.get("--tracing", X_TRACING)), fixed_contrast) if cross else configure()
    if bar_note:
        for tag in CONTRAST_FOOT:
            CONTRAST_FOOT[tag] += ". Bars = 5 μm."
    prs = Presentation()
    fast_image_lookup(prs)
    prs.slide_width = Inches(m.SLIDE_W)
    prs.slide_height = Inches(m.SLIDE_H)
    sink = {"prs": prs, "tags": []}
    m.build_compare_decks(sink)      # MT side view, synapse, MT broadest slice
    add_side_views(sources, sink)
    return save_ordered(prs, sink, cross, 4 if cross and not fixed_contrast else 6)


def save_ordered(prs, sink: dict, cross: bool, n_want: int) -> int:
    """Slides in ORDER, contrast footers finished, heading line breaks formatted; saved to OUT (backup first)."""
    lst = prs.slides._sldIdLst
    els = list(lst)
    for el in els:
        lst.remove(el)
    order = sorted(range(len(els)), key=lambda k: ORDER.index(sink["tags"][k]))
    for k in order:
        lst.append(els[k])
    for slide, k in zip(prs.slides, order):
        if sink["tags"][k] in CONTRAST_FOOT:
            finish_contrast_slides(slide, statement=not cross)
        format_line_breaks(slide)
    if OUT.exists():
        m.backup_presentation(str(OUT), BACKUP_BASE)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(OUT))
    print(f"[bTub montages] {len(prs.slides)} slides -> {OUT}")
    if sink.get("empty"):
        print(f"[MISSING] {len(sink['empty'])} block(s): " + "; ".join(sink["empty"]))
        return 1
    return 0 if len(prs.slides) == n_want else 1


if __name__ == "__main__":
    sys.exit(main())
