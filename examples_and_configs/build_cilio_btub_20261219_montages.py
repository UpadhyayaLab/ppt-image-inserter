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
results_compilation_H3K27me3_20261221; two blocks, headings and footers as the bTub deck, no finding sentence.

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

Deck 4, H3K27me3 DMSO 7 vs 12 min (montage session 2026-12-22, FF: "ok on 1", "Same as the cilio H3K27me3 deck"):
    python examples_and_configs/build_cilio_btub_20261219_montages.py --h3k27me3-crossday [--three-panel]
        [--tracing <cell_tracing.csv>]
Deck 3's montage slides (Nuclear flattening, Synapse, H3K27me3 broadest slice), or with --three-panel its six
three-panel slides (four XY, two side views with the yellow number from H4_SD_CSV, the Dec 19 + Dec 20 seed-depth
table), for GbB1 (Dec 19, 7 min) and GdA2 (Dec 20, 12 min), each well from its own experiment folder and
results.mat, kept cells from the cross-day cell_tracing.csv (default H4_TRACING); deck B's two-day conventions: two-row
headings (condition over date), no date in the titles.
"""

import functools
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
COMPILE = "results_compilation_20261221"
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
X_TRACING = Path("L:/FF/Nucleus_centrosome/crossday_compilations/results_crossday_bTub_DMSO_7_vs_12min_20261222/"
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
                  "results_crossday_H3K27me3_DMSO_7_vs_12min_20261222_longlabels/cell_tracing.csv")
H4_WELLS = [("GbB1_h3k27me3_dmso_7min_", "CD3 DMSO 7 min\vDec 19", ROOT19, "Jurkats_Cilio_H3K27me3_20261219_results.mat"),
            ("GdA2_h3k27me3_dmso_12min_", "CD3 DMSO 12 min\vDec 20", ROOT20, "Jurkats_Cilio_H3K27me3_20261220_results.mat")]

# Ciliobrevin H3K27me3 deck, Dec 19 (montage session 2026-12-22, FF: "go on 1"; montages "Nuclear flattening,
# Synapse, actin bottom slice, H3K27me3, broadest slice"): deck slides 3, 4 and 15, as October CilioD slides 5, 12
# and 29, in the bTub deck's two-block layout and headings. No centrin, no MT in these wells.
H_OUT = (Path(c.EXP19_DECKS) / "H3K27me3_20261219" / "parts"
         / "CilioD, Jurkats, H3K27me3, montage slides, 20261219.pptx")   # name agreed with the builder
H_COMPILE = "results_compilation_H3K27me3_20261221"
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
H3P_SD_COND = {"CD3 DMSO": "CD3 DMSO 7 min", "CD3 Cilio 50\u00b5M": "CD3 Cilio 50μM 7 min"}   # table key: micro sign


def configure_h3k27me3() -> dict:
    """The two H3K27me3 wells: tiles from prog_fixed_cells, kept cells from the H3K27me3 compile's cell_tracing.csv
    (condition -> well, checked against its results_mat_path)."""
    import csv
    m.EXP_ROOT = Path(c.EXP19_ROOT)
    m.CONDITIONS = [(w, lab) for w, lab, _ in H_WELLS]
    m.RESULTS_MAT = H_RESULTS
    m.COMPILE_TRACING = m.EXP_ROOT / H_COMPILE / "cell_tracing.csv"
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
    t = tp.tp_tile(path, crop_signal=True)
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
        c.side_view_dir = lambda well: Path(m.COMPARE_SOURCES[well]) / well / c.SIDE_VIEW_SUB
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
    m.COMPILE_TRACING = m.EXP_ROOT / COMPILE / "cell_tracing.csv"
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
    global OUT, ORDER, SIDE
    cross = "--crossday-dmso" in sys.argv
    h3k = "--h3k27me3" in sys.argv
    if "--h3k27me3-crossday" in sys.argv:      # deck 4: montage part, or with --three-panel the three-panel part
        opt = {a: sys.argv[i + 1] for i, a in enumerate(sys.argv[:-1]) if a == "--tracing"}
        three = "--three-panel" in sys.argv
        OUT, ORDER = (H4_3P_OUT, H3P_ORDER) if three else (H4_OUT, H_ORDER)
        SIDE = [s for s in SIDE if s[0] == "actin_nuc_xz_nolines"]     # Nuclear flattening only
        use_two_blocks_fill() if three else use_two_blocks()
        if (OUT.parent / f"~${OUT.name}").exists():
            print(f"{OUT.name} is open in PowerPoint: not built")
            return 1
        sources = configure_crossday(Path(opt.get("--tracing", H4_TRACING)), False, H4_WELLS)
        prs = Presentation()
        fast_image_lookup(prs)
        prs.slide_width = Inches(m.SLIDE_W)
        prs.slide_height = Inches(m.SLIDE_H)
        sink = {"prs": prs, "tags": []}
        if three:
            add_three_panel(*H3P_BZ, sink)
            add_three_panel(*H3P_DEEP, sink)
            add_side_deepest(sink, H4_SD_CSV, H4_SD_COND, cross=True)
            return save_ordered(prs, sink, cross=True, n_want=6)
        m.build_compare_decks(sink)      # synapse only (COMPARE_SLIDES, COMPARE_XY empty)
        add_side_views(sources, sink)
        add_top_view(sources, sink)
        return save_ordered(prs, sink, cross=True, n_want=3)
    if "--h3k27me3-3p" in sys.argv:
        OUT, ORDER = H3P_OUT, H3P_ORDER
        use_two_blocks_fill()
        if (OUT.parent / f"~${OUT.name}").exists():
            print(f"{OUT.name} is open in PowerPoint: not built")
            return 1
        configure_h3k27me3()
        prs = Presentation()
        fast_image_lookup(prs)
        prs.slide_width = Inches(m.SLIDE_W)
        prs.slide_height = Inches(m.SLIDE_H)
        sink = {"prs": prs, "tags": []}
        add_three_panel(*H3P_BZ, sink)
        add_three_panel(*H3P_DEEP, sink)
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
        m.backup_presentation(str(OUT))
    OUT.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(OUT))
    print(f"[bTub montages] {len(prs.slides)} slides -> {OUT}")
    if sink.get("empty"):
        print(f"[MISSING] {len(sink['empty'])} block(s): " + "; ".join(sink["empty"]))
        return 1
    return 0 if len(prs.slides) == n_want else 1


if __name__ == "__main__":
    sys.exit(main())
