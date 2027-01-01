#!/usr/bin/env python
"""
The CilioD deck in the form of the unified Noco deck (FF 2026-11-01), one experiment, Oct 29: FF's
Noco deck gives the opening slides and the master, then the same order: montages, side-by-side
mesh pairs, synapse, results plots, H3K27me3 montages, the region slides, deepest region, and the
H3K27me3 plots, the slices after the Region Nadir 25% plot.

The Noco results text states Noco findings, so it stays out: the results slides carry a plain title
and the plot. The MT slides have no CilioD counterpart. The region slides show cells of the Noco experiment, as in
the ordered CilioD deck: no CilioD tiles are rendered.

Rebuild the montages (--montages) only when cells or tiles change.

--btub-20261219 <montage deck> [<out>] builds the 12/19 beta-tubulin deck in this format (FF 2026-12-22, via the
director): slides 1-2 reworded for that experiment, the montage deck's slides as they are, then the 12/19 MT results.

Usage (base miniforge python):
    python examples_and_configs/build_cilio_shared_deck_10292026.py [--montages]
    python examples_and_configs/build_cilio_shared_deck_10292026.py --btub-20261219 <montage deck.pptx> [<out.pptx>]
        [--panel "<results slide title>=<picture path>" ...]     # a redrawn panel in place of the config's
    python examples_and_configs/build_cilio_shared_deck_10292026.py --btub-dmso-7-vs-12 <montage deck.pptx> [<out>] [--panel ...]
        [--omit "<results slide title>" ...]                      # an interim deck without that slide
    python examples_and_configs/build_cilio_shared_deck_10292026.py --h3k27me3-20261219 <montage deck.pptx> [<out>]
        # the 12/19 ciliobrevin H3K27me3 deck: montage slides 1-2, general results, montage slide 3, H3K27me3 results
    python examples_and_configs/build_cilio_shared_deck_10292026.py --h3k27me3-dmso-7-vs-12 <montage deck.pptx> [<out>]
    python examples_and_configs/build_cilio_shared_deck_10292026.py --noco-h3k27me3-20261214 <montage deck.pptx> [<out>]
        # deck 4 (H3K27me3 DMSO 7 vs 12 min) and deck 5 (Dec 14 nocodazole H3K27me3, 7 and 12 min), deck 3's form
    python examples_and_configs/build_cilio_shared_deck_10292026.py --noco-nup153-20261214 <montage deck.pptx> [<out>]
        # deck 6 (Dec 14 nocodazole Nup153, 7 and 12 min), deck 5's form
    ... --noco5-nfat | --noco5-h3k9me3-crossday | --noco5-h3k27ac | --noco5-nfat-crossday <montage deck.pptx> [<out>]
        # decks 7, 8, 9, 10
    Any of these also takes (2026-12-22):
        [--insert "<part.pptx>|<first>-<last>|after|<slide title>" ...]   # part slides (1-based) after / before the
                                                                          # deck slide whose title starts so
        [--insert-results "<part.pptx>|<first>-<last>|after|<slide title>" ...]   # the same for white results
                                                                          # slides made by plot_slide (2026-12-29)
        [--mesh <mesh part.pptx>]    # the deck's mesh sheets (build_h3k27me3_10292026_mesh_decks.py set), placed by
                                     # that set's "place", with its regions slides
"""

import copy
import hashlib
import re
import shutil
import sys
from pathlib import Path

import yaml
from pptx import Presentation
from pptx.util import Inches

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import build_noco_shared_deck_two_experiments as n  # noqa: E402
import build_noco_two_experiment_montages as b  # noqa: E402
from build_h3k27me3_10292026_full_decks import copy_slide  # noqa: E402
from build_h3k27me3_10292026_mesh_decks import PAIR_FOOT, PAIR_TITLE  # noqa: E402
from ppt_image_inserter.backup import backup_presentation  # noqa: E402
from ppt_image_inserter.slide_utils import fast_image_lookup  # noqa: E402
from ppt_image_inserter.workflow import _to_open_path  # noqa: E402  (\\?\ above 240 characters)

m = b.m
CILIO = Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/CilioD")
MONTAGES = CILIO / "CilioD, Jurkats, montages, 20261029.pptx"
OUT = CILIO / "CilioD, Jurkats, 20261029.pptx"
CONFIG = n.CONFIGS / "config_CilioD_H3K27me3_10292026_fixed_cells.yaml"
ORDERED = n.CONFIGS / "config_CilioD_H3K27me3_ordered_10292026.yaml"

TITLE_OLD = "Effects of High Dose Nocodazole Treatment on Jurkat T Cell Nuclear Morphology and Association with the Centrosome"
TITLE_NEW = "Effects of Ciliobrevin D Treatment on Jurkat T Cell Nuclear Morphology and Association with the Centrosome"
AUTHOR_NEW = "Based on experiment performed by Matthew Connell: October 29, 2026"
HULL_TITLE = "Hull Surf. Dist."
SIDE_VIEW_TITLE = "H3K27me3 and DNA, side view"
REGION_SLIDES = ("The regions measured, CD3 DMSO cell 10", "The regions measured, CD3 DMSO cell 34")
# (slide title, config title), or (slide title, panel in the compile) where the config has no such slide.
RESULTS = [("Centrosome-synapse distance", "Centrosome-synapse distance"),
           ("Fraction polarized (< 2 μm)", "Fraction polarized (< 2 μm)"),
           ("Invagination depth near centrosome", "Invagination depth near centrosome"),
           ("Min curvature near vs away from centrosome", "Min curvature near vs away from centrosome"),
           ("Mean Hull Surf. Dist.: Near / Away", "Mean Hull Surf. Dist.: Near / Away"),
           ("Synapse Area", "Synapse Area"),
           ("Actin inner/outer synapse ratio", "Actin inner/outer synapse ratio"),
           ("Nuclear aspect ratio", "Nuclear aspect ratio"),
           ("Nuclear volume", "Nuclear volume"),
           ("Nuclear surface area", "Nuclear surface area"),
           ("Invagination depth over the full nucleus", "grid_panels/chull_max_D_per_experiment_grid.png"),
           ("Invagination ratio", "grid_panels/invag_ratio_per_experiment_grid.png"),
           ("Concave Ratio", "grid_panels/concave_ratio_per_experiment_grid.png"),
           ("Nucleus-centrosome closest distance", "Nucleus-centrosome closest distance")]

# The 12/19 beta-tubulin deck (FF 2026-12-22, via the director): 12/19 wells only, 7 min; MT in place of centrin.
BTUB_OUT = Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_cilio_20261219/bTub_20261219"
                "/CilioD, Jurkats, bTub, 20261219.pptx")
BTUB_CONFIG = n.CONFIGS / "config_Cilio_MT_12192026_fixed_cells.yaml"     # the panels of "MT, results, 20261219"
BTUB_AUTHOR = "Based on experiment performed by Matthew Connell: December 19, 2026"
BTUB_CENTROSOME = "Centrosome located from the MT channel."
BTUB_QUESTION = ("Inhibit ", "centrosome repositioning to the synapse?")
# The 12/19 config titles two of the October slides differently; the slides keep the October titles.
BTUB_KEYS = {"Invagination ratio": "Invagination ratio (concave + saddle faces)",
             "Concave Ratio": "Concave surface fraction"}
# FF 2026-12-23 "put it in" (via the director): the MT fraction near the centrosome after the shell MFI, both decks.
MT_FRAC = "Microtubule fraction within 2 μm of the centrosome"
MT_INVAG = "MT_loc_wrto_invag/"     # the MT counterparts of the results deck's DNA slides 34, 37, 38
BTUB_RESULTS = ([("Microtubule total signal", "Microtubule total signal"),
                 ("Microtubule perinuclear shell MFI", "Microtubule perinuclear shell MFI"),
                 (MT_FRAC, "grid_panels/MT_frac_around_cent_2um_per_experiment_grid.png")]
                + [(title, BTUB_KEYS.get(title, title)) for title, _ in RESULTS]
                + [("MT density vs distance to convex hull (mean ± SEM)", MT_INVAG + "02a_MT_avg_hulldist.tiff"),
                   ("MT enrichment in invaginations > 0.5 μm deep", MT_INVAG + "03a_MT_enrichment_hulldist_gt0.5um.png"),
                   ("MT enrichment in invaginations > 1.0 μm deep", MT_INVAG + "03b_MT_enrichment_hulldist_gt1.0um.png")])
# Deck 1 only (FF 2026-12-23 "pls add invag volume results to the ppt. also nuclearsolidity", via the director):
# (slide title, panel, after this slide). The two invag-volume panels (cells at zero on the axis line) go in as they
# stand: FF "o produce the updated deck 1 asap" (montage session, stop rule lifted for deck 1); a redraw swaps in later.
BTUB1_EXTRA = [("Nuclear solidity", "grid_panels/nuc_solidity_per_experiment_grid.png", "Nuclear surface area"),
               ("Deepest invagination volume", "grid_panels/deepest_invag_volume_per_experiment_grid.png", "Concave Ratio"),
               ("Deepest invag: frac of convex hull volume",
                "grid_panels/deepest_invag_fraction_chull_volume_per_experiment_grid.png", "Deepest invagination volume")]
XD_GRID = "crossday_bTub_DMSO7_vs_DMSO12"       # the cross-day compile's grid folder for this comparison
XD_TWINS = {"centrosome_center_z_rel_bottom_actin_plane": "centrosome_from_MT_z_cell_bottom_distance"}
XD_FIXED = "7 min (Dec 19) or 12 min (Dec 20) post-drop."

# The 12/19 ciliobrevin H3K27me3 deck (FF 2026-12-22, via the director): wells GbB1 (CD3 DMSO) and GbB4 (CD3 Cilio
# 50 μM), no centrosome; the reference is the deepest invagination. (slide title, picture, subtitle); a relative
# picture path is in the compile H3K_BASE, an absolute one in the seed-depth output H3K_SD.
H3K_BASE = ("L:/FF/Nucleus_centrosome/ciliobrevin_fixed/12192026_cilioTreatmentJurkats_"
            "/results_compilation/H3K27me3_20261221")
H3K_SD = "L:/FF/Nucleus_centrosome/ciliobrevin_fixed/12192026_cilioTreatmentJurkats_/tests/seed_depth_H3K27me3_20261221"
H3K_DATE = ", Dec 19"          # after each H3K27me3 plot title, as October's ", Oct 29" (provisional)
H3K_REL_SUB = "1 = the cell's surface average"
H3K_RATIO_SUB = ("Mean in region / mean over the surface, for each channel, within 0.25 μm of the nuclear surface; "
                 "then H3K27me3 / DNA. 1 = the cell's surface average.")     # October's (provisional)
K27 = "H3K27me3_loc_wrto_invag/"
H3K_GENERAL = [(title, f"{K27}08_H3K27me3_{metric}_per_experiment_grid.png", None) for title, metric in (
    ("Synapse Area", "actin_bottom_mask_area"),
    ("Actin inner/outer synapse ratio", "actin_bottom_inner_outer_ratio"),
    ("Nuclear aspect ratio", "nuc_aspect_ratio"),
    ("Nuclear volume", "nuc_volume_mesh"),
    ("Nuclear surface area", "nuc_SA_mesh"))]
H3K_GENERAL[5:5] = [("Invagination depth over the full nucleus", "grid_panels/chull_max_D_per_experiment_grid.png", None),
                    ("Invagination ratio", "grid_panels/invag_ratio_per_experiment_grid.png", None),
                    ("Concave Ratio", "grid_panels/concave_ratio_per_experiment_grid.png", None),
                    ("Deepest invagination volume", f"{K27}08_H3K27me3_deepest_invag_volume_per_experiment_grid.png",
                     None),
                    ("Deepest invag: frac of convex hull volume",
                     f"{K27}08_H3K27me3_deepest_invag_fraction_chull_volume_per_experiment_grid.png", None)]
_V = f"{H3K_SD}/seed_depth/violins/"
H3K_PLOTS_1219 = ([("H3K27me3 and DNA MFI", f"{_V}MFI_CHANPANEL_violin_Dec_19,_2026.png", None)]
                  + [(f"H3K27me3 and DNA around the Deepest Invag., {z}% region",
                      f"{_V}S3_f0{z}_rel_CHANPANEL_violin_Dec_19,_2026.png", H3K_REL_SUB) for z in n.SIZES]
                  + [(f"H3K27me3 / DNA around the Deepest Invag., {z}% region",
                      f"{_V}S3_f0{z}_ratio_violin_Dec_19,_2026.png", H3K_RATIO_SUB) for z in n.SIZES]
                  + [("H3K27me3 and DNA vs distance from the Deepest Invag.",
                      f"{H3K_SD}/geom_density/profiles/pocket/H3K27me3_x_DNA_geomdens_pocketdist_CHANPANEL_line_Dec_19,_2026.png",
                      "Means ± SEM per bin; no test on this plot"),
                     ("H3K27me3 and DNA density vs hull distance", f"{K27}02_chan_hulldist_H3K27me3.tiff", None),
                     ("H3K27me3 and DNA density vs min curvature", f"{K27}02_chan_mincurv_H3K27me3.tiff", None)])
H3K_RESULTS = H3K_GENERAL + [(title + H3K_DATE, path, sub) for title, path, sub in H3K_PLOTS_1219]
# Deck 3 only (FF 07:44 "go. up to you", via the director 2026-12-23): the redrawn invag-volume panels in grid_panels.
H3K_REDRAWN = {"Deepest invagination volume": ("grid_panels/deepest_invag_volume_per_experiment_grid.png",
                                               "c5b670ea2a19da57614c85f36c1a04de0d478cd199100293c01a3493ac23887c"),
               "Deepest invag: frac of convex hull volume": (
                   "grid_panels/deepest_invag_fraction_chull_volume_per_experiment_grid.png",
                   "2a6be110b5066a586c8e13f9616b50c8dbc21471d823be95e423f63fb55d9b84")}
H3K_RESULTS = [(t, H3K_REDRAWN[t][0] if t in H3K_REDRAWN else p, s) for t, p, s in H3K_RESULTS]
# Deck 4, H3K27me3 DMSO 7 vs 12 min: the cross-day recompile (director 2026-12-22). Deck 3's general slides from the
# comparison's grid folder under the metric name (as deck B's xd_panel), and the two density figures of the compile.
# No dates in titles (deck B's rule). The seed-depth slides (MFI two-panel, regions, vs distance) from its own seed-depth
# run, same figures as deck 3's without the day suffix in the file names (director 2026-12-22).
H3K_XD_BASE = "L:/FF/Nucleus_centrosome/crossday_compilations/results_crossday_H3K27me3_DMSO_7_vs_12min_20261222"
H3K_XD_SD = "L:/FF/Nucleus_centrosome/crossday_compilations/tests/seed_depth_H3K27me3_DMSO7_vs_12_20261222"
H3K_XD_GRID = "grid_panels/crossday_H3K27me3_DMSO_7_vs_12min"


def h3k_xd(rel: str) -> str:
    """Deck 3's general panel's counterpart in the deck 4 compile: <grid folder>/<metric>.png."""
    name = rel.rsplit("/", 1)[-1]
    metric = name.removeprefix("08_H3K27me3_").removesuffix("_per_experiment_grid.png")
    assert metric != name, rel
    return f"{H3K_XD_GRID}/{metric}.png"


H3K_XD_RESULTS = ([(title, h3k_xd(path), sub) for title, path, sub in H3K_GENERAL]
                  + [(title, path if path.startswith(K27) else
                      path.replace(H3K_SD, H3K_XD_SD).replace("_Dec_19,_2026", ""), sub)
                     for title, path, sub in H3K_PLOTS_1219])
# Deck 5, Dec 14 nocodazole H3K27me3, 7 and 12 min in one deck, no centrosome (FF 2026-12-22, via the director). The
# compile with the centrosome excluded from the nucleus and its seed-depth run, S3 (Deepest Invag.) files only (the
# montage session's ruling, provisional). Deck 3's slides and titles with ", Dec 14"; general panels in grid_panels.
N14_ROOT = ("L:/FF/Nucleus_centrosome/12142026_egfpCentrin2jurkats_nocoAndCilio_aCD3_7and12min_p561LP45_"
            "abAndCentrin488LP45_h405LP40_")
N14_BASE = f"{N14_ROOT}/results_compilation/H3K27me3_centexclnuc_20261223"   # recompile with FF's 12/23 exclusions
N14_SD = f"{N14_ROOT}/tests/seed_depth_H3K27me3_centexclnuc_20261223"
N14_DATE = ", Dec 14"
N14_RESULTS = ([(title, "grid_panels/" + h3k_xd(path).rsplit("/", 1)[-1].replace(".png", "_per_experiment_grid.png"), sub)
                for title, path, sub in H3K_GENERAL]
               + [(title + N14_DATE, path if path.startswith(K27) else
                   path.replace(H3K_SD, N14_SD).replace("_Dec_19,_2026", "_Dec_14,_2026"), sub)
                  for title, path, sub in H3K_PLOTS_1219])
# The page owner's part 2 titles (montage session 2026-12-22: no time point in the titles, the headings carry it): the
# XY three-panel slides split by time point (FF 2026-12-22; pages 1-2 = 7 min, 3-4 = 12 min), after the broadest-slice
# montage; the two slices through the Deepest Invag. (part 2 slides 9-10) after the 25% region plot, as in deck 3.
N14_THREE_PANEL = [f"DNA, H3K27me3, merge: {where}{N14_DATE} {k}/4"
                   for where in ("broadest slice", "deepest invag. slice") for k in (1, 2, 3, 4)]
N14_SLICES = [f"H3K27me3, slice through Deepest Invag.{N14_DATE} {k}/2" for k in (1, 2)]
N14_AFTER_BROADEST = f"H3K27me3, broadest slice of nucleus{N14_DATE}"
N14_AFTER_25 = f"H3K27me3 and DNA around the Deepest Invag., 25% region{N14_DATE}"
# Deck 6, Dec 14 nocodazole Nup153 (FF 2026-12-22, via the director): deck 5's structure with Nup153 in the slide text
# only (the figures stay as the pipeline drew them, "NPC"); the compile with the centrosome excluded from the nucleus.
N6_BASE = f"{N14_ROOT}/results_compilation/NPC_centexclnuc_20261223"   # recompile with FF's 12/23 exclusions
N6_THREE_PANEL = [t.replace("H3K27me3", "Nup153") for t in N14_THREE_PANEL]
N6_SLICES = [t.replace("H3K27me3", "Nup153") for t in N14_SLICES]
N6_AFTER_BROADEST = N14_AFTER_BROADEST.replace("H3K27me3", "Nup153")
N6_AFTER_25 = N14_AFTER_25.replace("H3K27me3", "Nup153")
# The results: deck 5's list with Nup153 in titles and subtitles, the
# NPC files, the NPC study on the centexclnuc compile; the MFI slide left out (FF 2026-12-22: "Leave slide 26 out").
N6_SD = f"{N14_ROOT}/tests/seed_depth_NPC_centexclnuc_20261223"
N6_RESULTS = [(title.replace("H3K27me3", "Nup153"),
               path.replace(N14_SD, N6_SD).replace("H3K27me3_x_DNA", "NPC_x_DNA")
                   .replace("H3K27me3_loc_wrto_invag/", "NPC_loc_wrto_invag/").replace("_H3K27me3.tiff", "_NPC.tiff"),
               sub and sub.replace("H3K27me3", "Nup153"))
              for title, path, sub in N14_RESULTS if not title.startswith("H3K27me3 and DNA MFI")]
# Decks 7-9, 5 μM nocodazole (director 2026-12-22, code released; held until the text OK, redraw hashes, _longlabels
# choice and study confirmations are relayed). prog_fixed_cells compiles. All paths absolute.
XD_ROOT = "L:/FF/Nucleus_centrosome/crossday_compilations"
# "NFAT total signal" left out of deck 7 (montage session 2026-12-22: its y label has no unit; held for FF).
NFAT_EXTRA = [("NFAT fraction within nucleus", "NFAT_nuc_fraction")]
# Deck 7A scatters after "NFAT fraction within nucleus" (director 2026-12-22, FF: "see whether things like invag
# depth correlate with what frac of nfat is within nucleus").
NFAT_SCATTERS = [(f"NFAT fraction within nucleus vs. {t}", f"{N14_ROOT}/tests/nfat_pairwise_20261221/pairwise_plots/"
                  f"Dec_14,_2026/scatters_nfat/{f}_VS_NFAT_nuc_fraction.png", None) for t, f in (
    ("invagination depth", "chull_max_D"), ("deepest invagination volume", "deepest_invag_volume"))]
# "… vs. NFAT around Deepest Invag." left out (montage session 2026-12-22: its x axis is a different reference).


def d14_results(marker: str, compile_dir: str, study: str, extra: list = ()) -> list:
    """Deck 5's results for marker in a Dec 14 compile and its study; extra grid metrics after the ten general ones."""
    base = f"{N14_ROOT}/{compile_dir}"
    out = [(t.replace("H3K27me3", marker), p.replace(N14_SD, f"{N14_ROOT}/tests/{study}").replace("H3K27me3", marker),
            s and s.replace("H3K27me3", marker)) for t, p, s in N14_RESULTS]
    out[len(H3K_GENERAL):len(H3K_GENERAL)] = [(t, f"grid_panels/{m}_per_experiment_grid.png", None) for t, m in extra]
    return [(t, p if Path(p).is_absolute() else f"{base}/{p}", s) for t, p, s in out]


def xd_noco5_results(marker: str, extra: list = (), suffix: str = "", labels: str = "") -> list:
    """Deck 4's results for marker in the untreated (Dec 19) vs Noco 5 μM (Dec 14) 7 min cross-day compile (labels:
    "" or "_longlabels") and its study, no vs-distance slide, extra grid metrics after the ten general ones."""
    comp = f"crossday_{marker}_untreated_vs_noco5_7min"
    base = f"{XD_ROOT}/results_{comp}_20261223{labels}"
    out = [(t.replace("H3K27me3", marker) + suffix,
            p.replace(H3K_XD_SD, f"{XD_ROOT}/tests/seed_depth_{marker}_untreated_vs_noco5_7min_20261223")
             .replace("crossday_H3K27me3_DMSO_7_vs_12min", comp).replace("H3K27me3", marker),
            s and s.replace("H3K27me3", marker)) for t, p, s in H3K_XD_RESULTS if " vs distance " not in t]
    out[len(H3K_GENERAL):len(H3K_GENERAL)] = [(t + suffix, f"grid_panels/{comp}/{m}.png", None) for t, m in extra]
    return [(t, p if Path(p).is_absolute() else f"{base}/{p}", s) for t, p, s in out]


# Deck 7 after FF's answers (06:44, relayed by the director 2026-12-23): "NFAT total signal" back in section A after
# the scatters (its first place), a third scatter after the two, redrawn panels (y labels "NFAT Fraction within
# Nucleus", "NFAT Total Signal"). Third scatter title: the long form if it sets as slides 16 and 17 (same pt, one
# line), else "NFAT fraction within nucleus vs. relative NFAT near invag." (montage session).
NFAT_TOTAL = ("NFAT total signal", "NFAT_total_sig")
NFAT_SCATTER3 = "NFAT fraction within nucleus vs. relative NFAT near invag."   # long form 26 pt, not 32/27 as 16/17
# {slide title: (picture path, sha256)} of the redrawn panels, as relayed; None = not relayed yet (deck 7 stops).
# Relayed by the director 2026-12-23; scatters from the new tests folder ("do not use the 12/21 ones").
D7_GRID = f"{N14_ROOT}/results_compilation/NFAT_20261223/grid_panels"   # 12/23 recompile
D7_SC = f"{N14_ROOT}/tests/nfat_pairwise_20261223/pairwise_plots/Dec_14,_2026/scatters_nfat"
D7_REDRAWN = {
    "NFAT fraction within nucleus": (f"{D7_GRID}/NFAT_nuc_fraction_per_experiment_grid.png",
                                     "2291b98defb31cfe6a24549bc0eae9d1eee61bc7dcb50bc559c81f1beaecdce0"),
    NFAT_SCATTERS[0][0]: (f"{D7_SC}/chull_max_D_VS_NFAT_nuc_fraction.png",
                          "350435020fbec190bbfd21e3612aafffd1f5426e13571b71644ba04b3825ee18"),
    NFAT_SCATTERS[1][0]: (f"{D7_SC}/deepest_invag_volume_VS_NFAT_nuc_fraction.png",
                          "0f6da7d8261b2f065ff0c57f487d523f0a19be4c2d83d677800ff86f8246cb3b"),
    NFAT_SCATTER3: (f"{D7_SC}/NFAT_deepest_region_periph_ratio_025um_VS_NFAT_nuc_fraction.png",
                    "99ab00e6f66ff6e0b8569553e897eb960f02c6f3e62d3c6d7cb568a8f8512cde"),
    NFAT_TOTAL[0]: (f"{D7_GRID}/NFAT_total_sig_per_experiment_grid.png",
                    "76cf85e1ceb2c2a4479d64845340516d96db655718103694ff7a560fb38bab91"),
    "NFAT fraction within nucleus, cross-day": (
        f"{XD_ROOT}/results_crossday_NFAT_untreated_vs_noco5_7min_20261223/grid_panels/"
        "crossday_NFAT_untreated_vs_noco5_7min/NFAT_nuc_fraction.png",
        "113411ff658a525127790d90e5ec678a6c4e3c277e8da35f8ca8701fe238eeb0")}
D7A_RESULTS = d14_results("NFAT", "results_compilation/NFAT_20261223", "seed_depth_NFAT_20261223",
                          NFAT_EXTRA + [NFAT_TOTAL])
D7A_RESULTS[len(H3K_GENERAL) + len(NFAT_EXTRA):len(H3K_GENERAL) + len(NFAT_EXTRA)] = (
    NFAT_SCATTERS + [(NFAT_SCATTER3, "(not relayed)", None)])
D7A_SPLIT = len(H3K_GENERAL) + len(NFAT_EXTRA) + len(NFAT_SCATTERS) + 1 + 1    # the results before the side views
# Cytoplasm-side NFAT (FF "go" in the montage session, released by the director 2026-12-23): three section A slides
# after the NFAT / DNA ratio slides; titles and subtitle the montage session's wording; NFAT only (no DNA shell outside).
D7_OUT_VIOLINS = f"{N14_ROOT}/tests/seed_depth_NFAT_perinuc05_20261223/seed_depth/violins"
D7_OUT_SUB = "Region mean / surface mean, within 0.5 μm outside the nuclear surface. 1 = the cell's surface average."
D7_OUTSIDE = {q: (f"NFAT outside the nucleus, Deepest Invag., {q}% region, Dec 14",
                  f"{D7_OUT_VIOLINS}/S3_f{q:03d}_rel_CHANPANEL_violin_Dec_14,_2026.png", h) for q, h in (
    (10, "9899142838065426b05f098a2e5a81814150dbd250d35bb020ef2805a2f78e33"),
    (25, "a296d116f07e1aa3d1f29fd970ac73e58c44bdb1427193bd5d88cbfb488d6499"),
    (50, "9f9aa946a36cad2f30a67d9fcdf14dc874fcbeb94dc871f25d91ef20d700c5de"))}
_k = [k for k, (t, _, _) in enumerate(D7A_RESULTS) if t.startswith("NFAT / DNA around the Deepest Invag., 50% region")]
assert len(_k) == 1 and _k[0] >= D7A_SPLIT
D7A_RESULTS[_k[0] + 1:_k[0] + 1] = [(t, f, D7_OUT_SUB) for t, f, _ in D7_OUTSIDE.values()]
# Section B scatters (FF 07:08 "go", relayed by the director 2026-12-23): the three section A titles + ", cross-day",
# right after "NFAT fraction within nucleus, cross-day"; panels from the cross-day pairwise folder.
D7B_SC = f"{XD_ROOT}/tests/nfat_pairwise_crossday_20261223/pairwise_plots/scatters_nfat"
D7_REDRAWN.update({f"{t}, cross-day": (f"{D7B_SC}/{f}", h) for t, f, h in (
    (NFAT_SCATTERS[0][0], "chull_max_D_VS_NFAT_nuc_fraction.png",
     "631410cdfa7e3409956d959af3caf349589180cc03a78c9a46a685aba60c4a4a"),
    (NFAT_SCATTERS[1][0], "deepest_invag_volume_VS_NFAT_nuc_fraction.png",
     "4c11ad9f140cbc9c8cb96e5b6666b658403ca9743dfe3f880cd94d578d1259d2"),
    (NFAT_SCATTER3, "NFAT_deepest_region_periph_ratio_025um_VS_NFAT_nuc_fraction.png",
     "8e6577f25f45d8eafd39cd4a869f0dff626afd8d07b2e305a40fa2866059449c"))})
D7B_RESULTS = xd_noco5_results("NFAT", NFAT_EXTRA, ", cross-day")
D7B_RESULTS[len(H3K_GENERAL) + len(NFAT_EXTRA):len(H3K_GENERAL) + len(NFAT_EXTRA)] = [
    (f"{t}, cross-day", "(not relayed)", None) for t in (NFAT_SCATTERS[0][0], NFAT_SCATTERS[1][0], NFAT_SCATTER3)]
# FF 2026-12-28 (via the director): section B becomes its own deck ("let's make a separate deck based on this"), deck
# 8's form, titles without ", cross-day"; deck 7 keeps section A only ("yes take them out").
D7_RESULTS = [(t, D7_REDRAWN[t][0] if D7_REDRAWN.get(t) else p, s) for t, p, s in D7A_RESULTS]
D10_RESULTS = [(t.removesuffix(", cross-day"), D7_REDRAWN[t][0] if D7_REDRAWN.get(t) else p, s)
               for t, p, s in D7B_RESULTS]
# Redrawn panels: {results slide title: sha256 relayed by the director}, checked at build time ("sha256" in an entry).
D7A_SHA256 = {"Deepest invagination volume": "b5dd8addce5e0177b97c4ea33776339f90724cac81f3085b412fb010991985a6",
              "Deepest invag: frac of convex hull volume":
                  "fc67ce0347ac4c0895263517b27f438bc2226470e350a95261ba1d0bc74dada5",
              NFAT_SCATTERS[0][0]: "d5b195b2846282241be3e4b4b39540979e48da6ea8bd687e73899df796c3c1d6",
              NFAT_SCATTERS[1][0]: "7f2f25a0d78eada425567dc79a785b77e86adaea3b75f1855ed24de06c6496e9"}
# Cross-day _20261223 compiles (director 2026-12-23): section B and deck 8's redrawn deepest-invag panels.
D7_SHA256 = {**D7A_SHA256,
             "Deepest invagination volume, cross-day": "b0e3703b61a0f3edad25bc775aac5f123f2c79a0670ded16d2a1814ec0ffcfef",
             "Deepest invag: frac of convex hull volume, cross-day":
                 "8c1d13574f011e54ca4e93bec5e203981e876be4a2f6f0e6f2cf45dee88220eb",
             **{t: v[1] for t, v in D7_REDRAWN.items() if v},
             **{t: h for t, _, h in D7_OUTSIDE.values()}}
D10_SHA256 = {t.removesuffix(", cross-day"): h for t, h in D7_SHA256.items() if t.endswith(", cross-day")}
D8_RESULTS = xd_noco5_results("H3K9me3")
D8_SHA256 = {"Deepest invagination volume": "bd088b2cf5e3f15b5a03f76d65ab3cbc1b8d17c5e637ef31e2d07b8b6ca3cc36",
             "Deepest invag: frac of convex hull volume":
                 "2fca33c52a44fd67899647f6e8ce7a81d1319840f9b5a6627d8f42242e4cd74f"}
D9_RESULTS = d14_results("H3K27ac", "results_compilation/H3K27ac_20261223", "seed_depth_H3K27ac_20261223")
D9_SHA256 = {"Deepest invagination volume": "efa597e920cfba109238fb03582dd3ff594f7d3cd0185a52f64824f8368760fe",
             "Deepest invag: frac of convex hull volume":
                 "196fddcbdfe96eee81351f1f749635fcda2cc6c5dfb81a25700d678028c20f71",
             "Nuclear aspect ratio": "47353d72c5a6363d9378df9d2d1cde8fd701851536279d53df399a897f0f79e2",
             "Actin inner/outer synapse ratio": "5edc533676b081ec463a2ac8d89b91fe0f454cedbb80d91487aaf26ad5e31c30"}


def build_montages() -> int:
    """The Oct 29 half of the two-experiment montage deck, for CilioD."""
    prs = Presentation()
    fast_image_lookup(prs)
    prs.slide_width = Inches(m.SLIDE_W)
    prs.slide_height = Inches(m.SLIDE_H)
    sink = {"prs": prs, "tags": []}
    m.new_slide = b.dated_slide
    m.COMPARE_ALL_CELLS = set()
    m.STRIP_FOOT_FONT_PT = 15
    b.add_1029(sink, "cilio")
    lst = prs.slides._sldIdLst
    els = list(lst)
    for el in els:
        lst.remove(el)
    for k in sorted(range(len(els)), key=lambda k: b.ORDER.index(sink["tags"][k])):
        lst.append(els[k])
    if MONTAGES.exists():
        m.backup_presentation(str(MONTAGES))
    prs.save(str(MONTAGES))
    print(f"[CilioD montages] {len(prs.slides)} slides -> {MONTAGES}")
    if sink.get("empty"):
        print(f"[MISSING] {len(sink['empty'])} block(s): " + "; ".join(sink["empty"]))
        return 1
    return 0


def rework_overview(slide) -> None:
    """The Noco overview for this experiment. What only the Noco plan says stays out: the question on MT
    organization and the drug in the imaging chambers."""
    n.rework_overview(slide)
    paras = slide.placeholders[1].text_frame.paragraphs
    paras[0].runs[2].text = "H3K27me3"
    for run, text in zip(paras[3].runs[2:], ("50 ", "μM", " ciliobrevin D", "", "", " treatment. ")):
        run.text = text
    paras[4].runs[0].text = "30 min pre-incubation."
    paras[5].runs[0].text = "Does ciliobrevin D treatment:"
    paras[7].runs[0].text = "Lead to less prominent nuclear "
    paras[8].runs[2].text = "Does dynein activity influence "
    paras[6]._p.getparent().remove(paras[6]._p)


def rework_overview_btub(slide) -> None:
    """The CilioD overview for the 12/19 beta-tubulin wells (FF 2026-12-22): MT for centrin and H3K27me3, no PLL
    well, the centrosome line, and the polarization question in place of the H3K27me3 one."""
    rework_overview(slide)
    body = slide.placeholders[1].text_frame
    paras = body.paragraphs
    first = paras[0]
    assert first.runs[2].text == "H3K27me3" and paras[2].text == "PLL: DMSO"
    first.runs[0].text, first.runs[1].text = "The nucleus, MT", ", and actin"
    first.runs[2]._r.getparent().remove(first.runs[2]._r)
    line = copy.deepcopy(paras[4]._p)                  # "30 min pre-incubation.": a plain first-level line
    first._p.addnext(line)
    body.paragraphs[1].runs[0].text = BTUB_CENTROSOME
    pll = body.paragraphs[3]
    pll._p.getparent().remove(pll._p)
    question = body.paragraphs[-1]
    assert question.runs[0].text == "Influence "
    for run in question.runs[2:]:
        run._r.getparent().remove(run._r)
    question.runs[0].text, question.runs[1].text = BTUB_QUESTION


def rework_overview_dmso_7_vs_12(slide) -> None:
    """The cilio bTub overview for the two DMSO wells (FF 2026-12-22): both fixation times, DMSO only, no questions
    ("no need for questions here"). The fixation line and "CD3: DMSO." are the director's wording, provisional."""
    rework_overview_btub(slide)
    body = slide.placeholders[1].text_frame
    paras = body.paragraphs
    first, cd3 = paras[0], paras[3]
    assert first.runs[-1].text.endswith("fixed at 7 min post-drop") and cd3.runs[0].text == "CD3: "
    assert paras[5].text == "Does ciliobrevin D treatment:" and len(paras) == 8
    first.runs[-1].text = first.runs[-1].text.replace("7 min post-drop", XD_FIXED)
    cd3.runs[1].text = "DMSO."
    for run in cd3.runs[2:]:
        run._r.getparent().remove(run._r)
    for para in paras[5:]:
        para._p.getparent().remove(para._p)
    title = slide.shapes.title.text_frame.paragraphs[0]
    assert title.runs[0].text == "Experimental overview and main questions" and len(title.runs) == 1
    title.runs[0].text = "Experimental overview"      # no questions on this slide (director's ruling, provisional)


def rework_overview_h3k27me3(slide) -> None:
    """The CilioD overview for the 12/19 H3K27me3 wells (FF 2026-12-22): no centrosome, no PLL well, and the
    invagination question without "near the centrosome"."""
    rework_overview(slide)
    paras = slide.placeholders[1].text_frame.paragraphs
    first, pll, question = paras[0], paras[2], paras[6]
    assert first.runs[0].text == "The nucleus, centrosome" and first.runs[1].text == ", actin, and "
    assert pll.text == "PLL: DMSO" and question.runs[1].text == "invaginations near the centrosome?"
    first.runs[0].text = "The nucleus"
    question.runs[1].text = "invaginations?"
    pll._p.getparent().remove(pll._p)


def rework_overview_h3k27me3_7_vs_12(slide) -> None:
    """The H3K27me3 overview for the two DMSO wells, Dec 19 7 min (GbB1) and Dec 20 12 min (GdA2) (FF 2026-12-22:
    "Same as the cilio H3K27me3 deck", with deck B's two-day conventions; wording the montage session's, provisional):
    both fixation times, DMSO only, no questions."""
    rework_overview_h3k27me3(slide)
    body = slide.placeholders[1].text_frame
    paras = body.paragraphs
    first, cd3 = paras[0], paras[2]
    assert first.runs[-1].text.endswith("fixed at 7 min post-drop") and cd3.runs[0].text == "CD3: "
    assert paras[4].text == "Does ciliobrevin D treatment:" and len(paras) == 7
    first.runs[-1].text = first.runs[-1].text.replace("7 min post-drop", XD_FIXED)
    cd3.runs[1].text = "DMSO."
    for run in cd3.runs[2:]:
        run._r.getparent().remove(run._r)
    for para in paras[4:]:
        para._p.getparent().remove(para._p)
    title = slide.shapes.title.text_frame.paragraphs[0]
    assert title.runs[0].text == "Experimental overview and main questions" and len(title.runs) == 1
    title.runs[0].text = "Experimental overview"


def rework_overview_noco_h3k27me3_1214(slide) -> None:
    """Deck 5's overview (FF 2026-12-22 "As proposed", lines P1-P7): October's slide 2 without the centrosome, MT, PLL
    and 5 μM lines; H3K27me3 the marker; fixed at 7 min or 12 min; October's treatment line as it is."""
    n.rework_overview(slide)
    paras = slide.placeholders[1].text_frame.paragraphs
    first, pll, cd3, mt, invag = paras[0], paras[2], paras[3], paras[6], paras[7]
    assert first.runs[0].text == "The nucleus, centrosome" and first.runs[2].text == "MT (Oct 26) or H3K27me3 (Oct 29)"
    assert first.runs[3].text.endswith("fixed at 7 min post-drop") and pll.text == "PLL: DMSO"
    assert [r.text for r in cd3.runs[2:7]] == ["5 ", "μM", " nocodazole, 10 ", "μM", " nocodazole "], cd3.text
    assert mt.runs[0].text == "Disrupt " and invag.runs[1].text == "invaginations near the centrosome?"
    first.runs[0].text, first.runs[2].text = "The nucleus", "H3K27me3"
    first.runs[3].text = first.runs[3].text.replace("7 min post-drop", "7 min or 12 min post-drop")
    cd3.runs[2].text, cd3.runs[4].text = "10 ", " nocodazole "
    for run in cd3.runs[5:7]:
        run._r.getparent().remove(run._r)
    invag.runs[0].text, invag.runs[1].text = "Lead to less prominent nuclear ", "invaginations?"
    for para in (pll, mt):
        para._p.getparent().remove(para._p)


def rework_overview_noco_nup153_1214(slide) -> None:
    """Deck 6's overview (FF 2026-12-22): deck 5's lines with Nup153 for H3K27me3, and the last line's second
    sentence dropped ("Drop that sentence")."""
    rework_overview_noco_h3k27me3_1214(slide)
    paras = slide.placeholders[1].text_frame.paragraphs
    first, last = paras[0], paras[-1]
    assert first.runs[2].text == "H3K27me3" and last.runs[0].text == "Influence ", last.text
    assert last.runs[1].text == "H3K27me3 distribution near these invaginations? " and len(last.runs) == 4, last.text
    first.runs[2].text = "Nup153"
    last.runs[1].text = "Nup153 distribution near these invaginations?"
    for run in last.runs[2:]:
        run._r.getparent().remove(run._r)


def rework_overview_noco5(slide, marker: str, fixed: str, cd3: tuple, caveat: str = None, questions: str = None):
    """Decks 7-9 (director 2026-12-22; strings provisional): deck 5's lines with marker, the fixation phrase `fixed`,
    CD3 line (untreated part, 5 μM, ending), the ruled pre-incubation line, an optional caveat line after it, and the
    questions: None (none; title "Experimental overview"), "one" (invaginations, marker) or "both" (deck 5's)."""
    rework_overview_noco_h3k27me3_1214(slide)
    paras = slide.placeholders[1].text_frame.paragraphs
    first, cd3_line, pre, last = paras[0], paras[2], paras[3], paras[-1]
    assert first.runs[3].text.endswith("fixed at 7 min or 12 min post-drop") and len(pre.runs) == 1
    assert [r.text for r in cd3_line.runs] == ["CD3: ", "DMSO, ", "10 ", "μM", " nocodazole ", "treatment. "]
    assert last.runs[1].text == "H3K27me3 distribution near these invaginations? " and len(last.runs) == 4
    first.runs[2].text = marker
    first.runs[3].text = first.runs[3].text.replace("fixed at 7 min or 12 min post-drop", fixed)
    cd3_line.runs[1].text, cd3_line.runs[2].text, cd3_line.runs[5].text = cd3
    for run in cd3_line.runs:
        if not run.text:
            run._r.getparent().remove(run._r)
    pre.runs[0].text = "30 min pre-incubation. Nocodazole also added to imaging chambers."
    if questions is None:
        for para in paras[4:]:
            para._p.getparent().remove(para._p)
        title = slide.shapes.title.text_frame.paragraphs[0]
        assert title.runs[0].text == "Experimental overview and main questions" and len(title.runs) == 1
        title.runs[0].text = "Experimental overview"
    else:
        last.runs[1].text = f"{marker} distribution near these invaginations?" + (" " if questions == "both" else "")
        for run in last.runs[2:] if questions == "one" else ():
            run._r.getparent().remove(run._r)
    if caveat:
        line = copy.deepcopy(pre._p)
        pre._p.addnext(line)
        slide.placeholders[1].text_frame.paragraphs[4].runs[0].text = caveat


XD_NOCO5_CD3 = ("untreated (Dec 19), ", "5 ", "treatment (Dec 14).")
XD_CAVEAT = "Day and treatment cannot be separated."


def rework_overview_d7(slide) -> None:
    """Dec 14 only since 2026-12-28: decks 5 and 6's fixation phrase, deck 9's CD3 line, deck 7's own question."""
    rework_overview_noco5(slide, "NFAT", "fixed at 7 min or 12 min post-drop", ("", "5 ", "treatment."), None, "one")


def rework_overview_d10(slide) -> None:
    """The NFAT untreated vs Noco deck (2026-12-28): deck 8's lines with NFAT, deck 7's NFAT question."""
    rework_overview_noco5(slide, "NFAT", "fixed at 7 min post-drop (Dec 14 and Dec 19).", XD_NOCO5_CD3, XD_CAVEAT,
                          "one")


def rework_overview_d8(slide) -> None:
    rework_overview_noco5(slide, "H3K9me3", "fixed at 7 min post-drop (Dec 14 and Dec 19).", XD_NOCO5_CD3,
                          XD_CAVEAT, "both")


def rework_overview_d9(slide) -> None:
    rework_overview_noco5(slide, "H3K27ac", "fixed at 12 min post-drop", ("", "5 ", "treatment."))


def xd_panel(rel: str) -> str:
    """A 12/19 results panel's counterpart in the cross-day compile: grid violins sit in the comparison's grid folder
    under the metric name (the MT-defined centrosome height under its own name); the rest keep their paths."""
    if rel.startswith("grid_panels/") and rel.endswith("_per_experiment_grid.png"):
        metric = rel[len("grid_panels/"):-len("_per_experiment_grid.png")]
        return f"grid_panels/{XD_GRID}/{XD_TWINS.get(metric, metric)}.png"
    return rel


# The decks in the cilio bTub form: slides 1-2 reworded, the montage part's slides, then BTUB_RESULTS.
BTUB_DECKS = {
    "--btub-20261219": {"out": BTUB_OUT, "title": TITLE_NEW, "author": BTUB_AUTHOR,
                        "overview": rework_overview_btub, "base": None, "panel": None, "mesh": "btub1219",
                        "extra": BTUB1_EXTRA,
                        "sha256": {MT_FRAC: "cf0768aef2e36521f6f8b08ce89ce8f6ecae5fdb8891ba47de8170d5e4fa6c8d",
                                   "Nuclear solidity": "61b050ea73e8721511e2c3039b71335de79b8d3e79f553b75910483c1c453f71",
                                   "Deepest invagination volume":
                                       "85822e2da7d93e03586e32f48ada260a0817c047a0be2df91516ae4fbd6ff273",
                                   "Deepest invag: frac of convex hull volume":
                                       "4e0e2251dee4e262233f1c321c08e6137c40903702e0308407419d51e47175eb"}},
    # The tubulin DMSO 7 vs 12 min cross-day deck (FF 2026-12-22, via the director): the two DMSO wells, Dec 19 7 min
    # (GbA1) and Dec 20 12 min (GdA1), panels from the two-well cross-day compile.
    "--btub-dmso-7-vs-12": {
        "out": Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_crossday_20261222"
                    "/bTub_DMSO_7_vs_12min/bTub, DMSO, 7 vs 12 min, Jurkats, 20261219 and 20261220.pptx"),
        "title": "Jurkat T Cell Nuclear Morphology and Association with the Centrosome at 7 vs 12 min",
        "author": "Based on experiments performed by Matthew Connell: December 19, 2026 and December 20, 2026",
        "overview": rework_overview_dmso_7_vs_12,
        "base": "L:/FF/Nucleus_centrosome/crossday_compilations/results_crossday_bTub_DMSO7_vs_DMSO12_20261222",
        "panel": xd_panel, "mesh": "btub_7v12",
        "extra": BTUB1_EXTRA[1:],   # the invag-volume slides (FF "go. up to you", via the director 2026-12-23)
        "sha256": {MT_FRAC: "79ccfc415f71e0ca6571333f298db348b2fe70221debb9a8bf786c6a543673f6",   # y limits redrawn
                   "Deepest invagination volume": "c841e6fc006f05a7a7c0fa0a591cd37f0bc437cecfaf6d0a178b18b0dcb32b93",
                   "Deepest invag: frac of convex hull volume":
                       "d22be2ec8d34b8ebdade72a490a92a68dc61d94a9e821cd325ee0bbfb11961c2"}},
    # The 12/19 ciliobrevin H3K27me3 deck: montage part slides 1-2, the general results, part slide 3, then the
    # H3K27me3 results ("split": montage slides and results slides before the rest).
    "--h3k27me3-20261219": {
        "out": Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_cilio_20261219"
                    "/H3K27me3_20261219/CilioD, Jurkats, H3K27me3, 20261219.pptx"),
        "title": "Effects of Ciliobrevin D Treatment on Jurkat T Cell Nuclear Morphology and H3K27me3 Distribution",
        "author": BTUB_AUTHOR, "overview": rework_overview_h3k27me3, "base": H3K_BASE, "panel": None,
        "results": H3K_RESULTS, "split": (2, len(H3K_GENERAL)), "mesh": "h3k1219",
        "sha256": {t: h for t, (_, h) in H3K_REDRAWN.items()}},
    # Deck 4, H3K27me3 DMSO 7 vs 12 min (FF 2026-12-22, via the director; working name and wording provisional).
    # Preparation only: "results" None stops the build until the cross-day recompile and seed-depth run exist.
    "--h3k27me3-dmso-7-vs-12": {
        "out": Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_crossday_20261222"
                    "/H3K27me3_DMSO_7_vs_12min/H3K27me3, DMSO, 7 vs 12 min, Jurkats, 20261219 and 20261220.pptx"),
        "title": "Jurkat T Cell Nuclear Morphology and H3K27me3 Distribution at 7 vs 12 min",
        "author": "Based on experiments performed by Matthew Connell: December 19, 2026 and December 20, 2026",
        "overview": rework_overview_h3k27me3_7_vs_12, "base": H3K_XD_BASE, "panel": None,
        "results": H3K_XD_RESULTS, "split": (2, len(H3K_GENERAL)), "mesh": "h3k_7v12"},
    # Deck 5, Dec 14 nocodazole H3K27me3 (FF 2026-12-22, via the director): montage part slides 1-2 (flattening,
    # synapse), the general results, the rest of the part (H3K27me3 and DNA side view, broadest slice), then the H3K27me3
    # results; the parts by --insert after N14_AFTER_BROADEST and N14_AFTER_25. Results go relayed 2026-12-22 after the
    # three redrawn panels (deepest_invag_volume, deepest_invag_fraction_chull_volume, nuc_SA_mesh) were swapped in.
    "--noco-h3k27me3-20261214": {
        "out": Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_noco_cilio_20261214"
                    "/H3K27me3_noco_7_and_12min/Noco, Jurkats, H3K27me3, 7 and 12 min, 20261214.pptx"),
        "title": ("Effects of High Dose Nocodazole Treatment on Jurkat T Cell Nuclear Morphology and H3K27me3 "
                  "Distribution"),
        "author": "Based on experiment performed by Matthew Connell: December 14, 2026",
        "overview": rework_overview_noco_h3k27me3_1214, "base": N14_BASE, "panel": None,
        "results": N14_RESULTS, "split": (2, len(H3K_GENERAL)), "mesh": "h3k1214"},
    # Deck 6, Dec 14 nocodazole Nup153 (FF 2026-12-22, via the director): deck 5's form. Results released 2026-12-22
    # (montage session): the NPC study on the centexclnuc compile ran; FF released the swap of four redrawn panels
    # (invag_ratio, nuc_aspect_ratio, deepest_invag_volume, deepest_invag_fraction_chull_volume) into the compile's
    # grid_panels; build only after their new hashes are relayed. MFI slide left out (FF: "Leave slide 26 out").
    # Insert anchors: N6_AFTER_BROADEST and N6_AFTER_25.
    "--noco-nup153-20261214": {
        "out": Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_noco_cilio_20261214"
                    "/Nup153_noco_7_and_12min/Noco, Jurkats, Nup153, 7 and 12 min, 20261214.pptx"),
        "title": "Effects of High Dose Nocodazole Treatment on Jurkat T Cell Nuclear Morphology and Nup153 Distribution",
        "author": "Based on experiment performed by Matthew Connell: December 14, 2026",
        "overview": rework_overview_noco_nup153_1214, "base": N6_BASE, "panel": None,
        "results": N6_RESULTS, "split": (2, len(H3K_GENERAL)), "mesh": "nup1214"},
    # Decks 7-9 (director 2026-12-22): "results" None until released, then D7/D8/D9_RESULTS. Deck 7: section A (Dec 14
    # compile) results after montage slides 1-2 and the rest of the part. Section B (cross-day) is deck 10 since
    # 2026-12-28 (FF "yes take them out"); the file name drops "and 20261219" as decks 5 and 6.
    "--noco5-nfat": {
        "out": Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_noco_cilio_20261214"
                    "/NFAT_noco5_7_and_12min/Noco, Jurkats, NFAT, 7 and 12 min, 20261214.pptx"),
        "title": "Effects of High Dose Nocodazole Treatment on Jurkat T Cell Nuclear Morphology and NFAT Distribution",
        "author": "Based on experiment performed by Matthew Connell: December 14, 2026",
        "overview": rework_overview_d7, "base": None, "panel": None,
        "results": D7_RESULTS, "sha256": D7_SHA256, "split": (2, D7A_SPLIT), "mesh": "nfat1214",
        "pending": [t for t, v in D7_REDRAWN.items() if v is None]},   # redrawn panels not relayed yet
    # Deck 10, NFAT untreated (Dec 19) vs Noco 5 μM (Dec 14) 7 min (FF 2026-12-28, via the director): deck 7's former
    # section B in deck 8's form.
    "--noco5-nfat-crossday": {
        "out": Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_crossday_20261222"
                    "/NFAT_untreated_vs_noco5_7min/NFAT, untreated vs Noco, 7 min, Jurkats, 20261214 and 20261219.pptx"),
        "title": "Effects of High Dose Nocodazole Treatment on Jurkat T Cell Nuclear Morphology and NFAT Distribution",
        "author": "Based on experiments performed by Matthew Connell: December 14, 2026 and December 19, 2026",
        "overview": rework_overview_d10, "base": None, "panel": None,
        "results": D10_RESULTS, "sha256": D10_SHA256, "mesh": "nfat_xd",
        "split": (2, len(H3K_GENERAL) + len(NFAT_EXTRA) + len(NFAT_SCATTERS) + 1)},
    "--noco5-h3k9me3-crossday": {
        "out": Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_crossday_20261222"
                    "/H3K9me3_untreated_vs_noco5_7min/H3K9me3, untreated vs Noco, 7 min, Jurkats, 20261214 and 20261219.pptx"),
        "title": "Effects of High Dose Nocodazole Treatment on Jurkat T Cell Nuclear Morphology and H3K9me3 Distribution",
        "author": "Based on experiments performed by Matthew Connell: December 14, 2026 and December 19, 2026",
        "overview": rework_overview_d8, "base": None, "panel": None,
        "results": D8_RESULTS, "sha256": D8_SHA256, "split": (2, len(H3K_GENERAL)), "mesh": "h3k9_xd"},
    "--noco5-h3k27ac": {
        "out": Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_noco_cilio_20261214"
                    "/H3K27ac_noco5_12min/Noco, Jurkats, H3K27ac, 12 min, 20261214.pptx"),
        "title": "Effects of High Dose Nocodazole Treatment on Jurkat T Cell Nuclear Morphology and H3K27ac Distribution",
        "author": "Based on experiment performed by Matthew Connell: December 14, 2026",
        "overview": rework_overview_d9, "base": None, "panel": None,   # results released 2026-12-22 (H3K27ac swap)
        "results": D9_RESULTS, "sha256": D9_SHA256, "split": (2, len(H3K_GENERAL)), "mesh": "h3k27ac1214"},
}
# FF 2026-12-23 "yes add those in" (via the director): "Nuclear solidity<suffix>" after "Nuclear surface area<suffix>",
# its panel the nuc_SA_mesh panel's own family; {suffix: relayed sha256}. Deck 7 section A, decks 8 and 9 from the
# redrawn panels (a cell was on an axis line).
SOLIDITY = {"--btub-dmso-7-vs-12": {"": "ba8770989da6ecd1b33848163a9df4bb7b5e0735a2cf77644e862dd693c54753"},
            "--h3k27me3-20261219": {"": "1a4f05833bb2c45bac56b1946a8ac6b31844410dc900bb13cfac17e31e54495e"},
            "--h3k27me3-dmso-7-vs-12": {"": "32543164ad6e1300c80c838b97124d8115bd32ad4714b67c43cc22fa7c99a205"},
            "--noco-h3k27me3-20261214": {"": "e60b2b3c452a7b1dc344a64c34677dff87ff1fa074d72e4e5df5df208a8227f7"},   # 12/23 recompile
            "--noco-nup153-20261214": {"": "09f2faf0c97b2ee3487946b90f8a6826b1133e3be60d8155596cc062c734a163"},   # 12/23 recompile
            "--noco5-nfat": {"": "ff9d54e54d29c07c9dd2ea89fc10b083d8e0bf33beb70a32a0341ecc42371672"},   # 12/23 recompile
            "--noco5-nfat-crossday": {"": "5557ab7fd29064e6cf7f78d39f5aa72becf2f90dd2f83b49babd570399151767"},
            # Redrawn (FF 07:44 "go. up to you", via the director 2026-12-23):
            "--noco5-h3k9me3-crossday": {"": "13520dc2b3ca11572793320b686c433b7b934bf3c699b352332962c352661316"},
            "--noco5-h3k27ac": {"": "885525f24a5f3e246d877d182a0c272e7791596b362cb8aae406aa9e1aca94ad"}}   # 12/23 recompile
for _flag, _sha in SOLIDITY.items():
    BTUB_DECKS[_flag]["solidity"] = _sha


def btub_results(spec: dict) -> list:
    """BTUB_RESULTS with the spec's "extra" (title, key, after title) slides put in after their anchors."""
    out = list(BTUB_RESULTS)
    for title, key, after in spec.get("extra", ()):
        k = [t for t, _ in out].index(after)
        out.insert(k + 1, (title, key))
    return out


def btub_panels(spec: dict) -> list:
    """Each BTUB_RESULTS slide's picture path: the 12/19 config's panel, or the spec's counterpart of it."""
    config = yaml.safe_load(BTUB_CONFIG.read_text(encoding="utf-8"))
    rel = {}
    for entry in config["images"]:
        if "path" in entry:
            rel.setdefault(entry.get("title"), entry["path"])
    base = spec["base"] or config["base_dir"]
    panel = spec["panel"] or (lambda r: r)
    return [f"{base}/{panel(rel.get(key, key))}" for _, key in btub_results(spec)]


def slide_title(slide) -> str:
    """A slide's title: the title placeholder, else the first text box with text (montage and mesh slides)."""
    if slide.shapes.title is not None and slide.shapes.title.text_frame.text.strip():
        return slide.shapes.title.text_frame.text
    return next((sh.text_frame.text for sh in slide.shapes if sh.has_text_frame and sh.text_frame.text.strip()), "")


def mesh_blocks(prs, part: Path, set_name: str) -> list:
    """(slide elements, "after" | "before", anchor) of a mesh part, by its set's "place": each view's sheets (title
    "<view title>[, <date>] k/n"), "pairs" (PAIR_TITLE), "regions" (October's two regions slides, as plot_slide made
    them). Anchor "hull" etc. = after that block."""
    import build_h3k27me3_10292026_mesh_decks as mesh
    st = mesh.SETS[set_name]
    titles = {v: t for v, t, _, _ in mesh.VIEWS}
    titles["pairs"] = mesh.PAIR_TITLE
    source = list(Presentation(str(part)).slides)
    used, blocks = set(), []
    for what, rel, anchor in st["place"]:
        lst = prs.slides._sldIdLst
        start = len(lst)
        if what == "regions":
            for title, sub, path in st["regions"]:
                n.plot_slide(prs, title, sub, [str(path)])
        else:
            pat = re.compile(rf"^{re.escape(titles[what])}(, [A-Z][a-z]{{2}} \d+)? \d+/\d+$")
            mine = [k for k, sl in enumerate(source)       # any text box: a legend may come before the title
                    if any(sh.has_text_frame and pat.match(sh.text_frame.text) for sh in sl.shapes)]
            if not mine:
                raise SystemExit(f"[STOP] no '{titles[what]}' sheets in {part.name}")
            used.update(mine)
            for k in mine:
                copy_slide(source[k], prs)
        blocks.append((list(lst)[start:], rel, anchor if anchor not in titles else ("block", anchor), what))
    left = [slide_title(source[k]) for k in range(len(source)) if k not in used]
    if left:
        raise SystemExit(f"[STOP] {part.name} slides not placed by set {set_name}: {left}")
    return blocks


def place_blocks(prs, order: list, blocks: list) -> list:
    """order with each block put after / before the slide with a text box starting with its anchor (exactly one), or
    after an earlier block (anchor ("block", name)); blocks at one anchor keep their list order."""
    inserted = {el for els, _, _, _ in blocks for el in els}     # anchors are the deck's own slides
    ends, placed = {}, {}
    for els, rel, anchor, name in blocks:
        if isinstance(anchor, tuple):
            pos = order.index(placed[anchor[1]][-1]) + 1
        else:
            hits = [k for k, el in enumerate(order) if el not in inserted
                    and n.has_title(prs.part.related_part(el.rId).slide, anchor)]
            if len(hits) != 1:
                raise SystemExit(f"[STOP] anchor '{anchor}': {len(hits)} slides")
            pos = ends.get((rel, anchor), hits[0] + 1 if rel == "after" else hits[0])
        order[pos:pos] = els
        if not isinstance(anchor, tuple):
            ends[(rel, anchor)] = pos + len(els)
        placed[name] = els
    return order


ALL_DECKS = Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Noco_CilioD_Dec2026_all_decks")
# The all-decks folder holds decks only: the copy it replaces is backed up beside it (montage session 2026-12-23).
ALL_DECKS_BACKUPS = ALL_DECKS.with_name(ALL_DECKS.name + "_backups")


def copy_to_all_decks(out: Path) -> None:
    """FF 2026-12-23 ("it needs to be copied automatically. they all do"): an assembled December deck written to its
    own K: path is copied, same name, into ALL_DECKS. Parts, scratch builds and superseded copies are not copied."""
    if out.resolve() not in {Path(spec["out"]).resolve() for spec in BTUB_DECKS.values()}:
        print(f"[copy] not an assembled deck path: no copy to {ALL_DECKS.name}")
        return
    dest, lock = ALL_DECKS / out.name, ALL_DECKS / f"~${out.name}"
    try:
        if lock.exists():
            raise PermissionError
        if dest.exists():   # the copy being replaced goes to ALL_DECKS_BACKUPS first; a locked copy backs up nothing
            backup_presentation(str(dest), backup_base=str(ALL_DECKS_BACKUPS))
        shutil.copyfile(out, dest)
    except PermissionError:
        print(f"COPY NOT WRITTEN: {out.name.upper()} IS OPEN ({lock.name.upper()}) IN {str(ALL_DECKS).upper()}")
        return
    src, cpy = (hashlib.sha256(f.read_bytes()).hexdigest() for f in (out, dest))
    print(f"[copy] {dest}\n[copy] source sha256 {src}\n[copy] copy sha256   {cpy}")
    assert cpy == src, "copy sha256 differs from the source"


def build_btub(montages: Path, out: Path, overrides: dict = None, spec: dict = None, omit: set = (),
               inserts: list = (), mesh_part: Path = None) -> int:
    """Slides 1-2 of the October deck reworded by spec (default: the 12/19 cilio bTub deck), the montage deck's
    slides as they are, then the results.
    overrides = {slide title: picture path} puts a redrawn panel on that results slide in place of the config's;
    omit = results slide titles left out (an interim deck while a panel waits for a redraw)."""
    spec = spec or BTUB_DECKS["--btub-20261219"]
    if "results" in spec and spec["results"] is None:
        print("[STOP] this deck's results panels are not set yet (compile not run)")
        return 1
    if spec.get("pending"):
        print("[STOP] redrawn panels not relayed yet:", spec["pending"])
        return 1
    if (out.parent / f"~${out.name}").exists():
        print(f"{out.name} is open in PowerPoint: not built")
        return 1
    overrides = overrides or {}
    if "results" in spec:                           # (title, picture, subtitle), picture absolute or in spec["base"]
        results_spec = spec["results"]
        paths = [p if Path(p).is_absolute() else f"{spec['base']}/{p}" for _, p, _ in results_spec]
    else:
        results_spec = [(title, key, None) for title, key in btub_results(spec)]
        paths = btub_panels(spec)
    results_spec, split = list(results_spec), spec.get("split")
    for sfx, want in spec.get("solidity", {}).items():
        k = [t for t, _, _ in results_spec].index(f"Nuclear surface area{sfx}")
        assert "nuc_SA_mesh" in paths[k], paths[k]
        results_spec.insert(k + 1, (f"Nuclear solidity{sfx}", None, None))
        paths.insert(k + 1, paths[k].replace("nuc_SA_mesh", "nuc_solidity"))
        if hashlib.sha256(Path(_to_open_path(paths[k + 1])).read_bytes()).hexdigest() != want:
            print(f"[STOP] Nuclear solidity{sfx}: {paths[k + 1]} is not the relayed {want[:8]}")
            return 1
        split = split and (split[0], split[1] + (k < split[1]))
    unknown = (set(overrides) | set(omit)) - {title for title, _, _ in results_spec}
    if unknown:
        print("[STOP] --panel / --omit titles not in the deck:", sorted(unknown))
        return 1
    panels = [[overrides[title]] if title in overrides else [path]
              for (title, _, _), path in zip(results_spec, paths)]
    kept = [k for k, (title, _, _) in enumerate(results_spec) if title not in omit]
    missing = [results_spec[k][0] for k in kept if not Path(_to_open_path(panels[k][0])).exists()]
    if missing:
        print("[MISSING] no plot on disk for:", missing)
        return 1
    for k, (title, _, _) in enumerate(results_spec):     # redrawn panels: the relayed sha256
        want = spec.get("sha256", {}).get(title)
        got = want and hashlib.sha256(Path(_to_open_path(panels[k][0])).read_bytes()).hexdigest()
        if got != want:
            print(f"[STOP] {title}: sha256 {got[:8]} on disk, {want[:8]} relayed")
            return 1

    prs = Presentation(str(n.SHARED))
    fast_image_lookup(prs)
    lst = prs.slides._sldIdLst
    own = list(lst)
    slides = list(prs.slides)
    assert n.swap_text(slides[0], TITLE_OLD, spec["title"]) == 1
    assert n.swap_text(slides[0], n.AUTHOR_OLD, spec["author"]) == 1
    spec["overview"](slides[1])

    start = len(lst)
    montage_slides = list(Presentation(str(montages)).slides) if montages else []
    for slide in montage_slides:
        copy_slide(slide, prs)
    added = list(lst)[start:]
    results = [n.plot_slide(prs, results_spec[k][0], results_spec[k][2], panels[k]) for k in kept]
    blocks = []
    for part, first, last, rel, anchor, *white in inserts:   # --insert (black), --insert-results (white)
        part_slides = list(Presentation(str(part)).slides)[first - 1:last]
        mark = len(lst)
        for slide in part_slides:
            copy_slide(slide, prs, black=not white)
        blocks.append((list(lst)[mark:], rel, anchor, f"{part.name} {first}-{last}"))
    if mesh_part:
        blocks += mesh_blocks(prs, mesh_part, spec["mesh"])

    for el in own[2:]:                              # Noco's montages and results
        prs.part.drop_rel(el.rId)
    for el in list(lst):
        lst.remove(el)
    n_montage, n_results = split or (len(added), len(results_spec))
    n_results = sum(1 for k in kept if k < n_results)
    order = own[:2] + added[:n_montage] + results[:n_results] + added[n_montage:] + results[n_results:]
    for el in place_blocks(prs, order, blocks):
        lst.append(el)
    out.parent.mkdir(parents=True, exist_ok=True)
    if out.exists():
        backup_presentation(str(out))
    n.drop_sections(prs)
    prs.save(str(out))
    n_in = sum(len(els) for els, _, _, _ in blocks)
    print(f"{len(prs.slides)} slides: 2 opening, {len(added)} montages, {len(results)} results, {n_in} inserted -> {out}")
    copy_to_all_decks(out)
    return 0


def build() -> int:
    if (OUT.parent / f"~${OUT.name}").exists():
        print(f"{OUT.name} is open in PowerPoint: not built")
        return 1
    config = yaml.safe_load(CONFIG.read_text(encoding="utf-8"))
    src = n.sources(config)
    ordered = yaml.safe_load(ORDERED.read_text(encoding="utf-8"))
    h3k_src, h3k_sub = n.sources(ordered), n.subtitles(ordered)
    h3k_src[None] = [f"{ordered['base_dir']}/{n.MFI_PANEL}"]
    panels = [src.get(key) or ([f"{config['base_dir']}/{key}"] if key.endswith(".png") else None) for _, key in RESULTS]
    missing = [t for t, p in zip(RESULTS, panels) if not p]
    missing += [t for t in REGION_SLIDES if not h3k_src.get(t)]
    missing += [t for _, titles in n.H3K_PLOTS for t in titles or () if not h3k_src.get(t)]
    if missing:
        print("no plots in the config for:", missing)
        return 1

    prs = Presentation(str(n.SHARED))
    fast_image_lookup(prs)
    lst = prs.slides._sldIdLst
    own = list(lst)
    slides = list(prs.slides)
    assert n.swap_text(slides[0], TITLE_OLD, TITLE_NEW) == 1
    assert n.swap_text(slides[0], n.AUTHOR_OLD, AUTHOR_NEW) == 1
    rework_overview(slides[1])

    source = list(Presentation(str(MONTAGES)).slides)
    n_regions = next(k for k, s in enumerate(source) if n.has_title(s, n.MESH_LEFT_OUT))
    source = [s for s in source if not n.has_title(s, n.MESH_LEFT_OUT)]
    pair_slides = [s for s in source if n.has_title(s, PAIR_TITLE)]
    assert pair_slides, "no pair slides in the montage deck"
    source = [s for s in source if s not in pair_slides]
    n_hull = 1 + max(k for k, s in enumerate(source) if n.has_title(s, HULL_TITLE))
    n_h3k = next(k for k, s in enumerate(source) if n.has_title(s, SIDE_VIEW_TITLE))
    start = len(lst)
    swapped = 0
    for slide in source:
        copy_slide(slide, prs)
        swapped += n.swap_text(prs.slides[len(prs.slides) - 1], n.HULL_FOOT_OLD, n.HULL_FOOT_NEW)
    assert swapped, "hull footer not found"
    added = list(lst)[start:]
    slices = [el for s, el in zip(source, added) if n.has_title(s, n.SLICE_TITLE)]
    assert len(slices) == 2, "slice slides not found"
    for slide in pair_slides:
        copy_slide(slide, prs)
        assert n.swap_text(prs.slides[len(prs.slides) - 1], PAIR_FOOT, n.PAIR_FOOT_NEW) == 1
    pairs = list(lst)[start + len(added):]

    results = [n.plot_slide(prs, title, None, paths) for (title, _), paths in zip(RESULTS, panels)]
    regions = [n.plot_slide(prs, t, h3k_sub[t], h3k_src[t]) for t in REGION_SLIDES]
    h3k = [n.plot_slide(prs, f"{title}, Oct 29", h3k_sub.get((titles or (None,))[0]),
                        [p for t in titles or (None,) for p in h3k_src[t]]) for title, titles in n.H3K_PLOTS]

    for el in own[2:]:                              # Noco's montages and results
        prs.part.drop_rel(el.rId)
    for el in list(lst):
        lst.remove(el)
    order = (own[:2] + added[:n_hull] + pairs + added[n_hull:n_h3k] + results
             + [el for el in added[n_h3k:n_regions] if el not in slices] + regions + added[n_regions:]
             + h3k[:n.N_THROUGH_NADIR_25] + slices + h3k[n.N_THROUGH_NADIR_25:])
    for el in order:
        lst.append(el)
    if OUT.exists():
        backup_presentation(str(OUT))
    n.drop_sections(prs)
    prs.save(str(OUT))
    print(f"{len(prs.slides)} slides: 2 opening, {n_h3k} montages, {len(pairs)} mesh pairs, {len(results)} results, "
          f"{len(added) - n_h3k} H3K27me3 montages, {len(regions)} region, {len(h3k)} H3K27me3 plots, "
          f"{swapped} hull footers -> {OUT}")
    return 0


if __name__ == "__main__":
    deck = next((flag for flag in BTUB_DECKS if flag in sys.argv), None)
    if deck:
        args = sys.argv[sys.argv.index(deck) + 1:]
        swaps = dict(args[k + 1].split("=", 1) for k, a in enumerate(args) if a == "--panel")
        omit = {args[k + 1] for k, a in enumerate(args) if a == "--omit"}
        inserts = []
        for k, a in enumerate(args):
            if a in ("--insert", "--insert-results"):
                part, span, rel, anchor = args[k + 1].split("|", 3)
                first, last = (int(x) for x in span.split("-"))
                assert rel in ("after", "before"), rel
                inserts.append((Path(part), first, last, rel, anchor) + ((True,) if a == "--insert-results" else ()))
        mesh_part = next((Path(args[k + 1]) for k, a in enumerate(args) if a == "--mesh"), None)
        flags = ("--panel", "--omit", "--insert", "--insert-results", "--mesh")
        rest = [a for k, a in enumerate(args) if a not in flags and (k == 0 or args[k - 1] not in flags)]
        sys.exit(build_btub(Path(rest[0]) if rest and rest[0] != "-" else None,
                            Path(rest[1]) if len(rest) > 1 else BTUB_DECKS[deck]["out"], swaps, BTUB_DECKS[deck],
                            omit, inserts, mesh_part))
    code = build_montages() if "--montages" in sys.argv else 0
    sys.exit(code or build())
