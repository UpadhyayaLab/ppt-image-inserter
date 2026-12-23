#!/usr/bin/env python
"""
Write the 12/14/2026 results-deck configs, one per marker, from October's Noco results config
(config_Noco_H3K27me3_10292026_fixed_cells.yaml, read only): the same slides in the same order, with
H3K27me3 swapped for the marker (its pipeline name in plot paths, its display name in slide text) and the
date swapped (FF 2026-12-18: "copy the previous format without deviations except where required").

Required changes: paths and title; title_size 32 instead of title_fit (repo CLAUDE.md: every new deck);
the 8 seed-depth slides come from a separate run (run_seed_depth_study), so they are left out unless
--seed-depth <folder> gives that run's output folder (FF 2026-12-18: h3k27me3 only).

Every plot path is checked on disk; a slide whose plot is missing is left out of the config and listed
(batch_insert_images keeps the template's title slide when any insertion fails). Rerun after a recompile.
Marker settings come from build_h3k27me3_10292026_compare_decks.settings() (DEC14_NAMES must be filled).

Usage (base miniforge python):
    python examples_and_configs/make_dec14_results_configs.py <marker>|dec14 [--seed-depth <folder> [--s3-only]]
          (--s3-only: only the deepest-invagination seed (S3) slides from that run, no S1/S2 slides)
          [--transport]  (NFAT: nuclear fraction and total signal grids after the NFAT / DNA slide; TRANSPORT)
          [--correlations]  (NFAT: per-well pairwise scatters after the total-signal slide; CORRELATIONS)
    python examples_and_configs/make_dec14_results_configs.py btub --exp 20261219 [--front] [--finish]
          (12/19 tubulin results deck from config_Noco_MT_10262026_fixed_cells.yaml; MT19_FRONT / MT19_REST;
           --front: the front slides and scatters only, from stable SHA-256-checked copies, while the compile runs)
    DEC14_COMPILE_ROOT=<compile folder> python examples_and_configs/make_dec14_results_configs.py h3k27me3 --exp 20261219
          (12/19 antibody wells, EXP19_MARKS: the 12/14 form from October's config; the
           centrosome slides left out and listed, these wells have no centrosome; config_Cilio_<M>_12192026_fixed_cells)
          [--seed-depth <folder> --s3-only]  (h3k27me3, nfat, h3k9me3: the seed run's deepest (S3) slides, as 12/14)
    python examples_and_configs/make_dec14_results_configs.py nfat --crossday [--finish]
          (cross-day results deck, CROSSDAY: the 12/19 slide list from the cross-day compile; --finish adds slide 1's
           wells, n and caveats)
    then: python examples_and_configs/batch_insert_images.py <written config>
    then: python examples_and_configs/make_dec14_results_configs.py <marker> --finish
          (clears slide 1's speaker notes and checks its title, FF 2026-12-18: "clear speaker notes")
"""

import os
import sys
from pathlib import Path

import yaml

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import build_h3k27me3_10292026_compare_decks as c  # noqa: E402

CONFIGS = HERE / "configs" / "fixed" / "Jurkats"
OCTOBER = CONFIGS / "config_Noco_H3K27me3_10292026_fixed_cells.yaml"
APPROVED = "Centrin2_noco_cilio_20261214_results_approved_text.yaml"
OCT_ROOT = ("L:/FF/Nucleus_centrosome/nocodazole_fixed/"
            "10292026_jurkats_noco_h3k27me3640LP45_p549LP45_egfpcentrin2488LP45_h405LP40_")
OCT_SEED = f"{OCT_ROOT}/tests/seed_depth_20261101"
OCT_DATE_TAG = "Oct_29,_2026"   # October's compile experiment name, as in file names; the seed run's own: seed_date_tag
# Markers whose compile plots the nuclear-boundary shell, not October's 0.25 μm one (NPC compile 2026-12-19):
# October's shell phrase is deleted from their subtitles, no words added (montage session for FF, 2026-12-19).
SHELL_PHRASE = "Within 0.25 μm of the nuclear surface"
BOUNDARY_SHELL = {"nup153"}
# Plots the marker's compile names differently: October path (marker swapped) -> (new path, slide title).
# Title "Nup153 MFI at Nuc Boundary" = the plot's axis label with the display name (montage session, 2026-12-19).
RENAMED = {"nup153": {"NPC_loc_wrto_invag/08_NPC_MFI_per_experiment_grid.png":
                      ("NPC_loc_wrto_invag/08_NPC_MFI_at_nuc_boundary_per_experiment_grid.png",
                       "Nup153 MFI at Nuc Boundary"),
                      # NPC recompile 2026-12-19 07:37 moved the deepest-region grids to the lead rows: 08_ -> 00_,
                      # same file name otherwise; slide titles unchanged.
                      "NPC_loc_wrto_invag/08_NPC_deepest_region_periph_ratio_025um_per_experiment_grid.png":
                      ("NPC_loc_wrto_invag/00_NPC_deepest_region_periph_ratio_025um_per_experiment_grid.png",
                       "Nup153 levels near deepest invagination"),
                      "NPC_loc_wrto_invag/08_NPC_deepest_region_periph_ratio_025um_per_experiment_grid_DNA.png":
                      ("NPC_loc_wrto_invag/00_NPC_deepest_region_periph_ratio_025um_per_experiment_grid_DNA.png",
                       "DNA levels near deepest invagination")},
           # H3K27me3 recompile 2026-12-19 08:56 did the same: 08_ -> 00_, titles unchanged.
           "h3k27me3": {"H3K27me3_loc_wrto_invag/08_H3K27me3_deepest_region_periph_ratio_025um_per_experiment_grid.png":
                        ("H3K27me3_loc_wrto_invag/00_H3K27me3_deepest_region_periph_ratio_025um_per_experiment_grid.png",
                         "H3K27me3 levels near deepest invagination"),
                        "H3K27me3_loc_wrto_invag/08_H3K27me3_deepest_region_periph_ratio_025um_per_experiment_grid_DNA.png":
                        ("H3K27me3_loc_wrto_invag/00_H3K27me3_deepest_region_periph_ratio_025um_per_experiment_grid_DNA.png",
                         "DNA levels near deepest invagination")},
           # NFAT compile 2026-12-19 18:04: the same 08_ -> 00_ names, titles unchanged.
           "nfat": {"NFAT_loc_wrto_invag/08_NFAT_deepest_region_periph_ratio_025um_per_experiment_grid.png":
                    ("NFAT_loc_wrto_invag/00_NFAT_deepest_region_periph_ratio_025um_per_experiment_grid.png",
                     "NFAT levels near deepest invagination"),
                    "NFAT_loc_wrto_invag/08_NFAT_deepest_region_periph_ratio_025um_per_experiment_grid_DNA.png":
                    ("NFAT_loc_wrto_invag/00_NFAT_deepest_region_periph_ratio_025um_per_experiment_grid_DNA.png",
                     "DNA levels near deepest invagination")},
           # H3K9me3 compile 2026-12-20 05:25:42: the same 08_ -> 00_ names, titles unchanged.
           "h3k9me3": {"H3K9me3_loc_wrto_invag/08_H3K9me3_deepest_region_periph_ratio_025um_per_experiment_grid.png":
                       ("H3K9me3_loc_wrto_invag/00_H3K9me3_deepest_region_periph_ratio_025um_per_experiment_grid.png",
                        "H3K9me3 levels near deepest invagination"),
                       "H3K9me3_loc_wrto_invag/08_H3K9me3_deepest_region_periph_ratio_025um_per_experiment_grid_DNA.png":
                       ("H3K9me3_loc_wrto_invag/00_H3K9me3_deepest_region_periph_ratio_025um_per_experiment_grid_DNA.png",
                        "DNA levels near deepest invagination")},
           # H3K27ac: the same 08_ -> 00_ names as the other 12/14 compiles; titles unchanged. Checked on disk
           # when its compile lands (a missing plot is listed and left out).
           "h3k27ac": {"H3K27ac_loc_wrto_invag/08_H3K27ac_deepest_region_periph_ratio_025um_per_experiment_grid.png":
                       ("H3K27ac_loc_wrto_invag/00_H3K27ac_deepest_region_periph_ratio_025um_per_experiment_grid.png",
                        "H3K27ac levels near deepest invagination"),
                       "H3K27ac_loc_wrto_invag/08_H3K27ac_deepest_region_periph_ratio_025um_per_experiment_grid_DNA.png":
                       ("H3K27ac_loc_wrto_invag/00_H3K27ac_deepest_region_periph_ratio_025um_per_experiment_grid_DNA.png",
                        "DNA levels near deepest invagination")}}


# Deepest-invagination lead (FF 2026-12-19: "change our headline metrics here. since cent position is not
# reliable base on deepest invag"; "make sure depth over full nucleus is in ppt"): the whole-nucleus depth grid
# and the deepest-invagination slides lead, the slides chosen by the centrosome move to the end unchanged.
# Only figures already on disk. New titles: the October title without its centrosome qualifier, or with the
# seed study's own S3 name ("Deepest Invag.", geom_density_spec.m seed_study short/banner) for S1/S2's.
CENT_KEYS = ("by_cent", "centrosome", "nuc_cent_", "near_away", "prox_vs_distal", "near_cent", "prox_over_distal",
             "centdist", "centdeepdist", "/S1_", "/S2_", "cent_polarized", "cent_global")
DEPTH_GRID = ("grid_panels/chull_max_D_per_experiment_grid.png", "Invagination depth")   # 19's title, no "near centrosome"
# Seed-depth twins: (October file-name piece, deepest file-name piece, October title piece, new title piece)
SEED_TWINS = [("seed_depth/violins/chull_max_D_by_cent_violin", "seed_depth/violins/chull_max_D_violin",
               "Invag. Depth in Cent.-Prox. Reg.", "Invag. Depth"),
              ("profiles/cent_deepest/{m}_x_DNA_geomdens_centdeepdist", "profiles/pocket/{m}_x_DNA_geomdens_pocketdist",
               "the Region Nadir", "the Deepest Invag."),
              ("/S2_", "/S3_", "the Region Nadir", "the Deepest Invag."),
              ("/S1_f010_invag", "/S3_f010_invag", "the Centrosome Projection", "the Deepest Invag.")]


# --transport (off by default; FF 2026-12-21 via the montage session: "add to the deck", for NFAT nuclear fraction
# and total NFAT right after "NFAT / DNA near deepest invagination"): compile grids in the
# variant slide "NFAT MFI" uses (grid_panels/<family>_per_experiment_grid.png, byte-identical to its file), inserted
# after the anchor slide in this order. marker -> (anchor title, [(path under the compile, slide title), ...]).
TRANSPORT = {"nfat": ("NFAT / DNA near deepest invagination",
                      # Titles provisional (montage session 2026-12-21, option B, FF to decide): TCell
                      # get_default_display_labels.m labels (lines 980, 981; 920's pattern) with the marker.
                      [("grid_panels/NFAT_nuc_fraction_per_experiment_grid.png", "NFAT fraction within nucleus"),
                       # NFAT_nuc_cyto_ratio dropped (FF 2026-12-21 via the montage session: "b", drop it).
                       ("grid_panels/NFAT_total_sig_per_experiment_grid.png", "NFAT total signal")])}


def add_transport(images: list, marker: str, base: str, changed: list) -> list:
    """The TRANSPORT slides after their anchor; stops on a missing anchor, plot or title (an explicit request)."""
    if marker not in TRANSPORT:
        sys.exit(f"[STOP] --transport: no TRANSPORT entry for {marker}")
    anchor, slides = TRANSPORT[marker]
    at = [k for k, e in enumerate(images) if e.get("title") == anchor]
    if len(at) != 1:
        sys.exit(f"[STOP] --transport: anchor '{anchor}' found {len(at)} times")
    new = []
    for path, title in slides:
        if not title:
            sys.exit(f"[STOP] --transport: no title set for {path}")
        if not exists(f"{base}/{path}"):
            sys.exit(f"[STOP] --transport: plot missing: {base}/{path}")
        new.append({"path": path, "title": title})
        changed.append(f"added (--transport): {title} ({path})")
    return images[:at[0] + 1] + new + images[at[0] + 1:]


# --correlations (off by default; FF 2026-12-21 via the montage session: "also correlations"): the pipeline's
# per-well pairwise scatters (run by "Incoming instructions" 2026-12-21), one slide per pair, 7 min left and 12 min
# right in the deck's existing two-picture positions, after the anchor slide. Wells never pooled: the combined
# 7+12 min panels are not used. marker -> (anchor title, folder under the experiment root, [well, well], subtitle,
# [(x, y, title), ...]).
CORRELATIONS = {"nfat": ("NFAT total signal",
                         "tests/nfat_pairwise_20261221/pairwise_plots/Dec_14,_2026/scatters_nfat",
                         ["CD3_Noco5uM_7min", "CD3_Noco5uM_12min"],
                         # Wording provisional (montage session 2026-12-21, option 1, FF to decide): "<y> vs <x>"
                         # with each name verbatim from an existing line of the deck; the model scatter's subtitle
                         # with the test these panels print.
                         "Across cells; Pearson, unadjusted",
                         [("NFAT_deepest_region_periph_ratio_025um", "NFAT_nuc_fraction",
                           "NFAT fraction within nucleus vs NFAT levels near deepest invagination"),
                          ("chull_max_D", "NFAT_nuc_fraction", "NFAT fraction within nucleus vs Invag. Depth"),
                          ("deepest_invag_volume", "NFAT_nuc_fraction",
                           "NFAT fraction within nucleus vs Deepest invagination volume"),
                          ("NFAT_deepest_region_periph_ratio_025um", "NFAT_MFI",
                           "NFAT MFI vs NFAT levels near deepest invagination"),
                          ("chull_max_D", "NFAT_MFI", "NFAT MFI vs Invag. Depth"),
                          ("deepest_invag_volume", "NFAT_MFI", "NFAT MFI vs Deepest invagination volume")])}


def add_correlations(images: list, marker: str, root: str, changed: list) -> list:
    """The CORRELATIONS slides after their anchor, in the positions of the deck's existing two-picture entry;
    stops on a missing anchor, plot, title or two-picture entry (an explicit request)."""
    if marker not in CORRELATIONS:
        sys.exit(f"[STOP] --correlations: no CORRELATIONS entry for {marker}")
    anchor, folder, wells, subtitle, pairs = CORRELATIONS[marker]
    at = [k for k, e in enumerate(images) if e.get("title") == anchor]
    if len(at) != 1:
        sys.exit(f"[STOP] --correlations: anchor '{anchor}' found {len(at)} times")
    two = [e["positions"] for e in images if len(e.get("images", [])) == 2 and "positions" in e]
    if not two or any(p != two[0] for p in two):
        sys.exit("[STOP] --correlations: no single existing two-picture layout to reuse")
    if not subtitle:
        sys.exit("[STOP] --correlations: no subtitle set")
    new = []
    for x, y, title in pairs:
        if not title:
            sys.exit(f"[STOP] --correlations: no title set for {x} vs {y}")
        paths = [f"{root}/{folder}/{w}/{x}_VS_{y}.png" for w in wells]
        gone = [p for p in paths if not exists(p)]
        if gone:
            sys.exit(f"[STOP] --correlations: plot missing: {gone}")
        new.append({"images": paths, "positions": [dict(p) for p in two[0]], "title": title, "subtitle": subtitle})
        changed.append(f"added (--correlations): {title} ({x}_VS_{y}.png, {' | '.join(wells)})")
    return images[:at[0] + 1] + new + images[at[0] + 1:]


# 12/19 one-well correlations: the x measures after the six 12/14 pairs, in slide order (the ONE place to add an x;
# montage session 2026-12-21: "10 x features by 2 y (20 panels)"; order: director 2026-12-21). (pipeline field, x title,
# title source). Titles: the 12/14 results deck's slide title where it has a slide for that measure, else the
# pipeline display label (TCell-3D-Morphodynamics config/get_default_display_labels.m, custom_ylabels; their micro sign written as Greek mu).
EXP19_CORR_X = {"nfat": [
    ("n_invag_regions_0p5um", "N Invag Regions (>0.5 μm deep)", "display label, get_default_display_labels.m:129"),
    ("concave_ratio", "Concave Ratio", "display label, get_default_display_labels.m:161"),
    ("invag_ratio", "Invagination Ratio", "display label, get_default_display_labels.m:163"),
    ("nuc_solidity", "Nuclear solidity", "12/14 title"),
    ("nuc_aspect_ratio", "Nuclear aspect ratio", "12/14 title"),
    ("nuc_height", "Nuclear Height (μm)", "display label, get_default_display_labels.m:74"),
    ("nuc_volume_mesh", "Nuclear volume", "12/14 title")]}
# y fields and titles, in slide-block order: the 12/14 CORRELATIONS titles' y part ("<y> vs <x>").
EXP19_CORR_Y = {"nfat": [("NFAT_nuc_fraction", "NFAT fraction within nucleus"), ("NFAT_MFI", "NFAT MFI")]}


def exp19_corr_pairs(marker: str) -> list:
    """The six 12/14 pairs in their 12/14 order, then each y block (EXP19_CORR_Y) against EXP19_CORR_X."""
    pairs = list(CORRELATIONS[marker][4])
    pairs += [(x, y, f"{yt} vs {xt}") for y, yt in EXP19_CORR_Y.get(marker, []) for x, xt, _ in EXP19_CORR_X.get(marker, [])]
    return pairs


def add_correlations_one_well(images: list, marker: str, base: str, changed: list, missing: list) -> list:
    """--correlations with --exp 20261219 (one-well markers): the CORRELATIONS pairs from the compile's own suite
    (montage session 2026-12-21: "the 12/19 NFAT compile config now carries the 12/14 'scatters_nfat' suite"), the
    one well's per-well panel (folder = its compile condition name, EXP19_MARKS), one picture per slide in the deck's
    standard picture position, after the anchor; the 12/14 titles and subtitle. The date folder is read from the
    compile (pairwise_plots/<date>/<suite>), never typed. A missing scatter is listed [MISSING] and left out."""
    if marker not in CORRELATIONS:
        sys.exit(f"[STOP] --correlations: no CORRELATIONS entry for {marker}")
    anchor, folder, _, subtitle, _ = CORRELATIONS[marker]
    pairs = exp19_corr_pairs(marker)       # the 12/14 six, then EXP19_CORR_X by EXP19_CORR_Y
    wells = c.EXP19_MARKS[marker][1]
    if len(wells) != 1:
        sys.exit(f"[STOP] --correlations --exp 20261219: one-well form only; {marker} has {len(wells)} wells")
    key, suite = wells[0][2], folder.split("/")[-1]
    at = [k for k, e in enumerate(images) if e.get("title") == anchor]
    if len(at) != 1:
        sys.exit(f"[STOP] --correlations: anchor '{anchor}' found {len(at)} times")
    dates = sorted(d.parent.name for d in Path(base, "pairwise_plots").glob(f"*/{suite}") if d.is_dir())
    date = dates[0] if len(dates) == 1 else f"<{len(dates)} date folders with {suite}>"
    new = []
    for x, y, title in pairs:
        path = f"pairwise_plots/{date}/{suite}/{key}/{x}_VS_{y}.png"
        if len(dates) != 1 or not exists(f"{base}/{path}"):
            missing.append((title, [path]))
            continue
        new.append({"path": path, "title": title, "subtitle": subtitle})
        changed.append(f"added (--correlations, one well): {title} ({path})")
    return images[:at[0] + 1] + new + images[at[0] + 1:]


# 12/19 tubulin results deck (btub --exp 20261219; off by default): October's MT results deck
# (config_Noco_MT_10262026_fixed_cells.yaml, read only), front reordered to FF's questions (montage session rulings
# 2026-12-21): lead, block 1 (centrosome position, invagination), block 2 (MT signal), then the rest in the October
# order without October 5 (centrin mask), 15 (states October's result), 32-54 (MT morphology: "right let us leave
# out tub morphology for now") and MT MFI in hull. Single slides, all cells, no subtitles (no artifact twin here).
OCT_MT = CONFIGS / "config_Noco_MT_10262026_fixed_cells.yaml"
OCT_MT_ROOT = ("L:/FF/Nucleus_centrosome/nocodazole_fixed/"
               "10262026_jurkats_noco_h3k27me3640LP35_p549LP45_egfpcentrin2488LP45_h405LP40_")
# Front: (October slide whose title is reused, or None, title, figure under the compile). Title sources: Oct = that
# slide; Dec s48 / s53 = H3K27me3, results, 20261214; the others = montage session rulings 2026-12-21.
MT19_FRONT = [(2, "Microtubule total signal", "grid_panels/MT_total_sig_per_experiment_grid.png"),
              (3, "Centrosome-synapse distance",
               "grid_panels/centrosome_center_z_rel_bottom_actin_plane_per_experiment_grid.png"),
              (None, "Fraction polarized (< 2 μm)", "centrosome_summary/cent_polarized_lt2um_fraction.png"),
              (4, "Nucleus-centrosome closest distance", "grid_panels/nuc_cent_closest_dist_per_experiment_grid.png"),
              (7, "Invagination depth near centrosome", "grid_panels/chull_max_D_by_cent_per_experiment_grid.png"),
              (8, "Invagination depth over the full nucleus", "grid_panels/chull_max_D_per_experiment_grid.png"),
              (None, "Centrosomal Invagination Index (global)",
               "grid_panels/chull_mean_D_cent_global_ratio_per_experiment_grid.png"),
              (23, "Deepest invagination volume", "grid_panels/deepest_invag_volume_per_experiment_grid.png"),
              (10, "Min curvature near vs away from centrosome", "centrosome_summary/near_away/min_near_vs_away_cent.png"),
              (11, "Mean curvature near vs away from centrosome", "centrosome_summary/near_away/mean_near_vs_away_cent.png"),
              (26, "Nuclear solidity", "grid_panels/nuc_solidity_per_experiment_grid.png"),
              (25, "Nuclear aspect ratio", "grid_panels/nuc_aspect_ratio_per_experiment_grid.png"),
              (None, "Microtubule perinuclear shell MFI", "grid_panels/MT_all_perinuc_MFI_per_experiment_grid.png"),
              (None, "MT MFI near Cent (1 μm)", "grid_panels/MT_MFI_around_cent_1um_per_experiment_grid.png"),
              (None, "MT MFI near Cent (2 μm)", "grid_panels/MT_MFI_around_cent_2um_per_experiment_grid.png"),
              (None, "MT MFI near Cent (3 μm)", "grid_panels/MT_MFI_around_cent_3um_per_experiment_grid.png")]
# Also left out: October 6 (outside-hull bar: needs the centrin mask, draws n = 0 here) and 16-17 (MT scatters: the
# 12/19 compile writes no such suite). October 18-21 = the compile's two pairwise suites, one panel per well.
MT19_REST = [9, 12, 13, 14, 18, 19, 20, 21, 22, 24, 27, 28, 29, 30, 31, *range(55, 74)]
# October 10/28 custom panels -> the compile's own figures (names as the 12/14 compiles write them).
MT19_PATHS = [("noco_bycent_plots/grid_panels_all_cells/", "grid_panels/"),
              ("noco_bycent_plots/ratio_all_cells/", "centrosome_summary/near_away_ratio/")]
# October scatter slide -> (suite folder, file stem) under pairwise_plots/Dec_19,_2026/<folder>/<well key>/, per-well
# panels left to right in compile order (wells never pooled; as CORRELATIONS). October's two-picture positions.
MT19_SCATTERS = {18: ("scatters", "centrosome_center_z_rel_bottom_actin_plane_VS_chull_max_D_by_cent"),
                 19: ("scatters", "centrosome_center_z_rel_bottom_actin_plane_VS_chull_max_D"),
                 20: ("scatters_shape", "nuc_height_VS_chull_max_D_by_cent"),
                 21: ("scatters_shape", "actin_MIP_area_VS_chull_max_D_by_cent")}
# 12/14 scatter subtitle form ("Across cells; <test>, unadjusted"). The panels print only r/p/n; the test is from the
# pipeline code (corrcoef, plot_conditions_pairwise_parfor.m:51/:54, no correction), ruled by the montage session
# 2026-12-21 with the 12/14 NFAT wording. Set to None to leave the scatter slides out (listed).
MT19_SCATTER_SUB = "Across cells; Pearson, unadjusted"


def mt19_path(p: str):
    """October MT config path -> path under the 12/19 compile; None for an artifacts-excluded twin."""
    if "artifacts_excluded" in p:
        return None
    if ":" not in p:
        return f"grid_panels/{p}"                  # October base_dir = results_compilation_20261031/grid_panels
    for comp in ("results_compilation_20261031/", "results_compilation_20261028/"):
        if p.startswith(f"{OCT_MT_ROOT}/{comp}"):
            rest = p[len(f"{OCT_MT_ROOT}/{comp}"):]
            for old, new in MT19_PATHS:
                if rest.startswith(old):
                    return new + rest[len(old):]
            return rest
    sys.exit(f"[STOP] btub: no 12/19 path for October figure {p}")


MT19_STABLE_AGE_S, MT19_STABLE_WAIT_S = 30, 5   # --front: a figure is used once 30 s old and unchanged over 5 s


def mt19_out(front: bool) -> str:
    """The 12/19 tubulin results deck; --front: the front part, named as the partial decks (", partial" after the date)."""
    out = c.settings("btub")["outs"]["results"]
    return out.replace(", 20261219.pptx", ", 20261219, front part.pptx") if front else out


def mt19_title(front: bool) -> str:
    return title_of("btub") + (", front part" if front else "")


def stable(files: list) -> dict:
    """{file: (size, mtime)} for the files whose last write is MT19_STABLE_AGE_S old and whose size and mtime are
    unchanged over MT19_STABLE_WAIT_S (the compile may still be writing; never read a half-written figure)."""
    import time
    def stat(f):
        st = os.stat(f)
        return st.st_size, st.st_mtime
    first = {f: stat(f) for f in files}
    time.sleep(MT19_STABLE_WAIT_S)
    now = time.time()
    return {f: s for f, s in first.items() if stat(f) == s and now - s[1] >= MT19_STABLE_AGE_S}


def snapshot(base: str, rels: list, ok: dict) -> tuple:
    """--front: byte copies of the stable figures into a new tests folder (the compile is still writing into base);
    a copy is kept only if its SHA-256 equals the source's and the source is unchanged since the stability check."""
    import hashlib
    import shutil
    import time
    def sha(f):
        return hashlib.sha256(Path(f).read_bytes()).hexdigest()
    snap = f"{c.EXP19_ROOT}/tests/mt_results_front_{time.strftime('%Y%m%d_%H%M%S')}"
    kept, bad = [], []
    for r in rels:
        src, dst = f"{base}/{r}", f"{snap}/{r}"
        Path(dst).parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(src, dst)
        st = os.stat(src)
        if sha(src) == sha(dst) and (st.st_size, st.st_mtime) == ok[src]:
            kept.append(r)
        else:
            bad.append(r)
    print(f"[front] {len(kept)} figures copied to {snap} (SHA-256 checked); {len(bad)} changed during the copy")
    return snap, set(kept), bad


def write_mt19(front: bool = False) -> Path:
    """The 12/19 tubulin results config (btub --exp 20261219). A slide whose figure is missing, or that has no
    text yet, is left out and listed; never an empty slide. front (--front): only MT19_FRONT and the scatter slides,
    from stable byte copies of the figures, while the compile is still running."""
    exp = c.settings("btub")
    base = exp["compile"] if os.path.isabs(exp["compile"]) else f"{exp['root']}/{exp['compile']}"
    if not exists(base):
        sys.exit(f"[STOP] btub: compile folder not found: {base}")
    out = mt19_out(front)
    cfg = yaml.safe_load(OCT_MT.read_text(encoding="utf-8"))
    oct_images = cfg["images"]
    plan, missing, untitled = [], [], []
    for n, title, path in MT19_FRONT:
        if n is not None and oct_images[n - 2]["title"] != title:
            sys.exit(f"[STOP] btub: October slide {n} title is '{oct_images[n - 2]['title']}', not '{title}'")
        plan.append((title, [path], {}))
    keys = [w[2] for w in exp["wells"]]               # compile condition keys, compile order (DMSO, Cilio)
    for n in MT19_REST:
        e = oct_images[n - 2]
        if n in MT19_SCATTERS:
            folder, stem = MT19_SCATTERS[n]
            paths = [f"pairwise_plots/Dec_19,_2026/{folder}/{k}/{stem}.png" for k in keys]
            if not MT19_SCATTER_SUB:
                untitled.append((f"{e['title']} (subtitle: the test the panels print, not set yet)", paths))
                continue
            plan.append((e["title"], paths, {"positions": [dict(p) for p in e["positions"]],
                                             "subtitle": MT19_SCATTER_SUB}))
            continue
        if front:
            continue
        paths = [q for q in (mt19_path(p) for p in (e["images"] if "images" in e else [e["path"]])) if q]
        if len(paths) != 1:                        # every other slide is one figure (pairs keep all cells)
            sys.exit(f"[STOP] btub: October slide {n} maps to {len(paths)} figures")
        plan.append((e["title"], paths, {}))
    there = {p for _, paths, _ in plan for p in paths if exists(f"{base}/{p}")}
    if front:
        ok = stable([f"{base}/{p}" for p in sorted(there)])
        unstable = {p for p in there if f"{base}/{p}" not in ok}
        base, copied, changed = snapshot(base, sorted(there - unstable), ok)
        there = copied
    images = []
    for title, paths, extra in plan:
        gone = [p for p in paths if p not in there]
        if gone:
            why = ["" if not front or p not in unstable | set(changed) else " (still being written)" for p in gone]
            missing.append((title, [g + w for g, w in zip(gone, why)]))
            continue
        images.append({"path": paths[0], "title": title} if len(paths) == 1 else
                      {"images": paths, **extra, "title": title})
    cfg.pop("title_fit", None)
    cfg.update({"output_path": out,
                "backup_dir": f"{Path(out).parent.as_posix()}/backups",
                "title_slide_text": mt19_title(front),
                "title_size": 32,
                "approved_text": c.EXP19_APPROVED.name,
                "base_dir": base,
                "images": images})
    tail = ("_front" if front else "") + (f"_{Path(out).parent.name}" if os.environ.get("DEC14_OUT_DIR") else "")
    Path(out).parent.mkdir(parents=True, exist_ok=True)
    path = CONFIGS / f"config_Cilio_MT_12192026_fixed_cells{tail}.yaml"
    head = (f"# Generated by examples_and_configs/make_dec14_results_configs.py btub --exp 20261219"
            f"{' --front' if front else ''} from {OCT_MT.name};\n"
            f"# edit the generator, not this file. 12/19/2026 MT results deck, wells in compile order.\n"
            f"# Slides left out, figure missing when written ({len(missing)}):\n"
            + "".join(f"#   {t}: {', '.join(g)}\n" for t, g in missing) +
            f"# Slides left out, text not set yet ({len(untitled)}):\n"
            + "".join(f"#   {t}: {', '.join(g)}\n" for t, g in untitled) +
            "# Build: python examples_and_configs/batch_insert_images.py <this file>\n\n")
    path.write_text(head + yaml.safe_dump(cfg, allow_unicode=True, sort_keys=False, width=200), encoding="utf-8")
    print(f"[btub 20261219{' front' if front else ''}] {len(images)} slides -> {path.name}; left out: "
          f"{len(missing)} figure missing, {len(untitled)} text not set")
    for title, gone in missing:
        print(f"  [MISSING] {title}: {', '.join(gone)}")
    for title, gone in untitled:
        print(f"  [NO TEXT] {title}: {', '.join(gone)}")
    return path


def seed_date_tag(seed: str) -> str:
    """The seed run's own date tag, read from its file names (seed_depth/violins/chull_max_D_violin_<tag>.png),
    never typed (montage session 2026-12-21)."""
    found = sorted(Path(seed, "seed_depth", "violins").glob("chull_max_D_violin_*.png"))
    if len(found) != 1:
        sys.exit(f"[STOP] --seed-depth: want one chull_max_D_violin_<date>.png in {seed}/seed_depth/violins, "
                 f"found {len(found)}")
    return found[0].stem[len("chull_max_D_violin_"):]


def is_cent(paths: list) -> bool:
    return any(k in p for p in paths for k in CENT_KEYS)


def deep_lead(images: list, mark: str, base: str, seed: str, changed: list, missing: list,
              s3_only: bool = False) -> list:
    """Lead: whole-nucleus depth grid, the deepest-region grids, the seed-depth deepest twins; then the other
    slides in order; then the centrosome slides in order; the K: placeholder stays last. s3_only (--s3-only)
    leaves out the seed run's centrosome-seed (S1/S2) slides; their deepest (S3) twins stay in the lead."""
    def paths(e):
        return e["images"] if "images" in e else [e["path"]]
    lead, middle, end, last = [], [], [], []
    grid, title = DEPTH_GRID
    if exists(f"{base}/{grid}"):
        lead.append({"path": grid, "title": title})
        changed.append(f"added (lead): {title} ({grid})")
    else:
        missing.append((title, [grid]))
    lead += [e for e in images if any(p.endswith(f"{pre}_{mark}_deepest_region_periph_ratio_025um_per_experiment_grid{s}.png")
                                      for p in paths(e) for pre in ("08", "00") for s in ("", "_DNA"))]
    # The compile's own <mark>/DNA deepest-region grid, where it writes one (NPC recompile 2026-12-19 07:37),
    # beside the deepest-region rows (data owner via the director, 2026-12-19).
    ratio = f"{mark}_loc_wrto_invag/00_{mark}_over_DNA_deepest_region_periph_ratio_025um_per_experiment_grid.png"
    if exists(f"{base}/{ratio}"):
        shown = next(e["title"].split(" levels near")[0] for e in lead if e["title"].endswith("levels near deepest invagination"))
        lead.append({"path": ratio, "title": f"{shown} / DNA near deepest invagination"})
        changed.append(f"added (lead): {lead[-1]['title']} ({ratio})")
    for e in images:
        if seed and any(seed.replace("\\", "/") in p for p in paths(e)):
            for old, new, t_old, t_new in SEED_TWINS:
                old, new = old.format(m=mark), new.format(m=mark)
                if any(old in p for p in paths(e)):
                    twin = dict(e)
                    twin_paths = [p.replace(old, new) for p in paths(e)]
                    if "images" in e:
                        twin["images"] = twin_paths
                    else:
                        twin["path"] = twin_paths[0]
                    twin["title"] = e["title"].replace(t_old, t_new)
                    gone = [p for p in twin_paths if not exists(p)]
                    if gone:
                        missing.append((twin["title"], gone))
                    else:
                        lead.append(twin)
                        changed.append(f"added (lead): {twin['title']} ({twin_paths[0].split('/')[-1]})")
                    break
    for e in images:
        if e in lead:
            continue
        # Director 2026-12-20: "Only S3 (deepest-invagination seed) figures; nothing from the centrosome seeds S1/S2"
        if s3_only and seed and any(seed.replace("\\", "/") in p for p in paths(e)):
            changed.append(f"left out (--s3-only): {e.get('title', '')}")
            continue
        if any(p.startswith("K:/") for p in paths(e)):
            last.append(e)
        elif is_cent(paths(e)):
            end.append(e)
        else:
            middle.append(e)
    changed.append(f"moved to the end (centrosome): {len(end)} slides")
    return lead + middle + end + last


def drop_shell(text: str) -> str:
    """October's subtitle without the shell phrase and its comma; nothing added."""
    parts = [p for p in text.split(", ") if p != SHELL_PHRASE]
    return ", ".join(parts)


def exists(path: str) -> bool:
    p = os.path.abspath(path)
    return os.path.exists("\\\\?\\" + p if sys.platform == "win32" else p)


def swap(text: str, new: str) -> str:
    return text.replace("H3K27me3", new)


# 12/19 wells with one untreated condition (no ciliobrevin): slide 1 titles. NFAT: montage session 2026-12-21
# ("title slide 'NFAT, December 19, 2026'"); H3K9me3: director 2026-12-21 ("confirmed; it is the title settled
# earlier for that marker's 12/19 decks"). A one-condition marker without an entry stops the build.
EXP19_TITLES = {"nfat": "NFAT, December 19, 2026", "h3k9me3": "H3K9me3, December 19, 2026"}


def title_of(marker: str) -> str:
    if c.EXP == "20261219":   # the existing 12/19 MT decks' slide 1 ("MT, single channels, 20261219.pptx")
        if marker in EXP19_TITLES:
            return EXP19_TITLES[marker]
        if marker in c.EXP19_MARKS and len(c.EXP19_MARKS[marker][1]) == 1:
            sys.exit(f"[STOP] {marker} --exp 20261219: one condition, no ciliobrevin; slide 1 title not set "
                     "(EXP19_TITLES)")
        return f"Effects of Ciliobrevin, {c.settings(marker)['mark']}, December 19, 2026"
    return f"Effects of Noco, {c.settings(marker)['mark']}, December 14, 2026"


# Cross-day results decks (--crossday; off by default). FF 2026-12-22 via the montage session: "I want resuls decks";
# "different days is fine."; "we should not mix markers in any case (for now)". One comparisons-mode compile per
# marker (TCell config/compilation/fixed/Jurkats/CrossDay), in the marker's 12/19 results deck's slide list and order
# (its generated config here, read only). Comparisons mode writes grid_panels/<suffix>/<metric>.png, not the
# <metric>_per_experiment_grid.png of the day compiles. Left out and listed, nothing redrawn: the 12/19 correlation
# scatters and seed-depth slides (not in a cross-day compile: correlation_targets off, seed depth a separate tests run)
# and any centrosome figure (Dec 14 wells only, not a cross-day comparison). Labels provisional until FF approves.
CROSSDAY_ROOT = "L:/FF/Nucleus_centrosome/crossday_compilations"
CROSSDAY_DECKS = "K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_crossday_20261222"
CROSSDAY_DATE = "20261222"
CROSSDAY_CENT = ("geom_density/near_cent", "profiles/centrosome", "profiles/bycent")   # and metrics ending _cent
# marker -> compile folder, comparison suffix, the 12/19 config whose slide list is used, the comparison as the file
# name and title say it (comps.title of the compile config after "<mark>: "), slide 1 title, slide 1 caveat lines.
# n per well and the well labels are read from <compile>/cell_counts.csv at --finish (micro sign written as Greek mu).
# Jurkats_crossday_compilation_common.m report_caveats, cut to labels (lines 1, 2, 3, 4 of that list) for an antibody
# mark with a Dec 14 well; {m} = the mark. The "cannot be separated" line is added by finish_crossday when the wells
# span two days (director 2026-12-22). The last line is the config's own words (montage session ruling 2026-12-22).
CROSSDAY_CAVEATS_DEC14 = ["Wells from different days are separate groups, never pooled",
                          "Raw intensities (MFI) include staining and exposure differences between days",
                          "Per-cell ratios are normalized within each cell",
                          "Centrosome figures left out: Dec 14 wells only, not a cross-day comparison",
                          "Dec 14: {m} and eGFP-Centrin2 share the 488 channel, centrin not masked out",
                          "Dec 14 {m} levels near the centrosome include centrin signal"]
CROSSDAY = {"nfat": {
    "compile": "results_crossday_NFAT_untreated_vs_noco5_7min_20261222",
    "suffix": "crossday_NFAT_untreated_vs_noco5_7min",
    "from": "config_Cilio_NFAT_12192026_fixed_cells.yaml",
    "comparison": "untreated vs nocodazole",
    "title": "NFAT, untreated vs nocodazole, December 14 and 19, 2026",
    "caveats": [t.format(m="NFAT") for t in CROSSDAY_CAVEATS_DEC14]},
            # director 2026-12-22: "Second cross-day deck is released: H3K9me3 untreated vs noco 5 μM"
            "h3k9me3": {
    "compile": "results_crossday_H3K9me3_untreated_vs_noco5_7min_20261222",
    "suffix": "crossday_H3K9me3_untreated_vs_noco5_7min",
    "from": "config_Cilio_H3K9me3_12192026_fixed_cells.yaml",
    "comparison": "untreated vs nocodazole",
    "title": "H3K9me3, untreated vs nocodazole, December 14 and 19, 2026",
    "caveats": [t.format(m="H3K9me3") for t in CROSSDAY_CAVEATS_DEC14]},
            # Director 2026-12-22: prepare the other three (A, B, C). Wording provisional until ruled. Optional fields:
            # "mark" (file and folder name; default DEC14_MARK), "folder" (deck folder before _crossday_<date>),
            # "keep_cent" (keep centrosome figures), "span" (slide-1 line for a compared pair spanning two days;
            # absent = CROSSDAY_SPAN when the wells span two days, None = no line).
            # A: each drug against its same-day DMSO (Jurkats_crossday_H3K27me3_drugs_7min_compilation.m comps), so
            # no compared pair spans two days.
            "h3k27me3_drugs": {
    "mark": "H3K27me3",
    "compile": "results_crossday_H3K27me3_drugs_7min_20261222",
    "suffix": "crossday_H3K27me3_drugs_7min",
    "from": "config_Cilio_H3K27me3_12192026_fixed_cells.yaml",
    "comparison": "nocodazole and ciliobrevin vs DMSO, 7 min",
    "title": "H3K27me3, nocodazole and ciliobrevin vs DMSO, 7 min, December 14 and 19, 2026",
    "span": None,
    "caveats": [t.format(m="H3K27me3") for t in CROSSDAY_CAVEATS_DEC14]},
            # B: DMSO 7 min (Dec 19) vs DMSO 12 min (Dec 20); no Dec 14 well, so the config's caveats 1-2 and its
            # no-centrosome line (Jurkats_crossday_compilation_common.m report_caveats).
            "h3k27me3_dmso": {
    "mark": "H3K27me3",
    "compile": "results_crossday_H3K27me3_DMSO_7_vs_12min_20261222",
    "suffix": "crossday_H3K27me3_DMSO_7_vs_12min",
    "from": "config_Cilio_H3K27me3_12192026_fixed_cells.yaml",
    "comparison": "DMSO 7 vs 12 min",
    "title": "H3K27me3, DMSO 7 vs 12 min, December 19 and 20, 2026",
    "span": "Day and time cannot be separated",
    "caveats": CROSSDAY_CAVEATS_DEC14[:3] + ["No centrosome metric: Dec 19 and Dec 20 wells have no centrosome channel"]},
            # C: tubulin, DMSO 7 min and ciliobrevin 7 min (Dec 19), DMSO 12 min (Dec 20); centrosome metrics kept
            # (montage session ruling 2026-12-22); the config's caveats 1-2 only (is_mt: no centrosome or 488 line).
            # The 12/19 MT deck: folder bTub_20261219, file "MT, results, ...".
            "btub": {
    "mark": "MT",
    "folder": "bTub",
    "compile": "results_crossday_bTub_DMSO_7_vs_12min_20261222",
    "suffix": "crossday_bTub_DMSO_7_vs_12min",
    "from": "config_Cilio_MT_12192026_fixed_cells.yaml",
    "comparison": "DMSO 7 vs 12 min and ciliobrevin",
    "title": "MT, DMSO 7 vs 12 min and ciliobrevin, December 19 and 20, 2026",
    "keep_cent": True,
    # 12/19 metric -> the cross-day compile's field for it. Montage session ruling 2026-12-22, on "Incoming
    # instructions"' word: same values and y-label as the canonical field in an MT-only dataset
    # (unify_centrosome_synapse_dist.m lines 16-17).
    "metric_twins": {"centrosome_center_z_rel_bottom_actin_plane": "centrosome_from_MT_z_cell_bottom_distance"},
    "span": "DMSO 7 vs 12 min: day and time cannot be separated",
    "caveats": CROSSDAY_CAVEATS_DEC14[:3]}}
# Switches awaiting rulings (director 2026-12-22: "one switch changes both decks"):
# CROSSDAY_SEED_TWINS: a 12/19 seed-run slide takes the cross-day compile's figure of the same file name (date tag
#   dropped) where the compile draws one (the pocket-distance profile); False = every seed-run slide left out.
# CROSSDAY_DROP_PARTIAL: drop "Partial cells left out" from the 12/19 subtitles (the cross-day configs set
#   apply_partial_exclusions = false); False = the 12/19 subtitles unchanged.
# Rulings 2026-12-22 (montage session via the director): pocket profile in (revised ruling: the seed-depth render and
# the 12/19 compile's own render have byte-identical CSVs, so it is a compile output); "Partial cells left out"
# dropped (false here).
# Ruling F1/F2 2026-12-22 (montage session via the director; replaces the keep-ruling): pocket profile out. The
# compile's figure says "pocket" and its edge line is one value across both days; fixing it needs a plotter change.
CROSSDAY_SEED_TWINS = False
CROSSDAY_POCKET_GONE = ("left out: figure text says 'pocket' and its edge line is one value across both days; "
                        "needs a plotter change")
CROSSDAY_DROP_PARTIAL = True
CROSSDAY_PARTIAL = "Partial cells left out"
CROSSDAY_SPAN = "Day and treatment cannot be separated"    # director 2026-12-22, for a pair spanning two days
CROSSDAY_BOX = "Cross-day wells and caveats"               # slide 1 text box name (replaced on a rerun of --finish)


def crossday_mark(marker: str) -> str:
    return CROSSDAY[marker].get("mark") or c.DEC14_MARK[marker]


def crossday_out(marker: str) -> str:
    spec, mk = CROSSDAY[marker], crossday_mark(marker)
    return (f"{CROSSDAY_DECKS}/{spec.get('folder', mk)}_crossday_{CROSSDAY_DATE}/"
            f"{mk}, results, {spec['comparison']}, {CROSSDAY_DATE}.pptx")


def crossday_config(marker: str) -> Path:
    comp = CROSSDAY[marker]["comparison"].replace(",", "").replace(" ", "_")
    return CONFIGS / f"config_Crossday_{crossday_mark(marker)}_{comp}_{CROSSDAY_DATE}.yaml"


def grid_twin(src_base: str, rel: str):
    """The metric of a day compile's marker-folder grid copy (e.g. NFAT_loc_wrto_invag/08_NFAT_<...>_per_experiment_grid
    .png): the one grid_panels/<metric>_per_experiment_grid.png with the same bytes; None if there is not exactly one."""
    import hashlib
    f = Path(src_base, rel)
    if not exists(str(f)):
        return None
    size, want = f.stat().st_size, hashlib.sha256(f.read_bytes()).hexdigest()
    hits = {g.name[:-len("_per_experiment_grid.png")] for g in Path(src_base, "grid_panels").glob("*_per_experiment_grid.png")
            if g.stat().st_size == size and hashlib.sha256(g.read_bytes()).hexdigest() == want}
    return hits.pop() if len(hits) == 1 else None


def write_crossday(marker: str) -> Path:
    """The cross-day results config: the 12/19 slides in order, each figure from the cross-day compile."""
    spec = CROSSDAY[marker]
    base = f"{CROSSDAY_ROOT}/{spec['compile']}"
    if not exists(base):
        sys.exit(f"[STOP] --crossday {marker}: compile folder not found: {base}")
    src_cfg = yaml.safe_load((CONFIGS / spec["from"]).read_text(encoding="utf-8"))
    src_base = src_cfg["base_dir"].replace("\\", "/")
    sfx = spec["suffix"]
    images, gone_list, changed = [], [], []
    for e in src_cfg["images"]:
        paths, title = (e["images"] if "images" in e else [e["path"]]), e.get("title", "")
        if any(p.startswith("pairwise_plots/") for p in paths):
            gone_list.append((title, "correlation scatter, not in a cross-day compile", paths))
            continue
        if any(":" in p and not p.startswith("K:/") for p in paths):        # the 12/19 seed-depth tests run
            # Its figure by the same relative name (seed run's date tag dropped) where the cross-day compile draws
            # one too (geom_density/profiles/pocket: manifest review 2026-12-22); else left out.
            twins = []
            for p in paths:
                head, _, rest = p.partition("/tests/")
                seed_root = f"{head}/tests/{rest.split('/')[0]}"
                rel = p[len(seed_root) + 1:].replace(f"_{seed_date_tag(seed_root)}.png", ".png")
                twins.append(rel if exists(f"{base}/{rel}") else None)
            if None in twins or not CROSSDAY_SEED_TWINS:
                gone_list.append((title, CROSSDAY_POCKET_GONE if None not in twins
                                  else "seed depth, not in a cross-day compile", paths))
                continue
            new = {k: v for k, v in e.items() if k not in ("path", "images")}
            images.append({"images": twins, **new} if "images" in e else {"path": twins[0], **new})
            changed.append(f"{title}: {' | '.join(paths)} -> {' | '.join(twins)}")
            continue
        new_paths, why = [], None
        for p in paths:
            if p.startswith("K:/"):                                          # the stats placeholder, as 12/19
                new_paths.append(p)
            elif p.endswith("_per_experiment_grid.png") or p.endswith("_per_experiment_grid_DNA.png"):
                metric = (p.split("/")[-1][:-len("_per_experiment_grid.png")] if p.startswith("grid_panels/")
                          else grid_twin(src_base, p))
                if metric is None:
                    why = f"no single grid_panels twin of {p} in the 12/19 compile"
                    break
                new_paths.append(f"grid_panels/{sfx}/{spec.get('metric_twins', {}).get(metric, metric)}.png")
            else:
                new_paths.append(p)                                          # same file name in the cross-day compile
        if why is None and not spec.get("keep_cent") and (any(k in q for q in new_paths for k in CROSSDAY_CENT)
                            or any(Path(q).stem.endswith("_cent") for q in new_paths) or is_cent(new_paths)):
            why = "centrosome figure, Dec 14 wells only"
        if why is None:
            miss = [q for q in new_paths if not exists(q if ":" in q else f"{base}/{q}")]
            if miss:
                why = f"not in the cross-day compile: {', '.join(miss)}"
        if why:
            gone_list.append((title, why, paths))
            continue
        new = {k: v for k, v in e.items() if k not in ("path", "images")}
        if CROSSDAY_DROP_PARTIAL and CROSSDAY_PARTIAL in new.get("subtitle", ""):
            new["subtitle"] = ", ".join(s for s in new["subtitle"].split(", ") if s != CROSSDAY_PARTIAL)
            if not new["subtitle"]:
                del new["subtitle"]
            changed.append(f"{title}: subtitle without '{CROSSDAY_PARTIAL}'")
        if "images" in e:
            new = {"images": new_paths, **new}
        else:
            new = {"path": new_paths[0], **new}
        images.append(new)
        if new_paths != paths:
            changed.append(f"{title}: {' | '.join(paths)} -> {' | '.join(new_paths)}")
    out = crossday_out(marker)
    cfg = dict(src_cfg)
    cfg.update({"output_path": out,
                "backup_dir": f"{Path(out).parent.as_posix()}/backups",
                "title_slide_text": spec["title"],
                "base_dir": base,
                "images": images})
    Path(out).parent.mkdir(parents=True, exist_ok=True)
    mk = crossday_mark(marker)
    path = crossday_config(marker)
    head = (f"# Generated by examples_and_configs/make_dec14_results_configs.py {marker} --crossday from {spec['from']};\n"
            f"# edit the generator, not this file. Cross-day {mk} results deck ({sfx}), the 12/19 slide list and order.\n"
            f"# Slides left out ({len(gone_list)}):\n"
            + "".join(f"#   {t}: {w}\n" for t, w, _ in gone_list) +
            f"# Figure paths changed for the cross-day compile ({len(changed)}):\n"
            + "".join(f"#   {t}\n" for t in changed) +
            "# Build: python examples_and_configs/batch_insert_images.py <this file>, then this generator with --finish\n\n")
    path.write_text(head + yaml.safe_dump(cfg, allow_unicode=True, sort_keys=False, width=200), encoding="utf-8")
    print(f"[{marker} --crossday] {len(images)} slides -> {path.name}; left out: {len(gone_list)}")
    for t, w, p in gone_list:
        print(f"  [LEFT OUT] {t}: {w} ({' | '.join(p)})")
    return path


def finish_crossday(marker: str) -> int:
    """After batch_insert_images: slide 1 title moved to the top, the wells (label and n from cell_counts.csv) and
    caveats as bullets under it, then the montage builder's notes clear and title check."""
    import csv
    import build_h3k27me3_10292026_montage_decks as mont
    from pptx import Presentation
    from pptx.util import Inches
    sys.path.insert(0, str(HERE.parent))
    from ppt_image_inserter.bullets import add_bullets
    spec, out = CROSSDAY[marker], crossday_out(marker)
    with open(f"{CROSSDAY_ROOT}/{spec['compile']}/cell_counts.csv", encoding="utf-8", newline="") as f:
        rows = list(csv.DictReader(f))
    wells = [f"{r['Label'].replace('µ', 'μ')}: n = {r['FilteredCells']} cells" for r in rows]
    span = (spec["span"] if "span" in spec else
            CROSSDAY_SPAN if len({r["Condition"].split("_")[0] for r in rows}) > 1 else None)
    items = ([("Wells", 0)] + [(w, 1) for w in wells] + [("Caveats", 0)]
             + [(t, 1) for t in ([span] if span else []) + spec["caveats"]])
    prs = Presentation(out)
    slide = prs.slides[0]
    for sh in [s for s in slide.shapes if s.name == CROSSDAY_BOX]:
        sh._element.getparent().remove(sh._element)
    slide.shapes.title.top, slide.shapes.title.height = Inches(0.3), Inches(1.4)
    tb = add_bullets(slide, items, 0.9, 1.9, 11.6, 5.3, size=24, sub_char="•", main_bold=True)
    tb.name = CROSSDAY_BOX
    prs.save(out)
    print(f"Slide 1: {len(items)} lines ({len(wells)} wells)")
    for t, lv in items:
        print(f"  {'  ' * lv}{t}")
    return mont.finish_title_slide(out, spec["title"])


def tagged(out: str, name_tag: str = None) -> str:
    """--name-tag <tag>: the deck as "<name>, <tag>.pptx" beside the plain-name one (config name unchanged)."""
    return f"{out[:-len('.pptx')]}, {name_tag}.pptx" if name_tag else out


def finish(marker: str, front: bool = False, name_tag: str = None) -> int:
    """After batch_insert_images: slide 1 notes cleared, title checked (the montage builder's step)."""
    import build_h3k27me3_10292026_montage_decks as mont
    if c.EXP == "20261219" and marker == "btub":
        return mont.finish_title_slide(mt19_out(front), mt19_title(front))
    return mont.finish_title_slide(tagged(c.settings(marker)["outs"]["results"], name_tag), title_of(marker))


def write(marker: str, seed: str = None, s3_only: bool = False, transport: bool = False,
          correlations: bool = False, name_tag: str = None) -> Path:
    exp = c.settings(marker)
    mark, shown = c.DEC14_MARK[marker], exp["mark"]
    base = exp["compile"] if os.path.isabs(exp["compile"]) else f"{exp['root']}/{exp['compile']}"  # DEC14_COMPILE_ROOT
    out = tagged(exp["outs"]["results"], name_tag)
    cfg = yaml.safe_load(OCTOBER.read_text(encoding="utf-8"))
    images, dropped, missing, changed = [], 0, [], []
    exp19 = c.EXP == "20261219"     # 12/19 antibody wells (<mark> --exp 20261219; off by default)
    seed_tag = seed_date_tag(seed) if seed else None
    for entry in cfg["images"]:
        paths = entry["images"] if "images" in entry else [entry["path"]]
        if any(OCT_SEED in p for p in paths):
            if not seed:
                dropped += 1
                if exp19:   # montage session 2026-12-21: no 12/19 seed-depth run yet; listed as left out, not [MISSING]
                    title = swap(entry.get("title", ""), shown).replace(" · ", ", ")
                    shown_paths = [swap(p, mark) for p in paths]     # October's H3K27me3 -> the marker, as below
                    twin = next(((o.format(m=mark), n.format(m=mark), to, tn) for o, n, to, tn in SEED_TWINS
                                 if any(o.format(m=mark) in p for p in shown_paths)), None)
                    if twin:
                        changed.append(f"left out (no 12/19 seed-depth run): {title.replace(twin[2], twin[3])} "
                                       f"({shown_paths[0].replace(OCT_SEED + '/', '').replace(twin[0], twin[1])})")
                    changed.append(f"left out (no centrosome in these wells): {title} "
                                   f"({shown_paths[0].replace(OCT_SEED + '/', '')})")
                continue
            paths = [p.replace(OCT_SEED, seed.replace("\\", "/")).replace(OCT_DATE_TAG, seed_tag) for p in paths]
        paths = [swap(p, mark) if not p.startswith("K:/") else p for p in paths]   # K: = the stats placeholder
        # Slide text: marker swapped, "·" as commas (FF 2026-12-18).
        new = {k: swap(v, shown).replace(" · ", ", ") if k in ("title", "subtitle") else v for k, v in entry.items()}
        if marker in BOUNDARY_SHELL and SHELL_PHRASE in new.get("subtitle", ""):
            new["subtitle"] = drop_shell(new["subtitle"])
            if not new["subtitle"]:
                del new["subtitle"]
            changed.append(f"shell phrase removed: {new.get('title', '')}")
        for i, p in enumerate(paths):
            if p in RENAMED.get(marker, {}):
                paths[i], title = RENAMED[marker][p]
                changed.append(f"renamed plot: {new.get('title', '')} -> {title} ({paths[i]})")
                new["title"] = title
        if "images" in entry:
            new["images"] = paths
        else:
            new["path"] = paths[0]
        gone = [p for p in paths if not exists(p if ":" in p else f"{base}/{p}")]
        if gone and s3_only and seed and any(seed.replace("\\", "/") in p for p in paths):
            # --s3-only: an S1/S2 seed entry is kept only as the pattern for its S3 twin (which needs its own file,
            # checked in deep_lead) and is itself left out there, so its own file need not exist.
            images.append(new)
            continue
        if gone:              # left out and listed: a failed insertion would also keep the template's title slide
            missing.append((new.get("title", ""), gone))
            continue
        images.append(new)
    images = deep_lead(images, mark, base, seed, changed, missing, s3_only)
    if exp19 and not exp.get("centrosome", True):
        # No centrin and no MT in these wells (compare builder EXP19_MARKS): no centrosome, so the slides chosen by
        # the centrosome (is_cent, the ones deep_lead moved to the end) are left out and listed, not shown empty.
        # The seed run's root is left out of the test: its L: path holds "Nucleus_centrosome".
        root = seed.replace("\\", "/") if seed else "\0"
        gone = [e for e in images if is_cent([p.replace(root, "") for p in (e["images"] if "images" in e else [e["path"]])])]
        images = [e for e in images if e not in gone]
        for e in gone:
            changed.append(f"left out (no centrosome in these wells): {e.get('title', '')} "
                           f"({' | '.join(e['images'] if 'images' in e else [e['path']])})")
    if transport:
        images = add_transport(images, marker, base, changed)
    if correlations:
        images = (add_correlations_one_well(images, marker, base, changed, missing) if exp19
                  else add_correlations(images, marker, exp["root"], changed))
    cfg.pop("title_fit", None)
    cfg.update({"output_path": out,
                "backup_dir": f"{Path(out).parent.as_posix()}/backups",
                "title_slide_text": title_of(marker),
                "title_size": 32,
                # 12/19 antibody wells: the 12/14 results file (montage session 2026-12-21 for H3K27me3; the
                # wording is the 12/14 deck's), not the 12/19 image-deck file in exp["approved"]
                "approved_text": APPROVED,
                "base_dir": base,
                "images": images})
    # A build into another folder (DEC14_OUT_DIR) gets its own config, named after that folder; today's stays.
    tail = f"_{Path(out).parent.name}" if os.environ.get("DEC14_OUT_DIR") else ""
    Path(out).parent.mkdir(parents=True, exist_ok=True)     # batch_insert_images needs it; a new folder is empty
    path = CONFIGS / (f"config_Cilio_{shown}_12192026_fixed_cells{tail}.yaml" if exp19
                      else f"config_Noco_{shown}_12142026_fixed_cells{tail}.yaml")
    head = (f"# Generated by examples_and_configs/make_dec14_results_configs.py from {OCTOBER.name}; edit the\n"
            f"# generator, not this file. {'12/19' if exp19 else '12/14'}/2026 {shown} results deck, wells in compile "
            "order.\n"
            f"# Seed-depth slides: {'from ' + seed if seed else f'left out ({dropped})'}.\n"
            f"# Slides left out, plot missing when written ({len(missing)}):\n"
            + "".join(f"#   {t}: {', '.join(g)}\n" for t, g in missing) +
            f"# Changed from October for this marker's compile ({len(changed)}):\n"
            + "".join(f"#   {t}\n" for t in changed) +
            "# Build: python examples_and_configs/batch_insert_images.py <this file>\n\n")
    path.write_text(head + yaml.safe_dump(cfg, allow_unicode=True, sort_keys=False, width=200), encoding="utf-8")
    print(f"[{marker}] {len(images)} slides -> {path.name}; seed-depth slides left out: {dropped}; "
          f"slides left out for missing plots: {len(missing)}; changed from October: {len(changed)}")
    for t in changed:
        print(f"  [CHANGED] {t}")
    for title, gone in missing:
        print(f"  [MISSING] {title}: {', '.join(gone)}")
    return path


if __name__ == "__main__":
    args = c.use_exp(sys.argv[1:])     # --exp 20261219: the 12/19 sets (btub only here)
    seed = None
    if "--seed-depth" in args:
        k = args.index("--seed-depth")
        seed = args[k + 1]
        del args[k:k + 2]
    name_tag = None
    if "--name-tag" in args:     # 12/19 antibody wells: a second deck beside a locked one
        k = args.index("--name-tag")
        name_tag = args[k + 1]
        del args[k:k + 2]
    fin = "--finish" in args
    s3_only = "--s3-only" in args
    transport = "--transport" in args
    correlations = "--correlations" in args
    front = "--front" in args          # btub --exp 20261219 only: the front part while the compile still runs
    if front and c.EXP != "20261219":
        sys.exit("[ERROR] --front is for btub --exp 20261219 only")
    crossday = "--crossday" in args    # cross-day results decks (CROSSDAY); no other flag
    args = [a for a in args if a not in ("--finish", "--s3-only", "--transport", "--correlations", "--front",
                                         "--crossday")]
    if crossday:
        if c.EXP or seed or name_tag or s3_only or transport or correlations or front or len(args) != 1 \
                or args[0] not in CROSSDAY:
            sys.exit(f"[ERROR] --crossday takes one marker ({', '.join(CROSSDAY)}) and only --finish")
        sys.exit(finish_crossday(args[0]) if fin else (write_crossday(args[0]) and 0))
    bad = 0
    for name in c.set_names(args[0] if args else "dec14"):
        if name in c.EXPS:
            sys.exit(f"[ERROR] {name}: October configs are not generated here")
        if c.EXP == "20261219" and name != "btub" and name not in c.EXP19_MARKS:
            sys.exit(f"[ERROR] --exp 20261219: results configs for btub, {', '.join(c.EXP19_MARKS)}; not {name}")
        # 12/19 seed-depth run: H3K27me3 only, its deepest (S3) slides only (no centrosome in these wells)
        # 12/19 seed-depth runs: H3K27me3, NFAT, H3K9me3; deepest (S3) slides only (no centrosome in these wells);
        # --transport and --correlations (one-well form, from the compile): NFAT only (the 12/14 NFAT deck's form)
        if c.EXP == "20261219" and name != "btub" and (front or ((transport or correlations) and name != "nfat") or
                                                      (seed and (name not in ("h3k27me3", "nfat", "h3k9me3")
                                                                 or not s3_only))):
            sys.exit("[ERROR] --front is not set up for the 12/19 antibody wells; --transport and --correlations only "
                     "for nfat; --seed-depth only for h3k27me3, nfat and h3k9me3, with --s3-only")
        if fin:
            bad += finish(name, front, name_tag)
        elif c.EXP == "20261219" and name == "btub":
            write_mt19(front)
        else:
            write(name, seed, s3_only, transport, correlations, name_tag)
    sys.exit(1 if bad else 0)
