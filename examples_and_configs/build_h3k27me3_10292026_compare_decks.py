#!/usr/bin/env python
"""
Comparison montage decks for the 10/29/2026 H3K27me3 sets (Noco, Ciliobrevin), in
the 10/26 Noco layout (FF 2026-10-31: "format nicely like in 1026 expt"): black
slides, the conditions 2 x 2, 12 of the compile's kept cells per condition per
slide in cell-id order, side views cut at each cell's coverslip, one physical
scale per slide type.

Reuses insert_noco_10262026_montage_slides.py (xz_tiles, xy_tile, build_packed_deck,
kept_ids); only the experiment settings in EXPS differ. Every well reads
prog_fixed_cells (tile restore finished, TCell session, 2026-10-31).

"compile" in EXPS sets the kept cells (its cell_tracing.csv). A recompile under a new
folder name: change "compile" here and base_dir in the two results-deck configs, then
rebuild; otherwise the deck keeps the old kept-cell set. The path prints at build time.

Usage (base miniforge python):
    python examples_and_configs/build_h3k27me3_10292026_compare_decks.py [noco|cilio|all]
    python examples_and_configs/build_h3k27me3_10292026_compare_decks.py <marker>|dec14
        12/14 set, one deck per marker (DEC14_MARK keys; dec14 = all five); its names must be in DEC14_NAMES.
    python examples_and_configs/build_h3k27me3_10292026_compare_decks.py <h3k27me3|nfat|h3k9me3> --exp 20261219
        12/19 antibody wells (EXP19_MARKS), no centrosome families; needs the compile (EXP19_MARK_COMPILE).
    python examples_and_configs/build_h3k27me3_10292026_compare_decks.py <btub|h3k27me3> --exp 20261219 --dense
        12/19 wells, both conditions on every slide, up to 20 cells per half (DENSE_DECKS; btub = fixed-contrast MT,
        also as --mt-fixed). Partial deck while a run is going: add the shared builder's --prog-root <staged copy> /
        --only-well / --name-tag partial (file name ", partial") and --prelim (titles end ", PRELIMINARY").
"""

import csv
import os
import sys
from pathlib import Path

import numpy as np
from PIL import ImageDraw
from pptx import Presentation
from pptx.util import Inches

sys.path.insert(0, str(Path(__file__).resolve().parent))
import insert_noco_10262026_montage_slides as m  # noqa: E402
from insert_noco_10262026_montage_slides import CYAN, MAGENTA, ORANGE, RED, YELLOW  # noqa: E402

PROG ="prog_fixed_cells"
OUT_ROOT = "K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous"

H3K_XZ = ("H3K27me3_nuc_xz", "H3K27me3 and DNA, side view", [("H3K27me3", RED), ("DNA", CYAN)], True)
# wells: (well folder, label, compile condition_name, per-cell PNG source).
# xz: (family, title, channel legend, every kept cell?). Colors are the pipeline's:
# Noco sets params.actin_xz_colors (actin yellow, centrin magenta, DNA cyan) in its
# TCell dataset config; Ciliobrevin keeps the defaults (save_actin_cent_xz_mip_physical:
# actin magenta + centrin yellow; save_nuc_actin_xz_mip_physical: actin orange;
# save_cent_nuc_xz_mip_physical: centrin magenta, DNA cyan). Order as the 10/26
# combined deck, MT and hull slides dropped (no MT stain, no Blender renders yet).
EXPS = {
    "noco": {
        "root": "L:/FF/Nucleus_centrosome/nocodazole_fixed/"
                "10292026_jurkats_noco_h3k27me3640LP45_p549LP45_egfpcentrin2488LP45_h405LP40_",
        "results": "Jurkats_Noco_H3K27me3_20261029_results.mat",
        "compile": "results_compilation_20261101",
        "wells": [("G1A4_h3k27me3_PLL_dmso_", "PLL DMSO", "PLL_DMSO", PROG),
                  ("G1A1_h3k27me3_aCD3_dmso_", "CD3 DMSO", "CD3_DMSO", PROG),
                  ("G1B1_h3k27me3_aCD3_5uM_", "CD3 Noco 5μM", "CD3_Noco5uM", PROG),
                  ("G1B2_h3k27me3_aCD3_10uM_", "CD3 Noco 10μM", "CD3_Noco10uM", PROG)],
        "xz": [("actin_cent_xz_nolines", "Centrosome repositioning, side view",
                [("Actin", YELLOW), ("Centrin", MAGENTA)], True),
               ("cent_nuc_xz", "Centrosome and nucleus, side view",
                [("Centrin", MAGENTA), ("DNA", CYAN)], True),
               ("actin_nuc_xz_nolines", "Nuclear flattening, side view",
                [("Actin", YELLOW), ("DNA", CYAN)], True),
               H3K_XZ],
        "out": f"{OUT_ROOT}/Noco/H3K27me3_20261029/Noco_Jurkats_H3K27me3_compare_10292026.pptx",
        "footer": "",
    },
    "cilio": {
        "root": "L:/FF/Nucleus_centrosome/ciliobrevin_fixed/"
                "10292026_jurkats_ciliobrevin_h3k27me3640LP45_p549LP45_egfpcentrin2488LP45_h405LP40_",
        "results": "Jurkats_Ciliobrevin_H3K27me3_20261029_results.mat",
        "compile": "results_compilation_20261101",
        "wells": [("G0A4_h3k27me3_PLL_dmso_", "PLL DMSO", "PLL_DMSO", PROG),
                  ("G0A1_h3k27me3_aCD3_dmso_001", "CD3 DMSO", "CD3_DMSO", PROG),
                  ("G0B2_h3k27me3_aCD3_cilio_", "CD3 Cilio 50μM", "CD3_Cilio", PROG)],
        "xz": [("actin_cent_xz_nolines", "Centrosome repositioning, side view",
                [("Actin", MAGENTA), ("Centrin", YELLOW)], True),
               ("cent_nuc_xz", "Centrosome and nucleus, side view",
                [("Centrin", MAGENTA), ("DNA", CYAN)], True),
               ("actin_nuc_xz_nolines", "Nuclear flattening, side view",
                [("Actin", ORANGE), ("DNA", CYAN)], True),
               H3K_XZ],
        "out": f"{OUT_ROOT}/CilioD/H3K27me3_20261029/CilioD_Jurkats_H3K27me3_compare_10292026.pptx",
        "footer": "",
    },
}
# 12/14/2026 eGFP-Centrin2 set (FF 2026-12-18): one deck set per marker, 7 and 12 min wells together, in the
# October Noco format. Root, output folder, wells and slide labels come from the montage-deck builder
# (DEC14_MARKERS, dec14_conditions: one reader for both tasks); the compile condition names from
# dec14_conditions. Marker key -> the mark's channel name in Jurkats_Noco_<mark>_20261214_dataset.m.
DEC14_MARK = {"nup153": "NPC", "h3k27me3": "H3K27me3", "nfat": "NFAT", "h3k9me3": "H3K9me3", "h3k27ac": "H3K27ac"}
# Pipeline names per marker, None until confirmed on disk: fill with dec14_pipeline_names(<mark>) or the names
# found. A marker left at None stops its build.
DEC14_NAMES = {k: None for k in DEC14_MARK}
# Seen on disk 2026-12-18 in EXP/tests/npc_smoke_env_20261218/GaA1_nup153_control_7min_ (2-cell smoke) and the real
# GaA1 folders; field names seen in results_compilation_NPC_20261219/all_data.mat (2026-12-19).
DEC14_NAMES["nup153"] = {"xz": "NPC_nuc_xz", "xy": "NPC_nuc_bz", "side_sub": "NPC/side_views", "side_tile": "npc",
                         "field": "NPC", "compile": "results_compilation_NPC_20261219"}
# Seen on disk 2026-12-19 in GaB1_h3k27me3_control_7min_ (analysis running); compile folder set when it lands.
DEC14_NAMES["h3k27me3"] = {"xz": "H3K27me3_nuc_xz", "xy": "H3K27me3_nuc_bz", "side_sub": "H3K27me3/side_views",
                           "side_tile": "h3k27me3", "field": "H3K27me3", "compile": "results_compilation_H3K27me3_20261219"}
# Seen on disk 2026-12-19 in GaB2_nfat_noco5um_7min_ (NFAT_nuc_xz, NFAT_nuc_bz, NFAT/side_views/*_tile_nfat.png);
# Compile folder from the NFAT compile of 2026-12-19 18:04 (conformance PASS, per the director).
DEC14_NAMES["nfat"] = {"xz": "NFAT_nuc_xz", "xy": "NFAT_nuc_bz", "side_sub": "NFAT/side_views", "side_tile": "nfat",
                       "field": "NFAT", "compile": "results_compilation_NFAT_20261219"}
# One-well markers (GaA2 H3K9me3 Noco 5 μM 7 min, GcA2 H3K27ac Noco 5 μM 12 min): names as the pipeline code writes
# them (dec14_pipeline_names), not yet seen on disk; compile folder set when it lands (None stops the build).
for _key, _mark in (("h3k9me3", "H3K9me3"), ("h3k27ac", "H3K27ac")):
    DEC14_NAMES[_key] = {"xz": f"{_mark}_nuc_xz", "xy": f"{_mark}_nuc_bz", "side_sub": f"{_mark}/side_views",
                         "side_tile": _mark.lower(), "field": _mark, "compile": None}
# H3K9me3 names seen on disk 2026-12-20 in prog_fixed_cells/GaA2_h3k9me3_noco5um_7min_ (H3K9me3_nuc_xz, H3K9me3_nuc_bz,
# H3K9me3/side_views/*_tile_h3k9me3.png); compile of 2026-12-20 05:25:42 (conformance PASS, per the director).
DEC14_NAMES["h3k9me3"]["compile"] = "results_compilation_H3K9me3_20261220"
# H3K27ac names seen on disk 2026-12-20 in prog_fixed_cells/GcA2_h3k27ac_noco5um_12min_ (H3K27ac_nuc_xz, H3K27ac_nuc_bz,
# H3K27ac/side_views/*_tile_h3k27ac.png); compile of 2026-12-20 09:32:45 (conformance PASS, per the director).
DEC14_NAMES["h3k27ac"]["compile"] = "results_compilation_H3K27ac_20261220"
CURRENT = {}          # the set configure() last pointed the 10/26 module at
# 12/14: the 488 channel holds centrin AND the marker. Legend of that channel on the October side-view families,
# applied by extension of FF's approval (2026-12-18 side-view legend "centrin + <marker> (magenta)").
DEC14_CENT_LEGEND = "Centrin + {mark}"
# Slide text of the 12/14 decks built here (compare, side views, actin planes): lint and approved-text check after
# every build, reported, never blocking (repo CLAUDE.md).
DEC14_APPROVED = Path(__file__).resolve().parent / "configs/fixed/Jurkats/Centrin2_noco_cilio_20261214_review_approved_text.yaml"
# 12/19/2026 ciliobrevin set, β-tubulin wells (montage session 2026-12-21): off by default, chosen with
# "--exp 20261219" (use_exp), the flag the shared three-panel builder takes too; set key "btub" (agreed with
# "Awaiting implementation instructions"). Wells, compile condition names and results file from
# Jurkats_Cilio_bTub_20261219_dataset.m / _compilation.m. Labels as the shared three-panel builder's (exp19 below).
# Actin yellow: params.actin_xz_colors of that dataset config, as 12/14. No centrin in this
# set (FF). Only the actin QC deck reads this set; conditions side by side is not prepared for it.
# The antibody wells (director 2026-12-21: "their image decks follow the 12/14 formats for the same markers, without
# any centrosome family"): keys h3k27me3, nfat, h3k9me3, from Jurkats_Cilio_<mark>_20261219_dataset.m / _compilation.m
# (wells, compile condition names, results file; no centrin, no MT). Labels in the 12/14 deck form, provisional:
# H3K27me3 as the β-tubulin wells (DMSO / ciliobrevin 50 μM, the compilation config's dose); NFAT and H3K9me3 "CD3 7 min"
# (FF: "probably untreated"). The slide label and the compile condition name are separate fields. "centrosome": False drops every
# centrosome family (conditions side by side, one cell per slide); absent = True, as before.
EXP = None            # set by use_exp; None = the October and 12/14 sets, as before
EXP19_ROOT = "L:/FF/Nucleus_centrosome/ciliobrevin_fixed/12192026_cilioTreatmentJurkats_"
EXP19_DECKS = "K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_cilio_20261219"
EXP19_OUT = f"{EXP19_DECKS}/bTub_20261219"
# compile_results writes config.output_dir with the run date appended (results_compilation_<yyyymmdd>, as the 12/14
# compiles). The compile has not run: None until its folder is seen; None stops the build. DEC14_COMPILE_ROOT
# overrides, as for 12/14.
EXP19_COMPILE = None
EXP19_APPROVED = Path(__file__).resolve().parent / "configs/fixed/Jurkats/Centrin2_cilio_20261219_review_approved_text.yaml"
# key -> (mark = channel name in the dataset config, [(well folder, label, compile condition name)]); compile folder
# per key (results_compilation_<mark> + run date; None until the compile has run).
EXP19_MARKS = {
    "h3k27me3": ("H3K27me3", [("GbB1_h3k27me3_dmso_7min_", "CD3 DMSO 7 min", "CD3_DMSO"),
                              ("GbB4_h3k27me3_cilio_7min_", "CD3 Ciliobrevin 50 μM 7 min", "CD3_Cilio50uM")]),
    # Untreated wells: "CD3 7 min", montage session's provisional placeholder (2026-12-21); wording is FF's to pick.
    "nfat": ("NFAT", [("GbB3_nfat_none_7min_", "CD3 7 min", "CD3_none")]),
    "h3k9me3": ("H3K9me3", [("GbA3_h3k9me3_none_7min_", "CD3 7 min", "CD3_none")]),
}
EXP19_MARK_COMPILE = {k: None for k in EXP19_MARKS}


def use_exp(argv: list) -> list:
    """Pop "--exp <id>" from argv and set EXP; returns the rest. Only 20261219 is known. No flag = as before."""
    global EXP
    if "--exp" not in argv:
        return argv
    i = argv.index("--exp")
    if i + 1 >= len(argv) or argv[i + 1] != "20261219":
        raise SystemExit("[ERROR] --exp takes 20261219")
    EXP = argv[i + 1]
    print(f"[--exp] {EXP}")
    return argv[:i] + argv[i + 2:]


def exp19(name: str) -> dict:
    """A 12/19 set (--exp 20261219): "btub" (the fields the actin QC deck reads) or an antibody key of EXP19_MARKS."""
    if name in EXP19_MARKS:
        return exp19_mark(name)
    if name != "btub":
        raise SystemExit(f"[ERROR] --exp 20261219 sets: btub, {', '.join(EXP19_MARKS)}; not {name}")
    compile_dir = os.environ.get("DEC14_COMPILE_ROOT") or EXP19_COMPILE
    if not compile_dir:
        raise SystemExit("[ERROR] 20261219 btub: compile folder not set (compile not run yet): EXP19_COMPILE or "
                         "DEC14_COMPILE_ROOT")
    prog = os.environ.get("DEC14_PROG_ROOT") or PROG
    out_dir = os.environ.get("DEC14_OUT_DIR") or EXP19_OUT
    for key, val in (("DEC14_PROG_ROOT", prog), ("DEC14_COMPILE_ROOT", compile_dir), ("DEC14_OUT_DIR", out_dir)):
        if os.environ.get(key):
            print(f"[{key}] {name}: {val}")
    return {
        "root": EXP19_ROOT,
        "results": "Jurkats_Cilio_bTub_20261219_results.mat",
        "compile": compile_dir,
        "prog": prog,
        # Labels: montage session ruling (a), the 12/14 deck form, 2026-12-21; "CD3" provisional until FF confirms.
        "wells": [("GbA1_btub_dmso_7min_", "CD3 DMSO 7 min", "CD3_DMSO", prog),
                  ("GbA2_btub_cilio_7min_", "CD3 Ciliobrevin 50 μM 7 min", "CD3_Cilio", prog)],
        "mark": "MT",
        "actin_color": YELLOW,
        "approved": str(EXP19_APPROVED),
        "outs": {"actin_planes_QC": f"{out_dir}/MT, actin QC, 20261219.pptx",
                 # make_dec14_results_configs.py btub --exp 20261219 (12/14 "<mark>, results, <date>" naming)
                 "results": f"{out_dir}/MT, results, 20261219.pptx"},
        "footer": "",
    }


def exp19_mark(name: str) -> dict:
    """A 12/19 antibody set, in the dec14_exp form without centrosome families: the deepest-invagination slice,
    actin + DNA and mark + DNA side views, the mark top view; legend "<mark>" (no centrin in the 488 channel)."""
    mk, wells = EXP19_MARKS[name]
    compile_dir = os.environ.get("DEC14_COMPILE_ROOT") or EXP19_MARK_COMPILE[name]
    if not compile_dir:
        raise SystemExit(f"[ERROR] 20261219 {name}: compile folder not set (compile not run yet): "
                         f"EXP19_MARK_COMPILE[{name!r}] or DEC14_COMPILE_ROOT")
    prog = os.environ.get("DEC14_PROG_ROOT") or PROG
    out_dir = os.environ.get("DEC14_OUT_DIR") or f"{EXP19_DECKS}/{mk}_20261219"
    for key, val in (("DEC14_PROG_ROOT", prog), ("DEC14_COMPILE_ROOT", compile_dir), ("DEC14_OUT_DIR", out_dir)):
        if os.environ.get(key):
            print(f"[{key}] {name}: {val}")
    mark_dna = [(mk, RED), ("DNA", CYAN)]       # save_mark_nuc_xz: mark red, DNA cyan
    return {
        "root": EXP19_ROOT,
        "results": f"Jurkats_Cilio_{mk}_20261219_results.mat",
        "compile": compile_dir,
        "prog": prog,
        "wells": [(w, lab, cond, prog) for w, lab, cond in wells],
        # October's actin + DNA side view (12/19 actin_xz_colors: actin yellow, DNA cyan), then the mark's
        "xz": [EXPS["noco"]["xz"][2], (f"{mk}_nuc_xz", f"{mk} and DNA, side view", mark_dna, True)],
        "xy": [(f"{mk}_nuc_bz", f"{mk}, broadest slice of nucleus", mark_dna, True)],
        "side_sub": f"{mk}/side_views",
        "side_tile": mk.lower(),
        "side_title": f"{mk}, slice through Cent.-Prox. Reg.",
        "field": mk,
        "mark": mk,
        "chan_mark": mk,
        "actin_color": YELLOW,
        "centrosome": False,
        "approved": str(EXP19_APPROVED),
        "out": f"{out_dir}/{mk}, conditions side by side, 20261219.pptx",
        "outs": {"side_views": f"{out_dir}/{mk}, one cell per slide, 20261219.pptx",
                 "actin_planes_QC": f"{out_dir}/{mk}, actin QC, 20261219.pptx",
                 # make_dec14_results_configs.py <mark> --exp 20261219 (12/14 "<mark>, results, <date>" naming)
                 "results": f"{out_dir}/{mk}, results, 20261219.pptx"},
        "footer": "",
    }


def report_text(deck) -> int:
    """Lint and approved-text problems of a 12/14 (or --exp) deck, printed; returns their count."""
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
    from ppt_image_inserter import deck_strings, lint_presentation, load_approved, unapproved
    prs = Presentation(str(deck))
    lint = lint_presentation(prs)
    bad = unapproved(deck_strings(prs), load_approved(CURRENT.get("approved", DEC14_APPROVED)))
    print(f"[text] {Path(deck).name}: {len(lint)} clean-text problem(s), {len(bad)} unapproved line(s)")
    for line in lint + bad:
        print(f"  [text] {line}")
    return len(lint) + len(bad)


def dec14_pipeline_names(mark: str) -> dict:
    """The names the pipeline code writes for a mark (TCell-3D-Morphodynamics, read 2026-12-18; unconfirmed until
    the outputs exist): process_struct_in_nuc_channel.m (<mark>_nuc_xz, <mark>/side_views), montage_channel_nuc_combos.m
    (<mark>_nuc_bz), plot_invag_side_view.m (_tile_<lower(mark)>.png), Jurkats_Noco_20261214_compilation_common.m
    (results_compilation_<mark>, <mark>_deepest_region_*_periph_ratio_025um)."""
    return {"xz": f"{mark}_nuc_xz", "xy": f"{mark}_nuc_bz", "side_sub": f"{mark}/side_views",
            "side_tile": mark.lower(), "field": mark, "compile": f"results_compilation_{mark}"}


def dec14_exp(marker: str) -> dict:
    """The EXPS-style entry for one 12/14 marker. Also carries "mark" (name on the slides), the mark's pipeline
    names, "actin_color" and "outs" (every deck's path, October's file names with marker and date swapped)."""
    import build_h3k27me3_10292026_montage_decks as mont   # task A's builder: the one 12/14 well reader
    names = DEC14_NAMES[marker]
    if names is None or None in names.values():
        raise SystemExit(f"[ERROR] {marker}: pipeline names not all confirmed yet (DEC14_NAMES: {names})")
    spec = mont.DEC14_MARKERS[marker]
    conds = mont.dec14_conditions(marker)
    if [c["well"] for c in conds] != [w for _, w in spec["wells"]]:
        raise SystemExit(f"[ERROR] {marker}: DEC14_MARKERS wells differ from the compilation config's")
    pairs = list(zip(spec["wells"], conds))
    # A compile of some wells only (2026-12-19: H3K27me3's first compile has the 7 min wells): DEC14_WELLS names
    # the well folders to build, comma-separated; the others are left out of every deck, not shown empty.
    only = [w for w in os.environ.get("DEC14_WELLS", "").split(",") if w]
    if only:
        unknown = set(only) - {w for _, w in spec["wells"]}
        if unknown:
            raise SystemExit(f"[ERROR] {marker}: DEC14_WELLS names wells not in this set: {sorted(unknown)}")
        pairs = [p for p in pairs if p[0][1] in only]
        print(f"[PARTIAL] {marker}: wells {[w for (_, w), _ in pairs]} only (DEC14_WELLS)")
    on_disk = set(os.listdir(mont.DEC14_ROOT))
    for (_, w), _ in pairs:
        if w not in on_disk:
            print(f"[WARNING] {marker}: well folder {w} is not in {mont.DEC14_ROOT}")
    mk = spec["name"]
    # Folder parameters (2026-12-19, for the re-analysis into new folders): DEC14_PROG_ROOT = the folder holding
    # the well folders, DEC14_COMPILE_ROOT = the compile folder, DEC14_OUT_DIR = where this marker's decks go.
    # Unset = today's folders (EXP/prog_fixed_cells, EXP/<compile>, PPT_autogeneration/.../<M>_20261214).
    prog = os.environ.get("DEC14_PROG_ROOT") or PROG
    compile_dir = os.environ.get("DEC14_COMPILE_ROOT") or names["compile"]
    out_dir = os.environ.get("DEC14_OUT_DIR") or f"{mont.DEC14_OUT}/{mk}_20261214"
    for key, val in (("DEC14_PROG_ROOT", prog), ("DEC14_COMPILE_ROOT", compile_dir), ("DEC14_OUT_DIR", out_dir)):
        if os.environ.get(key):
            print(f"[{key}] {marker}: {val}")
    # FF 2026-12-19: "for those decks indicate that the centrosome was also there. it is not just nup153 etc":
    # every 12/14 legend of the 488 channel reads "Centrin + <M>" (DEC14_CENT_LEGEND); slide titles keep <M>.
    chan_mark = DEC14_CENT_LEGEND.format(mark=mk)
    mark_dna = [(chan_mark, RED), ("DNA", CYAN)]       # save_mark_nuc_xz: mark red, DNA cyan
    return {
        "root": mont.DEC14_ROOT,
        "results": f"Jurkats_Noco_{DEC14_MARK[marker]}_20261214_results.mat",
        "compile": compile_dir,      # relative to root, or absolute (DEC14_COMPILE_ROOT)
        "prog": prog,                # relative to root, or absolute (DEC14_PROG_ROOT)
        "wells": [(w, lab, c["name"], prog) for (lab, w), c in pairs],
        # The three October Noco side views: the 12/14 dataset sets the same actin_xz_colors
        # (Jurkats_Noco_20261214_dataset_common.m: actin yellow, centrin magenta, DNA cyan).
        "xz": [(f, t, [(DEC14_CENT_LEGEND.format(mark=mk) if n == "Centrin" else n, col) for n, col in ch], e)
               for f, t, ch, e in EXPS["noco"]["xz"][:3]]
              + [(names["xz"], f"{mk} and DNA, side view", mark_dna, True)],
        "xy": [(names["xy"], f"{mk}, broadest slice of nucleus", mark_dna, True)],
        "side_sub": names["side_sub"],
        "side_tile": names["side_tile"],
        "side_title": f"{mk}, slice through Cent.-Prox. Reg.",
        "field": names["field"],
        "mark": mk,
        "chan_mark": chan_mark,
        "actin_color": YELLOW,
        # 12/14 file names (FF 2026-12-19: "we need to clarify deck names before goingfurther"; "ok lean up the names")
        "out": f"{out_dir}/{mk}, conditions side by side, 20261214.pptx",
        "outs": {"side_views": f"{out_dir}/{mk}, one cell per slide, 20261214.pptx",
                 "actin_planes_QC": f"{out_dir}/{mk}, actin QC, 20261214.pptx",
                 "results": f"{out_dir}/{mk}, results, 20261214.pptx",
                 "review": f"{out_dir}/Noco, Jurkats, {mk}, 20261214.pptx",
                 "montages": f"{out_dir}/Noco, Jurkats, {mk}, montages, 20261214.pptx",
                 "actin_planes_thick_lines": f"{out_dir}/{mk}, actin plane sheets, 20261214.pptx"},
        "footer": "",
    }


_DEC14_CACHE = {}


def settings(name: str) -> dict:
    """One set's settings: an October EXPS entry (noco, cilio) or a 12/14 marker (DEC14_MARK key); with --exp
    20261219, the 12/19 set (exp19)."""
    if EXP == "20261219":
        key = ("20261219", name)
        if key not in _DEC14_CACHE:
            _DEC14_CACHE[key] = exp19(name)
        return _DEC14_CACHE[key]
    if name in EXPS:
        return EXPS[name]
    if name not in DEC14_MARK:
        raise SystemExit(f"[ERROR] unknown set {name}: one of {list(EXPS)}, {list(DEC14_MARK)}, all or dec14")
    if name not in _DEC14_CACHE:
        _DEC14_CACHE[name] = dec14_exp(name)
    return _DEC14_CACHE[name]


def set_names(which: str) -> list:
    """Command-line set: all = the October sets (as before), dec14 = the five 12/14 markers, or one name."""
    return {"all": list(EXPS), "dec14": list(DEC14_MARK)}.get(which, [which])
# Top views, both sets; H3K27me3 last, as in the results decks (FF 2026-10-31).
XY_SLIDES = [
    ("H3K27me3_nuc_bz", "H3K27me3, broadest slice of nucleus",
     [("H3K27me3", RED), ("DNA", CYAN)], True),
]
# Burned-in cell id on the top-view tiles: ~35 x 40 px at the bottom right
# (measured on Noco G1B1 Cell_0_z139.png), larger than the side views' XZ_ID_BOX.
XY_ID_BOX = (60, 50)
XY_BLOB_LEVEL = 15    # top-view crop follows the nucleus (largest blob above this), not stray specks
XZ_MIN_BLOB = 40      # side-view crop ignores specks under this many px (centrin spots are larger)
# Side-view crop also ignores dim blobs below this level, for these cells only: a dim 200 px
# speck pushed this nucleus off-center. As a general rule it clips the dim tops of real cells.
XZ_MIN_PEAK = {("G1A1_h3k27me3_aCD3_dmso_", 9): 64}
# Every view is scaled per cell, so brightness is not comparable between cells: top views
# 1st-99th percentile of the nucleus (visualize_struct_in_nuc_channel.m), side views each
# cell's own ceiling (xz_channel_clim.m). Footer on every slide, in the 10/26 wording.
CONTRAST_NOTE = "Per-cell contrast."
SIDE_TITLE = "H3K27me3, slice through Cent.-Prox. Reg."
SIDE_FOOT = "Number = cell id. Arrowhead = deepest point of Cent.-Prox. Reg. Bars = 5 μm."
# 12/14 only (FF 2026-12-19: "change our headline metrics here. since cent position is not reliable base on
# deepest invag"): the slice through the deepest invagination (Cell_N_deepest_*) leads; the families that
# show the centrosome follow the others, and the Cent.-Prox. Reg. slice is last. October decks unchanged.
DEEP_TITLE = "{mark}, slice through deepest invagination"   # build_mrtfa_gels_deck.py wording, marker swapped
DEEP_FOOT = "Number = cell id. Arrowhead = deepest point. Bars = 5 μm."
CENT_FAMILIES = ("actin_cent_xz_nolines", "cent_nuc_xz")
SAMPLE_FOOT = ("DNA, H3K27me3, merge. White = cell id. Yellow = H3K27me3 around Region Nadir "
               "(arrowhead), 25% region; 1 = cell's surface average. Bars = 5 μm.")
SIDE_PER_SLIDE = 6        # FF 2026-11-01: slice samples, 12 cells per condition over the two slides
SIDE_PER_SHELF = 2
SIDE_COL_GAP = 0.22       # inches, so a value does not read as the next cell's id
SIDE_METRIC = "H3K27me3_S2_f025_rel"      # FF 2026-11-01: printed by each slice, to compare with the eye
SEED_DEPTH_CSV = "tests/seed_depth_20261101/seed_depth/seed_depth_percell_Oct_29,_2026.csv"
SIDE_VALUE_GAP = 440      # px of black right of the merge tile, for the value: over the tile it hit the arrowhead
SAMPLE_PER_SLIDE = 3      # cells per condition per slide: three tiles each, so far fewer than PER_PAGE
SAMPLE_SLIDES = 2         # FF 2026-11-01: a sampling, not every cell
SAMPLE_GAP = 14           # px between a cell's three tiles
NATIVE_BAR_PX = 150       # white px in a row of a gray side-view tile: its burned-in bar, not signal
XZ_BAR_STRIP = 32         # px, the strip m.with_scalebar adds at its default thickness
PER_PAGE = m.PACK_SHELVES * m.PACK_PER_SHELF
SIDE_VIEW_SUB = "H3K27me3/side_views"     # of <prog_fixed_cells>/<well>
SIDE_VIEW_PPU = 61.5      # px/μm of the side-view tiles
SIDE_VIEW_LEVEL = 40      # the tiles' dark background carries noise above m.content_crop's level
SIDE_BAR_THICK = 40       # px; these tiles shrink more than the others on the slide
SIDE_LABEL_PT = 15        # cell ids, readable at FF's fit-to-width view
ARROW_SCALE = 1.8         # the native arrowhead is small at montage scale
ARROW_COLOR = (255, 255, 0)   # FF 2026-11-01: not magenta; yellow as the Cent.-Prox. Reg. on the meshes
EXCLUDED_CSV = "C:/Users/Upadhyaya_Lab/Code/TCell-3D-Morphodynamics/config/excluded_cells.csv"


def excluded_cells() -> set:
    """{(well, cell id)} of FF's exclusions; the CSV's header comments start with #."""
    with open(EXCLUDED_CSV, encoding="utf-8-sig", newline="") as fh:
        return {(r["source_folder"], int(float(r["cell_id"])))
                for r in csv.DictReader(line for line in fh if not line.startswith("#"))}


def side_view_dir(well: str) -> Path:
    """The well's side views, as analyze writes them: Cell_<id>_{deepest,centside}_*."""
    return m.EXP_ROOT / CURRENT.get("prog", PROG) / well / CURRENT.get("side_sub", SIDE_VIEW_SUB)


def families(exp: dict) -> list:
    """(family, title, channel legend, every kept cell?, view) of a set, in slide order."""
    return ([(c, t, ch, e, "xz") for c, t, ch, e in exp["xz"]]
            + [(c, t, ch, e, "xy") for c, t, ch, e in exp.get("xy", XY_SLIDES)])


def side_title(exp: dict) -> str:
    return exp.get("side_title", SIDE_TITLE)


def mark_legend(exp: dict) -> list:
    """Channel legend of the mark slices: mark red, DNA cyan."""
    return [(exp.get("chan_mark", exp.get("mark", "H3K27me3")), RED), ("DNA", CYAN)]


def sample_channels(exp: dict) -> tuple:
    """Tile names of the slice samples: DNA, mark, merge."""
    return ("hoechst", exp.get("side_tile", "h3k27me3"), "merge")


def configure(exp: dict) -> dict:
    """Point the 10/26 module at this experiment; returns {well: PNG source}."""
    CURRENT.clear()
    CURRENT.update(exp)
    m.EXP_ROOT = Path(exp["root"])
    m.CONDITIONS = [(w, lab) for w, lab, _, _ in exp["wells"]]
    m.RESULTS_MAT = exp["results"]
    m.COMPILE_TRACING = m.EXP_ROOT / exp["compile"] / "cell_tracing.csv"
    print(f"Kept cells from {m.COMPILE_TRACING}")
    m.COMPILE_WELLS = {cond: w for w, _, cond, _ in exp["wells"]}
    m.TILE_NOTES = {}
    return {w: src for w, _, _, src in exp["wells"]}


def xy_tiles(combo: str, sources: dict, name: str = None) -> dict:
    """{condition label: [(tile label, tile), ...]}: top views of the kept cells,
    cell-id order, cropped to content, a 5 μm bar under each."""
    out = {}
    for folder, label in m.CONDITIONS:
        keep = m.kept_ids(folder)
        files = m.percell_files(m.EXP_ROOT / sources[folder] / folder / "physical_scale_images"
                                / combo / "cells")
        out[label] = [(m.tile_id(cid),
                       m.with_scalebar(m.xy_tile(files[cid], id_box=XY_ID_BOX,
                                                 blob_level=0 if crop_all() else XY_BLOB_LEVEL),
                                       m.XZ_PPU))
                      for cid in sorted(c for c in files if c in keep)]
    if name is None or name in EXPS:
        return out
    if os.environ.get("DEC14_TOP_MARGIN_UM"):
        return margined(combo, sources, float(os.environ["DEC14_TOP_MARGIN_UM"]))
    if not top_window():
        return out
    return windowed(out, combo, sources, name)


def margined(combo: str, sources: dict, margin_um: float) -> dict:
    """Scratch measurement only (DEC14_TOP_MARGIN_UM=<μm>, 2026-12-19, for FF): each top view cropped to its largest
    object's box (level XY_BLOB_LEVEL, as today) plus margin_um on every side, clipped to the file; no window.
    Reports red pieces (red > 15, 8-connected) that cross the crop edge."""
    from scipy import ndimage
    pad = int(round(margin_um * m.XZ_PPU))
    out, widths = {}, []
    for folder, label in m.CONDITIONS:
        keep = m.kept_ids(folder)
        files = m.percell_files(m.EXP_ROOT / sources[folder] / folder / "physical_scale_images" / combo / "cells")
        tiles = []
        for cid in sorted(c for c in files if c in keep):
            with m.Image.open(m._winlong(files[cid])) as im:
                a = np.asarray(im.convert("RGB")).copy()
            h, w = a.shape[:2]
            a[h - XY_ID_BOX[1]:, w - XY_ID_BOX[0]:] = 0
            lab, n = ndimage.label(a.max(axis=-1) > XY_BLOB_LEVEL)
            ys, xs = np.nonzero(lab == 1 + int(np.bincount(lab.ravel())[1:].argmax()))
            widths.append(xs.max() - xs.min() + 1)
            x0, y0 = max(0, xs.min() - pad), max(0, ys.min() - pad)
            x1, y1 = min(w, xs.max() + 1 + pad), min(h, ys.max() + 1 + pad)
            inside = np.zeros((h, w), bool)
            inside[y0:y1, x0:x1] = True
            rlab, rn = ndimage.label(a[..., 0] > 15, structure=np.ones((3, 3), int))
            cut_px, peak = 0, 0
            for q in np.unique(rlab[inside & (rlab > 0)]):
                piece = rlab == q
                o = piece & ~inside
                if o.any():
                    cut_px += int(o.sum())
                    peak = max(peak, int(a[..., 0][o].max()))
            if cut_px:
                MARGIN_CUT.append((combo, label, cid, cut_px, peak))
            tiles.append((m.tile_id(cid), m.with_scalebar(m.Image.fromarray(a[y0:y1, x0:x1]), m.XZ_PPU)))
        out[label] = tiles
    cuts = [x for x in MARGIN_CUT if x[0] == combo]
    print(f"[TOP MARGIN] {combo}: {margin_um} μm = {pad} px; median largest-object width {float(np.median(widths)):.0f} "
          f"px; {len(cuts)} tile(s) with a red piece crossing the crop edge, {sum(x[3] > 20 for x in cuts)} with > 20 px "
          f"outside, {sum(x[4] > 50 for x in cuts)} with an outside peak > 50")
    for _, lab, cid, px, pk in cuts:
        print(f"    MARGINCUT {lab} cell {cid}: {px} px outside, peak {pk}")
    return out


MARGIN_CUT = []       # (family, condition, cell, red px of crossing pieces outside the crop, their peak)


def top_window() -> bool:
    """12/14 decks (FF 2026-12-19, "1. ok"; montage session ruling a): every top-view tile of a family shown
    through one fixed window, the size of the deck's tile slot at the old cut's scale for that family, centered on
    the center of the tile's largest object (level XY_BLOB_LEVEL), or that object's box where it is larger, so no
    cell is cut; the family's scale then follows the largest tile. No level decides what shows; a tile smaller than
    the window is shown whole. Pixels as before (id box blanked). October decks never; DEC14_TOP_WINDOW=0 gives the
    old cut (largest object + 4 px) for comparison."""
    return os.environ.get("DEC14_TOP_WINDOW") != "0"


def windowed(today: dict, combo: str, sources: dict, name: str) -> dict:
    """The top views of xy_tiles cut through one fixed window (top_window)."""
    from scipy import ndimage
    pages = paged(today, True)
    k, one = cells_per_row(name, pages), two_blocks(name)
    ppi = m.packed_ppi(pages, per_shelf=k, one_row=one)
    block_w, _, shelf_area_h = m.packed_block(False, one)
    shelves = -(-PER_PAGE // k)
    slot_w = (block_w - 0.06 * (k - 1)) / k
    slot_h = (shelf_area_h - 0.06 * (shelves - 1)) / shelves
    probe = m.Image.new("RGB", (10, 10))
    bar_px = m.with_scalebar(probe, m.XZ_PPU).height - probe.height
    win_w, win_h = int(slot_w * ppi), int(slot_h * ppi) - bar_px
    print(f"[TOP WINDOW] {combo}: {win_w} x {win_h} px = {win_w / m.XZ_PPU:.1f} x {win_h / m.XZ_PPU:.1f} μm "
          f"(slot {slot_w:.2f} x {slot_h:.2f} in at the old cut's {ppi:.1f} PPI, {k} per row)")
    out = crop_through(combo, sources, win_w, win_h)
    per_page = top_per_page(name)
    if per_page == PER_PAGE:
        return out
    # FF 2026-12-19 ("yes, rebuild them that way"): four-condition decks show their top views 8 per condition per
    # slide (k per row, 2 rows), at the scale of the 12-per-condition window deck, through the taller slot.
    hold = m.packed_ppi(paged(out, True), per_shelf=k, one_row=one)
    shelves = -(-per_page // k)
    slot_h = (shelf_area_h - 0.06 * (shelves - 1)) / shelves
    win_w, win_h = int(slot_w * hold), int(slot_h * hold) - bar_px
    TOP_HOLD_PPI[combo] = hold
    print(f"[TOP WINDOW] {combo}: {per_page} per condition per slide: {win_w} x {win_h} px = "
          f"{win_w / m.XZ_PPU:.1f} x {win_h / m.XZ_PPU:.1f} μm (slot {slot_w:.2f} x {slot_h:.2f} in at {hold:.1f} PPI)")
    for rec in (WINDOW_GREW, WINDOW_BEYOND, WINDOW_CUT):
        rec[:] = [x for x in rec if x[0] != combo]
    return crop_through(combo, sources, win_w, win_h)


def top_per_page(name: str) -> int:
    """Top-view cells per condition per slide: 8 in four-condition 12/14 decks (FF 2026-12-19), else PER_PAGE."""
    return 8 if name not in EXPS and len(m.CONDITIONS) == 4 and top_window() else PER_PAGE


TOP_HOLD_PPI = {}     # family -> the PPI its 8-per-condition top views are held at


def crop_through(combo: str, sources: dict, win_w: int, win_h: int) -> dict:
    """Every kept cell's top view through a win_w x win_h px window centered on its largest object, or the union
    with that object's box where it is larger; reports what lies beyond the crop."""
    from scipy import ndimage
    out = {}
    for folder, label in m.CONDITIONS:
        keep = m.kept_ids(folder)
        files = m.percell_files(m.EXP_ROOT / sources[folder] / folder / "physical_scale_images" / combo / "cells")
        tiles = []
        for cid in sorted(c for c in files if c in keep):
            with m.Image.open(m._winlong(files[cid])) as im:
                a = np.asarray(im.convert("RGB")).copy()
            h, w = a.shape[:2]
            a[h - XY_ID_BOX[1]:, w - XY_ID_BOX[0]:] = 0
            lab, n = ndimage.label(a.max(axis=-1) > XY_BLOB_LEVEL)
            if n:
                ys, xs = np.nonzero(lab == 1 + int(np.bincount(lab.ravel())[1:].argmax()))
                cy, cx = (ys.min() + ys.max()) / 2, (xs.min() + xs.max()) / 2
            else:
                ys = xs = None
                cy, cx = h / 2, w / 2
            x0 = int(round(min(max(cx - win_w / 2, 0), max(w - win_w, 0))))
            y0 = int(round(min(max(cy - win_h / 2, 0), max(h - win_h, 0))))
            x1, y1 = min(w, x0 + win_w), min(h, y0 + win_h)
            # FF 2026-12-19 ("1. ok"): window or the cell's own box, whichever is larger, so no cell is cut: where
            # the largest object's box (4 px pad, as today's cut) runs past the window, the crop is their union.
            if xs is not None:
                bx0, by0 = max(0, xs.min() - 4), max(0, ys.min() - 4)
                bx1, by1 = min(w, xs.max() + 5), min(h, ys.max() + 5)
                if bx0 < x0 or by0 < y0 or bx1 > x1 or by1 > y1:
                    WINDOW_GREW.append((combo, label, cid))
                x0, y0, x1, y1 = min(x0, bx0), min(y0, by0), max(x1, bx1), max(y1, by1)
            # Report only: above-level signal (any channel > 15) the crop leaves out; largest 8-connected piece
            # and nearest such pixel to the object's center (μm).
            inside = np.zeros((h, w), bool)
            inside[y0:y1, x0:x1] = True
            sig = a.max(axis=-1) > 15
            out_px = sig & ~inside
            if out_px.any():
                plab, pn = ndimage.label(sig, structure=np.ones((3, 3), int))
                big = max(int((out_px & (plab == q)).sum()) for q in np.unique(plab[out_px]))
                oy, ox = np.nonzero(out_px)
                near = float(np.min(np.hypot(oy - cy, ox - cx))) / m.XZ_PPU
                WINDOW_BEYOND.append((combo, label, cid, int(out_px.sum()), big, near))
                # red pieces (red > 15, 8-connected) that cross the crop edge: shown in part, cut in part
                rlab, _ = ndimage.label(a[..., 0] > 15, structure=np.ones((3, 3), int))
                cut = [(int(((rlab == q) & ~inside).sum()), int(((rlab == q) & inside).sum()))
                       for q in np.unique(rlab[inside & (rlab > 0)]) if ((rlab == q) & ~inside).any()]
                if cut:
                    WINDOW_CUT.append((combo, label, cid, sum(c[0] for c in cut), max(c[0] for c in cut)))
            tile = m.Image.fromarray(a[y0:y1, x0:x1])
            tiles.append((m.tile_id(cid), m.with_scalebar(tile, m.XZ_PPU)))
        out[label] = tiles
    grew = [x for x in WINDOW_GREW if x[0] == combo]
    print(f"[TOP WINDOW] {combo}: object box used (larger than the window) for {len(grew)} tile(s): "
          + ", ".join(f"{lab} cell {cid}" for _, lab, cid in grew))
    beyond = [x for x in WINDOW_BEYOND if x[0] == combo]
    print(f"[TOP WINDOW] {combo}: {len(beyond)} tile(s) with signal (any channel > 15) beyond the crop"
          + (f"; largest piece {max(b[4] for b in beyond)} px; nearest pixel to the object's center "
             f"{min(b[5] for b in beyond):.1f} μm (smallest), {sorted(b[5] for b in beyond)[len(beyond) // 2]:.1f} "
             f"μm (median)" if beyond else ""))
    for _, lab, cid, px, big, near in beyond:
        print(f"    {lab} cell {cid}: {px} px beyond, largest piece {big} px, nearest {near:.1f} μm")
    cuts = [x for x in WINDOW_CUT if x[0] == combo]
    print(f"[TOP WINDOW] {combo}: {len(cuts)} tile(s) with a red piece crossing the crop edge")
    for _, lab, cid, px, big in cuts:
        print(f"    CUT {lab} cell {cid}: {px} red px cut off, largest {big}")
    return out


WINDOW_CUT = []       # (family, condition, cell, red px cut off from pieces crossing the crop edge, largest)
WINDOW_GREW = []      # (family, condition, cell) where the largest object's box was larger than the window
WINDOW_BEYOND = []    # (family, condition, cell, px beyond the crop, largest piece px, nearest μm from center)


def bigger_arrowhead(tile):
    """Redraw the tile's native magenta arrowhead ARROW_SCALE times larger, same tip and direction,
    in ARROW_COLOR; the larger one covers the native one. plot_invag_side_view.m points it at the
    deepest point from the nucleus side: down for an invagination on the coverslip side, else up."""
    a = np.asarray(tile).astype(int)
    ys, xs = np.nonzero((a[..., 0] > 170) & (a[..., 1] < 90) & (a[..., 2] > 170))
    if not len(ys):
        return tile
    points_down = ys.mean() < (ys.min() + ys.max()) / 2     # most of a triangle lies toward its base
    tip_y = ys.max() if points_down else ys.min()
    tip_x = xs[ys == tip_y].mean()
    half_w = ARROW_SCALE * (xs.max() - xs.min() + 1) / 2
    h = ARROW_SCALE * (ys.max() - ys.min() + 1) * (1 if points_down else -1)
    ImageDraw.Draw(tile).polygon([(tip_x - half_w, tip_y - h), (tip_x + half_w, tip_y - h), (tip_x, tip_y)],
                                 fill=ARROW_COLOR)
    return tile


def side_view_tiles(region: str = "centside") -> dict:
    """{condition label: [(cell id, tile), ...]}: H3K27me3 + DNA merge of the slice through
    the deepest point of the Cent.-Prox. Reg. (region "centside") or of the deepest invagination
    ("deepest"), kept cells in cell-id order, a 5 μm bar under each."""
    out = {}
    for folder, label in m.CONDITIONS:
        tiles = []
        for cid in sorted(m.kept_ids(folder)):
            path = side_view_dir(folder) / f"Cell_{cid}_{region}_tile_merge.png"
            if not os.path.isfile(m._winlong(path)):
                print(f"  no {region} slice: {label} cell {cid}")
                continue
            with m.Image.open(m._winlong(path)) as im:
                tile = bigger_arrowhead(im.convert("RGB"))
            ys, xs = np.nonzero(np.asarray(tile).max(axis=-1) > SIDE_VIEW_LEVEL)
            tile = tile.crop((xs.min(), ys.min(), xs.max() + 1, ys.max() + 1))
            tiles.append((str(cid), m.with_scalebar(tile, SIDE_VIEW_PPU, thick=SIDE_BAR_THICK)))
        out[label] = tiles
    return out


def without_native_bar(tile, merge):
    """The H3K27me3 side-view tile carries the strip's burned-in bar; put back the merge's red there."""
    a = np.array(tile)
    rows = np.nonzero((a.min(axis=-1) > 220).sum(axis=1) > NATIVE_BAR_PX)[0]
    if len(rows):
        cols = np.nonzero((a[rows].min(axis=-1) > 220).any(axis=0))[0]
        r0, r1, c0, c1 = rows.min() - 8, rows.max() + 9, cols.min() - 8, cols.max() + 9
        a[r0:r1, c0:c1] = np.asarray(merge)[r0:r1, c0:c1, 0][..., None]
    return m.Image.fromarray(a)


def joined(tiles: list):
    """Tiles of one height side by side."""
    strip = m.Image.new("RGB", (sum(t.width for t in tiles) + SAMPLE_GAP * (len(tiles) - 1), tiles[0].height),
                        (0, 0, 0))
    x = 0
    for tile in tiles:
        strip.paste(tile, (x, 0))
        x += tile.width + SAMPLE_GAP
    return strip


def channel_strip(tile):
    """A red + cyan tile with its 5 μm bar strip as DNA, H3K27me3, merge: red and cyan never mix in
    these PNGs, so the channels split exactly. One bar, under the DNA tile."""
    a = np.asarray(tile.convert("RGB"))
    dna, h3k = (np.repeat(a[..., k:k + 1], 3, axis=-1) for k in (1, 0))
    merge = a.copy()
    h3k[-XZ_BAR_STRIP:] = 0
    merge[-XZ_BAR_STRIP:] = 0
    return joined([m.Image.fromarray(x) for x in (dna, h3k, merge)])


def seed_depth_values(field: str) -> dict:
    """{(condition label, cell id): value} from this experiment's seed-depth per-cell table."""
    with open(m._winlong(m.EXP_ROOT / SEED_DEPTH_CSV), encoding="utf-8-sig", newline="") as fh:
        return {(r["condition"], int(float(r["cell_id"]))): float(r[field]) for r in csv.DictReader(fh)}


def side_view_samples(region: str = "centside") -> dict:
    """{condition label: [((cell id, SIDE_METRIC), strip), ...]}: the first kept cells in cell-id
    order, each as DNA, H3K27me3, merge of the slice through the Cent.-Prox. Reg., all three on the
    merge's crop (it holds no native bar), one 5 μm bar under the strip."""
    values = seed_depth_values(SIDE_METRIC)
    out = {}
    for folder, label in m.CONDITIONS:
        strips = []
        for cid in sorted(m.kept_ids(folder)):
            if len(strips) == SIDE_PER_SLIDE * SAMPLE_SLIDES:
                break
            paths = [side_view_dir(folder) / f"Cell_{cid}_{region}_tile_{ch}.png"
                     for ch in sample_channels(CURRENT)]
            if not all(os.path.isfile(m._winlong(p)) for p in paths):
                print(f"  no Cent.-Prox. Reg. slice: {label} cell {cid}")
                continue
            tiles = []
            for path in paths:
                with m.Image.open(m._winlong(path)) as im:
                    tiles.append(im.convert("RGB"))
            tiles[1] = without_native_bar(tiles[1], tiles[2])
            tiles = [bigger_arrowhead(t) for t in tiles]
            ys, xs = np.nonzero(np.asarray(tiles[-1]).max(axis=-1) > SIDE_VIEW_LEVEL)
            box = (xs.min(), ys.min(), xs.max() + 1, ys.max() + 1)
            tiles = [t.crop(box) for t in tiles]
            strip = m.with_scalebar(joined(tiles), SIDE_VIEW_PPU, thick=SIDE_BAR_THICK)
            room = m.Image.new("RGB", (strip.width + SIDE_VALUE_GAP, strip.height), (0, 0, 0))
            room.paste(strip, (0, 0))
            strips.append(((str(cid), f"{values[label, cid]:.2f}"), room))
        out[label] = strips
    return out


def add_sample_slides(out: Path, tag: str, title: str, tiles: dict, ppu: float, footer: str, sink: dict = None,
                      label_pt: float = m.TILE_LABEL_PT, per_slide: int = SAMPLE_PER_SLIDE,
                      per_shelf: int = 1, col_gap: float = 0.06) -> int:
    """A sampling of the cells as DNA, H3K27me3, merge strips: SAMPLE_SLIDES slides."""
    pages = [{lab: t[k * per_slide:(k + 1) * per_slide] for lab, t in tiles.items()}
             for k in range(SAMPLE_SLIDES)]
    titles = [f"{title} {k + 1}/{SAMPLE_SLIDES}" for k in range(SAMPLE_SLIDES)]
    return m.build_packed_deck(out, tag, titles, pages, not_rendered(tag, tiles, sink if sink is not None else {}),
                               ppu, footer, channels=mark_legend(CURRENT), slide_bar=False,
                               sink=sink, per_shelf=per_shelf, label_pt=label_pt, right_pt=label_pt,
                               col_gap=col_gap)


def xz_samples(tiles: dict) -> dict:
    """The first cells of a red + cyan family as channel strips."""
    n = SAMPLE_PER_SLIDE * SAMPLE_SLIDES
    return {lab: [(text, channel_strip(tile)) for text, tile in t[:n]] for lab, t in tiles.items()}


def paged(tiles: dict, every_cell: bool, per_page: int = PER_PAGE) -> list:
    """Pages of per_page (default PER_PAGE) cells per condition: all of them, or the first page only."""
    n = max((-(-len(t) // per_page) for t in tiles.values()), default=1) if every_cell else 1
    return [{lab: t[k * per_page:(k + 1) * per_page] for lab, t in tiles.items()}
            for k in range(max(n, 1))]


def not_rendered(family: str, tiles: dict, sink: dict) -> dict:
    """Headings for wells with no tiles: a well lacking this family says so, not a silent
    gap, and build() then exits non-zero."""
    empty = [lab for lab, t in tiles.items() if not t]
    sink.setdefault("empty", []).extend(f"{family}: {lab}" for lab in empty)
    return {lab: f"{lab} (not rendered yet)" for lab in empty}


def add_slides(name: str, sink: dict, one_page: bool = False) -> int:
    """Every family of this set onto sink's deck, tagged by family. one_page: 12 cells per
    condition per family, not every kept cell (the two-experiment Noco deck)."""
    exp = settings(name)
    sources = configure(exp)
    results = {w: exp.get("prog", PROG) for w in sources}
    out = Path(exp["out"])
    n = 0
    fams = families(exp)
    deep_lead = name not in EXPS and not one_page      # 12/14 sets only
    if deep_lead:
        n += add_side_family(name, exp, out, "deepest", DEEP_TITLE.format(mark=exp["mark"]), DEEP_FOOT, sink)
        fams = ([f for f in fams if f[0] not in CENT_FAMILIES]
                + [f for f in fams if f[0] in CENT_FAMILIES])
    for combo, title, channels, every_cell, view in fams:
        src = family_sources(combo, sources) if deep_lead else sources
        tiles = (m.xz_tiles(combo, src, kept_only=True, results_sources=results,
                            min_blob=0 if crop_all() else XZ_MIN_BLOB, min_peak={} if crop_all() else XZ_MIN_PEAK)
                 if view == "xz" else xy_tiles(combo, src, name))
        headings = not_rendered(combo, tiles, sink)
        for lab, t in tiles.items():
            print(f"  {name} {combo} {lab}: {len(t)} cells")
        if one_page and combo == H3K_XZ[0]:     # FF 2026-11-01: the merge alone says too little
            n += add_sample_slides(out, combo, title, xz_samples(tiles), m.XZ_PPU,
                                   f"Left to right: DNA, H3K27me3, merge. {CONTRAST_NOTE} Bars = 5 μm.", sink,
                                   SIDE_LABEL_PT)
            continue
        per_page = top_per_page(name) if view == "xy" else PER_PAGE
        pages = paged(tiles, every_cell and not one_page, per_page)
        titles = [title] if len(pages) == 1 else [f"{title} {k + 1}/{len(pages)}"
                                                 for k in range(len(pages))]
        n += m.build_packed_deck(out, combo, titles, pages, headings, m.XZ_PPU,
                                 f"{CONTRAST_NOTE} Bars = 5 μm. {exp['footer']}",
                                 channels=channels, slide_bar=False, sink=sink, one_row=two_blocks(name),
                                 per_shelf=cells_per_row(name, pages), same_start=two_blocks(name),
                                 min_ppi=TOP_HOLD_PPI.get(combo, 0.0) if view == "xy" else 0.0)
        if view == "xy" and combo in TOP_HOLD_PPI:
            used = m.packed_ppi(pages, per_shelf=cells_per_row(name, pages), one_row=two_blocks(name))
            print(f"[TOP WINDOW] {combo}: held scale {TOP_HOLD_PPI[combo]:.1f} PPI, needed {used:.1f} PPI"
                  + (" -> SCALE CHANGED (a tile does not fit its slot at the held scale)"
                     if used > TOP_HOLD_PPI[combo] + 0.05 else " (fits)"))
    if one_page:
        return n + add_sample_slides(out, "h3k_side", side_title(exp), side_view_samples(), SIDE_VIEW_PPU,
                                     SAMPLE_FOOT, sink, SIDE_LABEL_PT, SIDE_PER_SLIDE, SIDE_PER_SHELF, SIDE_COL_GAP)
    if not exp.get("centrosome", True):    # 12/19 antibody wells: no Cent.-Prox. Reg. slice (no centrosome)
        return n
    return n + add_side_family(name, exp, out, "centside", side_title(exp), SIDE_FOOT, sink)


def crop_all() -> bool:
    """DEC14_CROP_ALL=1 (2026-12-19, rule c of the all-cells decks, held for FF's answer on these decks): crop every
    top- and side-view tile to the box around ALL signal above 15 in any channel (id box blanked, 4 px pad; side
    views above the coverslip cut), not the largest blob / blobs of 40 px or more. Unset = today's cut."""
    return os.environ.get("DEC14_CROP_ALL") == "1"


def family_sources(combo: str, sources: dict) -> dict:
    """{well: tile root} for one image family. DEC14_TILE_ROOT (12/14, 2026-12-19: NFAT whole-cell-contrast
    re-render): a folder of <well>/physical_scale_images/<family> re-renders. A family found there for every well
    is read from there; a family found for no well stays on the normal source; a family found for some wells only
    stops the build (no mixing of sources within a family). The compile and everything else are unchanged."""
    root = os.environ.get("DEC14_TILE_ROOT")
    if not root:
        return sources
    have = [w for w in sources if os.path.isdir(m._winlong(Path(root) / w / "physical_scale_images" / combo / "cells"))]
    if not have:
        print(f"[TILE SOURCE] {combo}: normal source ({sorted(set(map(str, sources.values())))})")
        return sources
    if len(have) != len(sources):
        raise SystemExit(f"[ERROR] {combo}: re-render in {root} for {have} only, not {sorted(set(sources) - set(have))}")
    print(f"[TILE SOURCE] {combo}: {root}")
    return {w: root for w in sources}


def add_side_family(name: str, exp: dict, out: Path, region: str, title: str, foot: str, sink: dict) -> int:
    """The paged slice family of one side-view region (centside = Cent.-Prox. Reg., deepest)."""
    tiles = side_view_tiles(region)
    for lab, t in tiles.items():
        print(f"  {name} {region} slice {lab}: {len(t)} cells")
    pages = paged(tiles, True)
    titles = ([title] if len(pages) == 1 else [f"{title} {k + 1}/{len(pages)}" for k in range(len(pages))])
    tag = "h3k_side" if region == "centside" else f"h3k_side_{region}"
    return m.build_packed_deck(out, tag, titles,
                               pages, not_rendered(tag, tiles, sink), SIDE_VIEW_PPU, f"{foot} {exp['footer']}",
                               channels=mark_legend(exp), slide_bar=False, sink=sink,
                               label_pt=SIDE_LABEL_PT, one_row=two_blocks(name),
                               per_shelf=cells_per_row(name, pages), same_start=two_blocks(name),
                               # 12/14 (montage session 2026-12-19): an id that would touch the enlarged
                               # arrowhead moves right of it; October decks unchanged
                               clear_color=None if name in EXPS else ARROW_COLOR)


def two_blocks(name: str) -> bool:
    """FF 2026-12-19 ("Larger tiles, full slide"): a 12/14 deck of two conditions puts its two condition blocks side
    by side at full slide height (build_packed_deck one_row), so the tiles grow; same slides and order, one PPI per
    family as before, 5 μm bars. Four-condition and October decks keep the 2 x 2 layout unchanged."""
    return name not in EXPS and len(m.CONDITIONS) == 2


def cells_per_row(name: str, pages: list) -> int:
    """Cells per row in a condition block: PACK_PER_SHELF (4), or for a two-block deck whichever of 4, 3 or 2
    gives this family the largest tiles in the full-height blocks (wide tiles fill the height in fewer columns).
    Same 12 cells per slide, same order (rows read left to right)."""
    if not two_blocks(name):
        return m.PACK_PER_SHELF
    return min((m.PACK_PER_SHELF, 3, 2), key=lambda k: (m.packed_ppi(pages, per_shelf=k, one_row=True), -k))


TITLE_KEY_GAP = 0.25   # in, least space between the color key's text and the title's text


def text_width_in(text: str, pt: float) -> float:
    """Rendered width (in) of bold slide text: Calibri Bold, the font PowerPoint draws these boxes in."""
    from PIL import ImageFont
    font = ImageFont.truetype("calibrib.ttf", 1000)
    return font.getlength(text) / 1000 * pt / 72


def fit_title(slide, title: str, channels):
    """12/14 only: "Centrin + <M>" makes the color key wider, so a long title centered on the slide can run into
    it. Only then the title box spans from the key's box to the right margin (text still centered in its box);
    a title that clears the key stays centered on the slide. Box position only, no wording or font change."""
    if not channels:
        return slide
    box = slide.shapes[-1]          # m.new_slide adds the title last
    key_right = m.MARGIN + 0.05 + text_width_in("  ".join(n for n, _ in channels), m.CHAN_FONT_PT)
    title_left = (m.SLIDE_W - text_width_in(title, m.TITLE_FONT_PT)) / 2
    if title_left >= key_right + TITLE_KEY_GAP:
        return slide
    box.left = Inches(m.MARGIN + m.CHAN_W)
    box.width = Inches(m.SLIDE_W - 2 * m.MARGIN - m.CHAN_W)
    return slide


def build(name: str, prelim: bool = False) -> int:
    """prelim (12/14 only): ", PRELIMINARY" ends every slide title, as in the side-view deck."""
    if "out" not in settings(name):
        raise SystemExit(f"[STOP] {name}: conditions side by side is not prepared for this set")
    out = Path(settings(name)["out"])
    prs = Presentation()
    prs.slide_width = Inches(m.SLIDE_W)
    prs.slide_height = Inches(m.SLIDE_H)
    sink = {"prs": prs, "tags": []}
    plain_new_slide = m.new_slide
    if name not in EXPS:
        tail = ", PRELIMINARY" if prelim else ""
        m.new_slide = lambda prs_, title, channels: fit_title(plain_new_slide(prs_, f"{title}{tail}", channels),
                                                              f"{title}{tail}", channels)
    try:
        n = add_slides(name, sink)
    finally:
        m.new_slide = plain_new_slide
    if out.exists():
        m.backup_presentation(str(out))
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    print(f"[10/29 {name} compare] {n} slides -> {out}")
    if name not in EXPS:
        print(f"[ids] {len(m.ID_NUDGED)} id(s) moved clear of the arrowhead: {m.ID_NUDGED}")
    if name not in EXPS:
        report_text(out)
    if sink.get("empty"):
        print(f"[MISSING] {len(sink['empty'])} block(s): " + "; ".join(sink["empty"]))
        return 0
    return n


# --dense (off by default; --exp 20261219 sets in DENSE_DECKS; montage session 2026-12-21, after FF: "for the MT level
# stuff - we need more cells in each slide!!!! they can be smaller. and we need both conditions in same slides"): one
# deck, both conditions on every slide (first well left half, second right half), at most 20 cells per half, side views
# then top views, no twins. Crop boxes from the shared three-panel builder, not computed here: side = its by-well cut
# (ts_boxes on the family the box is cut on; for a fixed-contrast family, its per-cell twin's box via ts_fixed_boxes);
# top = its ts_signal_box (level 15, id corner blanked for detection only) + 1.5 μm. Fixed windows from fixclim.py.
# --mt-fixed = btub --dense (the first name of this option).
# Per set: "file" (deck file name; None = not ruled, the build stops) and its views:
# (view, family shown, family the side box is cut on or None for the top signal box, fixclim arg or None for a
# per-cell family, slide title). Key: a fixed family -> head + "<mark> contrast lo–hi" in the mark's color; a per-cell
# family -> the shared builder's ts_key for that family (the by-well decks' key).
DENSE_DECKS = {
    "btub": {"file": "MT, conditions side by side, fixed contrast, 20261219.pptx", "views": [
        ("side", "MT_xz_nolines_fixedclim", "MT_xz_nolines", "xz", "MT, side view"),
        ("top", "MT_bz_fixedclim", None, "xy", "MT, broadest slice of nucleus")]},
    # Montage session 2026-12-21: side H3K27me3_nuc_xz and top H3K27me3_nuc_bz, both with DNA, per-cell contrast;
    # titles in the 12/14 conditions-side-by-side form (exp19_mark "xz"/"xy"). File name and the top key's head
    # (the key states per-cell contrast, this deck only; the by-well key stays in the 12/14 form): montage session
    # 2026-12-21, provisional.
    "h3k27me3": {"file": "H3K27me3, conditions side by side, per-cell contrast, 20261219.pptx", "views": [
        ("side", "H3K27me3_nuc_xz", "H3K27me3_nuc_xz", None, "H3K27me3 and DNA, side view"),
        ("top", "H3K27me3_nuc_bz", None, None, "H3K27me3, broadest slice of nucleus")],
        "key_head": {"top": "Top view, broadest nuclear slice, per-cell contrast: "},
        # Montage session 2026-12-21, ruling (a): the key on its own line, the title on the next (the titles do not
        # fit beside this key). False = the one-line header of the MT set.
        "two_line_header": True},
}
DENSE_HEADER_LINE = m.TITLE_HEIGHT   # in, the grid moves down by one header line with "two_line_header"
DENSE_HEAD = {"side": "Side view: ", "top": "Top view, broadest nuclear slice: "}
DENSE_COLS = (3, 4, 5, 6)       # columns per half tried per view; the one giving the largest tiles is used
DENSE_PER_HALF = 20             # montage session 2026-12-21: at most 20 cells per half; slides per view from the
#                                 larger condition, both conditions spread over every slide (spread)
DENSE_FOOT = "Bars = 5 μm."
DENSE_LABEL_PT = 16             # cell ids, every --dense deck (director 2026-12-21, after the reviewer: 12 pt ids under
#                                 the 14 px floor; the by-well decks' 16 pt). The 12/14 compare decks keep 12 pt.


def fixclim_window(arg: str) -> tuple:
    """(lo, hi) as fixclim.py prints them for xz / xy (read from MT_fixedclim_contrast.csv, not typed)."""
    import subprocess
    out = subprocess.run([sys.executable, str(Path(__file__).resolve().parent / "fixclim.py"), arg],
                         capture_output=True, text=True, check=True).stdout.split()
    return out[0], out[1]


def dense_tiles(b, marker: str, view: str, fam: str, box_fam) -> dict:
    """{condition label: [(cell id text, tile)]}: each kept cell's image of fam cut to its box (see --dense), cell-id
    order, a 5 μm bar strip under each (m.with_scalebar). Exclusions: excluded_cells.csv (b.tile_cells)."""
    wells = b.DEC14_MARKERS[marker]["wells"]
    if box_fam == fam:
        boxes = b.ts_boxes(marker, fam, wells)
    elif box_fam:
        boxes = b.ts_fixed_boxes(box_fam, b.ts_boxes(marker, box_fam, wells), fam)
    else:
        pad = round(1.5 * b.TP_PPU)
        boxes = {}
        for _, well in wells:
            boxes[well] = {}
            for cid, pth in b.tile_cells(well, fam).items():
                with b.ts_open(pth) as im:
                    W, H = im.size
                sb = b.ts_signal_box(pth)
                if sb is None:
                    raise SystemExit(f"[ERROR] {well} cell {cid}: no pixel above {b.TS_LEVEL} in {pth}; deck not built")
                boxes[well][cid] = (pth, (W, H), (max(sb[0] - pad, 0), max(sb[1] - pad, 0),
                                                  min(sb[2] + pad, W), min(sb[3] + pad, H)))
    out = {}
    for label, well in wells:
        tiles = []
        for cid, (pth, _, box) in sorted(boxes[well].items()):
            with b.ts_open(pth) as im:
                tiles.append((str(cid), m.with_scalebar(im.convert("RGB").crop(box), b.TP_PPU)))
            DENSE_BOXES[(view, well, cid)] = (str(pth), box)
        out[label] = tiles
        print(f"[dense] {view} {label}: {len(tiles)} cells {[int(t) for t, _ in tiles]}")
    return out


DENSE_BOXES = {}   # (view, well, cell id) -> (file, box), for the check script's report


def spread(tiles: dict, per_half: int) -> list:
    """Pages where every slide shows every condition (montage session 2026-12-21: "every slide must show both
    conditions"): as many slides as the largest condition needs at per_half, each condition's cells divided as evenly
    as possible over them, the larger shares first, ids in order (49 and 28 over 3 slides: 17/16/16 and 10/9/9)."""
    n = max(1, max(-(-len(t) // per_half) for t in tiles.values()))
    pages = [{} for _ in range(n)]
    for lab, t in tiles.items():
        q, r = divmod(len(t), n)
        at = 0
        for k in range(n):
            size = q + (1 if k < r else 0)
            pages[k][lab] = t[at:at + size]
            at += size
    return pages


DENSE_TWO_LINE = False   # set by build_dense from the set's "two_line_header"


def dense_slide(prs, title: str, runs):
    """Black slide: the key runs exactly as given (no added spaces) upper left, the title right of it (or, with
    DENSE_TWO_LINE, the title on the next line, full width)."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    m.set_slide_background(slide, m.BLACK)
    key_w = text_width_in("".join(t for t, _ in runs), m.CHAN_FONT_PT) + 0.15
    box = slide.shapes.add_textbox(Inches(m.MARGIN), Inches(m.TITLE_TOP), Inches(key_w), Inches(m.TITLE_HEIGHT))
    box.text_frame.margin_left = Inches(0.05)
    box.text_frame.word_wrap = False
    para = box.text_frame.paragraphs[0]
    from pptx.util import Pt
    for text, rgb in runs:
        run = para.add_run()
        run.text = text
        run.font.size, run.font.bold, run.font.color.rgb = Pt(m.CHAN_FONT_PT), True, rgb
    if DENSE_TWO_LINE:
        m.add_textbox(slide, title, m.MARGIN, m.TITLE_TOP + DENSE_HEADER_LINE, m.SLIDE_W - 2 * m.MARGIN,
                      m.TITLE_HEIGHT, font_pt=m.TITLE_FONT_PT, color=m.WHITE, bold=True)
        return slide
    left = m.MARGIN + key_w + TITLE_KEY_GAP
    m.add_textbox(slide, title, left, m.TITLE_TOP, m.SLIDE_W - m.MARGIN - left, m.TITLE_HEIGHT,
                  font_pt=m.TITLE_FONT_PT, color=m.WHITE, bold=True)
    return slide


def dense_key(b, marker: str, view: str, fam: str, arg) -> list:
    """The key runs of a view (see DENSE_DECKS)."""
    from pptx.dml.color import RGBColor
    spec = b.DEC14_MARKERS[marker]
    if arg:
        lo, hi = fixclim_window(arg)
        rgb = RGBColor(*spec["mark_rgb"]) if "mark_rgb" in spec else m.RED
        return [(DENSE_HEAD[view], m.WHITE), (f"{b.tp_mark_label(spec)} contrast {lo}\u2013{hi}", rgb)]
    if b.ts_view(fam) != view:
        raise SystemExit(f"[ERROR] --dense {marker}: {fam} is a {b.ts_view(fam)}-view family (ts_view), not {view}")
    runs = list(b.ts_key(fam, spec["name"], m, spec))
    head = DENSE_DECKS[marker].get("key_head", {}).get(view)
    if head:   # a set's own key head for this view (DENSE_DECKS "key_head"); the mark and DNA runs stay ts_key's
        runs[0] = (head, runs[0][1])
    return runs


def build_dense(marker: str, extra: list = (), prelim: bool = False) -> int:
    """--dense: the deck described at DENSE_DECKS for one 12/19 set. Returns its slide count.
    extra (off by default; montage session 2026-12-21, partial decks while a well's run is going): the shared builder's
    own options, read by its dec14_path_args (--prog-root <staged copy>, --only-well, --tag / --name-tag,
    --bottom-from-cells); a --name-tag / --tag text is added to the file name as ", <text>". prelim (--prelim): every
    slide title ends ", PRELIMINARY" (build()'s tail, the partial decks' wording)."""
    import math
    import build_h3k27me3_10292026_montage_decks as b
    if marker not in DENSE_DECKS:
        raise SystemExit(f"[ERROR] --dense: sets {list(DENSE_DECKS)}, not {marker}")
    deck = DENSE_DECKS[marker]
    if not deck["file"]:
        raise SystemExit(f"[STOP] --dense {marker}: deck file name not ruled yet (DENSE_DECKS)")
    left = b.dec14_path_args(["--exp", "20261219", *extra])
    if left:
        raise SystemExit(f"[ERROR] --dense: options not read by the shared builder: {left}")
    spec = b.DEC14_MARKERS[marker]
    wells = spec["wells"]
    out_dir = os.environ.get("DEC14_OUT_DIR") or (EXP19_OUT if marker == "btub" else f"{EXP19_DECKS}/{spec['name']}_20261219")
    tag = b.dec14_name_tag()
    out = Path(out_dir) / (deck["file"][:-len(".pptx")] + f", {tag}.pptx" if tag else deck["file"])
    print(f"[dense] {marker}: halves {[lab for lab, _ in wells]}; output {out}")
    CURRENT.clear()
    CURRENT["approved"] = str(EXP19_APPROVED)
    m.CONDITIONS = [(w, lab) for lab, w in wells]
    prs = Presentation()
    prs.slide_width = Inches(m.SLIDE_W)
    prs.slide_height = Inches(m.SLIDE_H)
    sink = {"prs": prs, "tags": []}
    global DENSE_TWO_LINE
    plain_new_slide, plain_grid_top = m.new_slide, m.GRID_TOP
    m.new_slide = dense_slide
    DENSE_TWO_LINE = bool(deck.get("two_line_header"))
    n = 0

    def pick(pages):
        """(columns, μm per slide inch, needs per column count) by the largest-tile rule at the current GRID_TOP."""
        needs = {k: m.packed_ppi(pages, per_shelf=k, one_row=True) for k in DENSE_COLS}
        cols = min(DENSE_COLS, key=lambda k: (needs[k], -k))
        return cols, math.ceil(needs[cols] / b.TP_PPU * 2) / 2, needs     # up to a 0.5 μm/in step
    try:
        for view, fam, box_fam, arg, title in deck["views"]:
            runs = dense_key(b, marker, view, fam, arg)
            tiles = dense_tiles(b, marker, view, fam, box_fam)
            pages = spread(tiles, DENSE_PER_HALF)
            # columns per half: the count giving the largest tiles (cells_per_row's rule; director 2026-12-21, "b")
            if DENSE_TWO_LINE:   # the one-line header's choice, for the report only
                one_cols, one_u, _ = pick(pages)
                m.GRID_TOP = plain_grid_top + DENSE_HEADER_LINE
            cols, u, needs = pick(pages)
            most = max(len(t) for p in pages for t in p.values())
            print(f"[dense] {view}: needs per column count " + ", ".join(f"{k}: {v / b.TP_PPU:.2f}"
                  for k, v in needs.items()) + f" μm/in; {cols} columns (up to {-(-most // cols)} rows) -> {u} "
                  f"μm/in; key {''.join(t for t, _ in runs)!r} ({fam})")
            if DENSE_TWO_LINE:
                print(f"[dense] {view}: two-line header {u} μm/in ({cols} columns); one-line header would give "
                      f"{one_u} μm/in ({one_cols} columns); tiles {one_u / u:.3f} x the one-line size")
            titles = [title] if len(pages) == 1 else [f"{title} {k + 1}/{len(pages)}" for k in range(len(pages))]
            titles = [f"{t}, PRELIMINARY" for t in titles] if prelim else titles
            n += m.build_packed_deck(out, fam, titles, pages, {}, b.TP_PPU, DENSE_FOOT, channels=runs,
                                     slide_bar=False, sink=sink, one_row=True, per_shelf=cols, same_start=True,
                                     min_ppi=u * b.TP_PPU, label_pt=DENSE_LABEL_PT)
    finally:
        m.new_slide, m.GRID_TOP, DENSE_TWO_LINE = plain_new_slide, plain_grid_top, False
    if out.exists():
        m.backup_presentation(str(out))
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    print(f"[dense] {n} slides -> {out}")
    report_text(out)
    import json
    side = Path(os.environ.get("DENSE_BOXES_JSON", ""))
    if side.name:
        side.write_text(json.dumps({"|".join(map(str, k)): v for k, v in DENSE_BOXES.items()}, indent=0),
                        encoding="utf-8")
    return n


if __name__ == "__main__":
    if "--dense" in sys.argv or "--mt-fixed" in sys.argv:
        rest = [a for a in use_exp(sys.argv[1:]) if a not in ("--dense", "--mt-fixed", "--prelim")]
        if "--mt-fixed" in sys.argv and rest != ["btub"]:
            raise SystemExit("[ERROR] --mt-fixed is for: btub --exp 20261219")
        if EXP != "20261219" or not rest or rest[0].startswith("--"):
            raise SystemExit(f"[ERROR] --dense is for: <{' | '.join(DENSE_DECKS)}> --exp 20261219 [shared builder "
                             "options: --prog-root, --only-well, --tag, --name-tag, --bottom-from-cells] [--prelim]")
        sys.exit(0 if build_dense(rest[0], rest[1:], "--prelim" in sys.argv) else 1)
    args = [a for a in use_exp(sys.argv[1:]) if a != "--prelim"]
    which = args[0] if args else "all"
    sys.exit(0 if all(build(n, "--prelim" in sys.argv) for n in set_names(which)) else 1)
