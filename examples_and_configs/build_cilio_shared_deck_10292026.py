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
    Any of the three also takes (2026-12-22):
        [--insert "<part.pptx>|<first>-<last>|after|<slide title>" ...]   # part slides (1-based) after / before the
                                                                          # deck slide whose title starts so
        [--mesh <mesh part.pptx>]    # the deck's mesh sheets (build_h3k27me3_10292026_mesh_decks.py set), placed by
                                     # that set's "place", with its regions slides
"""

import copy
import re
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
MT_INVAG = "MT_loc_wrto_invag/"     # the MT counterparts of the results deck's DNA slides 34, 37, 38
BTUB_RESULTS = ([("Microtubule total signal", "Microtubule total signal"),
                 ("Microtubule perinuclear shell MFI", "Microtubule perinuclear shell MFI")]
                + [(title, BTUB_KEYS.get(title, title)) for title, _ in RESULTS]
                + [("MT density vs distance to convex hull (mean ± SEM)", MT_INVAG + "02a_MT_avg_hulldist.tiff"),
                   ("MT enrichment in invaginations > 0.5 μm deep", MT_INVAG + "03a_MT_enrichment_hulldist_gt0.5um.png"),
                   ("MT enrichment in invaginations > 1.0 μm deep", MT_INVAG + "03b_MT_enrichment_hulldist_gt1.0um.png")])
XD_GRID = "crossday_bTub_DMSO7_vs_DMSO12"       # the cross-day compile's grid folder for this comparison
XD_TWINS = {"centrosome_center_z_rel_bottom_actin_plane": "centrosome_from_MT_z_cell_bottom_distance"}
XD_FIXED = "7 min (Dec 19) or 12 min (Dec 20) post-drop."

# The 12/19 ciliobrevin H3K27me3 deck (FF 2026-12-22, via the director): wells GbB1 (CD3 DMSO) and GbB4 (CD3 Cilio
# 50 μM), no centrosome; the reference is the deepest invagination. (slide title, picture, subtitle); a relative
# picture path is in the compile H3K_BASE, an absolute one in the seed-depth output H3K_SD.
H3K_BASE = ("L:/FF/Nucleus_centrosome/ciliobrevin_fixed/12192026_cilioTreatmentJurkats_"
            "/results_compilation_H3K27me3_20261221")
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
                        "overview": rework_overview_btub, "base": None, "panel": None, "mesh": "btub1219"},
    # The tubulin DMSO 7 vs 12 min cross-day deck (FF 2026-12-22, via the director): the two DMSO wells, Dec 19 7 min
    # (GbA1) and Dec 20 12 min (GdA1), panels from the two-well cross-day compile.
    "--btub-dmso-7-vs-12": {
        "out": Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_crossday_20261222"
                    "/bTub_DMSO_7_vs_12min/bTub, DMSO, 7 vs 12 min, Jurkats, 20261219 and 20261220.pptx"),
        "title": "Jurkat T Cell Nuclear Morphology and Association with the Centrosome at 7 vs 12 min",
        "author": "Based on experiments performed by Matthew Connell: December 19, 2026 and December 20, 2026",
        "overview": rework_overview_dmso_7_vs_12,
        "base": "L:/FF/Nucleus_centrosome/crossday_compilations/results_crossday_bTub_DMSO7_vs_DMSO12_20261222",
        "panel": xd_panel, "mesh": "btub_7v12"},
    # The 12/19 ciliobrevin H3K27me3 deck: montage part slides 1-2, the general results, part slide 3, then the
    # H3K27me3 results ("split": montage slides and results slides before the rest).
    "--h3k27me3-20261219": {
        "out": Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_cilio_20261219"
                    "/H3K27me3_20261219/CilioD, Jurkats, H3K27me3, 20261219.pptx"),
        "title": "Effects of Ciliobrevin D Treatment on Jurkat T Cell Nuclear Morphology and H3K27me3 Distribution",
        "author": BTUB_AUTHOR, "overview": rework_overview_h3k27me3, "base": H3K_BASE, "panel": None,
        "results": H3K_RESULTS, "split": (2, len(H3K_GENERAL)), "mesh": "h3k1219"},
    # Deck 4, H3K27me3 DMSO 7 vs 12 min (FF 2026-12-22, via the director; working name and wording provisional).
    # Preparation only: "results" None stops the build until the cross-day recompile and seed-depth run exist.
    "--h3k27me3-dmso-7-vs-12": {
        "out": Path("K:/FF/PPT/PPT_autogeneration/Fixed Jurkats, Miscellaneous/Centrin2_crossday_20261222"
                    "/H3K27me3_DMSO_7_vs_12min/H3K27me3, DMSO, 7 vs 12 min, Jurkats, 20261219 and 20261220.pptx"),
        "title": "Jurkat T Cell Nuclear Morphology and H3K27me3 Distribution at 7 vs 12 min",
        "author": "Based on experiments performed by Matthew Connell: December 19, 2026 and December 20, 2026",
        "overview": rework_overview_h3k27me3_7_vs_12, "base": H3K_XD_BASE, "panel": None,
        "results": H3K_XD_RESULTS, "split": (2, len(H3K_GENERAL)), "mesh": "h3k_7v12"},
}


def btub_panels(spec: dict) -> list:
    """Each BTUB_RESULTS slide's picture path: the 12/19 config's panel, or the spec's counterpart of it."""
    config = yaml.safe_load(BTUB_CONFIG.read_text(encoding="utf-8"))
    rel = {}
    for entry in config["images"]:
        if "path" in entry:
            rel.setdefault(entry.get("title"), entry["path"])
    base = spec["base"] or config["base_dir"]
    panel = spec["panel"] or (lambda r: r)
    return [f"{base}/{panel(rel.get(key, key))}" for _, key in BTUB_RESULTS]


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
    if (out.parent / f"~${out.name}").exists():
        print(f"{out.name} is open in PowerPoint: not built")
        return 1
    overrides = overrides or {}
    if "results" in spec:                           # (title, picture, subtitle), picture absolute or in spec["base"]
        results_spec = spec["results"]
        paths = [p if Path(p).is_absolute() else f"{spec['base']}/{p}" for _, p, _ in results_spec]
    else:
        results_spec = [(title, key, None) for title, key in BTUB_RESULTS]
        paths = btub_panels(spec)
    unknown = (set(overrides) | set(omit)) - {title for title, _, _ in results_spec}
    if unknown:
        print("[STOP] --panel / --omit titles not in the deck:", sorted(unknown))
        return 1
    panels = [[overrides[title]] if title in overrides else [path]
              for (title, _, _), path in zip(results_spec, paths)]
    kept = [k for k, (title, _, _) in enumerate(results_spec) if title not in omit]
    missing = [results_spec[k][0] for k in kept if not Path(panels[k][0]).exists()]
    if missing:
        print("[MISSING] no plot on disk for:", missing)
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
    for part, first, last, rel, anchor in inserts:           # --insert
        part_slides = list(Presentation(str(part)).slides)[first - 1:last]
        mark = len(lst)
        for slide in part_slides:
            copy_slide(slide, prs)
        blocks.append((list(lst)[mark:], rel, anchor, f"{part.name} {first}-{last}"))
    if mesh_part:
        blocks += mesh_blocks(prs, mesh_part, spec["mesh"])

    for el in own[2:]:                              # Noco's montages and results
        prs.part.drop_rel(el.rId)
    for el in list(lst):
        lst.remove(el)
    n_montage, n_results = spec.get("split") or (len(added), len(results_spec))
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
            if a == "--insert":
                part, span, rel, anchor = args[k + 1].split("|", 3)
                first, last = (int(x) for x in span.split("-"))
                assert rel in ("after", "before"), rel
                inserts.append((Path(part), first, last, rel, anchor))
        mesh_part = next((Path(args[k + 1]) for k, a in enumerate(args) if a == "--mesh"), None)
        flags = ("--panel", "--omit", "--insert", "--mesh")
        rest = [a for k, a in enumerate(args) if a not in flags and (k == 0 or args[k - 1] not in flags)]
        sys.exit(build_btub(Path(rest[0]) if rest and rest[0] != "-" else None,
                            Path(rest[1]) if len(rest) > 1 else BTUB_DECKS[deck]["out"], swaps, BTUB_DECKS[deck],
                            omit, inserts, mesh_part))
    code = build_montages() if "--montages" in sys.argv else 0
    sys.exit(code or build())
