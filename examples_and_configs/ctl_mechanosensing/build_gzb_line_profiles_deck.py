#!/usr/bin/env python
"""Build the GzB line-profile deck of all polarized cells (experiments 20240531 and 20240620, analyzed separately, in
chronological order). The 45-cell pilot deck was retired (FF 2026-12-06: "if we have only 2 active ppts the others
should be moved to old"); it is in the deck folder's old\ folder.

Slides: title; data slide(s) (pipeline_text.py), then FF's three raw-data slides of 20240620, copied unchanged from
his deck; methods slides (GzB puncta segmentation, actin foci segmentation, line profiles and foci density, each with
the rotation control, then three on the pooled foci density); F-actin line profiles averaged per cell (with a
note that the random-point control does not fit, then a slide on why the random-point curve rises above 1) and per
punctum; actin foci density by distance to the nearest GzB punctum, per cell and pooled by gel (the single-band
slides were removed, FF 2026-12-06: "I think 19-20 are not helpful"); a tests slide; and the GzB sections
(SECTIONS): whole-cell GzB; the whole population; GzB above a fixed threshold; GzB puncta metrics. Each but the
population starts with a methods slide; a measure with an all-cells version shows polarized cells first, then all cells.
Figures show both experiments, 20240531 first. Layout, sizes and run folders: deck_common.py.

Usage (--no-export to skip the PNG export):
    C:/Users/Upadhyaya_Lab/miniforge3/python.exe examples_and_configs/ctl_mechanosensing/build_gzb_line_profiles_deck.py
"""
import argparse
import csv
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from PIL import Image  # noqa: E402
from deck_common import DECK_DIR, FOOT_MAX_LINES, FOOT_ONE_LINE_TOP, MARGIN, PIPE_MAX_LINES, RUN_ALL, RUN_ALL_0531, \
    RUNS, SLIDE_H, build, figure_box, footnote_lines, pipeline_lines  # noqa: E402
import pipeline_text as pt  # noqa: E402

# ---- settings and slide text --------------------------------------------------------------------------------------
TITLE_SLIDE = "GzB puncta and actin foci: line profiles"
SUBTITLE = "20240531 and 20240620, polarized cells"
# Raw data: FF's slides "Actin and granules at the synapse", 2024-06-20, 1.5 / 6 / 12 kPa (FF 2026-12-05: "we could
# just insert the raw data here - before the nalysis. I mean copying the slides exactly"). His deck is only read.
# The copies go right after the data slide(s).
RAW_DATA_DECK = "K:/FF/PPT/Actin_foci_granules_PPT/20260124_Actin Foci, Granules.pptx"
RAW_DATA_SLIDES = [52, 53, 54]   # slide numbers in his deck, as PowerPoint shows them
BOTH_DIR = Path(RUN_ALL) / "both_experiments"   # the two-experiment figures
POPULATION_DIR = Path(RUNS) / "gzb_puncta_all_cells_20261206/both_experiments"   # whole-population figures (B)
TEST_TABLES = [("20240531", Path(RUN_ALL_0531) / "granule_line_profiles/signrank_tests_20240531_lines.csv"),
               ("20240620", Path(RUN_ALL) / "granule_line_profiles/signrank_tests_20240620_lines.csv")]   # slide order
OUT_PPTX = f"{DECK_DIR}/gzb_actin_foci_analysis.pptx"   # name: FF 2026-12-06 via director
TITLE_P = "F-actin along lines through GzB puncta"
ENDS = "F-actin is divided by its value at the line ends, 1.5 μm from the punctum."
MIN3 = " Cells with at least 3 puncta."
SEPARATE = " Experiments analyzed separately."
# (figure in BOTH_DIR, title, bullets, footnote)
FIGURES = [
    ("fig_granule_line_profiles_per_cell_both_slide.png", TITLE_P, ["Averaged per cell"],
     f"Mean ± SEM over cells. Profiles averaged with their mirror image. {ENDS}{MIN3}{SEPARATE}"),
    ("fig_granule_line_profiles_per_punctum_both_slide.png", TITLE_P, ["Averaged per punctum"],
     f"Mean ± SEM over puncta. Profiles averaged with their mirror image. {ENDS}{MIN3}{SEPARATE}"),
    ("fig_foci_density_both_slide.png", "Actin foci density by distance to the nearest GzB punctum", [],
     f"Mean ± SEM over cells. Foci counted as focus centers per μm² of synapse.{MIN3}{SEPARATE}"),
]
# Approval of each line, for the approved-text file (all via director "Figure 5 supplement description")
SOURCE_TITLES = 'FF 2026-12-05 saw the exact slide text and said "go" (via director "Figure 5 supplement description")'
SOURCE_REST = ('FF 2026-12-05: "i cannot approe text in this manner. just ok for now." '
               '(via director "Figure 5 supplement description")')
SOURCE_DROP_GZB = ('FF 2026-12-05: "the granzme b profiles have very little to offer here", "drop both"; new title '
                   'from director "Figure 5 supplement description"')
SOURCE_BOTH = ('director "Figure 5 supplement description", overnight plan 2026-12-05, exact text (standing go from '
               'FF; FF judges it on the slides); tests numbers from implementer A\'s test tables at build time')
# Pooled foci density, right after the density slide; its three methods slides (pt.POOLED_METHODS) follow the
# foci-density methods slide (director 2026-12-06, FF: "ok rebuild everything"): (figure, title, footnote)
POOLED_METHODS_SLIDES = (11, 13)   # first and last pooled methods slide, cited below; checked
POOLED = (BOTH_DIR / "fig_foci_density_pooled_both_slide.png",
          "Actin foci density by distance from GzB puncta, per gel",   # one line (director)
          "Polarized cells with at least 3 GzB puncta only. p: real vs. rotated puncta. Methods on slides "
          f"{POOLED_METHODS_SLIDES[0]} to {POOLED_METHODS_SLIDES[1]}.")
# The figure (with a legend row) keeps the per-cell density figure's left and width: its box reaches down to the
# one-line footnote; the build stops if that would scale it below POOLED_MIN_SCALE (director)
POOLED_LAYOUT = {"figure_bottom": FOOT_ONE_LINE_TOP - 0.05}
POOLED_MIN_SCALE = 0.88
SOURCE_POOLED = ('director "Figure 5 supplement description" 2026-12-06: exact title, footnote and methods text '
                 '(FF: "11 can become multiple slides!", "ok rebuild everything"); FF standing go for this deck')
# All-polarized deck only (FF 2026-12-06 via director: "on slide 11: note that the dashed line is not an appropridate
# control for this expt" and "please have a slide made which lays this out! make it slide 12")
NOTE = "The dashed line is not an appropriate control here; the next slide explains why"   # 2nd per-cell bullet
# Note one line at 24 pt under the 28 pt bullet; the figure is shrunk by what the line needs (director, option a).
# Band: 0.05 in inset + 28 pt line (1.2 x) + 16 pt space + 24 pt line + 0.05 in inset = 1.19 in.
NOTE_LAYOUT = {"bullet_pt": [28, 24], "bullet_h": 1.19, "figure_top": 0.7 + 1.19}
RANDOM_FIG = Path(RUN_ALL) / "random_profile_check/fig_random_rise_explained_slide.png"   # implementer B
RANDOM_TITLE = "Why the random-point curve rises above 1"
RANDOM_BULLETS = ["Random points disproportionately lie near the actin-rich periphery due to this region constituting "
                  "a large fraction of the total area",   # FF's exact words (2026-12-06)
                  "There the middle of a line is brighter than its ends, so middle / ends rises above 1 (bottom row)"]
RANDOM_N = "76 / 77 / 96"   # cells per stiffness in RANDOM_FIG (implementer B, 2026-12-06)
# Non-breaking hyphen in "F‑actin" keeps the word on one line (as "per‑pixel" in pipeline_text.py)
RANDOM_FOOT = (f"Experiment 20240620, mean ± SEM over cells (n = {RANDOM_N}). With F‑actin set to 1 inside the mask "
               "the profile is exactly 1. Rotated puncta (dotted curve, previous slide) are the position-matched "
               "control.")
# Bullets 22 pt (director); bullet 1 wraps to 2 lines. Band: 0.05 in inset + three 22 pt lines (1.2 x) + 16 pt space
# + 0.05 in inset = 1.43 in; the figure box starts under it (aspect kept, centered).
RANDOM_LAYOUT = {"bullet_pt": 22, "bullet_h": 1.43, "figure_top": 0.7 + 1.43}
# Last sections (director 2026-12-06): a methods slide (or none), then per figure slide (figure, title, footnote).
# Order (FF 2026-12-06: "I would think whole cell levels should be first", "ok go", "I think whole cell before
# this?"): whole-cell GzB, whole population, GzB above a fixed threshold, GzB puncta metrics (SECTIONS).
# Non-breaking hyphen in "Rank‑sum" keeps the word on one line (director 2026-12-06)
METRICS_FOOT = ("Polarized cells, one value per cell. Bars: median and quartiles. Rank‑sum test between stiffnesses, "
                "Benjamini-Hochberg adjusted within each experiment. Experiments analyzed separately.")
# Polarized cells only (FF 2026-12-06: "for synapse metrics show polarized cells only."); titles kept
METRICS = [(BOTH_DIR / f"fig_gzb_metric_{key}_both_slide.png", title, METRICS_FOOT) for key, title in [
    ("n_puncta", "GzB puncta per cell: polarized cells"),
    ("density", "GzB puncta per μm² of synapse: polarized cells"),
    ("total", "Total GzB in puncta: polarized cells"),
    ("peak", "Peak intensity of GzB puncta"),
    ("mfi", "GzB MFI inside puncta")]] + [
    # FF 2026-12-06: "we should also show what this would be for random points"; footnote sentence: director
    (BOTH_DIR / "fig_gzb_metric_radius_both_slide.png", "Radial position of GzB puncta",
     METRICS_FOOT + " Dashed: random points in the synapse (median over cells).")]
SOURCE_METRICS = ('FF 2026-12-06: "put together slides discussing this! it can be a new section at theend. make sure '
                  'methods are clear"; director "Figure 5 supplement description": exact titles, footnote and methods; '
                  'polarized / all-cells pairs: FF 2026-12-06 "ok. makes sense. go. rebuild ppt accordingly", '
                  'titles and all-cells footnote provisional until FF sees them')
THRESHOLD_FOOT = ("Threshold 22 counts. Polarized cells, one value per cell. Bars: median and quartiles. Rank‑sum test "
                  "between stiffnesses, Benjamini-Hochberg adjusted within each experiment. Experiments analyzed "
                  "separately.")
THRESHOLD = [
    (BOTH_DIR / "fig_gzb_above_thr_sum_both_slide.png", "Total GzB above threshold: polarized cells", THRESHOLD_FOOT),
    (BOTH_DIR / "fig_gzb_above_thr_mfi_both_slide.png", "GzB MFI above threshold", THRESHOLD_FOOT),
    (BOTH_DIR / "fig_gzb_above_thr_sensitivity_20240531_slide.png", "Threshold sensitivity (20240531)",
     "Threshold 17.5 counts (half of the median punctum peak). Polarized cells, one value per cell. Bars: median and "
     "quartiles. Rank‑sum test between stiffnesses, Benjamini-Hochberg adjusted."),
    # FF 2026-12-06: "can you add scatter plot(s) showing correletation?"; title: director; the figure carries its own
    # legend and footnote, so the slide has none
    (BOTH_DIR / "fig_gzb_above_thr_vs_whole_cell_polarized_both_slide.png",
     "GzB above threshold vs. whole-cell GzB (polarized cells)", None),
]
SOURCE_THRESHOLD = ('FF 2026-12-06: "I do want it at least for completeness"; director "Figure 5 supplement '
                    'description": exact titles, footnotes and methods; all-cells pair: FF said go (via director), '
                    'titles and footnote provisional until FF sees them; scatter slide title: director 2026-12-06, '
                    'his wording, shortened to fit one line')
# Whole population, no methods slide (FF 2026-12-06: "we should be reporting not just for polarized cells but for the
# whole population!")
SEGMENTATION_SLIDE = 7   # slide number of "Pipeline: GzB puncta segmentation", cited below; checked (CITED)
CLASSES = "Cells by number of GzB puncta: "
POPULATION = [(POPULATION_DIR / f, t, foot) for f, t, foot in [
    ("fig_gzb_population_fraction_polarized_both_slide.png", "Fraction of polarized cells",
     "All cells. Polarized: Lamp1 Z75 < 2.5 μm. Experiments analyzed separately."),
    ("fig_gzb_population_puncta_classes_both_slide.png", CLASSES + "all cells",
     f"All cells, polarized and not polarized. Puncta detected at the synapse as on slide {SEGMENTATION_SLIDE}. "
     "Experiments analyzed separately."),
    ("fig_gzb_population_puncta_classes_polarized_both_slide.png", CLASSES + "polarized cells",
     "Polarized cells only (Lamp1 Z75 < 2.5 μm). Experiments analyzed separately."),
    ("fig_gzb_population_puncta_classes_not_polarized_both_slide.png", CLASSES + "not polarized cells",
     "Not polarized cells only (Lamp1 Z75 ≥ 2.5 μm). Experiments analyzed separately.")]]
SOURCE_POPULATION = ('FF 2026-12-06: "for some of these metrics: we should be reporting not just for polarized cells but '
                     'for the whole population!", "show me stacked bar plots etc."; director "Figure 5 supplement '
                     'description": exact titles and footnotes, provisional until FF sees them')
# Whole-cell GzB, before the whole population (FF 2026-12-06: "I think whole cell before this?"; "1. yes"; wording
# the director's, FF "ok"); figures: implementer B
WHOLE_CELL_DIR = Path(RUNS) / "gzb_whole_cell_20261206/both_experiments"
METRICS_SLIDE, DATA_SLIDE, FRACTION_SLIDES = 34, 2, (23, 24)   # cited on the whole-cell methods slide; checked below
WHOLE_CELL_ZERO = "36 of 656"   # whole-cell sum of 0: 20 cells of 20240531, 16 of 20240620 (implementer B's report)
WHOLE_CELL = [(WHOLE_CELL_DIR / f"fig_gzb_whole_cell_{key}_both_slide.png", title,
               METRICS_FOOT.replace("Polarized cells, one value per cell.", cells)) for key, title, cells in [
    ("total_polarized", "Whole-cell GzB: polarized cells", "Polarized cells, one value per cell."),
    ("total_all_cells", "Whole-cell GzB: all cells", "All cells, polarized and not polarized, one value per cell."),
    ("fraction_polarized", "Fraction of GzB in synapse planes: polarized cells",
     "Polarized cells with a whole-cell sum above 0, one value per cell."),
    ("fraction_all_cells", "Fraction of GzB in synapse planes: all cells",
     "All cells with a whole-cell sum above 0, one value per cell.")]]
SOURCE_WHOLE_CELL = ('FF 2026-12-06: "1. yes" (whole-cell GzB slides) and "ok" to the director\'s wording; director '
                     '"Figure 5 supplement description": exact titles, footnotes and methods (facts checked against '
                     'the code by ctl-mechanosensing-6c)')
SECTIONS = [(pt.gzb_whole_cell(METRICS_SLIDE, DATA_SLIDE, FRACTION_SLIDES, WHOLE_CELL_ZERO), WHOLE_CELL,
             SOURCE_WHOLE_CELL),
            (None, POPULATION, SOURCE_POPULATION),
            (pt.GZB_THRESHOLD, THRESHOLD, SOURCE_THRESHOLD),
            (pt.GZB_METRICS, METRICS, SOURCE_METRICS)]
# Slide numbers cited in slide text -> the title that slide must have; the build stops if one moves
CITED = {SEGMENTATION_SLIDE: pt.GZB_SEGMENTATION["title"], DATA_SLIDE: "Data and synapse images",
         **{n: s["title"] for n, s in zip(range(POOLED_METHODS_SLIDES[0], POOLED_METHODS_SLIDES[1] + 1),
                                          pt.POOLED_METHODS, strict=True)},
         METRICS_SLIDE: pt.GZB_METRICS["title"], FRACTION_SLIDES[0]: WHOLE_CELL[2][1],
         FRACTION_SLIDES[1]: WHOLE_CELL[3][1]}
SOURCE_RANDOM = ('FF 2026-12-06 via director "Figure 5 supplement description": exact text of the per-cell note and '
                 'the random-point slide (footnote: "previous slide" added, mask sentence dropped; bullet 1 in FF '
                 'own words; FF approved); n from implementer B')
# --------------------------------------------------------------------------------------------------------------------


def test_rows():
    """(comparison, experiment, stiffness, p, n cells) from the test tables, in slide order."""
    rows = []
    for exp, table in TEST_TABLES:
        with open(table, newline="", encoding="utf-8") as f:
            table_rows = sorted(csv.DictReader(f), key=lambda r: float(r["stiffness"].split()[0]))   # softest first
            rows += [(r["comparison"], exp, r["stiffness"], float(r["p"]), int(r["n_cells"])) for r in table_rows]
    return rows


def random_slide():
    """The slide on why the random-point curve rises above 1."""
    if not RANDOM_FIG.exists():
        sys.exit(f"[ERROR] missing figure {RANDOM_FIG}")
    if footnote_lines(RANDOM_FOOT) > FOOT_MAX_LINES:
        sys.exit(f"[STOP] footnote of '{RANDOM_TITLE}' needs {footnote_lines(RANDOM_FOOT)} lines; not shrinking")
    return dict({"title": RANDOM_TITLE, "figure": RANDOM_FIG, "bullets": RANDOM_BULLETS, "footnote": RANDOM_FOOT,
                 "layout": "top"}, **RANDOM_LAYOUT)


def pooled_slide():
    """The pooled foci-density figure slide; stops if the footnote is not one line or the figure would shrink below
    POOLED_MIN_SCALE of the full slide width."""
    fig, title, foot = POOLED
    if not fig.exists():
        sys.exit(f"[ERROR] missing figure {fig}")
    if footnote_lines(foot) != 1:
        sys.exit(f"[STOP] footnote of '{title}' needs {footnote_lines(foot)} lines, not 1")
    spec = dict({"title": title, "figure": fig, "bullets": [], "footnote": foot, "layout": "top"}, **POOLED_LAYOUT)
    box = figure_box(spec)
    w, h = Image.open(fig).size
    scale = min(1.0, box["height"] / (box["width"] * h / w))   # 1 = full width, as the per-cell density figure
    print(f"pooled figure: scale {scale:.3f} of the per-cell density figure's width")
    if scale < POOLED_MIN_SCALE:
        sys.exit(f"[STOP] the pooled figure would need scale {scale:.3f} (< {POOLED_MIN_SCALE}) to fit")
    return spec


def section_slides(section, figures):
    """A methods slide (if any), then one figure slide per (figure, title, footnote); stops if anything overflows.
    A figure with footnote None runs down to the bottom margin."""
    if section and pipeline_lines(section["groups"]) > PIPE_MAX_LINES:
        sys.exit(f"[STOP] '{section['title']}' needs {pipeline_lines(section['groups'])} lines")
    for _, title, foot in figures:
        if foot and footnote_lines(foot) > FOOT_MAX_LINES:
            sys.exit(f"[STOP] footnote of '{title}' needs {footnote_lines(foot)} lines; not shrinking")
    missing = [str(f) for f, _, _ in figures if not f.exists()]
    if missing:
        sys.exit("[ERROR] missing figure(s):\n  " + "\n  ".join(missing))
    return [section] * bool(section) + [dict({"title": t, "figure": f, "bullets": [], "footnote": foot,
                                              "layout": "top"}, **({} if foot else {"figure_bottom": SLIDE_H - MARGIN}))
                                        for f, t, foot in figures]


def build_deck(export):
    data = pt.data_slides(pt.LAST_BOTH)
    if pipeline_lines(data[0]["groups"]) > PIPE_MAX_LINES:   # director: more than 14 lines -> two slides
        data = pt.data_slides(pt.LAST_BOTH, split=True)
    line_profiles = pt.with_control(pt.LINE_PROFILES, pt.ROTATION_LINES)
    density = pt.with_control(pt.FOCI_DENSITY, pt.ROTATION_DENSITY)
    methods = data + [pt.GZB_SEGMENTATION, pt.FOCI_SEGMENTATION, line_profiles, density]
    copies = [{"layout": "copy", "source": RAW_DATA_DECK, "slide": n} for n in RAW_DATA_SLIDES]
    for s in pt.POOLED_METHODS:
        if pipeline_lines(s["groups"]) > PIPE_MAX_LINES:
            sys.exit(f"[STOP] '{s['title']}' needs {pipeline_lines(s['groups'])} lines")
    slides = data + copies + methods[len(data):] + pt.POOLED_METHODS

    rand = random_slide()
    for name, title, bullets, footnote in FIGURES:
        fig = BOTH_DIR / name
        if footnote_lines(footnote) > FOOT_MAX_LINES:
            sys.exit(f"[STOP] footnote of '{title}' needs {footnote_lines(footnote)} lines; not shrinking")
        if not fig.exists():
            sys.exit(f"[ERROR] missing figure {fig}")
        if bullets == ["Averaged per cell"]:   # per-cell slide: the note, then the random-point slide
            slides.append(dict({"title": title, "figure": fig, "bullets": bullets + [NOTE], "footnote": footnote,
                                "layout": "top"}, **NOTE_LAYOUT))
            slides.append(rand)
            continue
        slides.append({"title": title, "figure": fig, "bullets": bullets, "footnote": footnote, "layout": "top"})
    slides.append(pooled_slide())   # FIGURES ends with the density slide
    tests = pt.tests_slide(test_rows())
    slides.append(tests)
    methods.append(tests)
    for section, figures, _ in SECTIONS:
        slides += section_slides(section, figures)
    for number, title in CITED.items():   # slides[0] is slide 2 (after the title slide)
        found = slides[number - 2].get("title") if number - 2 < len(slides) else None
        if found != title:
            sys.exit(f"[STOP] slide {number} is '{found}', not '{title}' as slide text says")
    new = [SUBTITLE, pt.EXPERIMENTS_BOTH, pt.ROTATION_LINES, pt.ROTATION_DENSITY] + [f[3] for f in FIGURES] + \
        pt.CELLS_BOTH[:2] + pt.LAST_BOTH + pt.lines([tests]) + [s["title"] for s in data]

    approved = [
        (new, SOURCE_BOTH),
        ([POOLED[1], POOLED[2]] + pt.lines(pt.POOLED_METHODS), SOURCE_POOLED),
    ] + [
        ([t for _, t, _ in figures] + [f for _, _, f in figures if f] + pt.lines([section] * bool(section)), source)
        for section, figures, source in SECTIONS
    ] + [
        ([NOTE, RANDOM_TITLE] + RANDOM_BULLETS + [rand["footnote"]], SOURCE_RANDOM),
        ([TITLE_SLIDE] + [f[1] for f in FIGURES if f[1] != TITLE_P], SOURCE_TITLES),
        ([b for f in FIGURES for b in f[2]], SOURCE_REST),
        ([TITLE_P], SOURCE_DROP_GZB),
        (pt.lines(methods), pt.SOURCE),
    ]
    build(slides, TITLE_SLIDE, SUBTITLE, OUT_PPTX, approved, export=export)


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--no-export", action="store_true")
    args = ap.parse_args()
    build_deck(export=not args.no_export)


if __name__ == "__main__":
    main()
