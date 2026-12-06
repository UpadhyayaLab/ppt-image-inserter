"""Text of the methods ("pipeline") slides, defined once and used by every GzB deck that shows them.

  data_slides(...)   "Data and cell selection", or split in two (both decks; last bullet(s) per deck, LAST_*)
  GZB_SEGMENTATION   "Pipeline: GzB puncta segmentation" (both decks)
  FOCI_SEGMENTATION, LINE_PROFILES, FOCI_DENSITY, POOLED_METHODS: the other methods slides (line-profile deck)
  GZB_METRICS        "Pipeline: GzB puncta metrics" (all-polarized line-profile deck, metrics section)
  GZB_THRESHOLD      "Pipeline: GzB above a fixed threshold" (all-polarized line-profile deck, threshold section)
  gzb_whole_cell(...) "Pipeline: whole-cell GzB" (all-polarized line-profile deck, last section)
Layout "pipeline" in deck_common.py, after FF's slides 10 and 37 of
K:/FF/PPT/Actin_foci_granules_PPT/20260124_Actin Foci, Granules.pptx.

Source: the director "Figure 5 supplement description"'s exact text, every statement checked against the code by
implementer A; FF 2026-12-05 "ok go". FF's later changes, each as the director's exact text: actin foci steps
shortened, sources on one line; synapse slide dropped ("I am just using Aashli's code. you need to say that");
detection one step ("just say thresh hof 2.5"); Oxford comma, data slide in three groups; "1 to 4 planes per cell"
("is usually 2 planes corrrect?"), later "per polarized cell" with the five 20240531 6 kPa cells of 7 to 15 planes
(gzb_cells_20240531.csv; error of fact fixed, FF 2026-12-06 via director); extrapolation step removed; GzB profile
rows dropped ("drop both"); density group cut to its first step ("I think only the first bullet is needed?"); GzB
segmentation detection and output steps reworded (FF: yes). Errors of fact fixed (FF 2026-12-06 via director): FWHM
step, which analyses use the 3-puncta minimum. Two-experiment additions (experiments bullet, rotation control, tests
slide): director "Figure 5 supplement description", overnight plan 2026-12-05, exact text (standing go from FF).
Experiments in chronological order, 20240531 first (FF: "you need to present expt in chrono order").
Non-breaking space in "12 kPa" and non-breaking hyphen in "per-pixel" keep wraps clean (director).
"""

from decimal import Decimal

SOURCE = ('FF 2026-12-05: "ok go" (via director "Figure 5 supplement description"); every statement checked '
          'against the code by implementer A')

# Last bullet(s) of the Cells group, per deck
LAST_SEGMENTATION = ["Montages: 15 randomly chosen polarized cells per stiffness"]
# 20240531 counts: implementer A (run log, 3 gels)
LAST_BOTH = ["Line-profile and foci-density analyses use cells with at least 3 GzB puncta: 20240531: 72 / 33 / 59 "
             "cells, 692 / 443 / 441 puncta; 20240620: 76 / 77 / 96 cells, 704 / 707 / 1284 puncta"]

CONFOCAL = ("Confocal stacks of beads, F-actin, LAMP1, and Granzyme B in 3SI CTLs fixed on 1.5, 6, or 12 kPa gels "
            "15 min after cell drop")
EXPERIMENTS_BOTH = ("Experiments 20240531 (1.5, 6, and 12 kPa) and 20240620 (1.5, 6, and 12 kPa), analyzed separately; "
                    "pixel size 65 nm, 0.3 μm between planes")
SYNAPSE = ("Synapse images (Aashli's established pipeline):", [
    "Synapse planes: lowest plane of the actin network up to the gel surface (1 to 4 planes per polarized cell, "
    "except 5 cells of the 20240531 6 kPa gel with 7 to 15 planes)",
    "F-actin and GzB images: maximum projection over the synapse planes",
    "Synapse mask: from the F-actin projection"])
Z75 = "Z75: height above the lowest actin plane that encloses 75% of the Lamp1 signal"
CELLS_BOTH = ["Cells (Aashli's established pipeline): 20240531: 110 / 62 / 119; 20240620: 118 / 129 / 118",
              "Polarized cells only (Lamp1 Z75 < 2.5 μm): 20240531: 88 / 47 / 111; 20240620: 88 / 100 / 105", Z75]


def data_slides(last, split=False):
    """The data slide(s): one "Data and cell selection" slide, or with split "Data and synapse images" followed by
    "Cell selection" (experiments 20240531 and 20240620). last = the deck's last Cells bullet(s)."""
    data = ("Data:", [CONFOCAL, EXPERIMENTS_BOTH])
    cells = ("Cells:", CELLS_BOTH + list(last))
    def slide(title, groups):
        return {"title": title, "layout": "pipeline", "sources": [], "groups": groups}
    if split:
        return [slide("Data and synapse images", [data, SYNAPSE]), slide("Cell selection", [cells])]
    return [slide("Data and cell selection", [data, SYNAPSE, cells])]


GZB_SEGMENTATION = {"title": "Pipeline: GzB puncta segmentation", "layout": "pipeline", "groups": [
    ("Feature extraction:", [
        "GzB projection band-pass filtered at two object sizes, 3 and 7 pixels (0.2 and 0.46 μm); per‑pixel "
        "maximum kept"]),
    ("Detection:", [
        "Puncta: local maxima of the filtered image inside the synapse above a threshold of 2.5 (one value for all "
        "gels)"]),
    ("Extent:", [
        "Connected pixels above 50% of the punctum's filtered peak; touching puncta split along watershed lines"]),
    ("Output per punctum:", [
        "Position: GzB intensity-weighted center of the punctum (used for the line profiles and distances)"]),
], "sources": []}

FOCI_SEGMENTATION = {"title": "Pipeline: actin foci segmentation", "layout": "pipeline", "groups": [
    ("Feature extraction (adapted from Roper et al.):", [
        "Applied dual-scale bandpass filtering (3 and 7 pixels) and subtracted linear signals to suppress "
        "filamentous structures and isolate puncta"]),
    ("Normalization and enhancement:", [
        "Estimated local background via median filtering (25 × 25 pixels; modified from Kumari et al.)",
        "Divided signal by local background (rather than subtraction)"]),
    ("Segmentation and refinement:", [
        "Applied Gaussian smoothing (σ=half a pixel/32.5 nm) and global thresholding (threshold 0.25) to produce "
        "an initial segmentation",
        "FWHM refinement: Within each connected object, retained only pixels > 50% of that object's maximum (this "
        "cuts dim bridges between bright foci)"]),   # actin_foci_analysis.m lines 111-133 (fact fix, director)
    ("Morphological filtering:", [
        "Removed elongated objects (eccentricity > 0.9) and objects < 10 or > 2000 pixels in area"]),
], "sources": ["Kumari et al., eLife, 2015; Roper et al., eLife, 2019"]}

LINE_PROFILES = {"title": "Pipeline: line profiles through GzB puncta", "layout": "pipeline", "groups": [
    ("Sampling:", [
        "50 lines through each punctum center, 3.6° apart (0° to 176.4°), each ±23 pixels (±1.5 μm)",
        "Read on the F-actin synapse projection by linear interpolation; samples outside the mask ignored",
        "The 50 lines are averaged; the profile is then averaged with its mirror image"]),
    ("Scaling:", [
        "F-actin: divided by the mean of its 6 end samples (3 at each end), so the edge is 1"]),
    ("Averaging:", [
        "Per cell: a cell's profiles averaged, then mean ± SEM over cells",
        "Per punctum: mean ± SEM over all puncta"]),
    ("Control:", [
        "Same analysis through 50 random points per cell, drawn uniformly from the synapse mask"]),
], "sources": ["Profile code from the RNA Pol II / ERα foci analysis"]}

FOCI_DENSITY = {"title": "Pipeline: actin foci density near GzB puncta", "layout": "pipeline", "sources": [],
              "groups": [
    ("Distance map:", [
        "Distance from every synapse pixel to the nearest GzB punctum center"]),
    ("Density:", [
        "Bands of 0.25 μm from 0 to 2 μm"]),
    ("Averaging:", [
        "One curve per cell, then mean ± SEM over cells"]),
    ("Control:", [
        "Puncta replaced by the same number of points drawn uniformly from the synapse mask",
        "1000 repeats per cell, averaged"]),
]}


# Rotation control, added to the Control group of the line-profile and density slides
ROTATION = "Rotation control: each punctum keeps its distance from the synapse center and gets a random angle"
ROTATION_LINES = ROTATION + "; 10 rotations per punctum"
ROTATION_DENSITY = ROTATION + "; 1000 repeats per cell"


def with_control(slide, step):
    """A copy of a pipeline slide with step added at the end of its "Control:" group."""
    groups = [(name, list(steps) + [step] if name == "Control:" else list(steps)) for name, steps in slide["groups"]]
    return dict(slide, groups=groups)


# "Tests: F-actin at the line center": one bullet per experiment and stiffness, numbers from the test tables
TESTS_TITLE = "Tests: F-actin at the line center"
TESTS_GROUPS = {"puncta vs uniform": "Puncta versus random points (paired signed-rank test across cells):",
                "puncta vs rotated": "Puncta versus rotated puncta:"}   # test-table comparison -> group name


SUPERSCRIPT = str.maketrans("-0123456789", "⁻⁰¹²³⁴⁵⁶⁷⁸⁹")


def p_text(p):
    """p with two significant digits: a plain decimal from 0.001 up ("0.0072"), below that "4.7 × 10⁻¹¹"."""
    if p >= 0.001:
        return format(Decimal(f"{p:.2g}"), "f")
    mantissa, exponent = f"{p:.1e}".split("e")
    return f"{mantissa} × 10{str(int(exponent)).translate(SUPERSCRIPT)}"


def tests_slide(rows):
    """rows: (comparison, experiment, stiffness, p, n cells), in slide order."""
    groups = [(name, [f"{exp}, {stiff}: p = {p_text(p)} (n = {n} cells)" for c, exp, stiff, p, n in rows if c == key])
              for key, name in TESTS_GROUPS.items()]
    return {"title": TESTS_TITLE, "layout": "pipeline", "sources": [], "groups": groups}


# "Pipeline: GzB puncta metrics", first slide of the all-polarized deck's GzB metrics section (FF 2026-12-06: "put
# together slides discussing this! it can be a new section at theend. make sure methods are clear"). Exact text from
# the director, details confirmed by implementers A and B.
GZB_METRICS = {"title": "Pipeline: GzB puncta metrics", "layout": "pipeline", "sources": [], "groups": [
    ("Input:", [
        "Puncta: same segmentation as before (threshold 2.5); puncta inside the synapse mask",
        "Cells: all polarized cells, no minimum number of puncta",
        "GzB intensity: synapse projection minus the camera dark image and a fixed 10 counts"]),
    ("Metrics, one value per cell:", [
        "Puncta per μm²: number of puncta / synapse area",
        "Normalized radius: distance from the synapse center / center-to-border distance in that direction "
        "(0 = center, 1 = border); mean over the cell's puncta",
        "Peak intensity: brightest pixel of each punctum; median over the cell's puncta",
        "MFI inside puncta: mean GzB over all punctum pixels of the cell (punctum = pixels above half of its peak in "
        "the filtered image)",
        "Total GzB in puncta: sum of GzB over all punctum pixels of the cell",
        "Cells without puncta: 0 for number, per μm² and total; left out of radius, peak and MFI"]),
]}


# "Pipeline: GzB above a fixed threshold", first slide of the all-polarized deck's last section (FF 2026-12-06: "I do
# want it at least for completeness"). Exact text from the director.
GZB_THRESHOLD = {"title": "Pipeline: GzB above a fixed threshold", "layout": "pipeline", "sources": [], "groups": [
    ("Definition (no segmentation):", [
        "Pixels of the GzB synapse projection inside the synapse mask that are brighter than a fixed threshold",
        "MFI above threshold: mean of those pixels; cells with no pixel above the threshold are left out",
        "Total above threshold: sum of those pixels; cells with no pixel above the threshold count as 0"]),
    ("Threshold, one per experiment:", [
        "Noise-based: twice the 99.99th percentile of background pixels (outside the synapse mask dilated by 1 μm), "
        "pooled over the experiment's polarized cells; 22 counts in both experiments",
        "Sensitivity: half of the median punctum peak; 17.5 counts for 20240531 and 22 counts for 20240620, so "
        "20240620 does not change"]),
]}


# The pooled foci-density methods, three slides right after the foci-density methods slide (FF 2026-12-06: "11 can
# become multiple slides!", "the rota5tion control is a reference - not something to normalize by?", "you need to use
# headings like other methods slides. less of a wall of text"; the director's exact text).
def _pooled(title, groups):
    return {"title": title, "layout": "pipeline", "sources": [], "groups": groups}


POOLED_METHODS = [
    _pooled("Pipeline: pooled foci density, what is measured", [
        ("Cells:", ["Polarized cells only, with at least 3 GzB puncta",
                    "n = 72 / 33 / 59 (20240531) and 76 / 77 / 96 (20240620) for 1.5 / 6 / 12 kPa"]),
        ("Distance bands:", ["Distance from every synapse pixel to the nearest GzB punctum center",
                             "Bands of 0.25 μm from 0 to 2 μm"]),
        ("Foci density, per gel:", ["Foci in the band / band area, both summed over all cells",
                                    "Each focus counted once, at its center"]),
        ("Plotted value:", ["Foci density of the band / foci density of the whole synapse",
                            "1 = synapse average"])]),
    _pooled("Pipeline: pooled foci density, error bars and reference", [
        ("Error bars:", ["95% interval from resampling the cells of a gel (10,000 resamples)"]),
        ("Reference (gray):", [
            "All puncta of a cell rotated together about the synapse center by one random angle",
            "Foci stay in place; each punctum keeps its distance from the center",
            "Rotated puncta landing outside the synapse get their own angle (2 to 8%, by gel)",
            "999 rotations per cell, pooled per gel like the real puncta",
            "Gray line: mean of the rotations; gray band: their 95% range",
            "Not used to normalize the plotted values"])]),
    _pooled("Pipeline: pooled foci density, tests", [
        ("Real vs. rotated puncta, 0 to 0.25 μm band:", [
            "Observed density ranked among the 999 rotations; two-sided p",
            "Band named before the test was run; smallest possible p: 0.002"]),   # "all bands" test removed (FF)
        ("Versus the synapse average:", [
            "An error bar that does not reach 1: density differs from the synapse average"]),
        ("Multiple testing:", ["Experiments and gels analyzed separately; no correction for six gels"])]),
]


# "Pipeline: whole-cell GzB", first slide of the whole-cell section (FF 2026-12-06: "1. yes"; wording the director's,
# FF "ok"; facts checked against the code by ctl-mechanosensing-6c). The builder passes the slide numbers it cites
# and checks them.
def gzb_whole_cell(metrics_slide, data_slide, fraction_slides, zero_cells):
    """The whole-cell methods slide; zero_cells e.g. "36 of 656" (cells with a whole-cell sum of 0)."""
    return {"title": "Pipeline: whole-cell GzB", "layout": "pipeline", "sources": [], "groups": [
        ("Image:", [f"GzB stack of each cell after background subtraction, as on slide {metrics_slide}"]),
        ("Sum (code from the CART project, unchanged):", [
            "Each plane is smoothed with a Gaussian (σ = 1 pixel, 65 nm) and restricted to the cell's F-actin "
            "projection mask",
            "Smoothed values below 5 counts are set to 0; the rest are summed"]),
        ("Measures:", [
            "Whole-cell GzB: the sum over all planes of the cell, from the lowest to the highest actin plane",
            f"Synapse planes: the same sum over the synapse planes only (slide {data_slide})",
            "Fraction in synapse planes: synapse-planes sum divided by whole-cell sum",
            f"Cells with a whole-cell sum of 0 ({zero_cells}) have no fraction and are left out of slides "
            f"{fraction_slides[0]} and {fraction_slides[1]}"]),
        ("Tests:", ["Rank‑sum test between stiffnesses, Benjamini-Hochberg adjusted within each experiment"]),
    ]}


def lines(slides):
    """Every text line of the given pipeline slides (titles, group names, steps, sources), for the approved file."""
    out = []
    for s in slides:
        out.append(s["title"])
        for name, steps in s["groups"]:
            out += [name] + list(steps)
        out += s.get("sources", [])
    return out
