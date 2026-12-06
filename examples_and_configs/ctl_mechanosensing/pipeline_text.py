"""Text of the methods ("pipeline") slides, defined once and used by every GzB deck that shows them.

  p1_data(last)  "Data and cell selection" (all three decks; last = the deck's own last bullet(s), LAST_*)
  P3_GZB         "Pipeline: GzB puncta segmentation" (all three decks)
  P4_FOCI, P5_PROFILES, P6_DENSITY   actin foci, line profiles, foci density (the two line-profile decks)
Layout "pipeline" in deck_common.py, after FF's slides 10 and 37 of
K:/FF/PPT/Actin_foci_granules_PPT/20260124_Actin Foci, Granules.pptx.

Source: the director "Figure 5 supplement description"'s exact text, every statement checked against the code by
implementer A; FF 2026-12-05 "ok go", then FF's later changes, each as the director's exact text: P4 shortened, its
sources on one line; synapse slide dropped ("I am just using Aashli's code. you need to say that"); P3 detection one
step ("just say thresh hof 2.5"); Oxford comma and P1 in three groups; "1 to 4 planes per cell" ("is usually 2 planes
corrrect?"); extrapolation step removed; GzB profile rows dropped from P5 ("drop both"). Non-breaking space in
"12 kPa" and non-breaking hyphen in "per-pixel" keep wraps clean (director).
"""

SOURCE = ('FF 2026-12-05: "ok go" (via director "Figure 5 supplement description"); every statement checked '
          'against the code by implementer A')

# Last bullet(s) of "Data and cell selection", per deck
LAST_ALL_POLARIZED = ["Analyses use cells with at least 3 GzB puncta: 76 / 77 / 96 cells, 704 / 707 / 1284 puncta"]
LAST_PILOT = ["Pilot: 15 randomly chosen polarized cells per stiffness",
              "Analyses use cells with at least 3 GzB puncta: 13 / 9 / 13 cells, 151 / 96 / 142 puncta"]
LAST_SEGMENTATION = ["Montages: 15 randomly chosen polarized cells per stiffness"]


def p1_data(last):
    return {"title": "Data and cell selection", "layout": "pipeline", "sources": [], "groups": [
        ("Data:", [
            "Confocal stacks of beads, F-actin, LAMP1, and Granzyme B in 3SI CTLs fixed on 1.5, 6, or 12 kPa gels "
            "15 min after cell drop",
            "Experiment of June 20, 2024; pixel size 65 nm, 0.3 μm between planes"]),
        ("Synapse images (Aashli's established pipeline):", [
            "Synapse planes: lowest plane of the actin network up to the gel surface (1 to 4 planes per cell)",
            "F-actin and GzB images: maximum projection over the synapse planes",
            "Synapse mask: from the F-actin projection"]),
        ("Cells:", [
            "118 / 129 / 118 cells on 1.5 / 6 / 12 kPa (Aashli's established pipeline)",
            "Polarized cells only (Lamp1 Z75 < 2.5 μm): 88 / 100 / 105",
            "Z75: height above the lowest actin plane that encloses 75% of the Lamp1 signal"] + list(last)),
    ]}


P3_GZB = {"title": "Pipeline: GzB puncta segmentation", "layout": "pipeline", "groups": [
    ("Feature extraction:", [
        "GzB projection band-pass filtered at two object sizes, 3 and 7 pixels (0.2 and 0.46 μm); per‑pixel "
        "maximum kept"]),
    ("Detection:", [
        "Punctum centers: local maxima of the filtered image inside the synapse above a threshold of 2.5 (one value "
        "for all gels)"]),
    ("Extent:", [
        "Connected pixels above 50% of the punctum's filtered peak; touching puncta split along watershed lines"]),
    ("Output per punctum:", [
        "Intensity-weighted center; peak and summed GzB intensity (no local background subtracted)"]),
], "sources": []}

P4_FOCI = {"title": "Pipeline: actin foci segmentation", "layout": "pipeline", "groups": [
    ("Feature extraction (adapted from Roper et al.):", [
        "Applied dual-scale bandpass filtering (3 and 7 pixels) and subtracted linear signals to suppress "
        "filamentous structures and isolate puncta"]),
    ("Normalization and enhancement:", [
        "Estimated local background via median filtering (25 × 25 pixels; modified from Kumari et al.)",
        "Divided signal by local background (rather than subtraction)"]),
    ("Segmentation and refinement:", [
        "Applied Gaussian smoothing (σ=half a pixel/32.5 nm) and global thresholding (threshold 0.25) to produce "
        "an initial segmentation",
        "FWHM splitting: Refined merged blobs by isolating local peaks and retaining only pixels > 50% of the local "
        "component maximum"]),
    ("Morphological filtering:", [
        "Removed elongated objects (eccentricity > 0.9) and objects < 10 or > 2000 pixels in area"]),
], "sources": ["Kumari et al., eLife, 2015; Roper et al., eLife, 2019"]}

P5_PROFILES = {"title": "Pipeline: line profiles through GzB puncta", "layout": "pipeline", "groups": [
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

P6_DENSITY = {"title": "Pipeline: actin foci density near GzB puncta", "layout": "pipeline", "sources": [],
              "groups": [
    ("Distance map:", [
        "Distance from every synapse pixel to the nearest GzB punctum center"]),
    ("Density:", [
        "Bands of 0.25 μm from 0 to 2 μm",
        "Foci per μm² = actin focus centers in the band / synapse area in the band",
        "Focus center: centroid of each segmented focus",
        "A band with less than 0.2 μm² of synapse in a cell is left out for that cell"]),
    ("Averaging:", [
        "One curve per cell, then mean ± SEM over cells"]),
    ("Control:", [
        "Puncta replaced by the same number of points drawn uniformly from the synapse mask",
        "1000 repeats per cell, averaged"]),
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
