#!/usr/bin/env python
"""
Lui-Roberts et al. 2012 (Eur J Immunol 42:2132) key results for the centrosome / nuclear-invagination project.
v2, 10 slides, one per figure (FF 2027-01-01: "make this more extensive", "say what figure everything is from",
"center titles", "feel free to use many more than 4 slide"; text approved "sgo", then "do not cite specific numbers
like this" -> n, p-values and experiment counts removed).

Images are figure crops rendered from the paper PDF (Supp Fig 1 from the Supporting Information PDF) with the
read-pdf skill's render_pdf.ps1 -Region at 300 dpi, in <crop root>\\<panel>\\*.png.
Text: configs/literature/lui_roberts2012_approved_text.yaml.

Usage (base python, from PowerShell):
    python examples_and_configs/build_lui_roberts2012_deck.py
"""
import glob
import sys
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
from ppt_image_inserter.approved_text import deck_strings, load_approved, unapproved  # noqa: E402
from ppt_image_inserter.bullets import add_bullets  # noqa: E402
from ppt_image_inserter.text_lint import lint_presentation  # noqa: E402

CROPS = Path("K:/FF/Papers/centrosome_nucleus/literature_review_20261110/lui_roberts2012_deck_20270101/crops")
OUT_DIR = Path("K:/FF/PPT/PPT_autogeneration/Lui-Roberts_2012")
OUT = OUT_DIR / "Lui-Roberts_2012_key_results_20270101.pptx"
APPROVED = HERE / "configs" / "literature" / "lui_roberts2012_approved_text.yaml"
SOURCE = "Lui-Roberts et al. 2012, Eur J Immunol"

SW, SH = 13.333, 7.5
TOP = 1.75       # below a two-line title
BOTTOM = 6.85    # above the source line
BODY = 28        # body text size (pt)
NB = "\u00a0"    # keeps "1 µm" on one line

SLIDES = [
    ("In CTLs conjugated to targets, the centrosome is often found detached from the nucleus", "fig1CDE", [
        "Fig 1C: centrosome **docked at the synapse, away from the nucleus**",
        "Fig 1D: centrosome away from the nucleus in **23% of lone CTLs \u2192 65% of CTLs on targets**",
        f"Fig 1E: centrosome to nearest nuclear envelope (lamin B1): **most within 1{NB}\u00b5m**"]),
    ("GFP-BICD2-NT-nesprin-3 efficiently prevents nucleus–centrosome dissociation", "fig2ABC", [
        "Fig 2A: GFP-BICD2-NT-nesprin-3: **BICD2 N-terminus fused to the nesprin-3 KASH domain**",
        "Fig 2B: the tether sits **on the nuclear envelope, on one side of the nucleus**",
        "Fig 2C: centrosome **on the nuclear envelope in every transfected CTL**"]),
    ("Nuclear membrane–centrosome detachment is not required for efficient conjugate formation", "fig3", [
        "Fig 3: GFP+ CTLs bound to red targets after 20 min, by flow cytometry",
        "Conjugates form **equally with GFP and with the tether**"]),
    ("dSMAC formation in GFP-BICD2-NT-nesprin-3-transfected CTLs", "fig4", [
        "Fig 4A\u2013F: pPKC\u03b8, actin and GFP; en face views of the synapse (C, F)",
        "Fig 4G: actin ring **forms equally in tether and control CTLs**"]),
    ("With the nucleus attached, the centrosome still docks at the immune synapse", "fig5", [
        "Fig 5A\u2013B: Lck marks the cSMAC, \u03b3-tubulin the centrosome",
        "Fig 5C: the centrosome **docks equally in tether and mock CTLs**"]),
    ("GFP-BICD2-NT-nesprin-3 brings the nucleus close to the synapse", "fig6", [
        "Fig 6A: RFP-PACT marks the docked centrosome, **with the nucleus right behind it**",
        f"Fig 6B: nearest nucleus\u2013synapse distance **0.5 \u2192 0.1{NB}\u00b5m**",
        "Fig 6C: lamin B1 marks the nuclear envelope, control vs tether"]),
    ("Granule polarization is not impaired in GFP-BICD2-NT-nesprin-3-transfected CTLs", "fig7", [
        "Fig 7A\u2013D: LAMP1 marks granules, Lck the cSMAC",
        "Fig 7E: granules **polarize equally in tether and control CTLs**"]),
    ("Granule function (degranulation and target killing) is not impaired in GFP-BICD2-NT-nesprin-3-transfected CTLs", "fig8AB", [
        "Fig 8A: surface LAMP1 after OVA, by flow cytometry: **same shift with the tether**",
        "Fig 8B: target lysis (LDH release) across CTL:target ratios: **curves overlap**"]),
    ("Dominant-negative SUN, reported to increase nucleus–centrosome distance, gave no difference in degranulation", "suppfig1", [
        "Supp Fig 1: DN-SUN vs SP-GFP, surface LAMP1 by flow cytometry",
        "**Same LAMP1 shift with DN-SUN**",
        "**One \"typical\" assay, no statistics; distance not measured**"]),
]
MEANING = ("Relevance to our results", [
    "Authors: \"CTL cytotoxicity is **independent of centrosomal dissociation from the nuclear envelope**\" (Abstract)",
    "Centrosome and nucleus move together, which **fits our cohesive-unit model**",
    "Tighter coupling **does not change killing** (Figs 3\u20138)",
    "**Not tested:** invaginations, or loosening the link beyond one degranulation assay (Supp Fig 1)"])


def crop(name):
    hits = sorted(glob.glob(str(CROPS / name / "*.png")))
    if len(hits) != 1:
        raise FileNotFoundError(f"expected one crop in {CROPS / name}, found {len(hits)}")
    return hits[0]


def add_image(slide, path, x, y, max_w, max_h):
    """Largest aspect-preserving fit inside the box; returns (w, h) in inches."""
    w_px, h_px = Image.open(path).size
    s = min(max_w / w_px, max_h / h_px)
    slide.shapes.add_picture(path, Inches(x), Inches(y), Inches(w_px * s), Inches(h_px * s))
    return w_px * s, h_px * s


def add_line(slide, text, x, y, w, h, size, bold=False, center=False):
    tf = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)).text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    if center:
        p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    r.font.size = Pt(size)
    r.font.bold = bold


def new_slide(prs, title, source=True):
    s = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    add_line(s, title, 0.4, 0.15, SW - 0.8, 1.5, 32, bold=True, center=True)
    if source:
        add_line(s, SOURCE, 0.4, 6.95, 8, 0.5, 20)
    return s


def bullets(slide, lines, x, y, w, h):
    add_bullets(slide, [(t, 0) for t in lines], x, y, w, h, size=BODY, markup=True)


def figure_slide(prs, title, panel, lines):
    s = new_slide(prs, title)
    path = crop(panel)
    w_px, h_px = Image.open(path).size
    if w_px / h_px > 1.9:  # wide, short figure: image on top, bullets below
        _, h = add_image(s, path, 0.4, TOP, SW - 0.8, 2.6)
        w = min(SW - 0.8, 2.6 * w_px / h_px)
        s.shapes[-1].left = Inches((SW - w) / 2)
        bullets(s, lines, 0.8, TOP + h + 0.3, SW - 1.6, BOTTOM - TOP - h - 0.3)
    else:                  # image left, as large as fits; bullets right
        w, _ = add_image(s, path, 0.4, TOP, 6.9, BOTTOM - TOP)
        x = 0.4 + w + 0.35
        bullets(s, lines, x, TOP + 0.2, SW - x - 0.3, BOTTOM - TOP - 0.2)


def main():
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(SW), Inches(SH)
    for title, panel, lines in SLIDES:
        figure_slide(prs, title, panel, lines)
    s = new_slide(prs, MEANING[0], source=False)
    bullets(s, MEANING[1], 0.8, 1.6, SW - 1.6, 5.2)

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    prs.save(str(OUT))
    print(OUT)
    for p in lint_presentation(prs):
        print("LINT:", p)
    for u in unapproved(deck_strings(prs, normalize=True), load_approved(APPROVED)):
        print("UNAPPROVED:", u)


if __name__ == "__main__":
    main()
