#!/usr/bin/env python
"""Make the template for the naive Cliff's delta deck (config: configs/live/ctl_nucleus/naive_cliffs_delta_deck.yaml).

FF 2026-12-05 (relayed): "I want to make a new one with the 5 metrics included in pc stuff ... but first. the cliff's
delta rep. make me new, simplified ppt (maintain old)"; "make sre cliff delta and everything is clearly defind in
initial slides". Layout picks (FF 2026-12-05): dot plot only per metric; slide 2 = the 11-05 main deck's overview.
After seeing the deck: "second slide is terrible. use bullets rather than - not walls of text on right"; "use bullets
overall - period"; "slide 5 including specific numbers and stuff is awful. clean stuff up"; slide 4: "no idea what
"Ring" means".

From the naive PC character template (read only, left unchanged): slide 1 = title slide, then the definition slides
below (text set here, every line in naive_cliffs_delta_approved_text.yaml), then the one-box picture slide the batch
builder copies per metric (remove_template_slide drops it after the build).

Usage:
    python examples_and_configs/ctl_nucleus/make_naive_cliffs_delta_template.py [--out PATH]
"""
import argparse
import re
import sys
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))   # repo root, for ppt_image_inserter
from ppt_image_inserter.workflow import _add_title  # noqa: E402
from ppt_image_inserter.slide_utils import duplicate_slide  # noqa: E402

SOURCE = "K:/FF/PPT/PPT_autogeneration/CTL_Nucleus/naive_pc_character/naive_pc_character_template.pptx"
OUT = ("K:/FF/PPT/PPT_autogeneration/CTL_Nucleus/naive_7expt_selected_5_features/"   # renamed 2026-12-05 (FF: "ok sounds good")
       "naive_7expt_selected_5_features_template.pptx")

TITLE_PT = 32
BODY_TOP, BODY_BOTTOM, MARGIN = 1.2, 7.3, 0.6   # inches; top = the picture box top, under the title
BULLET = "\u2022"

# Each slide: (title, [columns]); a column is a list of lines (level, text[, bullet]). **x** = bold.
# Level "h" = header line, no bullet; 0 = bullet; 1 = bullet indented under the line above. Bullet default: round dot.
# Lines split from approved text keep its words; only the joining "; " or ". " between the parts is dropped.

# Slide 2: 11-05 main deck slide 2, word for word, except the three phrases about the old decks (e1-e3).
OVERVIEW = ("Experimental overview", [
    [("h", "**Experiments considered (naive CTLs, confocal):**"),
     (1, "20240129: DNA and H3K27me3"), (1, "20240219: DNA and H3K27me3"), (1, "20240318: DNA and H3K27me3"),
     (1, "20240422: DNA and H3K9me3"), (1, "20240708: DNA and H3K27ac"), (1, "20240729: DNA and H3K27ac"),
     (1, "20241211: DNA and H3K9me3"),
     ("h", "**Naive CTLs, fixed at:**"),   # FF 2026-12-05: "1. yes to all" (slide 2 fixes after the violins were added)
     (1, "0129: glass 6, 27, 51 h; gels 27, 51 h"), (1, "0219: glass 25, 49 h; gels 25, 49 h"),
     (1, "0318: glass 6, 24, 48 h; gels 24, 48 h"), (1, "0422: glass 6, 25, 50 h; gels 25, 51 h"),
     (1, "0708: glass 6, 27, 50 h; gels 27, 50 h"), (1, "0729: glass 6, 24, 48 h; gels 25, 52 h"),
     (1, "1211: glass 4, 24, 48 h; gels 4, 24 h")],
    [(0, "Substrates: 1.5 kPa, 12 kPa, Glass (activated, αCD3/αCD28/ICAM), Glass PLL (2\u00a0h; 1211 2 and 4\u00a0h, "
         "non-activated)."),
     (0, "4\u00a0h (1211) is left out of all plots"),
     (0, "6\u00a0h (glass only; 0129, 0318, 0422, 0708 and 0729): in the Cliff’s δ plots only as glass 6 h → ~1 d"),
     (0, "PLL is not shown in the Cliff’s δ plots."),
     (0, "0422: glass 6 h pooled from two wells"),
     (0, "0708: glass 27 h and PLL 2 h each pooled from two wells."),
     (0, "Only the DNA channel in this PPT (7 independent experiments).")],
])

# Slide 3: 11-05 main deck slide 3 (Pipeline) "Excluded: ..." line, word for word (FF 2026-12-05: "Yes"), split at its
# clauses; its own slide so slide 2 stays readable.
EXCLUDED = ("Excluded cells", [[
    (0, "Excluded:"),
    (1, "cells in Matthew’s toCut notes (0708, 0729 and 1211: drift, touching, dividing, …)"),
    (1, "nuclei cut by the FOV edge or stack top/bottom"),
    (1, "18 duplicate crops of one nucleus (0318, 0422 and 0708)"),
    (1, "cells removed on visual review (0129, 0219, 0318, 0422, 0708, 1211; 0729 reviewed, none)."),
    (0, "The 14 flagged cells (0129: 3, 0318: 1, 0422: 3, 0708: 7) stay in all plots and statistics."),
    (0, "1211’s “Glassredo” wells are left out."),
]])

# Slide 4: 11-05 main deck slide 4, word for word (bold as there), split at sentences.
CLIFF = ("Effect size: Cliff’s δ", [[
    (0, "**δ = P(B > A) − P(B < A)** for a comparison “A → B”, over all pairs of one nucleus from A and one from B"),
    (0, "**A → B always reads softer → stiffer or earlier → later**: δ > 0 = higher on the stiffer substrate / at the "
        "later time."),
    (0, "Range −1 to +1; 0: neither group tends to be higher"),
    (0, "Rough size guide (Romano et al. 2006): |δ| < 0.15 negligible, < 0.33 small, < 0.47 medium, larger = large"),
    (0, "**Example** (0708, 27 h, aspect ratio): 1.5 kPa → glass, δ = +0.85: in 93% of pairs the glass nucleus is "
        "the flatter one"),
    (0, "Rank-based: no normality assumption, robust to outliers."),
    (0, "Significance: **Wilcoxon rank-sum test**, BH-adjusted"),
]])

# The "how to read" lines sit beside every Cliff's δ plot (config side_text; FF 2026-12-05: "needs to go on the dot
# plot slides everywhere"; the standalone slide: "go").

# Slide 5: the five features, FF's own text word for word (FF 2026-12-05, relayed by chromatin-analysis-f2: "for features
# slide pls do this:" with his text; heading = slide title; bold as in his screenshot; µ written as μ U+03BC).
METRICS = ("Specific Features of Interest", [[
        ("h", "Through an iterative process, five features of interest were pinpointed:"),
        (0, "**Nuclear Volume**"),
        (0, "**Nuclear Aspect Ratio**"),
        (0, "**Concavity** (1 - volume / volume of the convex hull). High values for nuclei with large invaginations."),
        (0, "**Peripheral DNA distribution:** Hoechst MFI in the outer 1 μm of the nucleus / Hoechst MFI overall, both on the "
            "widest z-slice"),   # FF 2026-12-05: 1 μm widest-slice measure in place of the 0.5 μm 3D shell
        (0, "**DNA (Excess) Kurtosis:** measures how concentrated the DNA signal is. High values for nuclei with "
            "pocket(s) of highly compacted chromatin."),
]])

SIZES = {"overview": 18, "excluded": 22, "cliff": 22, "metrics": 24}
# Picture template slide: the plot box on the left half, so the side text fits on the right (inches)
PIC_LEFT, PIC_WIDTH = 0.15, 6.4
# Second picture template slide, full width, for the violin grids (FF 2026-12-05: each feature's violins right after its
# Cliff's δ slide, "b")
WIDE_LEFT, WIDE_WIDTH = 0.15, 13.03


def add_runs(paragraph, text, size):
    for i, part in enumerate(re.split(r"\*\*", text)):
        if part:
            run = paragraph.add_run()
            run.text = part
            run.font.size = Pt(size)
            run.font.bold = i % 2 == 1


def add_text_slide(prs, layout, title, columns, size):
    slide = prs.slides.add_slide(layout)
    for ph in list(slide.placeholders):       # text boxes replace every placeholder
        ph._element.getparent().remove(ph._element)
    _add_title(slide, title, size=TITLE_PT)   # the batch builder's own title, so every slide's title matches
    slide_w = prs.slide_width / 914400
    left = MARGIN
    col_w = (slide_w - left - MARGIN - 0.3 * (len(columns) - 1)) / len(columns)
    for c, lines in enumerate(columns):
        box = slide.shapes.add_textbox(Inches(left + c * (col_w + 0.3)), Inches(BODY_TOP), Inches(col_w),
                                       Inches(BODY_BOTTOM - BODY_TOP))
        tf = box.text_frame
        tf.word_wrap = True
        for i, line in enumerate(lines):
            level, text = line[0], line[1]
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            if level != "h":                 # bullet with hanging indent (text boxes carry no theme bullets)
                ppr = p._p.get_or_add_pPr()
                ppr.set("marL", str(Inches(0.3 + 0.35 * level)))
                ppr.set("indent", str(-Inches(0.3)))
                bu = etree.SubElement(ppr, qn("a:buChar"))
                bu.set("char", line[2] if len(line) > 2 else BULLET)
            p.space_after = Pt(2 if level == 1 else 6)
            add_runs(p, text, size)
    return slide


def build_template(out, last_slides):
    """Title, overview, excluded cells, Cliff's δ, then `last_slides` [((title, columns), size), ...], then the two
    picture template slides. Returns the number of text slides (the picture templates are slides n+1 and n+2, 0-based)."""
    prs = Presentation(SOURCE)
    sld_ids = prs.slides._sldIdLst
    assert len(sld_ids) == 2, f"expected title + picture slide in {SOURCE}, found {len(sld_ids)}"
    layout = next(l for l in prs.slide_layouts if l.name == "Title and Content")
    slides = [(OVERVIEW, SIZES["overview"]), (EXCLUDED, SIZES["excluded"]), (CLIFF, SIZES["cliff"])] + list(last_slides)
    for (title, columns), size in slides:
        add_text_slide(prs, layout, title, columns, size)
    picture = sld_ids[1]
    pics = [sh for sh in prs.slides[1].shapes if sh.shape_type == 13]
    assert len(pics) == 1, f"expected one picture box on the picture template slide, found {len(pics)}"
    pics[0].left, pics[0].width = Inches(PIC_LEFT), Inches(PIC_WIDTH)
    sld_ids.remove(picture)
    sld_ids.append(picture)                  # order: title, text slides, picture template
    wide = duplicate_slide(prs, len(prs.slides) - 1)   # + the full-width picture template (violins)
    wpic = [sh for sh in wide.shapes if sh.shape_type == 13][0]
    wpic.left, wpic.width = Inches(WIDE_LEFT), Inches(WIDE_WIDTH)
    Path(out).parent.mkdir(parents=True, exist_ok=True)
    prs.save(out)
    print(f"Saved {out}: {len(prs.slides)} slides (title, {len(slides)} text, 2 picture templates)")
    return len(slides)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=OUT)
    args = ap.parse_args()
    build_template(args.out, [(METRICS, SIZES["metrics"])])


if __name__ == "__main__":
    main()
