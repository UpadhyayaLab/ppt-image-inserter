#!/usr/bin/env python
"""Make the template for the naive histone-mark findings deck (config: configs/live/ctl_nucleus/naive_histone_findings_deck.yaml).

FF 2026-12-09 (relayed by Nuclear mechanosensation PCA analysis): "these should be the first two slides of our ppt besides
title - methods etc."; "we should first show this concretely for h3k27me3 then the same metrics for h3k9me3".
Format copied from the 12-05 naive Hoechst decks (make_naive_cliffs_delta_template.py): the naive PC character
template's title slide, one bulleted text slide ("What is measured", text word for word from the brief), then the
picture template slide with the plot box on the left (side text goes on the right), which the batch builder
copies per plot and remove_template_slide drops.

Usage:
    python examples_and_configs/ctl_nucleus/make_naive_histone_findings_template.py
"""
import copy
import re
import sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
from ppt_image_inserter.slide_utils import duplicate_slide  # noqa: E402

sys.path.insert(0, str(Path(__file__).resolve().parent))
import make_naive_cliffs_delta_template as T  # noqa: E402

OUT = ("K:/FF/PPT/PPT_autogeneration/CTL_Nucleus/naive_histone_mark_findings/"
       "naive_histone_mark_findings_template.pptx")

# Keep values with units, and dates, on one line (FF 2026-12-09 via PPT session: "No value and unit
# split across lines anywhere"): non-breaking space before a unit, non-breaking hyphen in dates. Words unchanged.
UNIT = re.compile(r"(\d) (kPa|h|days?)\b")
DATE = re.compile(r"(\d{4})-(\d{2})-(\d{2})")


def keep(text):
    text = UNIT.sub("\\1\u00a0\\2", text)
    return DATE.sub("\\1\u2011\\2\u2011\\3", text)


# Text word for word from FF's PPT session 2026-12-09 (FF: "improve formatting in second slide. use subbullets and
# bold"), for FF's approval. Level 0 = bold heading bullet, level 1 = sub-bullet; **x** = bold.
METHODS = ("What is measured", [[(level, keep(t)) for level, t in [
    (0, "**Cells and conditions**"),
    (1, "Naive CD8 T cells on 1.5 kPa gel, 12 kPa gel or glass"),
    (1, "Fixed at about 1 and 2 days; glass also at 6 h"),
    (1, "PLL 2 h: the control that was not activated"),
    (0, "**Experiments** (each analyzed separately)"),
    (1, "**H3K27me3:** 2024-01-29, 2024-02-19, 2024-03-18"),
    (1, "**H3K9me3:** 2024-04-22, 2024-12-11 (the 4 h conditions of 2024-12-11 are not shown)"),
    (1, "**H3K27ac:** 2024-07-08, 2024-07-29"),
    (0, "**Mark level in dense DNA**"),
    (1, "The 5% of the nucleus with the brightest Hoechst signal"),
    (1, "Mean intensity of the mark there, divided by its mean over the whole nucleus (3D)"),
    (1, "**1 = same as the nuclear average**"),
    (0, "**Mark level in sparse DNA**"),
    (1, "The same, for the 5% of the nucleus with the dimmest Hoechst signal"),
    (0, "**Each point in the plots**"),
    (1, "The median over the nuclei of one condition in one experiment"),
]]])
METHODS_PT = 20   # largest size at which the 16 lines fit the one text box (measured in the PowerPoint render)

# Plot box, the same on every plot slide (inches). FF 2026-12-09 via PPT session: enlarge the plot into the empty space
# above it so the type inside is >= 14 px on a 1500 px slide. The values PNGs are 1920 x 1187 px with ~24 px condition
# labels, so the box must be >= ~10 in wide; height = width / (1920 / 1187), so the plot fills the box. Side text takes
# the column to its right.
# Top 0.6 in (was 0.85) leaves room for the metric caption under the plot (FF 2026-12-09); the plot cannot shrink
# without its labels dropping below 14 px.
PIC_LEFT, PIC_TOP, PIC_WIDTH, PIC_HEIGHT = 0.15, 0.6, 10.0, 6.18

# Violin box (FF 2026-12-10 via PPT session: "Yes, build all", the approved one-slide sample
# configs/live/ctl_nucleus/naive_histone_violin_sample.yaml): the violin grid PNGs (1710 x 573 px) span the slide width
# under the title ink (ends 0.47 in); height = width x 573 / 1710. Used by the violin entries' template_slide: 3.
VIOLIN_LEFT, VIOLIN_TOP, VIOLIN_WIDTH, VIOLIN_HEIGHT = 0.15, 0.55, 13.03, 4.366

# Cliff's δ box and wide violin box, copied from the naive_7expt_selected_5_features template (slides 6 and 7 there)
# for the selected-5 layout (FF 2026-12-10 via the director: "I also want to see things laid out like in
# naive_7expt_selected_5_features_20261205"). Slide 4 = δ plot left (side text right), slide 5 = violin grids, full
# width. The findings deck build drops them (not in its preserve_slides); the kurtosis sample uses them.
DELTA_BOX = (0.15, 1.2, 6.4, 6.1)
WIDE_BOX = (0.15, 1.2, 13.03, 6.1)
# Slide 6: two δ plots side by side, each at the selected-5 δ scale (6.4 in wide; the B2 PNGs are 1459 x 1075 px, so
# 4.72 in tall), for the mark δ beside the Hoechst δ (FF 2026-12-10 via the director: "yes" to the Hoechst δ beside
# the mark's). Caption room below.
PAIR_BOXES = ((0.15, 1.0, 6.4, 4.72), (6.78, 1.0, 6.4, 4.72))


def main():
    prs = Presentation(T.SOURCE)
    sld_ids = prs.slides._sldIdLst
    assert len(sld_ids) == 2, f"expected title + picture slide in {T.SOURCE}, found {len(sld_ids)}"
    layout = next(l for l in prs.slide_layouts if l.name == "Title and Content")
    title, columns = METHODS
    T.add_text_slide(prs, layout, title, columns, METHODS_PT)
    picture = sld_ids[1]
    pics = [sh for sh in prs.slides[1].shapes if sh.shape_type == 13]
    assert len(pics) == 1, f"expected one picture box on the picture template slide, found {len(pics)}"
    pics[0].left, pics[0].top = Inches(PIC_LEFT), Inches(PIC_TOP)
    pics[0].width, pics[0].height = Inches(PIC_WIDTH), Inches(PIC_HEIGHT)
    sld_ids.remove(picture)
    sld_ids.append(picture)                  # order: title, methods, picture template
    violin = duplicate_slide(prs, 2)        # order: title, methods, picture template, violin template
    vpics = [sh for sh in violin.shapes if sh.shape_type == 13]
    assert len(vpics) == 1, f"expected one picture box on the violin template slide, found {len(vpics)}"
    vpics[0].left, vpics[0].top = Inches(VIOLIN_LEFT), Inches(VIOLIN_TOP)
    vpics[0].width, vpics[0].height = Inches(VIOLIN_WIDTH), Inches(VIOLIN_HEIGHT)
    for box in (DELTA_BOX, WIDE_BOX):        # slides 4 and 5
        extra = duplicate_slide(prs, 2)
        epics = [sh for sh in extra.shapes if sh.shape_type == 13]
        assert len(epics) == 1
        epics[0].left, epics[0].top, epics[0].width, epics[0].height = (Inches(v) for v in box)
    pair = duplicate_slide(prs, 2)            # slide 6: two picture boxes
    ppics = [sh for sh in pair.shapes if sh.shape_type == 13]
    assert len(ppics) == 1
    twin = copy.deepcopy(ppics[0]._element)
    twin.nvPicPr.cNvPr.id = max(sh.shape_id for sh in pair.shapes) + 1   # unique shape id
    twin.nvPicPr.cNvPr.name = "Picture 2"
    ppics[0]._element.addnext(twin)
    for pic, box in zip([sh for sh in pair.shapes if sh.shape_type == 13], PAIR_BOXES):
        pic.left, pic.top, pic.width, pic.height = (Inches(v) for v in box)
    Path(OUT).parent.mkdir(parents=True, exist_ok=True)
    prs.save(OUT)
    print(f"Saved {OUT}: {len(prs.slides)} slides (title, methods, picture, violin, delta, wide violin, delta pair templates)")


if __name__ == "__main__":
    main()
