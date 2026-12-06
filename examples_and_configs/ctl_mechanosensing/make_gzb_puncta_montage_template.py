#!/usr/bin/env python
"""Make the template for the GzB puncta montage deck (built by build_gzb_puncta_montage_deck.py).

From the Naive CTL summary template (left unchanged):
  slide 1 = title slide (theme's "Title Slide" layout, title only; text set by the deck config's title_slide_text)
  slide 2 = its three-picture slide (three 4.1 in squares), with one column header above each picture
  slide 3 = one picture box across the slide under the title band (threshold-sensitivity PNGs), leaving room for
            the color key line at the bottom
Its other slides are dropped.

Column headers: FF 2026-12-05, "option 1." (via director "Figure 5 supplement description").

Usage:
    conda run -n PPT_editing python examples_and_configs/ctl_mechanosensing/make_gzb_puncta_montage_template.py
"""
from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

SOURCE = "K:/FF/PPT/PPT_autogeneration/Naive_CTL/NaiveCTL_GzmB_histone_summary_template.pptx"
OUT = "K:/FF/PPT/PPT_autogeneration/actin_foci_ctl_mechanosensing paper/gzb_puncta_montage_template.pptx"

HEADERS = ["GzB (raw)", "A: peak finding", "B: thresholding"]
HEADER_PT = 24
HEADER_TOP, HEADER_H = 1.7, 0.55          # inches; the pictures start at 2.3
WIDE_TOP, WIDE_BOTTOM, MARGIN = 1.4, 6.85, 0.15   # single wide box for the sensitivity slides


def main():
    prs = Presentation(SOURCE)
    slide_w = prs.slide_width / 914400
    sld_ids = prs.slides._sldIdLst
    ids = list(sld_ids)
    keep = [ids[3], ids[1]]                   # three-picture slide, then the one-picture slide
    for sld_id in ids:
        if sld_id not in keep:
            prs.part.drop_rel(sld_id.rId)
            sld_ids.remove(sld_id)
    if list(sld_ids) != keep:                 # put the three-picture slide first
        sld_ids.remove(keep[0])
        sld_ids.insert(0, keep[0])

    three, one = prs.slides[0], prs.slides[1]
    pics = sorted([s for s in three.shapes if s.shape_type == 13], key=lambda s: s.left)
    assert len(pics) == 3, f"expected 3 pictures on the source slide, found {len(pics)}"
    for pic, text in zip(pics, HEADERS):
        box = three.shapes.add_textbox(pic.left, Inches(HEADER_TOP), pic.width, Inches(HEADER_H))
        tf = box.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = text
        p.alignment = PP_ALIGN.CENTER
        p.runs[0].font.size = Pt(HEADER_PT)
        p.runs[0].font.bold = True

    wide = [s for s in one.shapes if s.shape_type == 13]
    assert len(wide) == 1, f"expected 1 picture on the one-picture slide, found {len(wide)}"
    w = wide[0]
    w.left, w.top = Inches(MARGIN), Inches(WIDE_TOP)
    w.width, w.height = Inches(slide_w - 2 * MARGIN), Inches(WIDE_BOTTOM - WIDE_TOP)

    # Title slide in front: title placeholder only
    layout = next(l for l in prs.slide_layouts if l.name == "Title Slide")
    title_slide = prs.slides.add_slide(layout)
    for ph in list(title_slide.placeholders):
        if ph.placeholder_format.type != 3:   # 3 = CENTER_TITLE; drop the subtitle box
            ph._element.getparent().remove(ph._element)
    title_slide.shapes.title.text = "Title"
    sld_ids.insert(0, sld_ids[-1])

    prs.save(OUT)
    print(f"Saved {OUT}: slide 1 title; slide 2 three 4.1 in boxes + headers {HEADERS}; slide 3 one box "
          f"{slide_w - 2 * MARGIN:.2f} x {WIDE_BOTTOM - WIDE_TOP:.2f} in")


if __name__ == "__main__":
    main()
