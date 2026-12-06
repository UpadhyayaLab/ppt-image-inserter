#!/usr/bin/env python
"""Make the template for the GzB line-profile deck (built by build_gzb_line_profiles_deck.py).

From the Naive CTL summary template (left unchanged), the same style as the GzB puncta montage deck:
  slide 1 = title slide (theme's "Title Slide" layout): title set by the deck config's title_slide_text, subtitle
            box kept with SUBTITLE (FF saw it and said "go", 2026-12-05, via director "Figure 5 supplement
            description")
  slide 2 = one picture box under the title and the bullet line (the builder draws the bullet at 0.7-1.2 in);
            each figure is centered in it at full fit
Its other slides are dropped.

Usage:
    C:/Users/Upadhyaya_Lab/miniforge3/python.exe examples_and_configs/ctl_mechanosensing/make_gzb_line_profiles_template.py
"""
from pptx import Presentation
from pptx.util import Inches

SOURCE = "K:/FF/PPT/PPT_autogeneration/Naive_CTL/NaiveCTL_GzmB_histone_summary_template.pptx"
OUT = "K:/FF/PPT/PPT_autogeneration/actin_foci_ctl_mechanosensing paper/gzb_granule_line_profiles_template.pptx"

SUBTITLE = "20240620, polarized cells, 1.5 / 6 / 12 kPa"
BOX_TOP, MARGIN = 1.25, 0.15     # inches; room above for the one-line 32 pt title and one 24 pt bullet line


def main():
    prs = Presentation(SOURCE)
    slide_w, slide_h = prs.slide_width / 914400, prs.slide_height / 914400
    sld_ids = prs.slides._sldIdLst
    ids = list(sld_ids)

    # Title slide added before any slide is dropped, so its part name does not collide with a kept slide's
    layout = next(l for l in prs.slide_layouts if l.name == "Title Slide")
    title_slide = prs.slides.add_slide(layout)
    title_slide.shapes.title.text = "Title"
    subs = [ph for ph in title_slide.placeholders if ph.placeholder_format.type == 4]   # 4 = SUBTITLE
    assert len(subs) == 1, f"expected 1 subtitle placeholder, found {len(subs)}"
    subs[0].text = SUBTITLE

    for sld_id in ids:
        if sld_id is not ids[1]:              # keep the one-picture slide
            prs.part.drop_rel(sld_id.rId)
            sld_ids.remove(sld_id)
    sld_ids.insert(0, sld_ids[-1])            # title slide first

    pics = [s for s in prs.slides[1].shapes if s.shape_type == 13]
    assert len(pics) == 1, f"expected 1 picture on the one-picture slide, found {len(pics)}"
    p = pics[0]
    p.left, p.top = Inches(MARGIN), Inches(BOX_TOP)
    p.width, p.height = Inches(slide_w - 2 * MARGIN), Inches(slide_h - BOX_TOP - MARGIN)

    prs.save(OUT)
    print(f"Saved {OUT}: slide 1 title + subtitle; slide 2 one box {slide_w - 2 * MARGIN:.2f} x "
          f"{slide_h - BOX_TOP - MARGIN:.2f} in at top {BOX_TOP}")


if __name__ == "__main__":
    main()
