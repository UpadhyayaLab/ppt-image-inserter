"""Shared settings and build steps for the three GzB decks (two line-profile decks, GzB puncta segmentation).

Settings (deck folder, run folders, template) are at the top of this file; each builder holds its own slide text and
calls build(); the methods slides they share are in pipeline_text.py. One slide spec per slide after the title slide:
    {"title": str, "figure": path or None, "bullets": [str], "footnote": str or None, "layout": one of
     "top"   bullets in one band under the title, figure between them and the footnote
     "side"  square figure on the left, as tall as fits; bullets on the right, vertically centered
     "below" figure across the slide under the title (height from its aspect); bullets under it
     "pipeline" no figure; "groups": [(group name, [step, ...]), ...] and "sources": [line, ...] instead of
            bullets (FF's model: K:/FF/PPT/Actin_foci_granules_PPT/20260124_Actin Foci, Granules.pptx, slides 10
            and 37): group name bold, no bullet; its steps as bullets indented under it; sources bottom right}
    Optional "bullet_gap_pt": space after each bullet instead of add_bullets' 16 pt.
Sizes (director "Figure 5 supplement description" 2026-12-05, after FF: "text way larger", "some text can be in
footnote (in italics)"): titles 32 pt, bullets 28 pt (FF's repo rule "use bullets overall - period"), footnote
italic 18 pt, no bullet, one or two lines at the bottom of the slide.

Steps: write configs/live/ctl_mechanosensing/<deck stem>_deck.yaml (+ _approved_text.yaml); batch_insert_images.py
for the figure slides (each figure in its own box, aspect kept, centered); text-only slides, bullets, footnotes and
the title-slide subtitle; lint_presentation and the approved-text check (reported, never stop the build); export
every slide to PNG (1920x1080) in <deck folder>/slide_png/<deck stem>/.
"""
import subprocess
import sys
from pathlib import Path

import yaml
from PIL import Image
from pptx import Presentation
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

REPO = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(REPO))
from ppt_image_inserter import deck_strings, lint_presentation, load_approved, unapproved  # noqa: E402
from ppt_image_inserter.bullets import add_bullets  # noqa: E402
from ppt_image_inserter.workflow import _add_title  # noqa: E402  (the same title box the batch builder draws)

# ---- settings -----------------------------------------------------------------------------------------------------
DECK_DIR = "K:/FF/PPT/PPT_autogeneration/actin_foci_ctl_mechanosensing paper"   # decks, template, slide_png/
RUNS = "J:/FF/fixed_cell/CTL_fixed_lamp1_GzB_no_treatment/20240620_Fixed_CTLs_Gels_Lamp1_GzB/tests"
RUN_PILOT = f"{RUNS}/gzb_puncta_pilot_20261205"                 # 15 random polarized cells per stiffness
RUN_ALL = f"{RUNS}/gzb_puncta_all_polarized_20261205"           # all polarized cells
TEMPLATE = f"{DECK_DIR}/gzb_granule_line_profiles_template.pptx"   # made by make_gzb_line_profiles_template.py
# --------------------------------------------------------------------------------------------------------------------
CONFIG_DIR = REPO / "examples_and_configs/configs/live/ctl_mechanosensing"
PY = "C:/Users/Upadhyaya_Lab/miniforge3/python.exe"   # base env: python-pptx, PyYAML, pywin32 (text_clear, export)
EXPORT_SCRIPT = REPO / "examples_and_configs/cellpose_qc/export_deck_pngs.py"

# Geometry, inches (slide 13.333 x 7.5)
SLIDE_W, SLIDE_H, MARGIN = 13.333, 7.5, 0.15
TITLE_PT, BULLET_PT, FOOT_PT = 32, 28, 18
TITLE_BOTTOM = 0.75                       # one-line 32 pt title
BULLET_TOP, BULLET_H = 0.7, 0.6           # "top": one bullet band under the title
FOOT_H = 0.65                             # two 18 pt lines, bottom-anchored
FOOT_TOP = SLIDE_H - MARGIN - FOOT_H      # 6.70
FIG_BOTTOM = FOOT_TOP - 0.05
SIDE_GAP = 0.3
# "pipeline" slides (director 2026-12-05): group names bold 22 pt, steps 22 pt bullets, sources 16 pt bottom right
PIPE_PT, SOURCE_PT = 22, 16
PIPE_TOP = 0.85
PIPE_STEP_INDENT = 0.375                  # as FF's model slides (342900 EMU)
SOURCE_W = SLIDE_W - 2 * MARGIN           # right-aligned, so a one-line source list can run across


def figure_box(spec):
    """The box batch_insert_images fits the figure into (aspect kept, centered)."""
    layout = spec["layout"]
    if layout == "side":
        side = FIG_BOTTOM - TITLE_BOTTOM
        return {"left": MARGIN, "top": TITLE_BOTTOM, "width": side, "height": side}
    if layout == "below":
        w, h = Image.open(spec["figure"]).size
        width = SLIDE_W - 2 * MARGIN
        return {"left": MARGIN, "top": TITLE_BOTTOM, "width": width, "height": width * h / w}
    top = BULLET_TOP + BULLET_H if spec.get("bullets") else TITLE_BOTTOM
    return {"left": MARGIN, "top": top, "width": SLIDE_W - 2 * MARGIN, "height": FIG_BOTTOM - top}


def add_footnote(slide, text):
    """One italic 18 pt paragraph, no bullet, bottom-anchored in the band above the slide's bottom margin."""
    tb = slide.shapes.add_textbox(Inches(MARGIN), Inches(FOOT_TOP), Inches(SLIDE_W - 2 * MARGIN), Inches(FOOT_H))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.BOTTOM
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    r = p.add_run()
    r.text = text
    r.font.size, r.font.italic = Pt(FOOT_PT), True


def source_box_height(sources):
    return len(sources) * SOURCE_PT * 1.2 / 72 + 0.1


def add_pipeline(slide, groups, sources):
    """Step groups (bold name, then its steps as indented bullets) and the sources in the bottom-right corner."""
    bottom = SLIDE_H - MARGIN - (source_box_height(sources) if sources else 0)
    tb = slide.shapes.add_textbox(Inches(0.4), Inches(PIPE_TOP), Inches(SLIDE_W - 0.8), Inches(bottom - PIPE_TOP))
    tf = tb.text_frame
    tf.word_wrap = True
    first = True
    for gi, (name, steps) in enumerate(groups):
        for k, text in enumerate([name] + list(steps)):
            p = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            last_in_group = k == len(steps)
            p.space_after = Pt(12 if last_in_group and gi < len(groups) - 1 else 3)
            pPr = p._p.get_or_add_pPr()
            if k == 0:
                pPr.append(pPr.makeelement(qn("a:buNone"), {}))
            else:
                pPr.set("marL", str(Inches(PIPE_STEP_INDENT + 0.3)))
                pPr.set("indent", str(-Inches(0.3)))
                pPr.append(pPr.makeelement(qn("a:buChar"), {"char": "•"}))
            r = p.add_run()
            r.text = text
            r.font.size, r.font.bold = Pt(PIPE_PT), k == 0
    if sources:
        h = source_box_height(sources)
        sb = slide.shapes.add_textbox(Inches(SLIDE_W - MARGIN - SOURCE_W), Inches(SLIDE_H - MARGIN - h),
                                      Inches(SOURCE_W), Inches(h))
        stf = sb.text_frame
        stf.word_wrap = True
        stf.vertical_anchor = MSO_ANCHOR.BOTTOM
        for i, line in enumerate(sources):
            p = stf.paragraphs[0] if i == 0 else stf.add_paragraph()
            p.alignment = PP_ALIGN.RIGHT
            r = p.add_run()
            r.text = line
            r.font.size = Pt(SOURCE_PT)
    return tb


def add_text_slide(prs, index, title):
    """A slide with no picture at position index (0-based), same layout and title box as the figure slides."""
    slide = prs.slides.add_slide(prs.slides[1].slide_layout)
    for ph in list(slide.placeholders):       # no empty "click to add" boxes
        ph._element.getparent().remove(ph._element)
    _add_title(slide, title, size=TITLE_PT)
    ids = prs.slides._sldIdLst
    el = ids[-1]
    ids.remove(el)
    ids.insert(index, el)
    return slide


def set_subtitle(prs, text):
    subs = [ph for ph in prs.slides[0].placeholders if ph.placeholder_format.type == 4]   # 4 = SUBTITLE
    assert len(subs) == 1, f"expected 1 subtitle box on the title slide, found {len(subs)}"
    subs[0].text = text


def build(slides, title_slide_text, subtitle, out_pptx, approved_sources, export=True):
    """Build the deck. approved_sources: [(lines, source)] written to the approved-text file."""
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")   # slide text has μ and ±
    stem = Path(out_pptx).stem
    config_path = CONFIG_DIR / f"{stem}_deck.yaml"
    approved_path = CONFIG_DIR / f"{stem}_approved_text.yaml"

    entries = [{"images": [str(s["figure"]).replace("\\", "/")], "positions": [figure_box(s)], "title": s["title"]}
               for s in slides if s["layout"] != "pipeline"]
    config = {
        "presentation": TEMPLATE, "output_path": str(out_pptx).replace("\\", "/"),
        "template_slide": 1, "preserve_slides": [0, 1], "remove_template_slide": True,
        "title_slide_text": title_slide_text, "base_dir": str(Path(out_pptx).parent).replace("\\", "/"),
        "auto_position": True, "add_label": False, "title_size": TITLE_PT,
        "approved_text": approved_path.name, "images": entries,
    }
    seen, exact = set(), []
    for lines, source in approved_sources:
        for t in lines:
            if t and t not in seen:
                seen.add(t)
                exact.append({"text": t, "source": source})
    gen = f"# GENERATED by examples_and_configs/ctl_mechanosensing builders (deck_common.py): edit the builder.\n"
    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    config_path.write_text(gen + yaml.safe_dump(config, sort_keys=False, allow_unicode=True), encoding="utf-8")
    approved_path.write_text(gen + yaml.safe_dump({"exact": exact}, sort_keys=False, allow_unicode=True),
                             encoding="utf-8")
    print(f"wrote {config_path} ({len(entries)} figure slides, {len(slides) - len(entries)} text slides)")

    run = subprocess.run([PY, str(REPO / "examples_and_configs/batch_insert_images.py"), str(config_path)])
    if run.returncode != 0:
        sys.exit(f"[ERROR] build failed (exit {run.returncode})")

    prs = Presentation(out_pptx)
    set_subtitle(prs, subtitle)
    for k, s in enumerate(slides, start=1):   # slide 0 is the title slide; text slides go in at their place
        if s["layout"] == "pipeline":
            add_text_slide(prs, k, s["title"])
    for k, s in enumerate(slides, start=1):
        slide = prs.slides[k]
        if s["layout"] == "pipeline":
            add_pipeline(slide, s["groups"], s.get("sources", []))
        items = [(b, 0) for b in s.get("bullets", [])]
        if items and s["layout"] == "side":
            box = figure_box(s)
            left = MARGIN + box["width"] + SIDE_GAP
            tb = add_bullets(slide, items, left, box["top"], SLIDE_W - left - MARGIN, box["height"], size=BULLET_PT)
            tb.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        elif items and s["layout"] == "below":
            box = figure_box(s)
            top = box["top"] + box["height"] + 0.1
            tb = add_bullets(slide, items, 0.5, top, SLIDE_W - 1.0, FOOT_TOP - top, size=BULLET_PT)
        elif items:
            tb = add_bullets(slide, items, 0.5, BULLET_TOP, SLIDE_W - 1.0, BULLET_H, size=BULLET_PT)
        if items and s.get("bullet_gap_pt") is not None:   # space after each bullet (add_bullets: 16 pt)
            for para in tb.text_frame.paragraphs:
                para.space_after = Pt(s["bullet_gap_pt"])
        if s.get("footnote"):
            add_footnote(slide, s["footnote"])
    prs.save(out_pptx)

    problems = lint_presentation(prs)
    missing = unapproved(deck_strings(prs), load_approved(approved_path))
    print(f"lint_presentation: {len(problems)} problem(s)" + "".join(f"\n  {p}" for p in problems))
    print(f"approved-text check: {len(missing)} line(s) not approved" + "".join(f"\n  {m}" for m in missing))
    if export:
        out = Path(out_pptx).parent / "slide_png"
        subprocess.run([PY, str(EXPORT_SCRIPT), "--out", str(out), str(out_pptx)], check=True)
