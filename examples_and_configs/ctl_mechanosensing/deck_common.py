"""Shared settings and build steps for the two GzB decks (all-polarized line profiles, GzB puncta segmentation).

Settings (deck folder, run folders, template) are at the top of this file; each builder holds its own slide text and
calls build(); the methods slides they share are in pipeline_text.py. One slide spec per slide after the title slide:
    {"title": str, "figure": path or None, "bullets": [str], "footnote": str or None, "layout": one of
     "top"   bullets in one band under the title, figure between them and the footnote
     "below" figure across the slide under the title (height from its aspect); bullets under it
     "pipeline" no figure; "groups": [(group name, [step, ...]), ...] and "sources": [line, ...] instead of
            bullets (FF's model: K:/FF/PPT/Actin_foci_granules_PPT/20260124_Actin Foci, Granules.pptx, slides 10
            and 37): group name bold, no bullet; its steps as bullets indented under it; sources bottom right
     "copy"  {"source": deck path, "slide": 1-based number}: that slide of another deck, copied unchanged (FF's
            own slides; its text is approved as copied and left out of the lint)
     "pair"  "figures": [path] or [path, path] instead of "figure": one or two images side by side, each in a
            half-width box (a lone image centered), each with "labels": [[line, ...], ...] centered under it
            (LABEL_PT); the image boxes start below the title ("figure_top", default TITLE_BOTTOM)
     "grid"  "figures": [path, ...] with "positions": [box, ...] (inches; each image fills its box, so a box with
            the image's aspect places it exactly) and "labels": [(text, box), ...] at "label_pt", one line each     "text"  no figure: title and bullets; "bullet_h" sets the band's height
     "table" no figure: "table": [header row, row, ...] (strings) in "table_box" (inches, optional "col_widths") at
            "table_pt"; bullets from "bullet_top" (lint and the approved-text check do not read table cells)}
    "footnote" may be one line or a list of lines (one paragraph each).
    Optional "bullet_gap_pt": space after each bullet instead of add_bullets' 16 pt.
    Optional on "top": "bullet_pt" (bullet size, or one size per bullet; default 28), "bullet_h" (band height, default BULLET_H) and
    "figure_top" (top of the figure box, default the band's default bottom; without bullets, default TITLE_BOTTOM); a taller band may reach over white
    space at the top of the figure. Optional "figure_bottom" (bottom of the figure box, default FIG_BOTTOM; lower for
    a slide with a one-line footnote, FOOT_ONE_LINE_TOP).
Sizes (director "Figure 5 supplement description" 2026-12-05, after FF: "text way larger", "some text can be in
footnote (in italics)"): titles 32 pt, bullets 28 pt (FF's repo rule "use bullets overall - period"), footnote
italic 18 pt, no bullet, one or two lines at the bottom of the slide.

Steps: write configs/live/ctl_mechanosensing/<deck stem>_deck.yaml (+ _approved_text.yaml); batch_insert_images.py
for the figure slides (each figure in its own box, aspect kept, centered); text-only slides, bullets, footnotes and
the title-slide subtitle; lint_presentation and the approved-text check (reported, never stop the build); export
every slide to PNG (1920x1080) in <deck folder>/slide_png/<deck stem>/.
"""
import io
import subprocess
import sys
from copy import deepcopy
from pathlib import Path

import yaml
from PIL import Image, ImageFont
from pptx import Presentation
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

REPO = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(REPO))
from ppt_image_inserter import deck_strings, lint_presentation, load_approved, unapproved  # noqa: E402
from ppt_image_inserter.bullets import add_bullets  # noqa: E402
from ppt_image_inserter.workflow import _add_title  # noqa: E402  (the same title box the batch builder draws)

# ---- settings -----------------------------------------------------------------------------------------------------
DECK_DIR = "K:/FF/PPT/PPT_autogeneration/actin_foci_ctl_mechanosensing paper"   # decks, template, slide_png/
RUNS = "J:/FF/fixed_cell/CTL_fixed_lamp1_GzB_no_treatment/20240620_Fixed_CTLs_Gels_Lamp1_GzB/tests"
RUN_PILOT = f"{RUNS}/gzb_puncta_pilot_20261205"   # 15 random polarized cells per stiffness (montage tiles)
RUN_ALL = f"{RUNS}/gzb_puncta_all_polarized_20261205"           # all polarized cells
RUNS_0531 = "J:/FF/fixed_cell/CTL_fixed_lamp1_GzB_no_treatment/20240531_Fixed_CTLs_Gels_Lamp1_GzB/tests"
RUN_ALL_0531 = f"{RUNS_0531}/gzb_puncta_all_polarized_20261205"   # experiment 20240531, all polarized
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
FOOT_ONE_LINE_TOP = SLIDE_H - MARGIN - 0.05 - FOOT_PT * 1.2 / 72   # top of a one-line footnote (7.0)
# "pipeline" slides (director 2026-12-05): group names bold 22 pt, steps 22 pt bullets, sources 16 pt bottom right
PIPE_PT, SOURCE_PT = 22, 16
PIPE_TOP = 0.85
PIPE_STEP_INDENT = 0.375                  # as FF's model slides (342900 EMU)
SOURCE_W = SLIDE_W - 2 * MARGIN           # right-aligned, so a one-line source list can run across


LABEL_PT, PAIR_GAP = 24, 0.3              # "pair" slides: label size under each image; gap between the two boxes
PIPE_MAX_LINES = 14                       # most lines a pipeline slide takes (director 2026-12-05)
FOOT_MAX_LINES = 2                        # footnote band: two 18 pt lines
FONTS = {(False, False): "calibri.ttf", (True, False): "calibrib.ttf", (False, True): "calibrii.ttf"}


def text_lines(text, width_in, size_pt, bold=False, italic=False):
    """Estimated wrapped line count of one paragraph (word wrap with Calibri metrics, as PowerPoint draws it)."""
    font = ImageFont.truetype(f"C:/Windows/Fonts/{FONTS[(bold, italic)]}", size_pt * 10)   # 720 px per inch
    n, line = 1, ""
    for word in text.split(" "):
        trial = f"{line} {word}" if line else word
        if font.getlength(trial) > width_in * 720 * 1.005 and line:   # 1.005: matches the rendered slides of these decks
            n, line = n + 1, word
        else:
            line = trial
    return n


def pipeline_lines(groups):
    """Estimated line count of a pipeline slide's groups (names and wrapped steps)."""
    width = SLIDE_W - 0.8 - 0.2                      # text box minus its insets
    return sum(text_lines(name, width, PIPE_PT, bold=True) +
               sum(text_lines(t, width - PIPE_STEP_INDENT - 0.3, PIPE_PT) for t in steps) for name, steps in groups)


def footnote_lines(text):
    """Estimated line count of a footnote (one line or a list of lines)."""
    return sum(text_lines(t, SLIDE_W - 2 * MARGIN - 0.2, FOOT_PT, italic=True)
               for t in ([text] if isinstance(text, str) else text))


def figure_box(spec):
    """The box batch_insert_images fits the figure into (aspect kept, centered)."""
    layout = spec["layout"]
    if layout == "below":
        w, h = Image.open(spec["figure"]).size
        width = SLIDE_W - 2 * MARGIN
        return {"left": MARGIN, "top": TITLE_BOTTOM, "width": width, "height": width * h / w}
    top = spec.get("figure_top", BULLET_TOP + BULLET_H if spec.get("bullets") else TITLE_BOTTOM)
    bottom = spec.get("figure_bottom", FIG_BOTTOM)   # lower for a slide with a one-line footnote or none
    return {"left": MARGIN, "top": top, "width": SLIDE_W - 2 * MARGIN, "height": bottom - top}


def title_bottom(title):
    """Bottom of the 32 pt title box's text (inches): TITLE_BOTTOM for a one-line title, lower when it wraps or has
    a line break ("\v")."""
    lines = sum(text_lines(part, 11.0 - 0.2, TITLE_PT, bold=True) for part in title.split(""))   # 11 in box, 0.1 in insets
    return max(TITLE_BOTTOM, 0.1 + lines * TITLE_PT * 1.2 / 72 + 0.05)


def label_height(spec):
    n = max((len(lines) for lines in spec.get("labels", [])), default=0)
    return n * LABEL_PT * 1.2 / 72 + 0.15 if n else 0


def pair_boxes(spec):
    """The boxes of a "pair" slide's images: half the slide width each (a lone image centered), from figure_top down
    to the footnote band minus room for the labels."""
    top = spec.get("figure_top", TITLE_BOTTOM)
    bottom = spec.get("figure_bottom", FIG_BOTTOM) - label_height(spec)
    w = (SLIDE_W - 2 * MARGIN - PAIR_GAP) / 2
    lefts = [MARGIN, MARGIN + w + PAIR_GAP] if len(spec["figures"]) == 2 else [(SLIDE_W - w) / 2]
    return [{"left": x, "top": top, "width": w, "height": bottom - top} for x in lefts]


def fitted(path, box):
    """Where batch_insert_images puts an image in its box (aspect kept, centered): (left, top, width, height)."""
    w, h = Image.open(path).size
    width = min(box["width"], box["height"] * w / h)
    height = width * h / w
    return (box["left"] + (box["width"] - width) / 2, box["top"] + (box["height"] - height) / 2, width, height)


def add_labels(slide, spec):
    """Each image's label lines, centered right under the image (LABEL_PT, plain)."""
    for path, box, lines in zip(spec["figures"], pair_boxes(spec), spec.get("labels", [])):
        if not lines:
            continue
        left, top, width, height = fitted(path, box)
        tb = slide.shapes.add_textbox(Inches(box["left"]), Inches(top + height + 0.05), Inches(box["width"]),
                                      Inches(label_height(spec)))
        tf = tb.text_frame
        tf.word_wrap = True
        for i, line in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = line
            r.font.size = Pt(LABEL_PT)


def add_grid_labels(slide, labels, size_pt):
    """One plain line per (text, box), left-aligned (centered if box["center"]), no insets, bottom-anchored."""
    for text, box in labels:
        tb = slide.shapes.add_textbox(Inches(box["left"]), Inches(box["top"]), Inches(box["width"]),
                                      Inches(box["height"]))
        tf = tb.text_frame
        tf.word_wrap = False
        tf.vertical_anchor = MSO_ANCHOR.BOTTOM
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        if box.get("center"):
            tf.paragraphs[0].alignment = PP_ALIGN.CENTER
        r = tf.paragraphs[0].add_run()
        r.text = text
        r.font.size = Pt(size_pt)
        if box.get("bold"):
            r.font.bold = True
        if box.get("rotate"):     # degrees clockwise about the box center; 270 reads bottom to top
            tb.rotation = box["rotate"]


def add_footnote(slide, text):
    """Italic 18 pt, no bullet, bottom-anchored in the band above the slide's bottom margin; text is one line or a
    list of lines (one paragraph each)."""
    tb = slide.shapes.add_textbox(Inches(MARGIN), Inches(FOOT_TOP), Inches(SLIDE_W - 2 * MARGIN), Inches(FOOT_H))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.BOTTOM
    for i, line in enumerate([text] if isinstance(text, str) else text):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        r = p.add_run()
        r.text = line
        r.font.size, r.font.italic = Pt(FOOT_PT), True


def add_table(slide, rows, box, size_pt):
    """A plain table: rows[0] is the header (bold), every cell size_pt, centered, the first column left-aligned."""
    shape = slide.shapes.add_table(len(rows), len(rows[0]), Inches(box["left"]), Inches(box["top"]),
                                   Inches(box["width"]), Inches(box["height"]))
    table = shape.table
    for col, w in zip(table.columns, box.get("col_widths", [])):
        col.width = Inches(w)
    for i, row in enumerate(rows):
        for j, text in enumerate(row):
            cell = table.cell(i, j)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
            r = p.add_run()
            r.text = text
            r.font.size, r.font.bold = Pt(size_pt), i == 0
    return shape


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


def copy_slide(src_slide, prs, index):
    """Insert an unchanged copy of src_slide (another deck's slide) at position index (0-based): its own background
    and every shape as they are, each picture's image carried into this deck under a new relationship id. The copy
    uses this deck's layout of the same name with its placeholders removed (only for source slides without
    placeholders)."""
    assert not src_slide.placeholders, "copy_slide: the source slide has placeholders; not handled"
    refs = src_slide._element.xpath(".//@r:*")
    embeds = src_slide._element.xpath(".//a:blip/@r:embed")
    assert len(refs) == len(embeds), "copy_slide: the source slide links something other than picture images"
    layout = next(l for l in prs.slide_layouts if l.name == src_slide.slide_layout.name)
    slide = prs.slides.add_slide(layout)
    for ph in list(slide.placeholders):
        ph._element.getparent().remove(ph._element)
    bg = src_slide._element.cSld.bg
    if bg is not None:
        slide._element.cSld.insert(0, deepcopy(bg))
    tree = slide.shapes._spTree
    for el in src_slide.shapes._spTree.iterchildren():
        if el.tag.endswith("}nvGrpSpPr") or el.tag.endswith("}grpSpPr"):
            continue
        new = deepcopy(el)
        for blip in new.xpath(".//a:blip[@r:embed]"):
            rid = blip.get(qn("r:embed"))
            _, new_rid = slide.part.get_or_add_image_part(io.BytesIO(src_slide.part.related_part(rid).blob))
            blip.set(qn("r:embed"), new_rid)
        tree.append(new)
    ids = prs.slides._sldIdLst
    el = ids[-1]
    ids.remove(el)
    ids.insert(index, el)
    return slide


def copied_lines(slides):
    """[(lines, source)] for the text of the "copy" slides, read from their source decks."""
    out = []
    for s in slides:
        if s["layout"] == "copy":
            lines = [t for where, t in deck_strings(Presentation(s["source"])) if where == f"slide {s['slide']}"]
            out.append((lines, f"FF's own slide {s['slide']} of {s['source']}, copied unchanged (FF 2026-12-05: "
                               f"\"copying the slides exactly\", via director \"Figure 5 supplement description\")"))
    return out


def set_subtitle(prs, text):
    subs = [ph for ph in prs.slides[0].placeholders if ph.placeholder_format.type == 4]   # 4 = SUBTITLE
    assert len(subs) == 1, f"expected 1 subtitle box on the title slide, found {len(subs)}"
    subs[0].text = text


def build(slides, title_slide_text, subtitle, out_pptx, approved_sources, export=True, black=False):
    """Build the deck. approved_sources: [(lines, source)] written to the approved-text file. title_slide_text None:
    no title slide (the template's is dropped). black: black background and white text on every slide."""
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")   # slide text has μ and ±
    stem = Path(out_pptx).stem
    config_path = CONFIG_DIR / f"{stem}_deck.yaml"
    approved_path = CONFIG_DIR / f"{stem}_approved_text.yaml"

    entries = [{"images": [str(f).replace("\\", "/") for f in s["figures"]],
                "positions": pair_boxes(s) if s["layout"] == "pair" else s["positions"], "title": s["title"]}
               if s["layout"] in ("pair", "grid") else
               {"images": [str(s["figure"]).replace("\\", "/")], "positions": [figure_box(s)], "title": s["title"]}
               for s in slides if s["layout"] not in ("pipeline", "copy", "text", "table")]
    config = {
        "presentation": TEMPLATE, "output_path": str(out_pptx).replace("\\", "/"),
        "backup_dir": str(Path(out_pptx).parent / "backups").replace("\\", "/"),   # beside the deck, not the template
        "template_slide": 1, "preserve_slides": [0, 1], "remove_template_slide": True,
        "title_slide_text": title_slide_text, "base_dir": str(Path(out_pptx).parent).replace("\\", "/"),
        "auto_position": True, "add_label": False, "title_size": TITLE_PT,
        "approved_text": approved_path.name, "images": entries,
    }
    seen, exact = set(), []
    for lines, source in list(approved_sources) + copied_lines(slides):
        for t in lines:
            if t and t not in seen:
                seen.add(t)
                exact.append({"text": t, "source": source})
    gen = f"# GENERATED by examples_and_configs/ctl_mechanosensing builders (deck_common.py): edit the builder.\n"
    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    config_path.write_text(gen + yaml.safe_dump(config, sort_keys=False, allow_unicode=True), encoding="utf-8")
    approved_path.write_text(gen + yaml.safe_dump({"exact": exact}, sort_keys=False, allow_unicode=True),
                             encoding="utf-8")
    print(f"wrote {config_path} ({len(entries)} figure slides, {len(slides) - len(entries)} text or copied slides)")

    run = subprocess.run([PY, str(REPO / "examples_and_configs/batch_insert_images.py"), str(config_path)])
    if run.returncode != 0:
        sys.exit(f"[ERROR] build failed (exit {run.returncode})")

    prs = Presentation(out_pptx)
    if title_slide_text:
        set_subtitle(prs, subtitle)
    for k, s in enumerate(slides, start=1):   # slide 0 is the title slide; text slides go in at their place
        if s["layout"] in ("pipeline", "text", "table"):
            add_text_slide(prs, k, s["title"])
        elif s["layout"] == "copy":
            src = Presentation(s["source"])   # read only, never saved
            if (src.slide_width, src.slide_height) != (prs.slide_width, prs.slide_height):
                sys.exit(f"[STOP] {s['source']} has a different slide size; not copying")
            copy_slide(src.slides[s["slide"] - 1], prs, k)
    for k, s in enumerate(slides, start=1):
        if s["layout"] == "copy":
            continue
        slide = prs.slides[k]
        if s["layout"] == "pipeline":
            add_pipeline(slide, s["groups"], s.get("sources", []))
        if s["layout"] == "pair":
            add_labels(slide, s)
        if s["layout"] == "grid":
            add_grid_labels(slide, s["labels"], s["label_pt"])
        if s["layout"] == "table":
            add_table(slide, s["table"], s["table_box"], s["table_pt"])
        items = [(b, 0) for b in s.get("bullets", [])]
        if items and s["layout"] == "below":
            box = figure_box(s)
            top = box["top"] + box["height"] + 0.1
            tb = add_bullets(slide, items, 0.5, top, SLIDE_W - 1.0, FOOT_TOP - top, size=BULLET_PT)
        elif items:
            sizes = s.get("bullet_pt", BULLET_PT)
            sizes = sizes if isinstance(sizes, list) else [sizes] * len(items)
            tb = add_bullets(slide, items, 0.5, s.get("bullet_top", BULLET_TOP), SLIDE_W - 0.5 - MARGIN,
                             s.get("bullet_h", BULLET_H), size=sizes[0])
            for para, size in zip(tb.text_frame.paragraphs, sizes):
                para.runs[0].font.size = Pt(size)
        if items and s.get("bullet_gap_pt") is not None:   # space after each bullet (add_bullets: 16 pt)
            for para in tb.text_frame.paragraphs:
                para.space_after = Pt(s["bullet_gap_pt"])
        if s.get("footnote"):
            add_footnote(slide, s["footnote"])
    if not title_slide_text:   # no title slide: drop the template's
        first = prs.slides._sldIdLst[0]
        prs.part.drop_rel(first.rId)
        prs.slides._sldIdLst.remove(first)
    if black:
        for slide in prs.slides:
            slide.background.fill.solid()
            slide.background.fill.fore_color.rgb = RGBColor(0, 0, 0)
            for shape in slide.shapes:
                if shape.has_text_frame:
                    for para in shape.text_frame.paragraphs:
                        for run in para.runs:
                            run.font.color.rgb = RGBColor(255, 255, 255)
    prs.save(out_pptx)
    for k, s in enumerate(slides, start=2):
        if s["layout"] == "pipeline" and pipeline_lines(s["groups"]) > PIPE_MAX_LINES:
            print(f"[OVER] slide {k} '{s['title']}': about {pipeline_lines(s['groups'])} lines (limit {PIPE_MAX_LINES})")
        if s.get("footnote") and footnote_lines(s["footnote"]) > FOOT_MAX_LINES:
            print(f"[OVER] slide {k} '{s['title']}': footnote about {footnote_lines(s['footnote'])} lines "
                  f"(band holds {FOOT_MAX_LINES})")

    copied = {k + 1 for k, s in enumerate(slides, start=1) if s["layout"] == "copy"}   # 1-based deck numbers
    problems = [p for p in lint_presentation(prs) if int(p.split(":")[0].split()[1]) not in copied]
    if copied:
        print(f"lint leaves out copied slides {sorted(copied)} (FF's own slides, unchanged)")
    missing = unapproved(deck_strings(prs), load_approved(approved_path))
    print(f"lint_presentation: {len(problems)} problem(s)" + "".join(f"\n  {p}" for p in problems))
    print(f"approved-text check: {len(missing)} line(s) not approved" + "".join(f"\n  {m}" for m in missing))
    if export:
        out = Path(out_pptx).parent / "slide_png"
        subprocess.run([PY, str(EXPORT_SCRIPT), "--out", str(out), str(out_pptx)], check=True)
