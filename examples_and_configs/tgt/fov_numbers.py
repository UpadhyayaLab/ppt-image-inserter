"""Per-FOV numbers on TGT movie slides: four values per movie beside it, the layout FF approved on 2026-11-23
("example slide looks good. standing go for remaing full ppt", relayed), built as review\\fov_numbers_example_v7.

FF 2026-11-23, relayed by "TGT Sept EMCCD copy and first look": "on each data slide we need to record key quantitative
results of each fov to left and right of it"; "we need single numbers"; "it must be per-fov period". The four labels
are FF's, with "under" and "away" as subscripts of I and 3x MAD in labels 3 and 4 ("say 3X MAD and write out full
form"). Values are read by script from the per-FOV csv, never typed: labels 1 and 2 with 2 decimals as in the csv,
labels 3 and 4 as whole percent. An empty csv cell stays blank; a removed FOV keeps its red mark and gets no values.

Layout (the director's brief, 2026-11-23): movies at the deck's size, CAT column at the left edge, FMC at the right,
CAT / FMC headers on the title line. Each row of movies gets one block filling the gap between its two movies: the CAT
movie's values at the block's left edge, the four labels in the middle, the FMC movie's values at the right edge,
each value centered vertically on its label. Definitions at the bottom, dark, full width.

Used by build_cat_fmc_slides.py (config key `fov_numbers`) and fov_numbers_example.py.
"""
import csv
import re
import sys
from dataclasses import replace
from itertools import combinations
from pathlib import Path

from PIL import ImageFont

import build_cat_fmc_slides as b
from ppt_image_inserter.movies import SlideSpec, TextboxSpec

# FF's four labels as (text, subscript) runs, and whether "(last frame)" goes under the expression.
LABELS = [
    ([("I", 0), ("away", 1), (": last / first", 0)], False),
    ([("I", 0), ("under", 1), (" / I", 0), ("away", 1)], True),
    ([("area with I", 0), ("under", 1), (" < I", 0), ("away", 1), (" − 3× MAD", 0)], True),
    ([("area with I", 0), ("under", 1), (" > I", 0), ("away", 1), (" + 3× MAD", 0)], True),
]
QUALIFIER = "(last frame)"
PERCENT = (False, False, True, True)   # labels 3 and 4 are area fractions, shown as whole percent
# The two definition lines, FF's approval (2026-11-23, relayed): "really redo both lines to make clearer and more
# concise"; "also use italics at ottom"; "ok to the two lines". In "Iaway" (line 2) "away" is a subscript; nothing else.
DEF_LINES = ("I: TGT signal. under: pixels inside a cell; away: pixels at least 0.5 μm from every object; both in "
             "every IRM frame.",
             "Ratios: means of I. Areas: % of under pixels, with I smoothed (Gaussian, 1 pixel) and Iaway the median. "
             "MAD: median absolute deviation of I away.")
DEFINITIONS = "\r".join(DEF_LINES)
DEF_SUBS = [(DEFINITIONS.index("Iaway") + 2, len("away"))]   # 1-based start of "away" in "Iaway"
PROVISIONAL = "Provisional values"   # example only, while the values were from the old threshold

# Sizes (pt) and exact line pitches. Brief: values 24 bold, labels 18, qualifier 14, definitions >= 14. Labels at 18
# are 231 pt wide (Calibri, measured) and the block has 212 pt for them, so labels are 16, the largest that fits.
VAL_PT, VAL_PITCH = 24.0, 29.0
LAB_PT, LAB_PITCH = 16.0, 20.0
QUAL_PT, QUAL_PITCH = 14.0, 17.0
DEF_PT, DEF_PITCH = 14.0, 17.0
PROV_PT = 14.0
ITEM_GAP = 10.0                   # between the four label items
EDGE = 6.0                        # slide edge to the nearest movie
CLEAR = 10.8                      # block to each movie: 0.15 in
VAL_W, PAD = 43.0, 4.0            # value column (widest csv value at 24 pt bold: 43 pt); value to label column
MARK_W = 444.0                    # red mark box, no inner side margins: longest mark at 16 pt is 433 pt (Calibri)
TITLE_W, HEAD_W = 540.0, 80.0     # title box between the CAT / FMC header boxes, all on the title line
ROWS_TOP = b.TITLE_TOP + b.TITLE_H + 2
DEF_H = 2 * DEF_PITCH
MIN_PT = 14.0                     # no text on a movie slide under this size (the director's check)
STEM_RE = re.compile(r"^(?P<day>.+)_(?P<ct>CAT|FMC)_(?P<w>W\d+)_p(?P<p>\d+)$")
VALUE_RE = re.compile(r"\d+(\.\d+)?%?")   # a shown value (2 decimals or whole percent)


def load_rows(path):
    """{(day, "CAT W1", position): row} from the per-FOV csv, or from several csv files (a list, e.g. one per
    experiment section of a deck); one row per FOV across all of them."""
    rows = {}
    for r in (r for p in ([path] if isinstance(path, str) else path) for r in csv.DictReader(open(p, encoding="utf-8"))):
        key = (r["day"], r["well"], int(r["position"]))
        if key in rows:
            sys.exit(f"STOP: two csv rows for {key}")
        rows[key] = r
    return rows


_MARKED_CSV_NO = set()   # movies marked in the deck whose csv still says removed=no (printed once each)


def row_for(stem, rows, removed):
    """The csv row of a movie, checked against the stack name and the deck's removed marks."""
    m = STEM_RE.match(stem)
    if not m:
        sys.exit(f"STOP: movie name {stem} not understood")
    r = rows.get((m["day"], f"{m['ct']} {m['w']}", int(m["p"])))
    if r is None:
        sys.exit(f"STOP: no csv row for {stem}")
    if f"_{m['ct']}_{m['w']}_" not in r["stack"] or not r["stack"].endswith(f"_p{m['p']}"):
        sys.exit(f"STOP: csv stack {r['stack']} does not match movie {stem}")
    if r["removed"] == "yes" and stem not in removed:
        sys.exit(f"STOP: {stem}: csv removed=yes, deck mark absent")
    if stem in removed and r["removed"] != "yes":   # marked "Excluded" before the redraw sets the csv (director 2026-12-01, option b)
        if stem not in _MARKED_CSV_NO:
            _MARKED_CSV_NO.add(stem)
            print(f"MARKED, CSV removed={r['removed']}: {stem}: numbers left blank", flush=True)
        r = dict(r, removed="yes")
    return r


def values(r, columns):
    """The four values as shown: 2 decimals as in the csv, or whole percent; an empty cell stays ""."""
    out = []
    for c, pct in zip(columns, PERCENT):
        v = r[c].strip()
        out.append("" if v == "" else (f"{round(float(v) * 100):d}%" if pct else v))
    return out


def box(text, left, top, width, height, pt, align, bold=False, color=None, subs=None, pitch=None, anchor="middle",
        italic=False):
    """A text box exactly its lines' height (no top/bottom or side inner margins), so boxes can sit close."""
    return TextboxSpec(text, left, top, width, height, pt, bold=bold, align=align, anchor=anchor, font_name=b.FONT,
                       color_rgb=color, side_margin_pt=0.0, vert_margin_pt=0.0, subscripts=subs,
                       line_spacing_pt=pitch or height, italic=italic)


def label_h(qual):
    return LAB_PITCH + (QUAL_PITCH if qual else 0)


def item_offsets():
    """Top of each label item's expression line relative to the block top, and the block height. Positions as the
    director approved (fov_numbers_example_v5); each value is centered vertically on its whole label (both lines),
    which keeps it inside the space its item has."""
    tops, y, half_extra = [], (VAL_PITCH - LAB_PITCH) / 2, (VAL_PITCH - LAB_PITCH) / 2
    for _, qual in LABELS:
        tops.append(y)
        bottom = max(y + label_h(qual), y + LAB_PITCH / 2 + VAL_PITCH / 2)
        y = bottom + ITEM_GAP + half_extra
    return tops, y - ITEM_GAP - half_extra


def label_boxes(left, width, block_top, tops, on=None):
    """The labels of the value items; on: one flag per item, False = no FOV of the row has that value (e.g. a
    data set whose area columns are not computed yet), so no label."""
    boxes = []
    for k, ((runs, qual), t) in enumerate(zip(LABELS, tops)):
        if on is not None and not on[k]:
            continue
        text, subs = "", []
        for s, is_sub in runs:
            if is_sub:
                subs.append((len(text) + 1, len(s)))
            text += s
        boxes.append(box(text, left, block_top + t, width, LAB_PITCH, LAB_PT, "center", subs=subs))
        if qual:
            boxes.append(box(QUALIFIER, left, block_top + t + LAB_PITCH, width, QUAL_PITCH, QUAL_PT, "center"))
    return boxes


def value_boxes(vals, left, align, color, block_top, tops):
    return [box(v, left, block_top + t + label_h(qual) / 2 - VAL_PITCH / 2, VAL_W, VAL_PITCH, VAL_PT, align,
                bold=True, color=color)
            for v, t, (_, qual) in zip(vals, tops, LABELS) if v != ""]


def title_fits(title):
    """True when a movie title fits its box on the title line at the deck's title size (bold Calibri, measured)."""
    font = ImageFont.truetype(b.FONT_FILE_BOLD, 100)
    return font.getlength(title) / 100 * b.TITLE_PT <= TITLE_W   # no side insets in the title box (2026-12-02)


def definition_text(definitions=None):
    """The footer text and its subscripts: FF's two approved lines (DEF_LINES) by default, or the given lines (a
    config's `definitions`, e.g. for a data set whose method differs), with "away" / "under" after an I as subscripts."""
    if definitions is None:
        return DEFINITIONS, DEF_SUBS
    if len(definitions) not in (2, 3):   # 3 lines: the director 2026-12-02 (summary decks)
        sys.exit(f"STOP: footer definitions must be 2 or 3 lines: {definitions}")
    for ln in definitions:   # one line each; the overshoot in pt is printed
        if b.wrapped_lines(ln, DEF_PT, b.SLIDE_W - 16, insets_pt=0.0, slack=1.0) > 1:
            over = ImageFont.truetype(b.FONT_FILE, 100).getlength(ln) / 100 * DEF_PT - (b.SLIDE_W - 16)
            sys.exit(f"STOP: footer line is {over:.0f} pt over the {b.SLIDE_W - 16:g} pt width at {DEF_PT:g} pt: {ln!r}")
    text = "\r".join(definitions)
    return text, [(m.start() + 1, len(m.group())) for m in b.SUBSCRIPT_RE.finditer(text)] or None


def numbers_slide(spec, maker, rows, removed, columns, provisional=False, definitions=None, pending_days=(),
                  all_labels=False, block=True, mark_w=MARK_W, mark_min=12.0):
    """The deck's movie slide (MovieSlideMaker output at the deck's movie size) in the numbers layout. Returns the
    SlideSpec and the values shown, one list of four per non-removed movie. definitions: the footer lines (None: FF's
    approved DEF_LINES). pending_days: days whose per-FOV numbers csv does not exist yet (config
    fov_numbers.pending_days): their movies get no values and no labels, like a removed FOV. all_labels (config
    fov_numbers.all_labels): every label row on a row with values, even a label no FOV of the row has a value for
    (director 2026-12-01: February 4 W1 "as the April/May deck does"). pending_days may
    instead be {day: text}: the text then stands where that row's numbers would be (e.g. FF's "Little TGT Signal"
    for a day whose numbers must not be shown). block=False: no value / label block (the caller draws its own, e.g.
    the spot rows); mark_w: width of a red mark's box (the spot rows fill the middle column, so a mark stays under its
    movie); mark_min: the smallest mark size before a STOP (spot-row slides 10.5 pt: the director 2026-12-02, (a),
    provisional, for the nine "removed from analysis" reason marks)."""
    MARK_W = mark_w   # noqa: N806
    w, h, dy = maker.movie_w, maker.movie_h, ROWS_TOP - b.ROWS_TOP
    lefts = [EDGE, b.SLIDE_W - EDGE - w]

    def col(left):
        return 0 if left < b.SLIDE_W / 2 else 1

    boxes = []
    for tb in spec.textboxes:
        if tb.width_pt >= b.SLIDE_W:   # title, narrowed so the headers fit beside it on the same line
            if not title_fits(tb.text):
                sys.exit(f"STOP: title {tb.text!r} is wider than its {TITLE_W:.0f} pt box")
            boxes.append(replace(tb, left_pt=(b.SLIDE_W - TITLE_W) / 2, width_pt=TITLE_W, anchor="middle",
                                 side_margin_pt=0.0))   # the whole 540 pt for the letters, still centered
        elif tb.color_rgb == b.MARK_BGR:   # right under its own movie (top-anchored, no inner margins)
            center = lefts[col(tb.left_pt + tb.width_pt / 2)] + w / 2
            # one line of room above the movie below: a longer mark steps down 0.5 pt at a time until it fits one
            # line (Aug 2025 confocal mark wrapped onto the movie below at 16 pt, 2026-12-01)
            pt = tb.font_size_pt
            while b.wrapped_lines(tb.text, pt, MARK_W, insets_pt=0.0) > 1:
                pt -= 0.5
                if pt < mark_min:
                    sys.exit(f"STOP: mark {tb.text!r} does not fit one line in {MARK_W:.0f} pt at {mark_min:g} pt")
            boxes.append(replace(tb, left_pt=min(max(center - MARK_W / 2, 0.0), b.SLIDE_W - MARK_W), font_size_pt=pt,
                                 width_pt=MARK_W, top_pt=tb.top_pt + dy, anchor="top", side_margin_pt=0.0,
                                 vert_margin_pt=0.0))
        else:   # CAT / FMC header, on the title line above its column
            center = lefts[col(tb.left_pt)] + w / 2
            hw, more = HEAD_W, {}
            if b.wrapped_lines(tb.text, tb.font_size_pt, HEAD_W, font_path=b.FONT_FILE_BOLD) > 1:
                # a longer label (config columns, e.g. "FMC W1", Dec 3 2026): as wide as the room up to the title box,
                # no inner side margins; still wrapping stops the build
                hw = 2 * min(center - 0.0, (b.SLIDE_W - TITLE_W) / 2 - center if col(tb.left_pt) == 0
                             else center - (b.SLIDE_W + TITLE_W) / 2, b.SLIDE_W - center)
                more = {"side_margin_pt": 0.0}
                pt = tb.font_size_pt   # one line if it fits; else two lines ("FMC W1," over "Lamp 50"), shrunk until
                # both fit the title line's height (FF 2026-12-03, relayed: "you must say lamp level in label everywhere")
                while b.wrapped_lines(tb.text, pt, hw, font_path=b.FONT_FILE_BOLD, insets_pt=0.0) > (
                        1 if pt == tb.font_size_pt else 2) or (pt < tb.font_size_pt and 2 * 1.22 * pt > b.TITLE_H):
                    pt -= 0.5
                    if pt < 14:
                        sys.exit(f"STOP: column label {tb.text!r} does not fit two lines in {hw:.0f} pt beside the title")
                more.update(font_size_pt=pt, vert_margin_pt=0.0)
            boxes.append(replace(tb, left_pt=center - hw / 2, width_pt=hw, top_pt=b.TITLE_TOP,
                                 height_pt=b.TITLE_H, anchor="middle", **more))
    movies = [replace(mv, left_pt=lefts[col(mv.left_pt)], top_pt=mv.top_pt + dy) for mv in spec.movies]

    gap_l, gap_r = EDGE + w + CLEAR, b.SLIDE_W - EDGE - w - CLEAR
    lab_left, lab_w = gap_l + VAL_W + PAD, gap_r - gap_l - 2 * (VAL_W + PAD)
    tops, block_h = item_offsets()
    if block_h > h:
        sys.exit(f"STOP: the block ({block_h:.0f} pt) is taller than a movie ({h:.0f} pt)")
    by_row = {}
    for mv in movies:
        by_row.setdefault(round(mv.top_pt), []).append(mv)
    shown = []
    for top, mvs in (sorted(by_row.items()) if block else []):
        block_top = top + (h - block_h) / 2
        any_values, row_vals, row_note = False, [], ""
        for mv in mvs:
            stem = Path(mv.movie_path).stem
            if STEM_RE.match(stem) and STEM_RE.match(stem)["day"] in pending_days:
                if isinstance(pending_days, dict):
                    row_note = pending_days[STEM_RE.match(stem)["day"]] or row_note
                continue   # numbers not computed yet (or not shown) for this day: its value column stays empty
            r = row_for(stem, rows, removed)
            if r["removed"] == "yes":
                continue   # its value column stays empty
            vals, ctype = values(r, columns), STEM_RE.match(stem)["ct"]
            shown.append(vals)
            row_vals.append(vals)
            any_values = True
            if col(mv.left_pt) == 0:
                boxes += value_boxes(vals, gap_l, "left", b.COLOR_BGR[ctype], block_top, tops)
            else:
                boxes += value_boxes(vals, gap_r - VAL_W, "right", b.COLOR_BGR[ctype], block_top, tops)
        if any_values:
            boxes += label_boxes(lab_left, lab_w, block_top, tops,
                                 None if all_labels else [any(v[k] for v in row_vals) for k in range(len(LABELS))])
        elif row_note:   # pending_days {day: text}: the text where the numbers would be
            boxes.append(box(row_note, gap_l, block_top, gap_r - gap_l, block_h, VAL_PT, "center", bold=True,
                             pitch=VAL_PITCH))
    if provisional:   # centered between the two rows of movies, clear of the red marks
        row_tops = sorted(by_row)
        mid = (row_tops[0] + h + row_tops[-1]) / 2 if len(row_tops) > 1 else row_tops[0] + h + maker.mark_h / 2
        boxes.append(box(PROVISIONAL, b.SLIDE_W / 2 - 70, mid - 9, 140, 18, PROV_PT, "center", bold=True))
    def_text, def_subs = definition_text(definitions)
    def_h = DEF_PITCH * (def_text.count("\r") + 1)   # 2 or 3 lines, growing upward from the bottom
    boxes.append(box(def_text, 8, b.SLIDE_H - def_h - 3, b.SLIDE_W - 16, def_h, DEF_PT, "center", pitch=DEF_PITCH,
                     anchor="bottom", subs=def_subs, italic=True))
    return SlideSpec(boxes, movies, spec.pictures), shown


def check_numbers_slide(slide, shown, definitions=None):
    """Script checks on one saved movie slide: no text under 14 pt, no shape overlaps another, the values shown equal
    the csv-derived ones. Returns problem lines (empty when all pass)."""
    from pptx.util import Pt
    problems = []
    for sh in slide.shapes:
        if sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                for run in p.runs:
                    if run.text.strip() and (run.font.size is None or run.font.size < Pt(MIN_PT)):
                        problems.append(f"text under {MIN_PT:g} pt or size unknown: {run.text!r} ({run.font.size})")
    rect = [(sh.left / 12700, sh.top / 12700, (sh.left + sh.width) / 12700, (sh.top + sh.height) / 12700,
             sh.text_frame.text[:30] if sh.has_text_frame else f"movie {sh.name}") for sh in slide.shapes]
    for a, c in combinations(rect, 2):
        if min(a[2], c[2]) - max(a[0], c[0]) > 0.01 and min(a[3], c[3]) - max(a[1], c[1]) > 0.01:
            problems.append(f"overlap: {a[4]!r} and {c[4]!r}")
    lines = DEF_LINES if definitions is None else definitions
    defs = [sh for sh in slide.shapes if sh.has_text_frame and sh.text_frame.text == "\n".join(lines)]
    if len(defs) != 1:
        problems.append(f"{len(defs)} boxes with the slide's definition lines (expected 1)")
    elif not all(r.font.italic for p in defs[0].text_frame.paragraphs for r in p.runs if r.text.strip()):
        problems.append("definition lines not italic throughout")
    got = [sh.text_frame.text for sh in slide.shapes if sh.has_text_frame and VALUE_RE.fullmatch(sh.text_frame.text)]
    want = [v for vals in shown for v in vals if v != ""]
    if sorted(got) != sorted(want):
        problems.append(f"values {sorted(got)} != csv {sorted(want)}")
    return problems
