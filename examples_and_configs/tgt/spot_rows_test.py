"""One test slide with 10 per-movie rows instead of 4 (director 2026-12-02, for FF: "add many more metrics for spot
detection", "we do not need 20 rows! more like 10-15", "I need to see a single slide right now"). All wording on it is
the director's draft.

Input: a one-slide deck made by build_cat_fmc_slides.py --config tgt_confocal_aug_2025_deck.yaml --slides 3 --out <deck>.
This script edits that deck in place: the 4-row block beside the top movies is replaced by 10 rows and two group lines
running down through the bottom row's gap (director's option (a)); the means table and the scaling key move down so the
key ends at the bottom row's lower edge; footer line 2 is replaced. Movies are not touched.
All 10 rows come from a csv, one row per movie (column `stack` = movie name), columns given in row order (director
2026-12-02: rows 1 and 2 too, from the rerun with the cleaned-up definitions).

Usage: python spot_rows_test.py <deck.pptx> <values.csv> <col1> ... <col10> --footer "<line 1>" "<line 2>" ["<line 3>"]
"""
import argparse
import copy
import csv
import sys

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR
from pptx.util import Pt

EMU = 12700
BLOCK_L, BLOCK_R = 327.0, 633.0            # gap between the movies (slide 3 of the confocal Aug deck, measured)
VAL_W, LAB_L, LAB_W = 43.0, 374.0, 211.9   # as the 4-row block
TOP, MOVIE_BOTTOM, CLEAR = 54.0, 476.0, 10.0
LAB_PT, LAB_PITCH, VAL_PT, VAL_PITCH = 14.0, 17.0, 16.0, 19.0
TIGHT, RULE_PT, RULE_RGB = 1.0, 0.75, "A6A6A6"   # pt between rows of a section; section line width (pt) and gray
KEY_TEXT, KEY_PT, KEY_PITCH = "Top: per-movie scaling. Bottom: per-frame scaling", 14.0, 17.0   # director 2026-12-02
SLIDE_H, FOOT_PITCH, FOOT_EDGE = 540.0, 17.0, 3.0
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
SUB_RE = __import__("re").compile(r"(?<=I)(under|away)\b")
CAT_RGB = "3373D9"                          # FMC color read from the slide

# (label runs (text, subscript), "(last frame)" under it, value kind) ; kind: "slide" = keep the built value,
# "pct" = whole percent, "dec" = 2 decimals. Group lines are ("group", runs).
ROWS = [
    ([("I", 0), ("away", 1), (": last / first", 0)], False, "dec"),
    ("group", [("Last frame", 0)]),   # director 2026-12-02 for FF's "isn't a lot of stuff measured in last frame?"
    ([("I", 0), ("under", 1), (" / I", 0), ("away", 1)], False, "dec"),
    ([("area with I", 0), ("under", 1), (" < I", 0), ("away", 1), (" − 2X MAD", 0)], False, "pct"),
    ([("top 5% / cell mean", 0)], False, "dec"),
    ("group", [("Spots brighter than the rest of the cell", 0)]),   # FF 2026-12-02 "it just needs another row of text"
    ("group", [("Last frame, I > cell median + 2X MAD", 0)]),
    ([("area in spots", 0)], False, "pct"),
    ([("spot peak / cell mean", 0)], False, "dec"),
    ([("spot peak / I", 0), ("away", 1)], False, "dec"),
    ("group", [("Spots brighter than away from cells", 0)]),
    ("group", [("Last frame, I > I", 0), ("away", 1), (" + 2X MAD", 0)]),
    ([("area in spots", 0)], False, "pct"),
    ([("spot peak / I", 0), ("away", 1)], False, "dec"),
    ([("spot peak / cell mean", 0)], False, "dec"),
]


def pt(e):
    return e / EMU


def set_box(sp, left, top, width, height):
    x = sp._element.spPr.xfrm
    x.off.x, x.off.y, x.ext.cx, x.ext.cy = (int(round(v * EMU)) for v in (left, top, width, height))


def clone(slide, proto, runs, left, top, width, height, size, pitch, bold=None, color=None):
    """A copy of an existing text box (same font, margins, anchor) with new runs, place, size and line pitch."""
    el = copy.deepcopy(proto._element)
    slide.shapes._spTree.append(el)
    sp = slide.shapes[-1]
    set_box(sp, left, top, width, height)
    for extra in sp.text_frame.paragraphs[1:]:   # one paragraph only (the old key box had two)
        extra._p.getparent().remove(extra._p)
    p = sp.text_frame.paragraphs[0]
    r0 = copy.deepcopy(p.runs[0]._r)
    for r in list(p.runs):
        p._p.remove(r._r)
    p._p.get_or_add_pPr().find("{http://schemas.openxmlformats.org/drawingml/2006/main}lnSpc")[0].set(
        "val", str(int(pitch * 100)))
    for text, sub in runs:
        r = copy.deepcopy(r0)
        p._p.append(r)
        run = p.runs[-1]
        run.text = text
        run.font.size = Pt(size)
        if bold is not None:
            run.font.bold = bold
        rpr = run._r.get_or_add_rPr()
        if sub:
            rpr.set("baseline", "-25000")
        elif "baseline" in rpr.attrib:
            del rpr.attrib["baseline"]
        if color:
            run.font.color.rgb = __import__("pptx.dml.color", fromlist=["RGBColor"]).RGBColor.from_string(color)
    return sp


def fmt(v, kind):
    v = v.strip()
    if v == "":
        return ""
    if kind == "pct":   # whole percent from 1% up, one decimal below so a small area does not read as 0 (director 2026-12-02)
        p = float(v) * 100
        return f"{round(p):d}%" if round(p) >= 1 else f"{p:.1f}%"
    return f"{float(v):.2f}"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("deck")
    ap.add_argument("csv")
    ap.add_argument("cols", nargs=10)
    ap.add_argument("--footer", nargs="+", required=True, help="footer lines, 2 or 3")
    a = ap.parse_args()

    prs = Presentation(a.deck)
    if len(prs.slides) != 1:
        sys.exit(f"STOP: expected the one-slide test deck, got {len(prs.slides)} slides")
    s = prs.slides[0]
    movies = sorted((sh for sh in s.shapes if sh.shape_type == 16), key=lambda m: (m.top, m.left))
    top_movies = [m for m in movies if m.top == movies[0].top]
    if len(top_movies) != 2:
        sys.exit("STOP: expected two movies in the top row")
    top_movies.sort(key=lambda m: m.left)   # CAT left, FMC right
    names = [m.name for m in top_movies]    # the builder names each movie shape after its movie
    texts = [sh for sh in s.shapes if sh.has_text_frame]
    in_gap = [sh for sh in texts if BLOCK_L - 1 <= pt(sh.left) and pt(sh.left + sh.width) <= BLOCK_R + 1]
    block = [sh for sh in in_gap if pt(sh.top) < pt(top_movies[0].top + top_movies[0].height)]
    lower = [sh for sh in in_gap if sh not in block]
    vals = sorted((sh for sh in block if sh.text_frame.paragraphs[0].runs and
                   sh.text_frame.paragraphs[0].runs[0].font.bold), key=lambda sh: (sh.top, sh.left))
    labels = [sh for sh in block if sh not in vals]
    if len(vals) != 8:
        sys.exit(f"STOP: expected 8 values in the 4-row block, found {len(vals)}")
    cat_vals = [v for v in vals if pt(v.left) < 480]
    fmc_vals = [v for v in vals if pt(v.left) >= 480]
    keep = {0: (cat_vals[0].text_frame.text, fmc_vals[0].text_frame.text),
            1: (cat_vals[1].text_frame.text, fmc_vals[1].text_frame.text)}
    fmc_rgb = str(fmc_vals[0].text_frame.paragraphs[0].runs[0].font.color.rgb)
    proto_val = vals[0]
    proto_lab = next(sh for sh in labels if sh.text_frame.text.startswith("I") and len(sh.text_frame.paragraphs[0].runs) > 1)

    rows = {r["stack"]: r for r in csv.DictReader(open(a.csv, encoding="utf-8"))}
    picked = []
    for side, n in zip(("CAT", "FMC"), names):
        if n not in rows:
            sys.exit(f"STOP: {side} movie {n}: no csv row with stack = {n}")
        picked.append(rows[n])

    # the scaling key leaves the middle column: one line in the gap between the top and bottom movie, CAT and FMC side
    # alike, centered on the movie width (FF 2026-12-02: "can be moved to between the movies?", "that font can be made
    # smaller. option 2")
    key = next(sh for sh in lower if sh.text_frame.text.startswith("Top:"))
    lower = [sh for sh in lower if sh is not key]
    bottom_movies = sorted((m for m in movies if m.top != movies[0].top), key=lambda m: m.left)
    for mt, mb in zip(top_movies, bottom_movies):
        mid = (pt(mt.top + mt.height) + pt(mb.top)) / 2
        if pt(mb.top) - pt(mt.top + mt.height) < KEY_PITCH:
            sys.exit("STOP: no room for the key line between the movies")
        clone(s, key, [(KEY_TEXT, 0)], pt(mt.left), mid - KEY_PITCH / 2, pt(mt.width), KEY_PITCH, KEY_PT, KEY_PITCH,
              bold=True)
    key._element.getparent().remove(key._element)

    # the means table moves down so it ends at the bottom movies' lower edge
    shift = MOVIE_BOTTOM - max(pt(sh.top + sh.height) for sh in lower)
    for sh in lower:
        sh.top = int(round(sh.top + shift * EMU))
    room_bottom = min(pt(sh.top) for sh in lower) - CLEAR

    for sh in block:
        sh._element.getparent().remove(sh._element)

    # rows inside a section TIGHT apart; the rest of the room shared equally by the gaps above the group lines that start
    # a section (a gray line in the middle of each); a group line right under another stays TIGHT under it
    heights = [(LAB_PITCH * (2 if r[1] else 1)) if r[0] != "group" else LAB_PITCH for r in ROWS]
    starts = [i for i, r in enumerate(ROWS) if i and r[0] == "group" and ROWS[i - 1][0] != "group"]
    spare = room_bottom - TOP - sum(heights) - TIGHT * (len(ROWS) - 1 - len(starts))
    sec_gap = spare / len(starts)
    if sec_gap < RULE_PT + 2 * TIGHT:
        sys.exit(f"STOP: {RULE_PT + 2 * TIGHT - sec_gap:.1f} pt missing per section gap")
    y, k_csv = TOP, 0
    shown = []
    for i, (r, h) in enumerate(zip(ROWS, heights)):
        if i in starts:
            line_y = y - sec_gap / 2
            ln = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, int(BLOCK_L * EMU), int(line_y * EMU),
                                        int(BLOCK_R * EMU), int(line_y * EMU))
            ln.line.color.rgb = RGBColor.from_string(RULE_RGB)
            ln.line.width = Pt(RULE_PT)
        if r[0] == "group":
            clone(s, proto_lab, r[1], BLOCK_L, y, BLOCK_R - BLOCK_L, LAB_PITCH, LAB_PT, LAB_PITCH, bold=True)
        else:
            runs, qual, kind = r
            clone(s, proto_lab, runs, LAB_L, y, LAB_W, LAB_PITCH, LAB_PT, LAB_PITCH)
            if kind == "slide":
                v = keep[len([x for x in ROWS[:i] if x[0] != "group"])]
            else:
                col = a.cols[k_csv]
                k_csv += 1
                v = (fmt(picked[0][col], kind), fmt(picked[1][col], kind))
            shown.append(v)
            vy = y + h / 2 - VAL_PITCH / 2
            for txt, left, rgb in ((v[0], BLOCK_L, CAT_RGB), (v[1], BLOCK_R - VAL_W, fmc_rgb)):
                if txt:
                    clone(s, proto_val, [(txt, 0)], left, vy, VAL_W, VAL_PITCH, VAL_PT, VAL_PITCH, color=rgb)
        y += h + (sec_gap if i + 1 in starts else TIGHT)

    # footer: the given lines (2 or 3), one paragraph each, same font as now, bottom kept FOOT_EDGE pt above the slide's
    # lower edge; "away" / "under" right after an I as subscripts, as the builder does
    footer = max(texts, key=lambda sh: sh.top)
    tb = footer.text_frame._txBody
    p0 = copy.deepcopy(footer.text_frame.paragraphs[0]._p)
    for p_ in list(footer.text_frame.paragraphs):
        tb.remove(p_._p)
    for line in a.footer:
        p_ = copy.deepcopy(p0)
        r0 = copy.deepcopy(p_.findall(A + "r")[0])
        for r_ in p_.findall(A + "r"):
            p_.remove(r_)
        pos = 0
        for m in list(SUB_RE.finditer(line)) + [None]:
            for text, sub in ((line[pos:m.start()] if m else line[pos:], 0), ((m.group(), 1) if m else ("", 0))):
                if not text:
                    continue
                r_ = copy.deepcopy(r0)
                r_.find(A + "t").text = text
                rpr = r_.find(A + "rPr")
                if sub:
                    rpr.set("baseline", "-25000")
                elif "baseline" in rpr.attrib:
                    del rpr.attrib["baseline"]
                p_.append(r_)
            if m:
                pos = m.end()
        tb.append(p_)
    foot_h = FOOT_PITCH * len(a.footer)
    foot_top = SLIDE_H - FOOT_EDGE - foot_h
    if foot_top < MOVIE_BOTTOM:
        sys.exit(f"STOP: a {len(a.footer)}-line footer overlaps the bottom movies by {MOVIE_BOTTOM - foot_top:.1f} pt")
    set_box(footer, pt(footer.left), foot_top, pt(footer.width), foot_h)
    prs.save(a.deck)
    print(f"{a.deck}: 10 rows, rows {TIGHT:g} pt apart, {sec_gap:.1f} pt around each section line, means table moved {shift:+.1f} pt (ends {MOVIE_BOTTOM:g} pt), footer {len(a.footer)} lines at {foot_top:.0f}-{foot_top + foot_h:.0f} pt")
    for (runs_or_tag, *rest), v in zip([x for x in ROWS if x[0] != "group"], shown):
        print(f"  {''.join(t for t, _ in runs_or_tag):40s} CAT {v[0]:>6s}  FMC {v[1]:>6s}")


if __name__ == "__main__":
    main()
