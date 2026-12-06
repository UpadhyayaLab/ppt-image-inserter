"""CAT and FMC movies on PowerPoint slides: 2 fields per cell type per slide, CAT left, FMC right.

FF 2026-11-22: "we do not need these pages. can use ppt"; "2 fovs per cell type per page sounds good but: IRM should
be to left of [TGT]"; "pls produce 1 slide to start"; "show me full day movies"; "one deck total".
Movies: render_cat_fmc_movies.py output (IRM with cell outlines left, TGT right, IRM frames only), version "movie"
(each movie on its own TGT brightness range) by default. Slide 13.33 x 7.5 in: title (32 pt); column headers CAT (blue)
and FMC (red); two rows of movies under each header. Movies autoplay and loop. Posters (first frames) are JPEG
(FF 2026-11-22: "yes" to JPEG posters; PNG posters were 40 % of the d5 deck).
Built with PPT_image_inserter's build_movie_deck_via_com (PowerPoint COM), which closes its deck and quits PowerPoint
when no other presentation is open.

Three modes:
  --fields W1:1 W1:2   one slide with those two fields of each cell type; title "20260925 d5: W1 FOV1 and FOV2".
  --full-day           every movie of one day; titles "20260925 d5 (slide X of Y)".
  --config <yaml>      one deck: title page, details slides, then every movie of each day in the config, in order;
                       movie slide titles count slides across the whole deck (FF: "Deck slides, whole deck").
Field order (--full-day, --config): each cell type W1 FOV1 onward, then W2 and so on. Each slide takes the next 2 CAT
(left) and next 2 FMC (right) fields; when one cell type runs out, the other's remaining fields fill slides column by
column (left top, left bottom, right top, right bottom) under its own header (FF: "last slide can just be 3 fmc that
is fine").
The deck is a new file; the script stops if it exists.
Incremental builds (2026-11-23, FF: "how does it take 15 min to make this tiny change?"; "improve the infra to speed up
changes broadly"): --from <existing deck> builds only the slides whose spec changed (text, values, notes, marks, slides
added, removed or moved) and splices them into a copy of that deck (ppt_image_inserter.incremental.update_deck); every
other slide is kept byte for byte and checked by content hash. Needs the deck's sidecar <deck>.slides.json, written by
every full build of this script (or --seed <deck>, which checks an older deck against its specs first). Every build
logs each stage's time (STAGE lines and a STAGE TIMES table).
    python examples_and_configs	gtuild_cat_fmc_slides.py --config <yaml> --pairs --from <live deck> --out <live>_building.pptx
    python -m ppt_image_inserter.incremental swap <live>_building.pptx <live deck>     (after the checks pass)
Moved from TGT_analysis\\scripts\\first_look 2026-11-22 (FF: "the script needs to be in ppt-inserter / period").
Run from the PPT_image_inserter repo root (env PPT_editing):
    python examples_and_configs\\tgt\\build_cat_fmc_slides.py --config examples_and_configs\\configs\\live\\tgt\\cat_fmc_sept_2026_deck.yaml
"""
import argparse
import re
import shutil
import sys
import tempfile
from pathlib import Path

import imageio.v3 as iio
import yaml
from PIL import Image

PPT_TOOL = Path(__file__).resolve().parents[2]   # repo root (examples_and_configs\tgt\ -> PPT_image_inserter)
sys.path.insert(0, str(PPT_TOOL))
from ppt_image_inserter.movies import (  # noqa: E402
    MovieSpec, PictureSpec, SlideSpec, TextboxSpec, build_movie_deck_via_com, make_run_scratch_dir)
from ppt_image_inserter import incremental  # noqa: E402
from ppt_image_inserter.stage_timer import StageTimer  # noqa: E402

DECK_DIR = Path(r"K:\FF\PPT\PPT_autogeneration\TGT")   # FF 2026-11-22: "it needs to be in ppt autogen folder"
SLIDE_W, SLIDE_H = 960.0, 540.0              # points (13.333 x 7.5 in)
MOVIE_RATIO = 1032 / 652                      # render_cat_fmc_movies.py frame: 2 x 512 + 8 gap, 512 + 2 x 70 strips
TITLE_TOP, TITLE_H, TITLE_PT = 6.0, 46.0, 32.0
HEAD_TOP, HEAD_H, HEAD_PT = 52.0, 32.0, 24.0
ROWS_TOP, ROWS_BOTTOM, ROW_GAP, COL_GAP = 88.0, 532.0, 8.0, 30.0
COLOR_BGR = {"CAT": 0xD97333, "FMC": 0x4040D9}   # CAT [0.20 0.45 0.85], FMC [0.85 0.25 0.25] as BGR integers
GREY_BGR = 0x707070                               # the cytokine deck's grey (subtitle, caption)
CELL_TYPES = ("CAT", "FMC")
COLUMNS = {}   # config columns: {well: label}, e.g. {"FMC_W1": "FMC W1"}; empty = columns by cell type
PAIR_BY_POSITION = False   # config columns: left well pNN beside right well pNN


def bgr(hex_rgb):
    """'#rrggbb' -> the BGR integer PowerPoint takes (as COLOR_BGR)."""
    r, g, b = (int(hex_rgb.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4))
    return (b << 16) | (g << 8) | r


def apply_labels(cfg_labels):
    """Config labels {by_well: {well: label}, colors: {CAT: "#rrggbb", FMC: ...}, figure_labels: [...]}: CAT left,
    FMC right as usual, but each movie column is labeled by its well (e.g. "CAT W2, Lamp 50") and the colors are the
    config's (20261203_d3, FF 2026-12-04, relayed: "you must say lamp level in label everywhere", "green and
    magenta"). figure_labels: the label texts plot slides may use (each figure's label_types), colored by their first
    word's cell type."""
    global CELL_TYPES
    colors = {t: bgr(c) for t, c in cfg_labels["colors"].items()}
    COLOR_BGR.update(colors)
    for well, lab in cfg_labels["by_well"].items():
        COLUMNS[well] = lab
        COLOR_BGR[lab] = colors[well.split("_")[0]]
    for lab in cfg_labels.get("figure_labels") or []:
        COLOR_BGR[lab] = colors[lab.split(",")[0].split()[0]]
    CELL_TYPES = ("CAT", "FMC") + tuple(cfg_labels.get("figure_labels") or [])


def apply_columns(cols):
    """Config columns [{well, label, color "#rrggbb"}, left first]: one cell type, two wells side by side. Movies pair
    by position (left well pNN beside right well pNN) and the column labels and colors are the wells' instead of
    CAT / FMC (December 3 2026 set, FF 2026-12-03, relayed: "can we use green and magenta colors pls")."""
    global CELL_TYPES, PAIR_BY_POSITION
    PAIR_BY_POSITION = True
    if len(cols) != 2:
        sys.exit(f"STOP: columns: expected 2 entries (left, right), got {len(cols)}")
    for c in cols:
        COLUMNS[c["well"]] = c["label"]
        r, g, b = (int(c["color"].lstrip("#")[i:i + 2], 16) for i in (0, 2, 4))
        COLOR_BGR[c["label"]] = (b << 16) | (g << 8) | r
    CELL_TYPES = tuple(c["label"] for c in cols)


def col_key(stem):
    """A movie's column key: its cell type ("CAT" / "FMC"), or with config columns its well's label."""
    m = re.search(r"_((CAT|FMC)_W\d+)_p", stem)
    return COLUMNS.get(m[1], m[2])
POSTER_JPEG_QUALITY = 90
WORKERS = 12   # threads reading movies (posters, movie checks); the global cap is 12; 1 = serial
POSTER_RULE = f"poster: first frame of the movie, JPEG q{POSTER_JPEG_QUALITY}"   # in every slide hash (incremental)
# Expected seconds per build stage, for the FAR OVER flag (StageTimer). Only measured values go here, each with its
# run; a stage not listed logs "expected: unmeasured".
# Measured 2026-11-23 on the 119-slide movie-pairs deck (398 movies, 481 MB, deck on K:): full build
# tests\incrementalull_build2.log (345.6 s); incremental tests t0 / t1 / t2 .log (40 / 43 / 88 s); seed 19 s.
# (base, per_item) = base + per_item x the first number in the stage name (StageTimer).
EXPECTED_STAGE_S = {
    "plan": 1.0, "slide specs": 1.0,
    "posters (": (0.0, 0.035),                       # per movie: 13.2 s / 398 (full), 2.9 s / 80 (t2)
    "PowerPoint build and save (": (2.0, 0.70),      # per movie: 277.4 s / 398 (full); 1 text slide 2.1 s (t1)
    "autoplay": 23.0,                                # one rewrite of the 481 MB file: 22.2 s
    "check source pictures": 2.0, "write sidecar": 2.5, "read sidecar": 1.2, "hash slide specs": 1.0,
    "splice into the existing deck and save": 22.0,  # 19.7-22.2 s, mostly writing 481 MB to K:
    "check splice": 5.0, "picture checks": 3.0, "text, format and value checks": 5.0,
    "deck checks (": (0.6, 0.18),                    # per slide whose movies are read: 18.4 s / 101, 4.8 s / 20
    "check deck against specs": 18.0,                # seed: 16-18 s (md5 of every movie)
}
APPROVED_TEXT = PPT_TOOL / "examples_and_configs" / "configs" / "live" / "tgt" / "cat_fmc_approved_text.yaml"
FONT = "Calibri"   # the reference deck's theme font (build_biad2255_deck.py: "the deck's theme font (Calibri)")
# Title page and details slides copy the reference deck (FF: "base these on our recent cytokine ppt"; "titles need to
# be centered"). Boxes as measured on it with python-pptx (inches x 72 = points); the code that drew it:
# insert_channel_misalignment_slides.title_slide / text_slide / add_footer.
REFERENCE_DECK = Path(r"K:\FF\PPT\PPT_autogeneration\BIAD2255_smFISH\BIAD2255_smFISH_20261119.pptx")
# Title page: title 0.60/0.80 in, 12.13 x 3.30 in, 54 pt bold, centered, anchored bottom; subtitle at 4.40 in,
# 1.40 in tall, 32 pt grey, centered, anchored top.
TP_LEFT, TP_W, TP_TITLE_TOP, TP_TITLE_H, TP_TITLE_PT = 43.2, 873.4, 57.6, 237.6, 54.0
TP_SUB_TOP, TP_SUB_H, TP_SUB_PT = 316.8, 100.8, 32.0
# Details: title band 0.12/0.05 in, 13.09 x 1.30 in, bold, centered, anchored middle; 32 pt (repo rule: titles fixed
# 32 pt; the reference used 40). Bullets in one box at 0.52/1.59 in, 12.29 x 5.49 in, 26 pt (the reference's size),
# 18 pt after each. Caption 0.12/7.06 in, 13.09 x 0.40 in, 18 pt grey, right-aligned.
DT_LEFT, DT_W, DT_TITLE_TOP, DT_TITLE_H = 8.64, 942.5, 3.6, 93.6
BUL_LEFT, BUL_W, BUL_TOP, BUL_H, BUL_PT, BUL_GAP = 37.4, 884.9, 114.5, 395.3, 26.0, 18.0
CAP_TOP, CAP_H, CAP_PT = 508.3, 28.8, 18.0
# Removed-FOV mark under a movie (proposal shown to FF 2026-11-23, not yet picked): one line, red.
MARK_H, MARK_PT, MARK_BGR = 22.0, 16.0, 0x0000C0   # RGB (192, 0, 0) as BGR


def fields_title(day, fields):
    """'20260925 d5: W1 FOV1 and FOV2' (FF 2026-11-22: "in slide titles specific fovs should be indicated")."""
    (w1, p1), (w2, p2) = (f.split(":") for f in fields)
    second = f"FOV{int(p2)}" if w1 == w2 else f"{w2} FOV{int(p2)}"
    return f"{day.replace('_', ' ')}: {w1} FOV{int(p1)} and {second}"


def day_movies(movie_dir, day, ctype):
    """This cell type's movies, in order W1 FOV1 onward, then W2."""
    pat = re.compile(rf"{re.escape(day)}_{ctype}_W(\d+)_p(\d+)\.mp4$")
    hits = [(int(m[1]), int(m[2]), p) for p in movie_dir.glob(f"{day}_{ctype}_W*_p*.mp4") if (m := pat.match(p.name))]
    return [p for _, _, p in sorted(hits)]


def full_day_plan(cat, fmc, one_type="both_columns", start="left"):
    """List of slides; each slide is a list of columns (cell type, [movies top to bottom]); ("", []) = empty column.
    Fields left of one cell type when the other runs out (FF's open choices A and C):
      one_type "both_columns": 4 per slide, column by column; "right_only": 2 per slide in its usual column.
      start "left" | "right": with both_columns, the column filled first."""
    slides = []
    while cat and fmc:
        slides.append([("CAT", cat[:2]), ("FMC", fmc[:2])])
        cat, fmc = cat[2:], fmc[2:]
    for ctype, rest in (("CAT", cat), ("FMC", fmc)):
        if one_type == "right_only":
            for i in range(0, len(rest), 2):
                col = (ctype, rest[i:i + 2])
                slides.append([col, ("", [])] if ctype == "CAT" else [("", []), col])
            continue
        for i in range(0, len(rest), 4):
            chunk = rest[i:i + 4]
            cols = [(ctype, chunk[j:j + 2]) for j in range(0, len(chunk), 2)]
            if start == "right":
                cols = [cols[1] if len(cols) > 1 else ("", []), cols[0]]
            slides.append(cols)
    return slides


def day_plan(movies_root, day, version, layout=None, wells=None, fovs=None):
    """wells (optional): keep only these wells, e.g. ["FMC_W6"] (the flagged-wells deck, FF 2026-11-23)."""
    layout = layout or {}
    movie_dir = Path(movies_root) / version / day
    by_type = {c: day_movies(movie_dir, day, c) for c in ("CAT", "FMC")}   # the file names' cell types
    if wells:
        by_type = {c: [p for p in v if any(p.name.startswith(f"{day}_{w}_p") for w in wells)]
                   for c, v in by_type.items()}
    if fovs:   # only these movie stems, e.g. a summary deck's example pair (FF 2026-12-03)
        by_type = {c: [p for p in v if p.stem in fovs] for c, v in by_type.items()}
        if sum(len(v) for v in by_type.values()) != len(fovs):
            sys.exit(f"STOP: days[].fovs: not every stem found in {movie_dir}: {fovs}")
    print(f"{movie_dir}: " + ", ".join(f"{c} {len(v)} movies" for c, v in by_type.items()))
    if PAIR_BY_POSITION:   # config columns: left well pNN beside right well pNN, two positions per slide
        pos = lambda p: int(re.search(r"_p(\d+)$", p.stem)[1])   # noqa: E731
        by_well = [{pos(p): p for v in by_type.values() for p in v if p.name.startswith(f"{day}_{w}_p")}
                   for w in COLUMNS]
        if set(by_well[0]) != set(by_well[1]):
            sys.exit(f"STOP: columns: the two wells have different positions: {sorted(by_well[0])} vs "
                     f"{sorted(by_well[1])}")
        ps = sorted(by_well[0])
        return [[(lab, [bw[q] for q in ps[i:i + 2]]) for lab, bw in zip(COLUMNS.values(), by_well)]
                for i in range(0, len(ps), 2)]
    return full_day_plan(by_type["CAT"], by_type["FMC"], layout.get("one_type", "both_columns"),
                         layout.get("start", "left"))


FIG_MARGIN = 9.0   # pt around a figure slide's image (left, right, bottom)
# Side layout (figure_slide side_text): figure at the left, SIDE_FIG_FRAC of the slide wide, title to bottom margin;
# a column SIDE_GAP right of it holds CAT / FMC, a description and a bold takeaway (FF 2026-12-02, relayed: "to the
# side. these plots take up like half the width. most them left - then put takeaways and dscriptions to the right").
SIDE_FIG_FRAC, SIDE_GAP, SIDE_PARA_GAP = 0.58, 18.0, 12.0
SIDE_PT_MAX, SIDE_PT_MIN = 18, 14   # column bullets: as large as fits, never below 14 pt (director 2026-12-02)
SIDE_NOTE_PT = 14   # the grey line under the bullets (director 2026-12-02: "one small gray line (14 pt)")
# side_text "pt": one bullet size for every plot slide (director 2026-12-02, FF: "use the space way better: larger font
# on the right"), "pt_max": the largest tried (up to 28); CAT / FMC at 4/3 of the bullet size (24 pt at 18 pt, as
# before). "p": one p text per right-hand panel, top to bottom, just right of the picture and centered on that panel
# (panels found from the figure's axis lines), "p_drop" pt under the bullets (director: at most 2); the column then
# starts right of the p texts (FF: "the p-vals should be separate - coming from actual plot."). "footer": one line in
# the movie slides' footer style (italic 14 pt) under the figure (FF: "ranksum at final timepoint should be a footer").
# Leftover column height widens the gaps between bullets, at most by one bullet size (director: "spread the content").
SIDE_P_GAP = 4.0          # picture edge to the p texts
SIDE_LABEL_SCALE = 24.0 / 18.0


def right_panels(png):
    """(x just right of the right axis lines, as a fraction of the figure's width; vertical centers of the figure's
    right-hand panels, as fractions of its height, top to bottom): the dark vertical runs longer than 20% of the
    height in the rightmost column that has one (the right axis lines)."""
    import numpy as np
    a = np.asarray(Image.open(png).convert("L")) < 80
    H, W = a.shape
    for x in range(W - 1, W // 2, -1):
        d = np.diff(np.r_[0, a[:, x].astype(int), 0])
        runs = [(s, e) for s, e in zip(np.where(d == 1)[0], np.where(d == -1)[0]) if e - s > 0.2 * H]
        if runs:
            return (x + 1) / W, [(s + e) / 2 / H for s, e in runs]
    sys.exit(f"STOP: {png}: no right axis line found")


LABEL_W_FRAC = 0.10   # each CAT / FMC label box, as a fraction of the picture width
LABEL_MIN_W = 62.0    # pt, at least: "FMC" 24 pt bold is 44.7 pt + 14.4 pt insets; a one-panel figure's 10% wraps it (2026-11-30)


LABEL_LIFT_MAX = 14.0   # pt a CAT / FMC box may start above its picture (check_figure_labels)
BAND_GAP = 24.0   # pt between the experiment text and CAT / FMC when labels_at is "band" (pictures with no empty
# top strip, the v2 all-experiments figures, director 2026-12-01: the line and CAT/FMC above the figure)
# labels_at "fit" (FF 2026-12-01, relayed: "make it just largge enough to that images do not need to shrink"): the
# picture keeps the size it has with no experiment line; the experiment line and CAT / FMC go in the gap between the
# title's letters and the figure's first ink. Measured on a 1600 px export of tgt_results_by_metric_away_rise_v3.pptx
# (2026-12-01): a one-line 32 pt title's letters end at FIT_TITLE_INK_BOTTOM; in a Calibri bold box anchored middle,
# letters span FIT_INK_UP x pt above the box center (ascenders of "Confocal"; capitals 0.281) to FIT_INK_DOWN x pt
# below it, and capitals are centered FIT_CAP_SHIFT x pt below the box center.
FIT_TITLE_INK_BOTTOM = 61.2   # letters without descenders (in the word's columns, v4 export); with descenders 66.0.
# Spacing is set from this line (figure-reviewer 2026-12-01: measured from the descenders the word sat ~2 pt low);
# descenders can reach 4.8 pt lower, which FIT_GAP (8 pt) still clears
FIT_INK_UP, FIT_INK_DOWN, FIT_CAP_SHIFT = 0.322, 0.347, 0.033
FIT_CAP_UP = 0.281   # capitals only (no ascender letters): their top above the box center, x pt; the baseline is
# FIT_INK_DOWN x pt below the center (no descenders in these words)
FIT_GAP = 8.0   # pt kept at least between letters (title / experiment line / figure ink) when a figure grows up into the
# gap; otherwise the experiment line sits in the middle of the gap (director 2026-12-01: "give the word even space")
FIT_DESC = 0.21   # descenders (p, g, y, comma) below the baseline, x pt (Calibri bold, conservative)
FIT_GROW_GAP = 10.4   # pt above and below the line when a figure grows (fit_grow): the title's descenders, 4.8 pt
# below FIT_TITLE_INK_BOTTOM, keep at least 5.6 pt (figure-reviewer 2026-12-01: per-well slides crowded at 8 pt)
TEXT_WORD_GAP = 16.7   # pt from the title's letters to a text slide's word line (details_slide), as on the EMCCD fit
# figure slides of TGT_results_2026.pptx
FIT_FULL_H = 411.1   # pt, a fit figure's height with a one-line note; a figure with a longer note grows upward toward it
EXP_H = 40.0   # pt band under the title for a figure slide's `experiment` label (24 pt bold, one line), e.g.
# "September 2026, Confocal"; the figure fits below it (FF 2026-12-01, relayed: "clearly label whether what is being
# plotted is emccd confocal etc")


def side_below_slide(title, png, ratio, top, title_box, side_text, label_types):
    """side_text with "below": the side layout's text under the figure instead of beside it (director 2026-12-06;
    FF: "Yes, on top", for the 14-well per-well plots). The figure on top, as large as fits (aspect kept, centered
    with its p texts, the CAT / FMC labels stacked to their right); under it the bullets in one box across the slide (below "pt",
    default 16, and "gap", default 6, as the overview's below_text); the p texts beside the right-hand panels and the
    footer at the bottom as in the side layout. Uses the side keys bullets, p, p_pt, footer, labels, lab_pt; the
    column keys (col_left, col_right, fig_w, fig_v, pt, pt_max, pt_min, gap) do not apply."""
    import fov_numbers as fn
    import numpy as np
    from PIL import ImageFont
    below = side_text["below"] if isinstance(side_text["below"], dict) else {}
    b_pt, b_gap = float(below.get("pt", 16)), float(below.get("gap", 6))
    if not side_text.get("all_regular", False):
        sys.exit(f"STOP: figure '{title}': side below needs all_regular (one bullet box)")
    p_texts = list(side_text.get("p", []))
    p_x, p_fracs = right_panels(png) if p_texts else (1.0, [])
    if len(p_fracs) != len(p_texts):
        sys.exit(f"STOP: figure '{title}': {len(p_texts)} p texts for {len(p_fracs)} right-hand panels")
    p_pt = float(side_text.get("p_pt", b_pt - 2))
    font_reg = ImageFont.truetype(FONT_FILE, 100)
    p_w = max((font_reg.getlength(ln) / 100 * p_pt for t in p_texts for ln in t.split("\n")), default=0.0)
    foot = side_text.get("footer", "")
    bottom = SLIDE_H - 3 - fn.DEF_PITCH - 3 if foot else SLIDE_H - FIG_MARGIN
    labels = side_text.get("labels", True)
    lab_pt = float(side_text.get("lab_pt", HEAD_PT))
    lw, lh = LABEL_MIN_W * lab_pt / HEAD_PT, HEAD_H * lab_pt / HEAD_PT
    lw = max(lw, max(ImageFont.truetype(FONT_FILE_BOLD, 100).getlength(t) / 100 * lab_pt for t in label_types)
             + 14.4 + 6.0)
    b_w = SLIDE_W - 2 * FIG_MARGIN
    bullets = list(side_text.get("bullets", []))
    b_items = ["• " + t for t in bullets]
    b_ind = bullet_indent_pt(b_pt)
    b_n = [wrapped_lines(SUBSCRIPT_RE.sub(lambda m: m.group()[:max(1, round(0.6 * len(m.group())))], t), b_pt,
                         b_w - b_ind, slack=1.05) for t in bullets]
    b_h = sum(b_n) * 1.22 * b_pt + b_gap * max(len(b_items) - 1, 0) + 7.2 if b_items else 0.0
    room_h = bottom - top - SIDE_PARA_GAP - b_h
    lab_w = SIDE_GAP + lw if labels else 0.0   # CAT over FMC, right of the figure and its p texts, top-aligned:
    w = min(room_h * ratio, b_w - lab_w)   # the side room a height-limited figure leaves (no label row under it)
    if p_texts:   # the p texts right of the axis line stay on the slide
        w = min(w, (b_w - lab_w - SIDE_P_GAP - p_w - 2.0) / p_x)
    h = w / ratio
    total_w = max(w, p_x * w + SIDE_P_GAP + p_w + 2.0) if p_texts else w
    pic_top = top + (room_h - h) / 2   # figure centered in its room, the text right under it
    left = (SLIDE_W - total_w - lab_w) / 2
    pic = PictureSpec(str(png), left, pic_top, w, h)
    boxes = [title_box]
    if labels:
        for k, ctype in enumerate(label_types):
            boxes.append(TextboxSpec(ctype, left + total_w + SIDE_GAP, pic_top + k * lh, lw, lh, lab_pt,
                                     color_rgb=COLOR_BGR[ctype], align="left", font_name=FONT))
    y = pic_top + h + SIDE_PARA_GAP
    if b_items:
        text = "\r".join(b_items)
        boxes.append(TextboxSpec(text, FIG_MARGIN, y, b_w, b_h, b_pt, bold=False, align="left", anchor="top",
                                 font_name=FONT, hanging_indent_pt=b_ind, space_after_pt=b_gap,
                                 subscripts=subscript_ranges(text), line_spacing_pt=1.22 * b_pt))
    if p_texts:
        p_left = pic.left_pt + p_x * w + SIDE_P_GAP
        grey = np.asarray(Image.open(png).convert("L"))
        sx = grey.shape[1] / w
        for t, f in zip(p_texts, p_fracs):   # as the side layout: in the figure's white margin, never on its ink
            ph = 1.2 * p_pt * (t.count("\n") + 1)
            top_p = pic.top_pt + f * h - ph / 2
            x0, x1 = (p_left - pic.left_pt) * sx, (min(p_left + p_w + 2.0, pic.left_pt + w) - pic.left_pt) * sx
            under = grey[int((top_p - pic.top_pt) * sx):int((top_p + ph - pic.top_pt) * sx) + 1, int(x0):int(x1) + 1]
            if under.size and under.min() < 245:
                sys.exit(f"STOP: figure '{title}': p text {t!r} would cover the figure's ink")
            boxes.append(fn.box(t, p_left, top_p, p_w + 2.0, ph, p_pt, "left", pitch=1.2 * p_pt))
    if foot:
        if wrapped_lines(foot, fn.DEF_PT, SLIDE_W - 16, insets_pt=0.0, slack=1.0) > 1:
            sys.exit(f"STOP: figure '{title}': the footer does not fit one line at {fn.DEF_PT:g} pt")
        boxes.append(fn.box(foot, 8, SLIDE_H - 3 - fn.DEF_PITCH, SLIDE_W - 16, fn.DEF_PITCH, fn.DEF_PT, "center",
                            italic=True, anchor="bottom", subs=subscript_ranges(foot)))
    print(f"  '{title}': side text below, figure {w:.1f} x {h:.1f} pt, bullets {b_pt:g} pt, "
          f"{', '.join(str(n) for n in b_n)} lines, {bottom - y - b_h:.0f} pt left under them")
    return SlideSpec(boxes, [], [pic])


def figure_slide(title, png, title_pt=TITLE_PT, labels_at=None, note="", label_types=CELL_TYPES, experiment="",
                 experiment_pt=HEAD_PT, label_pt=HEAD_PT, title_raise=0.0, note_beside=False, fit_grow=False,
                 side_text=None, footer=None, takeaway="", takeaway_pt=None, below_text=None):
    """A metric figure slide: the details slides' centered title band, then one figure as large as fits below it
    (aspect kept, centered) (FF 2026-11-22, relayed: "One figure per slide, as large as fits"). labels_at (x, y):
    "CAT" and "FMC" text boxes side by side, as the movie slides' headers (24 pt bold, same colors), their left edge
    and top at these fractions of the picture (FF 2026-11-23: legend "in colored text in ppt not part of figure").
    note: one line in the reference deck's caption box (18 pt grey, right-aligned, bottom); the picture then fits
    above the box, so the two never overlap (FF 2026-11-23, relayed). A list of lines (the low/high slides' second
    line, FF 2026-11-23 "ok on 5 and 6") grows the box upward one caption height per extra line; a line that would
    wrap stops the build. label_types: the cell types labeled, left to right (a figure with only FMC lines: [FMC]).
    experiment_pt / label_pt: sizes of the experiment line and the CAT / FMC boxes (default 24 pt); their boxes grow
    with them (FF 2026-12-01, relayed: "EMCCD needs to be much larger/more prominent. CAT/FMC legend can be a bit
    larger.").
    title_raise: pt the title's letters sit higher (its middle-anchored box ends 2 x title_raise pt sooner; FF
    2026-12-01, relayed: "titles should be moved slightly higher in each slide"). labels_at "fit": see FIT_* above.
    note_beside: the note lines go, word wrapped, in a column right of the picture, bottom-aligned, and the picture
    is laid out as with a one-line note (director 2026-12-01, for the confocal low/high slides under the 14 px floor).
    fit_grow: a fit figure shorter than FIT_FULL_H (longer note) grows upward into the gap (director 2026-12-01: the
    EMCCD low/high slides, for the 14 px floor).
    side_text {"bullets": [...], "note": ...}: side layout (SIDE_* above); no note, experiment or labels_at.
    footer: 2 or 3 lines in the movie slides' footer style (14 pt italic, one line each), the figure fits above it
    (the spot-detection decks, the director 2026-12-02); no note or side_text.
    takeaway: with footer, the footer lines left-aligned at the bottom left and this bold text (takeaway_pt) to their
    right, word-wrapped; with side_text, a bold paragraph under the bullets (FF 2026-12-02, relayed).
    below_text {"bullets": [...], "pt": 20, "gap": 10}: the figure across the full slide width, the bullets in one box
    under it (FF 2026-12-04, relayed, for a wide two-panel overview: "Full width, bullets below"); no note, side_text,
    footer, experiment or labels."""
    takeaway_pt = float(takeaway_pt or TAKEAWAY_PT)
    if below_text and (note or side_text or footer or experiment or labels_at or takeaway):
        sys.exit(f"STOP: figure '{title}': below_text goes without note, side_text, footer, experiment, labels, takeaway")
    if footer and (note or side_text):
        sys.exit(f"STOP: figure '{title}': footer goes without note and side_text")
    if side_text and (note or experiment or labels_at):
        sys.exit(f"STOP: figure '{title}': side_text goes without note, experiment and labels_at")
    lines = [note] if isinstance(note, str) else list(note)
    lines = [ln for ln in lines if ln]
    for ln in ([] if note_beside else lines):   # beside the picture the column word-wraps (checked below)
        if wrapped_lines(ln, CAP_PT, DT_W) > 1:
            sys.exit(f"STOP: note line wraps at {CAP_PT:g} pt: {ln!r}")
    side_lines, lines = (lines, []) if note_beside else ([], lines)
    note_top = CAP_TOP - CAP_H * (len(lines) - 1)
    if not label_types or any(t not in CELL_TYPES for t in label_types):
        sys.exit(f"STOP: figure '{title}': label_types {label_types!r} must be some of {CELL_TYPES}")
    png = Path(png)
    if not png.is_file():
        sys.exit(f"STOP: figure {png} not found")
    with Image.open(png) as im:
        ratio = im.width / im.height
    top = DT_TITLE_TOP + DT_TITLE_H
    if experiment and wrapped_lines(experiment, experiment_pt, DT_W) > 1:
        sys.exit(f"STOP: experiment label wraps at {experiment_pt:g} pt: {experiment!r}")
    fit = labels_at == "fit"
    exp_h = EXP_H * experiment_pt / HEAD_PT   # 40 pt band at 24 pt, in proportion above it
    exp_box = TextboxSpec(experiment, DT_LEFT, top, DT_W, exp_h, experiment_pt, align="center", anchor="middle",
                          font_name=FONT) if experiment and not fit else None
    top += exp_h if experiment and not fit else 0.0
    bottom = note_top if lines else (CAP_TOP if side_lines else SLIDE_H - FIG_MARGIN)
    foot_box = None
    if footer:
        import fov_numbers as fn
        def_text, def_subs = fn.definition_text(list(footer))
        def_h = fn.DEF_PITCH * len(footer)
        foot_box = fn.box(def_text, 8, SLIDE_H - def_h - 3, SLIDE_W - 16, def_h, fn.DEF_PT, "center",
                          pitch=fn.DEF_PITCH, anchor="bottom", subs=def_subs, italic=True)
        band_h = def_h
        if takeaway:   # footer lines at the bottom left, the takeaway to their right, both centered in one band
            from PIL import ImageFont
            ital = ImageFont.truetype(str(Path(FONT_FILE).with_name("calibrii.ttf")), 100)
            plain = [SUBSCRIPT_RE.sub(lambda m: m.group()[:max(1, round(0.6 * len(m.group())))], ln) for ln in footer]
            foot_w = max(ital.getlength(ln) / 100 * fn.DEF_PT for ln in plain) * 1.03 + 2.0
            tx = 8 + foot_w + TAKEAWAY_GAP
            tw = SLIDE_W - 8 - tx
            n_t = takeaway_lines(takeaway, takeaway_pt, tw)
            band_h = max(def_h, n_t * 1.2 * takeaway_pt)
            foot_box = fn.box(def_text, 8, SLIDE_H - 3 - band_h, foot_w, band_h, fn.DEF_PT, "left",
                              pitch=fn.DEF_PITCH, anchor="middle", subs=def_subs, italic=True)
            take_box = takeaway_box(takeaway, tx, SLIDE_H - 3 - band_h, tw, band_h, takeaway_pt)
            print(f"  '{title}': footer {foot_w:.0f} pt wide at the left, takeaway {tw:.0f} pt wide, {n_t} line(s) at "
                  f"{takeaway_pt:g} pt")
        bottom = SLIDE_H - band_h - 3 - FIG_MARGIN
    room_w, room_h = SLIDE_W - 2 * FIG_MARGIN, bottom - top
    title_box = TextboxSpec(title, DT_LEFT, DT_TITLE_TOP, DT_W, DT_TITLE_H - 2 * title_raise, title_pt, align="center",
                            anchor="middle", font_name=FONT, subscripts=subscript_ranges(title))   # "Iaway" (FF 2026-12-02)
    boxes = [title_box] + ([exp_box] if exp_box else []) + ([foot_box] if foot_box else [])
    if takeaway and not (footer or side_text):
        sys.exit(f"STOP: figure '{title}': takeaway goes with footer or side_text")
    if takeaway and footer:
        boxes.append(take_box)
    title_ink = FIT_TITLE_INK_BOTTOM - title_raise
    if fit:
        if not experiment or wrapped_lines(title, title_pt, DT_W) > 1:
            sys.exit(f"STOP: figure '{title}': labels_at 'fit' needs an experiment line and a one-line title")
        import numpy as np
        with Image.open(png) as im:
            ink = np.array(im.convert("L")) < 245
        ink_frac = np.argmax(ink.any(axis=1)) / ink.shape[0]   # figure's first ink row, fraction of its height
        up = FIT_INK_UP if any(ch in "bdfhklt" for ch in experiment) else FIT_CAP_UP
        down = FIT_INK_DOWN + (FIT_DESC if any(ch in "gjpqy," for ch in experiment) else 0.0)
        word_h = (up + down) * experiment_pt
        if fit_grow and room_h < FIT_FULL_H:   # grow upward toward FIT_FULL_H, FIT_GROW_GAP around the line
            top_min = (title_ink + 2 * FIT_GROW_GAP + word_h - ink_frac * bottom) / (1 - ink_frac)
            top = min(top, max(top_min, bottom - FIT_FULL_H))
            room_h = bottom - top
    if side_text and side_text.get("below"):   # text under the figure (side_below_slide)
        return side_below_slide(title, png, ratio, top, title_box, side_text, label_types)
    if side_text:
        import fov_numbers as fn
        foot = side_text.get("footer", "")
        foot_top = SLIDE_H - 3 - fn.DEF_PITCH
        room_w, room_h = SIDE_FIG_FRAC * SLIDE_W, (foot_top - 3 if foot else SLIDE_H - FIG_MARGIN) - top
        if side_text.get("fig_w"):   # pt cap on the figure's width: a short figure at the same scale as its
            room_w = min(room_w, float(side_text["fig_w"]))   # taller siblings (same pixel width), 2026-12-02
    if below_text:   # bullets under the figure: their height comes off the figure's room
        b_pt, b_gap = float(below_text.get("pt", 20)), float(below_text.get("gap", SIDE_PARA_GAP))
        b_items = ["• " + t for t in below_text["bullets"]]
        b_ind = bullet_indent_pt(b_pt)
        b_w = SLIDE_W - 2 * FIG_MARGIN
        b_n = [wrapped_lines(SUBSCRIPT_RE.sub(lambda m: m.group()[:max(1, round(0.6 * len(m.group())))], t), b_pt,
                             b_w - b_ind) for t in below_text["bullets"]]
        b_h = sum(b_n) * 1.22 * b_pt + b_gap * (len(b_items) - 1) + 7.2
        room_h -= b_h + SIDE_PARA_GAP
    w = min(room_w, room_h * ratio)
    h = w / ratio
    pic = PictureSpec(str(png), FIG_MARGIN if side_text else (SLIDE_W - w) / 2, top + (room_h - h) / 2, w, h)
    if fit:   # experiment line in the middle of the gap between the title's letters and the figure's first ink
        fig_ink = pic.top_pt + ink_frac * h
        gap = (fig_ink - title_ink - word_h) / 2
        print(f"  '{title}' / {experiment}: figure {w:.1f} x {h:.1f} pt; {gap:.1f} pt above and below the "
              f"{experiment_pt:g} pt line (fits up to {(fig_ink - title_ink - 2 * FIT_GAP) / (up + down):.1f} pt)")
        if gap < FIT_GAP - 0.01:
            sys.exit(f"STOP: experiment_pt {experiment_pt:g} leaves {gap:.1f} pt (< {FIT_GAP:g}) around the line")
        c = title_ink + gap + up * experiment_pt   # box center: letters' top at title_ink + gap
        eh = 1.6 * experiment_pt
        boxes.append(TextboxSpec(experiment, DT_LEFT, c - eh / 2, DT_W, eh, experiment_pt, align="center",
                                 anchor="middle", font_name=FONT))
        from PIL import ImageFont
        text_w = ImageFont.truetype(FONT_FILE_BOLD, 1000).getlength(experiment) / 1000 * experiment_pt
        lw = 14.4 + (LABEL_MIN_W - 14.4) * label_pt / HEAD_PT
        lc = c + FIT_INK_DOWN * (experiment_pt - label_pt)   # CAT / FMC baseline on the experiment line's baseline
        lh = 1.2 * label_pt
        x0 = SLIDE_W / 2 + text_w / 2 + BAND_GAP * experiment_pt / 44.0
        for k, ctype in enumerate(label_types):
            boxes.append(TextboxSpec(ctype, x0 + k * lw, lc - lh / 2, lw, lh, label_pt, color_rgb=COLOR_BGR[ctype],
                                     anchor="middle", font_name=FONT))
    elif labels_at:
        grow = label_pt / HEAD_PT   # box width floor and height in proportion to the 24 pt ones
        floor_w = LABEL_MIN_W if grow == 1 else 14.4 + (LABEL_MIN_W - 14.4) * grow   # exact at 24 pt (slide hashes)
        lw = max(LABEL_W_FRAC * w, floor_w)
        lh = HEAD_H * grow
        if labels_at == "band":   # in the experiment band, BAND_GAP right of the experiment text, centered on it
            if not experiment:
                sys.exit(f"STOP: figure '{title}': labels_at 'band' needs an experiment line")
            from PIL import ImageFont
            text_w = ImageFont.truetype(FONT_FILE_BOLD, 1000).getlength(experiment) / 1000 * experiment_pt
            x0, y0 = SLIDE_W / 2 + text_w / 2 + BAND_GAP, top - exp_h + (exp_h - lh) / 2
        else:
            x0, y0 = pic.left_pt + labels_at[0] * w, pic.top_pt + labels_at[1] * h
        for k, ctype in enumerate(label_types):
            boxes.append(TextboxSpec(ctype, x0 + k * lw, y0, lw, lh, label_pt, color_rgb=COLOR_BGR[ctype],
                                     font_name=FONT))
    if lines:
        boxes.append(TextboxSpec("\r".join(lines), DT_LEFT, note_top, DT_W, CAP_H * len(lines), CAP_PT, bold=False,
                                 align="right", color_rgb=GREY_BGR, font_name=FONT))
    if side_lines:   # column right of the picture, bottom-aligned with the usual note box
        x = pic.left_pt + w + 18.0
        if SLIDE_W - FIG_MARGIN - x < 150:
            sys.exit(f"STOP: figure '{title}': no room beside the picture for the note")
        n_wrapped = sum(wrapped_lines(ln, CAP_PT, SLIDE_W - FIG_MARGIN - x) for ln in side_lines)
        if n_wrapped * CAP_H > h:
            sys.exit(f"STOP: figure '{title}': the note beside the picture needs {n_wrapped} lines "
                     f"({n_wrapped * CAP_H:.0f} pt), taller than the picture ({h:.0f} pt)")
        boxes.append(TextboxSpec("\r".join(side_lines), x, pic.top_pt, SLIDE_W - FIG_MARGIN - x,
                                 h, CAP_PT, bold=False, align="left", anchor="bottom",   # ends at the figure's bottom
                                 color_rgb=GREY_BGR, font_name=FONT))
    if below_text:
        text = "\r".join(b_items)
        b_top = pic.top_pt + h + SIDE_PARA_GAP
        boxes.append(TextboxSpec(text, FIG_MARGIN, b_top, b_w, b_h, b_pt, bold=False, align="left", anchor="top",
                                 font_name=FONT, hanging_indent_pt=b_ind, space_after_pt=b_gap,
                                 subscripts=subscript_ranges(text), line_spacing_pt=1.22 * b_pt))
        print(f"  '{title}': below layout, figure {w:.1f} x {h:.1f} pt, bullets {b_pt:g} pt, "
              f"{', '.join(str(n) for n in b_n)} lines, {SLIDE_H - FIG_MARGIN - b_top - b_h:.0f} pt left under them")
    if side_text:   # CAT / FMC, then bullets (first regular unless all_regular, the rest bold), p texts, footer
        # labels: false drops CAT / FMC; the column starts SIDE_GAP right of the picture (or of the p texts)
        from PIL import ImageFont
        font_reg = ImageFont.truetype(FONT_FILE, 100)
        bullets = list(side_text.get("bullets", []))
        all_regular = bool(side_text.get("all_regular", False))
        p_texts = list(side_text.get("p", []))
        p_x, p_fracs = right_panels(png) if p_texts else (1.0, [])
        if len(p_fracs) != len(p_texts):
            sys.exit(f"STOP: figure '{title}': {len(p_texts)} p texts for {len(p_fracs)} right-hand panels")
        if side_text.get("note"):
            sys.exit(f"STOP: figure '{title}': side note dropped (the p values go beside the panels)")
        labels = side_text.get("labels", True)
        # fig_v (a short figure, e.g. a one-row plot; the director 2026-12-02): "top" puts the figure at the top of the
        # room, "center" centers the figure and the text block together; either way the bullets may use the room's
        # whole height. Without it the figure is centered and the bullets end by the figure's bottom.
        fig_v = side_text.get("fig_v")
        if fig_v not in (None, "top", "center"):
            sys.exit(f"STOP: figure '{title}': fig_v {fig_v!r} must be top or center")
        from dataclasses import replace as _replace
        if fig_v:
            pic = _replace(pic, top_pt=top)
        col_bottom = top + room_h if fig_v else pic.top_pt + h

        def n_lines(t, pt, bold, width):   # a subscript ("away" of Iaway) measured at about 60% of its letters
            t = SUBSCRIPT_RE.sub(lambda m: m.group()[:max(1, round(0.6 * len(m.group())))], t)
            return wrapped_lines(t, pt, width, font_path=FONT_FILE_BOLD if bold else FONT_FILE,
                                 slack=1.0 if "pt" in side_text else 1.05)   # auto size: 5% spare;
            # PowerPoint wrapped earlier than the estimate at slack 1.0 (figure review 2026-12-02, text ran onto the footer)

        pt_min = int(side_text.get("pt_min", SIDE_PT_MIN))   # the director 2026-12-02: never below 15 on the summary decks
        pts = [int(side_text["pt"])] if "pt" in side_text else range(int(side_text.get("pt_max", SIDE_PT_MAX)),
                                                                        pt_min - 1, -1)
        for pt in pts:
            p_pt = float(side_text["p_pt"]) if "p_pt" in side_text else pt - float(side_text.get("p_drop", 2))   # p_pt:
            # a fixed p size, apart from the bullet size (per-slide bullet sizes, 2026-12-02)
            p_w = max((font_reg.getlength(ln) / 100 * p_pt for s in p_texts for ln in s.split("\n")), default=0.0)
            p_left = pic.left_pt + p_x * w + SIDE_P_GAP   # in the figure's white right margin, next to the axis line
            col_x = max(pic.left_pt + w, p_left + p_w) + SIDE_GAP if p_texts else pic.left_pt + w + SIDE_GAP
            if side_text.get("col_left") is not None:   # one column edge on every plot slide (the director 2026-12-02,
                if float(side_text["col_left"]) < col_x - 0.01:   # review fix J); never over the figure or p texts
                    sys.exit(f"STOP: figure '{title}': col_left {side_text['col_left']} is left of the figure / p "
                             f"texts' edge ({col_x:.1f} pt)")
                col_x = float(side_text["col_left"])
            col_w = float(side_text.get("col_right", SLIDE_W - FIG_MARGIN)) - col_x
            fixed_lab = labels and "lab_pt" in side_text   # lab_pt: one CAT / FMC size, at the room's top, on every plot
            lab_pt = float(side_text["lab_pt"]) if fixed_lab else pt * SIDE_LABEL_SCALE   # slide (director 2026-12-02)
            lw, lh = LABEL_MIN_W * lab_pt / HEAD_PT, HEAD_H * lab_pt / HEAD_PT
            lw = max(lw, max(ImageFont.truetype(FONT_FILE_BOLD, 100).getlength(t) / 100 * lab_pt for t in label_types)
                     + 14.4 + 6.0)   # never narrower than its word + the box's fixed inner margins ("FMC" wrapped, 2026-12-02)
            y0 = (top if fixed_lab else pic.top_pt) + (lh + SIDE_PARA_GAP if labels else 0.0)
            items = []   # (text, bold, lines, height, hanging indent)
            for k, t in enumerate(bullets):
                bold = k > 0 and not all_regular
                ind = bullet_indent_pt(pt, font_path=FONT_FILE_BOLD if bold else FONT_FILE)
                n = n_lines(t, pt, bold, col_w - ind)
                items.append(("• " + t, bold, n, n * 1.22 * pt + 7.2, ind))
            take_h = 0.0
            if takeaway:   # bold, no bullet mark, under the bullets, at the bullets' size
                n_t = n_lines(takeaway, pt, True, col_w)
                take_h = n_t * 1.22 * pt + 7.2
            need = sum(it[3] for it in items) + float(side_text.get("gap", SIDE_PARA_GAP)) * max(len(items) - 1, 0)
            bullets_need = need
            need += (take_h + float(side_text.get("gap", SIDE_PARA_GAP))) if takeaway else 0.0
            if col_w > 0 and y0 + need <= col_bottom:
                break
        else:
            sys.exit(f"STOP: figure '{title}': the side text does not fit the column at "
                     f"{'pt ' + str(side_text['pt']) if 'pt' in side_text else str(pt_min) + ' pt'} (needs {need:.0f} pt "
                     f"from y {y0:.0f}, room to {col_bottom:.0f}: {y0 + need - col_bottom:.0f} pt short; column {col_w:.0f} pt "
                     f"wide; figure {w:.0f} x {h:.0f} pt)")
        col_top = top if fixed_lab else pic.top_pt
        if fig_v == "center" and fixed_lab:   # labels stay at the top; the bullets centered in the room under them,
            y0 += (top + room_h - y0 - need) / 2   # the figure centered in the room
            pic = _replace(pic, top_pt=top + (room_h - h) / 2)
            col_bottom = top + room_h
        elif fig_v == "center":   # figure and text block centered together in the room
            block_h = max(h, y0 - pic.top_pt + need)
            col_top = top + (room_h - block_h) / 2
            y0 += col_top - pic.top_pt
            pic = _replace(pic, top_pt=col_top + (block_h - h) / 2)
            col_bottom = col_top + block_h
        spare = (pic.top_pt + h if not fig_v else col_bottom) - y0 - need
        gap = SIDE_PARA_GAP + (min(spare / (len(items) - 1), pt) if len(items) > 1 else 0.0)
        if side_text.get("gap") is not None:   # one fixed bullet gap on every plot slide (review fix J)
            gap = float(side_text["gap"])
        wraps = [f"bullet {k + 1} ({it[2]} lines)" for k, it in enumerate(items) if it[2] > 1]
        print(f"  '{title}': side layout, figure {w:.1f} x {h:.1f} pt, column {col_w:.1f} pt wide, bullets {pt} pt, "
              f"gap {gap:.1f} pt, {spare - (gap - SIDE_PARA_GAP) * max(len(items) - 1, 0):.0f} pt left under them"
              + (f"; wraps: {', '.join(wraps)}" if wraps else ""))
        if labels:
            for k, ctype in enumerate(label_types):
                boxes.append(TextboxSpec(ctype, col_x + k * lw, col_top, lw, lh, lab_pt,
                                         color_rgb=COLOR_BGR[ctype], align="left", font_name=FONT))
        y = y0
        if all_regular:   # one box, the bullets as paragraphs with one fixed gap: PowerPoint lays the lines out, so the
            text = "\r".join(it[0] for it in items)   # gaps stay even (review 2026-12-02: blank gaps, text on the footer)
            boxes.append(TextboxSpec(text, col_x, y0, col_w, bullets_need if takeaway else max(col_bottom - y0, need),
                                     pt, bold=False, align="left",
                                     anchor="top", font_name=FONT, hanging_indent_pt=items[0][4], space_after_pt=gap,
                                     subscripts=subscript_ranges(text), line_spacing_pt=1.22 * pt))
            items = []
        for t, bold, n, hh, ind in items:
            boxes.append(TextboxSpec(t, col_x, y, col_w, hh, pt, bold=bold, align="left", anchor="top", font_name=FONT,
                                     hanging_indent_pt=ind, subscripts=subscript_ranges(t) or None,   # "Iaway"
                                     line_spacing_pt=1.22 * pt))   # exact pitch: a subscript line no taller (review 2026-12-02)
            y += hh + gap
        if takeaway:
            ty = y0 + bullets_need + gap
            boxes.append(TextboxSpec(takeaway, col_x, ty, col_w, take_h, pt, bold=True, align="left", anchor="top",
                                     font_name=FONT, line_spacing_pt=1.22 * pt))
        import fov_numbers as fn
        if p_texts:
            import numpy as np
            grey = np.asarray(Image.open(png).convert("L"))
            sx = grey.shape[1] / w
        for s, f in zip(p_texts, p_fracs):   # dark, regular, no inner margins, centered on its panel
            ph = 1.2 * p_pt * (s.count("\n") + 1)   # a p text may hold several lines ("Sep 24: p = ...")
            top_p = pic.top_pt + f * h - ph / 2
            x0, x1 = (p_left - pic.left_pt) * sx, (min(p_left + p_w + 2.0, pic.left_pt + w) - pic.left_pt) * sx
            under = grey[int((top_p - pic.top_pt) * sx):int((top_p + ph - pic.top_pt) * sx) + 1, int(x0):int(x1) + 1]
            if under.size and under.min() < 245:   # the text may sit in the figure's white margin, never on its ink
                sys.exit(f"STOP: figure '{title}': p text {s!r} would cover the figure's ink")
            boxes.append(fn.box(s, p_left, top_p, p_w + 2.0, ph, p_pt, "left", pitch=1.2 * p_pt))
        foot = side_text.get("footer", "")
        if foot:
            if wrapped_lines(foot, fn.DEF_PT, SLIDE_W - 16, insets_pt=0.0, slack=1.0) > 1:
                sys.exit(f"STOP: figure '{title}': the footer does not fit one line at {fn.DEF_PT:g} pt")
            boxes.append(fn.box(foot, 8, SLIDE_H - 3 - fn.DEF_PITCH, SLIDE_W - 16, fn.DEF_PITCH, fn.DEF_PT, "center",
                                italic=True, anchor="bottom", subs=subscript_ranges(foot)))
    return SlideSpec(boxes, [], [pic])


PAIR_FIG_GAP = 24.0   # pt between the two pictures of an example slide
PAIR_LABEL_H = 38.0   # pt for its labels: PowerPoint grows a 32 pt box to 36.4 pt for one 24 pt line (2026-11-24)


def example_pair_slide(title, pics, note, title_pt=TITLE_PT, title_raise=0.0):
    """An example slide (peak-to-mean, director 2026-11-24): two figures side by side at the same physical scale (one
    pt-per-pixel factor for both, so their widths keep the ratio of their pixel widths, aspect kept), as large as fits
    between the title band and the note; a colored label over each (the movie headers' 24 pt bold, CAT / FMC color).
    pics: [{png, label, ctype}, {...}]. note: lines in the figure slides' grey caption box, growing upward one caption
    height per line; a line that would wrap stops the build. title_raise: as figure_slide (title only; the figures,
    labels and note keep their place)."""
    lines = [note] if isinstance(note, str) else [ln for ln in note if ln]
    for ln in lines:
        if wrapped_lines(ln, CAP_PT, DT_W) > 1:
            sys.exit(f"STOP: note line wraps at {CAP_PT:g} pt: {ln!r}")
    if len(pics) != 2:
        sys.exit(f"STOP: example slide '{title}' needs 2 figures, has {len(pics)}")
    sizes = []
    for p in pics:
        if not Path(p["png"]).is_file():
            sys.exit(f"STOP: figure {p['png']} not found")
        if p["ctype"] not in CELL_TYPES:
            sys.exit(f"STOP: example slide '{title}': ctype {p['ctype']!r} is not one of {CELL_TYPES}")
        with Image.open(p["png"]) as im:
            sizes.append(im.size)
    note_top = CAP_TOP - CAP_H * (len(lines) - 1) if lines else SLIDE_H - FIG_MARGIN
    top = DT_TITLE_TOP + DT_TITLE_H
    room_w, room_h = SLIDE_W - 2 * FIG_MARGIN - PAIR_FIG_GAP, note_top - top - PAIR_LABEL_H
    scale = min(room_w / sum(w for w, _ in sizes), room_h / max(h for _, h in sizes))   # pt per pixel, both figures
    widths = [w * scale for w, _ in sizes]
    left = (SLIDE_W - sum(widths) - PAIR_FIG_GAP) / 2
    boxes = [TextboxSpec(title, DT_LEFT, DT_TITLE_TOP, DT_W, DT_TITLE_H - 2 * title_raise, title_pt, align="center",
                         anchor="middle", font_name=FONT)]
    pictures = []
    for p, (w_px, h_px), w in zip(pics, sizes, widths):
        pictures.append(PictureSpec(str(p["png"]), left, top + PAIR_LABEL_H, w, h_px * scale))
        boxes.append(TextboxSpec(p["label"], left, top, w, PAIR_LABEL_H, HEAD_PT, align="center",
                                 color_rgb=COLOR_BGR[p["ctype"]], font_name=FONT))
        left += w + PAIR_FIG_GAP
    if lines:
        boxes.append(TextboxSpec("\r".join(lines), DT_LEFT, note_top, DT_W, CAP_H * len(lines), CAP_PT, bold=False,
                                 align="right", color_rgb=GREY_BGR, font_name=FONT))
    return SlideSpec(boxes, [], pictures)


def check_example_pair_slide(prs, i, pics):
    """The example slide at 0-based index i: two pictures, same pt per pixel (within 0.5%), side by side, not
    overlapping each other, the labels or the note; each label above its picture, its text and color as configured.
    One line per problem."""
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    shapes = list(prs.slides[i].shapes)
    ps = sorted([s for s in shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE], key=lambda s: s.left)
    if len(ps) != 2:
        return [f"slide {i + 1}: {len(ps)} pictures, expected 2"]
    problems = [f"slide {i + 1}: the picture under '{p['label']}' is not {Path(p['png']).name}"
                for s, p in zip(ps, pics) if s.image.blob != Path(p["png"]).read_bytes()]
    px = [s.image.size for s in ps]   # the embedded images' pixel sizes
    sx =[s.width / w for s, (w, _) in zip(ps, px)] + [s.height / h for s, (_, h) in zip(ps, px)]
    if max(sx) / min(sx) > 1.005:
        problems.append(f"slide {i + 1}: pictures not at one scale (EMU per pixel {[round(x) for x in sx]})")
    if ps[0].left + ps[0].width > ps[1].left:
        problems.append(f"slide {i + 1}: the two pictures overlap")
    for s, p in zip(ps, pics):
        hits = [b for b in shapes if b.has_text_frame and b.text_frame.text == p["label"]]
        if len(hits) != 1:
            problems.append(f"slide {i + 1}: {len(hits)} '{p['label']}' boxes, expected 1")
            continue
        b, want = hits[0], COLOR_BGR[p["ctype"]]
        rgb = b.text_frame.paragraphs[0].runs[0].font.color.rgb
        if (rgb[2] << 16 | rgb[1] << 8 | rgb[0]) != want or b.top + b.height > s.top or b.left < s.left - 1 or \
                b.left + b.width > s.left + s.width + 1:
            problems.append(f"slide {i + 1}: label '{p['label']}' not above its picture in its color")
    for b in shapes:
        if b.has_text_frame and b.top > ps[0].top and any(b.top < s.top + s.height for s in ps):
            problems.append(f"slide {i + 1}: note '{b.text_frame.text[:30]}' overlaps a picture")
    return problems


GRID_LABEL_H, GRID_LABEL_PT = 30.0, 20.0   # a group label over its pictures ("April 2026"), bold, centered
GRID_GAP, GRID_GROUP_GAP, GRID_ROW_GAP = 12.0, 30.0, 8.0   # pt between pictures, between groups, between rows


def grid_slide(title, header, rows, note="", key=CELL_TYPES, title_pt=TITLE_PT):
    """Several figures on one slide (FF 2026-12-01, relayed: "we should show more plots in one slide. ibe one slide can
    have all confocal, one all emccd? if that fits"): the figure slides' title band, then `header` (e.g. "EMCCD") in
    the experiment line with a CAT / FMC color key at its right, then rows of groups; each group is a label (e.g.
    "April 2026") over its pictures side by side. Every picture at one pt-per-pixel scale (as example_pair_slide), as
    large as fits; never pooled, each picture is its own figure. rows: [[{label, pngs: [...]}, ...], ...].
    note: lines in the grey caption box, as figure_slide. Prints the pictures' size as a share of their printed size
    (300 dpi), so the figure text size can be read off."""
    lines = [note] if isinstance(note, str) else [ln for ln in note if ln]
    lines = [ln for ln in lines if ln]
    for ln in lines:
        if wrapped_lines(ln, CAP_PT, DT_W) > 1:
            sys.exit(f"STOP: note line wraps at {CAP_PT:g} pt: {ln!r}")
    for t in key:
        if t not in CELL_TYPES:
            sys.exit(f"STOP: grid slide '{title}': key {t!r} is not one of {CELL_TYPES}")
    sizes = {}
    for row in rows:
        for g in row:
            for p in g["pngs"]:
                if not Path(p).is_file():
                    sys.exit(f"STOP: figure {p} not found")
                with Image.open(p) as im:
                    sizes[p] = im.size
    note_top = CAP_TOP - CAP_H * (len(lines) - 1) if lines else SLIDE_H - FIG_MARGIN
    top = DT_TITLE_TOP + DT_TITLE_H + EXP_H
    room_w = SLIDE_W - 2 * FIG_MARGIN
    room_h = note_top - top - len(rows) * GRID_LABEL_H - (len(rows) - 1) * GRID_ROW_GAP

    def gaps(row):
        return sum((len(g["pngs"]) - 1) * GRID_GAP for g in row) + (len(row) - 1) * GRID_GROUP_GAP

    scale = min(min((room_w - gaps(row)) / sum(sizes[p][0] for g in row for p in g["pngs"]) for row in rows),
                room_h / sum(max(sizes[p][1] for g in row for p in g["pngs"]) for row in rows))   # pt per pixel
    print(f"grid slide '{header}': pictures at {scale / (72 / 300):.0%} of their printed size (300 dpi)")
    boxes = [TextboxSpec(title, DT_LEFT, DT_TITLE_TOP, DT_W, DT_TITLE_H, title_pt, align="center", anchor="middle",
                         font_name=FONT),
             TextboxSpec(header, DT_LEFT, DT_TITLE_TOP + DT_TITLE_H, DT_W, EXP_H, HEAD_PT, align="center",
                         anchor="middle", font_name=FONT)]
    for k, t in enumerate(key):   # the color key, right end of the header line
        boxes.append(TextboxSpec(t, SLIDE_W - FIG_MARGIN - (len(key) - k) * LABEL_MIN_W, DT_TITLE_TOP + DT_TITLE_H,
                                 LABEL_MIN_W, EXP_H, HEAD_PT, color_rgb=COLOR_BGR[t], anchor="middle",
                                 font_name=FONT))
    block_h = sum(max(sizes[p][1] for g in row for p in g["pngs"]) * scale for row in rows) + \
        len(rows) * GRID_LABEL_H + (len(rows) - 1) * GRID_ROW_GAP
    y = top + (note_top - top - block_h) / 2
    pictures = []
    for row in rows:
        row_h = max(sizes[p][1] for g in row for p in g["pngs"]) * scale
        x = (SLIDE_W - (sum(sizes[p][0] for g in row for p in g["pngs"]) * scale + gaps(row))) / 2
        for g in row:
            g_w = sum(sizes[p][0] * scale for p in g["pngs"]) + (len(g["pngs"]) - 1) * GRID_GAP
            boxes.append(TextboxSpec(g["label"], x, y, g_w, GRID_LABEL_H, GRID_LABEL_PT, align="center",
                                     anchor="bottom", font_name=FONT))
            for p in g["pngs"]:
                w, h = sizes[p][0] * scale, sizes[p][1] * scale
                pictures.append(PictureSpec(str(p), x, y + GRID_LABEL_H + (row_h - h) / 2, w, h))
                x += w + GRID_GAP
            x += GRID_GROUP_GAP - GRID_GAP
        y += GRID_LABEL_H + row_h + GRID_ROW_GAP
    if lines:
        boxes.append(TextboxSpec("\r".join(lines), DT_LEFT, note_top, DT_W, CAP_H * len(lines), CAP_PT, bold=False,
                                 align="right", color_rgb=GREY_BGR, font_name=FONT))
    return SlideSpec(boxes, [], pictures)


def check_grid_slide(prs, i, rows):
    """The grid slide at 0-based index i: as many pictures as configured, one scale (within 0.5%), inside the slide,
    no two overlapping, no text box overlapping a picture. One line per problem."""
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    shapes = list(prs.slides[i].shapes)
    ps = [s for s in shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
    want = sum(len(g["pngs"]) for row in rows for g in row)
    if len(ps) != want:
        return [f"slide {i + 1}: {len(ps)} pictures, expected {want}"]
    problems = []
    sx = [s.width / s.image.size[0] for s in ps] + [s.height / s.image.size[1] for s in ps]
    if max(sx) / min(sx) > 1.005:
        problems.append(f"slide {i + 1}: pictures not at one scale")

    def hit(a, b):
        return a.left < b.left + b.width and b.left < a.left + a.width and a.top < b.top + b.height and \
            b.top < a.top + a.height
    for k, a in enumerate(ps):
        if a.left < 0 or a.top < 0 or a.left + a.width > prs.slide_width or a.top + a.height > prs.slide_height:
            problems.append(f"slide {i + 1}: picture {k + 1} is not inside the slide")
        problems += [f"slide {i + 1}: pictures {k + 1} and {m + 1} overlap" for m, b in enumerate(ps) if m > k and hit(a, b)]
        problems += [f"slide {i + 1}: text '{b.text_frame.text[:30]}' overlaps picture {k + 1}" for b in shapes
                     if b.has_text_frame and hit(a, b)]
    return problems


def divider_slide(text):
    """A day divider (FF's open choice B): the day, 54 pt bold, centered on a plain slide."""
    return SlideSpec([TextboxSpec(text, TP_LEFT, 0, TP_W, SLIDE_H, TP_TITLE_PT, align="center", anchor="middle",
                                  font_name=FONT)], [])


def title_page(title, subtitle):
    """Title and (when not empty) subtitle; an empty subtitle adds no box (TGT_IRM_dip_2026.pptx, 2026-12-01)."""
    return SlideSpec([
        TextboxSpec(title, TP_LEFT, TP_TITLE_TOP, TP_W, TP_TITLE_H, TP_TITLE_PT, align="center", anchor="bottom",
                    font_name=FONT)] + ([
        TextboxSpec(subtitle, TP_LEFT, TP_SUB_TOP, TP_W, TP_SUB_H, TP_SUB_PT, bold=False, align="center",
                    anchor="top", color_rgb=GREY_BGR, font_name=FONT)] if subtitle else []), [])


def wrapped_lines(text, pt, width_pt, font_path=r"C:\Windows\Fonts\calibri.ttf", insets_pt=14.4, slack=1.05):
    """Lines PowerPoint needs for text in a Calibri box of width_pt (greedy word wrap, measured with PIL;
    widths padded by slack so the estimate errs toward more lines)."""
    from PIL import ImageFont
    font = ImageFont.truetype(font_path, 1000)
    room = width_pt - insets_pt
    lines, cur = 1, ""
    for word in text.split():
        trial = f"{cur} {word}".strip()
        if font.getlength(trial) / 1000 * pt * slack > room and cur:
            lines, cur = lines + 1, word
        else:
            cur = trial
    return lines


# Sub-bullets (FF 2026-11-23: "subbullets. less flat"; "use subbullets not - this should be case everywhere"): a bullet
# mark like the main bullets, never a dash, 4 pt smaller, indented under the main bullet's text, 6 pt after a line
# that is followed by a sub-bullet. On a slide with sub-bullets the main bullets are bold and the sub-bullets are not
# (FF 2026-11-23: "bold stuff in main bllets -but not in subbelets"). The reference deck has no sub-bullets.
SUB_MARK, SUB_DROP_PT, SUB_GAP = "\u2022 ", 4.0, 6.0
FONT_FILE, FONT_FILE_BOLD = r"C:\Windows\Fonts\calibri.ttf", r"C:\Windows\Fonts\calibrib.ttf"


def paragraphs(b):
    """The lines of one details-slide entry as (text, level). A string is a bullet ("\u2022 " added); {heading: text}
    is a heading line with no mark (FF 2026-11-22, slide 3 "Brightness, fixed for each movie"); {text, sub: [...]} is
    a bullet with sub-bullets one level down (SUB_MARK added)."""
    if isinstance(b, str):
        return [("\u2022 " + b, 0)]
    if "heading" in b:
        return [(b["heading"], 0)]
    return [("\u2022 " + b["text"], 0)] + [(SUB_MARK + t, 1) for t in b.get("sub") or []]


def flat_paragraphs(bullets):
    return [p for b in bullets for p in paragraphs(b)]


def has_sub(bullets):
    """True when the slide has sub-bullets: then its main bullets are bold."""
    return any(level == 1 for _, level in flat_paragraphs(bullets))


def bullets_height(bullets, pt):
    """Estimated height (pt) of the bullet box's text at this size: wrapped lines x 1.2 line spacing (main bullets in
    bold when the slide has sub-bullets; sub-bullets at pt - SUB_DROP_PT, in the box width less the bullet indent),
    plus the space after each line (SUB_GAP before a sub-bullet, else BUL_GAP)."""
    paras = flat_paragraphs(bullets)
    bold = has_sub(bullets)
    h = 0.0
    for k, (text, level) in enumerate(paras):
        size = pt - SUB_DROP_PT * level
        font = FONT_FILE_BOLD if bold and level == 0 else FONT_FILE
        h += wrapped_lines(text, size, BUL_W - bullet_indent_pt(pt) * level, font_path=font) * size * 1.2
        if k + 1 < len(paras):
            h += SUB_GAP if paras[k + 1][1] == 1 else BUL_GAP
    return h


def bullet_indent_pt(pt, mark="• ", font_path=FONT_FILE):
    """Width (pt) of a typed bullet mark at this size (bold font file for a bold main bullet): the hanging indent of a
    bullet paragraph, so its wrapped lines start under the text (figure review 2026-11-23: wrapped line started under
    the mark)."""
    from PIL import ImageFont
    return ImageFont.truetype(font_path, 100).getlength(mark) * pt / 100


def deck_bullet_pt(details, floor=22.0):
    """One bullet size for every details slide, as in the reference deck: its 26 pt if every slide's bullets fit the
    box, else the largest whole size down to floor (default 22 pt) that fits (24 pt is the reference's smallest; 22 pt
    added 2026-11-22 when FF's slide 3 text needed it, reported to FF). floor: config layout.details_pt_min (TGT
    summary decks 21 pt, the director 2026-12-02)."""
    pt = float(BUL_PT)
    while pt >= floor:
        if all(bullets_height(d["bullets"], pt) <= BUL_H for d in details):
            return pt
        pt -= 1.0
    sys.exit(f"STOP: details bullets do not fit their box even at {floor:g} pt")


def own_fit_pt(entry, deck_pt, floor=14.0):
    """The largest whole-pt size, from the deck's bullet size down to floor, at which the entry's bullets fit the box;
    STOP below floor. Printed, so the build log says the size."""
    pt = float(deck_pt)
    while pt >= floor:
        if bullets_height(entry["bullets"], pt) <= BUL_H:
            print(f"text slide '{entry['title']}': bullets {pt:g} pt, sized on its own (deck {deck_pt:g} pt)")
            return pt
        pt -= 1.0
    sys.exit(f"STOP: text slide '{entry['title']}' does not fit its box at {floor:g} pt")


def details_slide(title, bullets, caption="", pt=BUL_PT, title_pt=TITLE_PT, reference="", title_raise=0.0,
                  experiment="", experiment_pt=HEAD_PT):
    """The reference deck's text slide: centered title band, all bullets in one box (18 pt after each, so a wrapped
    bullet pushes the next one down), grey caption at the bottom right. reference: a short citation in italics at the
    bottom left (FF 2026-11-23), in the caption's band, size and grey. title_raise: as figure_slide. experiment: a
    word line under the title, as on the labels_at "fit" figure slides (director 2026-12-01: the definitions slides
    carry "EMCCD" / "Confocal"); its baseline where a capitals-only word sits on a full-size fit figure slide
    (TEXT_WORD_GAP below the title's letters); the bullet box keeps its place. Off by default."""
    boxes = [TextboxSpec(title, DT_LEFT, DT_TITLE_TOP, DT_W, DT_TITLE_H - 2 * title_raise, title_pt, align="center",
                         anchor="middle", font_name=FONT, subscripts=subscript_ranges(title))]
    if experiment:
        baseline = FIT_TITLE_INK_BOTTOM - title_raise + TEXT_WORD_GAP + (FIT_CAP_UP + FIT_INK_DOWN) * experiment_pt
        if baseline + FIT_DESC * experiment_pt > BUL_TOP:
            sys.exit(f"STOP: text slide '{title}': word line {experiment!r} reaches the bullet box")
        c, eh = baseline - FIT_INK_DOWN * experiment_pt, 1.6 * experiment_pt
        boxes.append(TextboxSpec(experiment, DT_LEFT, c - eh / 2, DT_W, eh, experiment_pt, align="center",
                                 anchor="middle", font_name=FONT))
    paras, bold_main = flat_paragraphs(bullets), has_sub(bullets)
    bul_text = "\r".join(t for t, _ in paras)
    boxes.append(TextboxSpec(bul_text, BUL_LEFT, BUL_TOP, BUL_W, BUL_H, pt, subscripts=subscript_ranges(bul_text),
                             bold=False, align="left", anchor="top", space_after_pt=BUL_GAP, font_name=FONT,
                             hanging_indent_pt=bullet_indent_pt(pt, font_path=FONT_FILE_BOLD if bold_main else FONT_FILE),
                             para_levels=[level for _, level in paras],
                             sub_indent_pt=bullet_indent_pt(pt - SUB_DROP_PT, SUB_MARK),
                             sub_font_size_pt=pt - SUB_DROP_PT, sub_space_after_pt=SUB_GAP,
                             main_bold=True if bold_main else None))
    if caption:
        boxes.append(TextboxSpec(caption, DT_LEFT, CAP_TOP, DT_W, CAP_H, CAP_PT, bold=False, align="right",
                                 color_rgb=GREY_BGR, font_name=FONT))
    if reference:
        boxes.append(TextboxSpec(reference, DT_LEFT, CAP_TOP, DT_W, CAP_H, CAP_PT, bold=False, align="left",
                                 color_rgb=GREY_BGR, font_name=FONT, italic=True))
    return SlideSpec(boxes, [])


def check_bullet_format(prs):
    """FF's slide-text rules (2026-11-23), checked on every slide; one line per problem, empty when clean:
    no dash ("-", "–", "—") used as a bullet mark ("use subbullets not -"); in a text box with sub-bullets
    (paragraphs indented further than the box's least-indented bullet), main bullets bold and sub-bullets not bold
    ("bold stuff in main bllets -but not in subbelets"); no "field" in any form or case ("say FOVs never ay Fields of
    View"; the director, relayed 2026-11-23: every "field" that means a FOV changes)."""
    import re
    problems = []
    for n, slide in enumerate(prs.slides, 1):
        for sh in slide.shapes:
            if not sh.has_text_frame:
                continue
            if re.search(r"field", sh.text_frame.text, re.I):
                problems.append(f"slide {n}: 'field' in {sh.text_frame.text[:60]!r}")
            paras = [p for p in sh.text_frame.paragraphs if p.text.strip()]
            for p in paras:
                if re.match(r"\s*[-–—]\s", p.text):
                    problems.append(f"slide {n}: dash used as a bullet mark: {p.text[:50]!r}")
            bul = [(int(p._p.pPr.get("marL", 0)) if p._p.pPr is not None else 0, p) for p in paras
                   if p.text.startswith("•")]
            if len({m for m, _ in bul}) < 2:
                continue   # no sub-bullets in this box
            top = min(m for m, _ in bul)
            for m, p in bul:
                bold = [r.font.bold for r in p.runs if r.text.strip()]
                if m == top and not all(b is True for b in bold):
                    problems.append(f"slide {n}: main bullet not bold: {p.text[:50]!r}")
                if m > top and any(b is True for b in bold):
                    problems.append(f"slide {n}: sub-bullet bold: {p.text[:50]!r}")
    return problems


def check_figure_labels(prs, fig_slides, types_by_slide=None):
    """Each figure slide (0-based indices) has one "CAT" and one "FMC" box, inside its picture and not below the
    picture's bottom edge (FF 2026-11-23: "where there is space in figs not below figures"). types_by_slide: {index:
    cell types} for slides labeled with fewer types (no box for the others). One line per problem."""
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    problems = []
    for i in fig_slides:
        shapes = list(prs.slides[i].shapes)
        pics = [s for s in shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
        if len(pics) != 1:
            problems.append(f"slide {i + 1}: {len(pics)} pictures, expected 1")
            continue
        p = pics[0]
        want = (types_by_slide or {}).get(i, CELL_TYPES)
        for ctype in CELL_TYPES:
            if ctype not in want:
                if any(s.has_text_frame and s.text_frame.text.strip() == ctype for s in shapes):
                    problems.append(f"slide {i + 1}: '{ctype}' box on a figure without {ctype}")
                continue
            hits = [s for s in shapes if s.has_text_frame and s.text_frame.text.strip() == ctype]
            if len(hits) != 1:
                problems.append(f"slide {i + 1}: {len(hits)} '{ctype}' boxes, expected 1")
                continue
            b = hits[0]
            inside = (b.left >= p.left and b.left + b.width <= p.left + p.width and b.top >= p.top
                      and b.top + b.height <= p.top + p.height)
            in_band = (b.top >= (DT_TITLE_TOP + DT_TITLE_H) * 12700 - 1 and b.top + b.height <= p.top and b.left >= 0
                       and b.left + b.width <= SLIDE_W * 12700 + 1)   # EMU; labels_at "band": above the picture, under the title
            # a box may start up to LABEL_LIFT_MAX above the picture: its letters start about 11 pt below the box top,
            # so a lifted box puts them in a thin white band at the picture's top (TGT_IRM_dip_2026.pptx, 2026-12-01)
            lifted = (b.top >= p.top - LABEL_LIFT_MAX * 12700 and b.top < p.top and b.left >= p.left
                      and b.left + b.width <= p.left + p.width and b.top + b.height <= p.top + p.height)
            # labels_at "fit": over the picture's top edge, below the title band's middle (letters measured on export)
            over_top = (b.top >= (DT_TITLE_TOP + DT_TITLE_H / 2) * 12700 and b.top < p.top
                        and b.top + b.height <= p.top + LABEL_LIFT_MAX * 12700 and b.left >= 0
                        and b.left + b.width <= SLIDE_W * 12700 + 1)
            if not (inside or in_band or lifted or over_top):
                problems.append(f"slide {i + 1}: '{ctype}' box is neither inside the picture nor in the band above it")
            if shapes.index(b) < shapes.index(p):
                problems.append(f"slide {i + 1}: '{ctype}' box is behind the picture (hidden)")
        for s in shapes:   # the note (any other box below the title band) must not overlap the picture
            if (s.has_text_frame and s.text_frame.text.strip() not in CELL_TYPES and s.top > p.top
                    and s.left < p.left + p.width):   # a note beside the picture (note_beside) is right of it
                if s.top < p.top + p.height:
                    problems.append(f"slide {i + 1}: note '{s.text_frame.text[:30]}' overlaps the picture")
    return problems


def check_against_reference(prs, text_slides, ref_path=REFERENCE_DECK, title_only=()):
    """Title page (slide 0) and the text slides at 0-based indices text_slides vs the reference deck (its slide 1 and
    slide 5), measured with python-pptx: alignment and vertical anchor of titles, subtitle and caption; bold; font.
    Title size is not compared (repo rule 32 pt vs the reference's 40 pt). The italic reference line has no
    counterpart in the reference deck and is skipped. Returns one line per difference; empty when they match."""
    from pptx import Presentation
    ref = Presentation(str(ref_path))

    def boxes(slide):
        return [sh for sh in slide.shapes if sh.has_text_frame and sh.text_frame.text.strip()]

    def fmt(sh):
        p = sh.text_frame.paragraphs[0]
        return {"align": p.alignment, "anchor": sh.text_frame.vertical_anchor, "bold": bool(p.runs[0].font.bold)}

    problems = []

    def compare(name, ours, theirs):
        a, b = fmt(ours), fmt(theirs)
        problems.extend(f"{name}: {k} {a[k]} (reference {b[k]})" for k in a if a[k] != b[k])
        fonts = {r.font.name for p in ours.text_frame.paragraphs for r in p.runs}
        if fonts != {FONT}:
            problems.append(f"{name}: font {sorted(map(str, fonts))} (reference theme font {FONT})")

    r1, o1 = boxes(ref.slides[0]), boxes(prs.slides[0])
    compare("title page title", o1[0], r1[0])
    if len(o1) > 1:   # no subtitle box when the subtitle is empty
        compare("title page subtitle", o1[1], r1[1])
    r5 = boxes(ref.slides[4])
    for i in text_slides:
        o = [sh for sh in boxes(prs.slides[i]) if not sh.text_frame.paragraphs[0].runs[0].font.italic]
        compare(f"slide {i + 1} title", o[0], r5[0])
        if len(o) > 2 and i not in title_only:   # figure slides: their CAT / FMC labels are no caption
            compare(f"slide {i + 1} caption", o[-1], r5[-1])
    return problems


class MovieSlideMaker:
    """Movie slides from (title, columns); posters (JPEG first frames) go in a local scratch folder, written by
    write_posters only for the slides that are built (an incremental build reads no frame of an unchanged slide)."""

    def __init__(self, scratch, removed=None, mark_room=False):
        """removed: {movie stem: mark text}. When given, every movie gets a line of room under it (all slides keep
        one movie size) and each removed movie its mark there, in red (FF 2026-11-23: "on the deck slides we need
        to highlight removed FOVs"; the mark itself is FF's pick)."""
        self.scratch = scratch
        self.removed = removed or {}
        # mark_room: the line of room even with no removed FOV, so a movie-pairs deck keeps the movie size its numbers
        # layout was made for (a deck with no removed FOV, e.g. April-May 2026, 2026-11-30)
        self.mark_h = MARK_H if self.removed or mark_room else 0.0
        self.movie_h = (ROWS_BOTTOM - ROWS_TOP - ROW_GAP - 2 * self.mark_h) / 2
        self.movie_w = self.movie_h * MOVIE_RATIO
        self.left0 = (SLIDE_W - 2 * self.movie_w - COL_GAP) / 2
        self.fps_seen = set()

    def __call__(self, title, columns):
        boxes = [TextboxSpec(title, 0, TITLE_TOP, SLIDE_W, TITLE_H, TITLE_PT, font_name=FONT)]
        movies = []
        for col, (ctype, paths) in enumerate(columns):
            if not ctype:   # empty column
                continue
            left = self.left0 + col * (self.movie_w + COL_GAP)
            boxes.append(TextboxSpec(ctype, left, HEAD_TOP, self.movie_w, HEAD_H, HEAD_PT,
                                     color_rgb=COLOR_BGR[ctype], font_name=FONT))
            for row, mp4 in enumerate(paths):
                if not mp4.is_file():
                    sys.exit(f"STOP: {mp4} not found")
                # version folder in the name: a movie and its per-frame copy share a stem (movie-pairs deck)
                poster = self.scratch / f"{mp4.parent.parent.name}_{mp4.stem}_poster.jpg"
                top = ROWS_TOP + row * (self.movie_h + self.mark_h + ROW_GAP)
                movies.append(MovieSpec(str(mp4), str(poster), left, top, self.movie_w, self.movie_h))
                if mp4.stem in self.removed:
                    boxes.append(TextboxSpec(self.removed[mp4.stem], left - COL_GAP / 2, top + self.movie_h,
                                             self.movie_w + COL_GAP, self.mark_h, MARK_PT, bold=False,
                                             color_rgb=MARK_BGR, font_name=FONT,
                                             subscripts=subscript_ranges(self.removed[mp4.stem])))
        return SlideSpec(boxes, movies)

    def write_posters(self, slides, workers=None):
        """Write the poster (JPEG first frame) of every movie on these slides, in `workers` threads (default WORKERS;
        1 = serial); stops on a movie of the wrong shape. Records each movie's fps (fps_seen)."""
        from concurrent.futures import ThreadPoolExecutor
        workers = WORKERS if workers is None else workers

        def poster(mv):
            mp4 = Path(mv.movie_path)
            frame = iio.imread(mp4, index=0)
            if abs(frame.shape[1] / frame.shape[0] - MOVIE_RATIO) > 0.01:
                return f"STOP: {mp4.name} is {frame.shape[1]} x {frame.shape[0]}, not the expected shape", None
            Image.fromarray(frame).convert("RGB").save(mv.poster_path, "JPEG", quality=POSTER_JPEG_QUALITY)
            return None, iio.immeta(mp4).get("fps")

        mvs = [mv for s in slides for mv in s.movies]
        if workers > 1 and len(mvs) > 1:
            with ThreadPoolExecutor(min(workers, len(mvs))) as ex:
                results = list(ex.map(poster, mvs))
        else:
            results = [poster(mv) for mv in mvs]
        for err, fps in results:
            if err:
                sys.exit(err)
            self.fps_seen.add(fps)


def describe(columns, day):
    return " | ".join(f"{c} " + ", ".join(p.stem.split(f"{day}_")[-1] for p in paths) for c, paths in columns)


# Movie-pairs deck (TGT_EMCCD_confocal_Sept_2026.pptx, named tgt_cat_fmc_sept_2026_movie_pairs.pptx until 2026-12-01): FF 2026-11-23, relayed: "every slide should have just one
# pair of movies. one is just like the current one. the second should employ per-frame scaling below - and we need to
# indicate that"; "on eevery slide now: the scaling must be clearly stated"; go: "Yes, build it". Key wording: the
# director's, shown to FF, who did not object; not approved verbatim. Example: review\perframe_example (PASS).
PAIR_KEY = ("Top: TGT per-movie scaling", "Bottom: TGT per-frame scaling")
PAIR_KEY_PT, PAIR_KEY_PITCH = 20.0, 24.0   # above the number labels' 16 pt, bold, black


def frame_movie(mp4):
    """The per-frame version of a deck movie (render_cat_fmc_movies.py, same run): <root>/movie/<day>/x.mp4 ->
    <root>/frame/<day>/x.mp4. TGT low and high = 1st and 99.9th percentile of that frame; IRM unchanged."""
    return mp4.parents[2] / "frame" / mp4.parent.name / mp4.name


def pair_entries(e):
    """One movie entry (two rows) -> one entry per row: each column holds [movie, its per-frame movie]."""
    n_rows = max(len(ps) for _, ps in e[2])
    out = []
    for r in range(n_rows):
        cols = [(c, [ps[r], frame_movie(ps[r])]) if c and len(ps) > r else ("", []) for c, ps in e[2]]
        if any(ps for _, ps in cols):
            out.append((e[0], None, cols, e[3]))
    return out


def one_type(e):
    """True for a movie-pairs entry whose movies are all of one cell type."""
    return e[0] == "movie" and len({c for c, ps in e[2] if ps}) == 1


def repair_one_type(entries):
    """Slides with one cell type only: consecutive FOVs of the same well paired, lower FOV left; a well's odd last FOV
    alone, on the left (FF 2026-11-23, relayed: "Pair consecutive"; the director: "A pair never mixes two wells",
    single movie "on the left on every such slide"). Per day, the one-type slides form one block, replaced in place."""
    out, k = [], 0
    while k < len(entries):
        e = entries[k]
        if not one_type(e):
            out.append(e)
            k += 1
            continue
        j = k
        while j < len(entries) and one_type(entries[j]) and entries[j][3] == e[3]:
            j += 1
        block = [(c, ps) for x in entries[k:j] for c, ps in x[2] if ps]
        key = lambda cp: (cp[0], int(re.search(r"_W(\d+)_p(\d+)$", cp[1][0].stem)[1]),   # noqa: E731
                          int(re.search(r"_W(\d+)_p(\d+)$", cp[1][0].stem)[2]))
        block.sort(key=key)
        wells = {}
        for cp in block:
            wells.setdefault(key(cp)[:2], []).append(cp)
        for w in sorted(wells):
            fovs = wells[w]
            for i in range(0, len(fovs), 2):
                pair = fovs[i:i + 2]
                out.append(("movie", None, pair + [("", [])] * (2 - len(pair)), e[3]))
        k = j
    return out


def check_one_type(entries):
    """Every one-type movie slide: two consecutive FOVs of one well (lower left), or one FOV on the left that is its
    well's last one-type FOV. Returns problem lines."""
    problems = []
    for k, e in enumerate(entries, 1):
        if not one_type(e):
            continue
        cols = [(c, ps) for c, ps in e[2]]
        ids = [re.search(r"_(CAT|FMC)_W(\d+)_p(\d+)$", ps[0].stem).groups() for c, ps in cols if ps]
        if len(ids) == 2:
            (c1, w1, p1), (c2, w2, p2) = ids
            if not (c1 == c2 and w1 == w2 and int(p2) == int(p1) + 1):
                problems.append(f"slide {k}: {ids} not two consecutive FOVs of one well")
        elif not cols[0][1]:
            problems.append(f"slide {k}: single movie not on the left")
    return problems


# Mean raw TGT signal on movie slides, config key `fov_means` (FF 2026-11-30, relayed: "please write on each slide the
# mean values away from cells and under cells in both th efirst and the last frames. show me one slide first"). Values
# are read from run_measure_tgt_under_away.m's tgt_under_away_per_frame.csv (one per day), columns away_mean_raw and
# under_mean_raw, at frame 1 and the stack's last TGT frame, minus the camera offset, as whole counts (FF 2026-11-30,
# relayed: "Last TGT frame", "Minus 100", so the table agrees with the ratios above it; "Blank where no value": a removed
# FOV shows no values, a FOV with no under-cells pixels shows only its away values). Heading: the director's wording
# shown to FF ("Mean TGT signal (counts)"). Layout: a small table in row 2's middle gap (header, First / Last frame
# columns over each side that has values, the CAT FOV's values at the left, the FMC FOV's at the right, in their
# colors), the scaling key under it; table and key centered as a group. No FOV with values: no table.
MEANS_HEAD = "Mean TGT signal (counts)"
MEANS_COLS = ("First\rframe", "Last\rframe")
MEANS_ROWS = (("Away from cells", "away_mean_raw"), ("Under cells", "under_mean_raw"))
MEANS_HEAD_PT, MEANS_HEAD_PITCH = 16.0, 20.0
MEANS_COL_PT, MEANS_COL_PITCH = 14.0, 16.0
MEANS_PT, MEANS_PITCH = 16.0, 22.0
MEANS_VAL_W = 42.0     # 5 digits at 16 pt bold Calibri: 40.8 pt (largest csv mean: 12228)
MEANS_COL_GAP, MEANS_PAD, MEANS_KEY_GAP = 8.0, 6.0, 12.0


def load_means(csv_by_day):
    """{(day, "CAT_W1", position): {"n": frames, "away_mean_raw": (first, last), "under_mean_raw": (first, last)}},
    the csv cells as written, from each day's tgt_under_away_per_frame.csv."""
    import csv
    out = {}
    for day, path in csv_by_day.items():
        by = {}
        for r in csv.DictReader(open(path, encoding="utf-8")):
            if r["day"] != day:
                sys.exit(f"STOP: {path}: a row of day {r['day']}, expected {day}")
            by.setdefault((day, r["well"], int(r["position"].lstrip("p"))), []).append(r)
        for key, rs in by.items():
            n = len(rs)
            if sorted(int(r["frame"]) for r in rs) != list(range(1, n + 1)):
                sys.exit(f"STOP: {key}: csv frames are not 1..{n}")
            first, last = (next(r for r in rs if int(r["frame"]) == f) for f in (1, n))
            out[key] = {"n": n, **{c: (first[c], last[c]) for _, c in MEANS_ROWS}}
    return out


def mean_text(v, offset, decimals=0):
    """A csv mean as shown: minus the camera offset, then whole counts (or that many decimals), half up; empty or
    NaN -> ""."""
    import math
    x = float(v) if v.strip() else float("nan")
    if math.isnan(x):
        return ""
    if not decimals:
        return str(math.floor(x - offset + 0.5))
    return f"{math.floor((x - offset) * 10 ** decimals + 0.5) / 10 ** decimals:.{decimals}f}"


def means_for(stem, means, offset, decimals=0):
    """The four shown values of a movie: [away first, away last, under first, under last], offset subtracted."""
    m = re.match(r"^(?P<day>.+)_(?P<w>(CAT|FMC)_W\d+)_p(?P<p>\d+)$", stem)
    r = means.get((m["day"], m["w"], int(m["p"]))) if m else None
    if r is None:
        sys.exit(f"STOP: no per-frame csv rows for {stem}")
    return [mean_text(v, offset, decimals) for _, c in MEANS_ROWS for v in r[c]]


def means_boxes(fovs, gap_l, gap_r, top, head=MEANS_HEAD):
    """The means table from top: header, column headers over each side that has a FOV, row labels in the middle, each
    FOV's values in its color. fovs: [(side 0 left / 1 right, ctype, four values)]. Returns (boxes, height)."""
    import fov_numbers as fn
    lefts = {0: (gap_l, gap_l + MEANS_VAL_W + MEANS_COL_GAP),
             1: (gap_r - 2 * MEANS_VAL_W - MEANS_COL_GAP, gap_r - MEANS_VAL_W)}
    side_w = 2 * MEANS_VAL_W + MEANS_COL_GAP + MEANS_PAD
    lab_left, lab_w = gap_l + side_w, gap_r - gap_l - 2 * side_w
    for t, pt in [(head, MEANS_HEAD_PT)] + [(lab, MEANS_PT) for lab, _ in MEANS_ROWS]:
        width = gap_r - gap_l if t == head else lab_w
        if wrapped_lines(t, pt, width, font_path=FONT_FILE_BOLD if t == head else FONT_FILE, insets_pt=0.0) > 1:
            sys.exit(f"STOP: {t!r} does not fit one line at {pt:g} pt in {width:.0f} pt")
    boxes = [fn.box(head, gap_l, top, gap_r - gap_l, MEANS_HEAD_PITCH, MEANS_HEAD_PT, "center", bold=True)]
    y_cols = top + MEANS_HEAD_PITCH
    y_rows = y_cols + 2 * MEANS_COL_PITCH
    for side, ctype, vals in fovs:
        if not any(vals):   # a removed FOV: no values and no column headers on its side
            continue
        for x, head in zip(lefts[side], MEANS_COLS):
            boxes.append(fn.box(head, x, y_cols, MEANS_VAL_W, 2 * MEANS_COL_PITCH, MEANS_COL_PT, "center",
                                pitch=MEANS_COL_PITCH))
        for i in range(len(MEANS_ROWS)):
            for j, x in enumerate(lefts[side]):
                v = vals[2 * i + j]
                if len(v) > 5:
                    sys.exit(f"STOP: value {v} is wider than the {MEANS_VAL_W:g} pt column")
                if v:
                    boxes.append(fn.box(v, x, y_rows + i * MEANS_PITCH, MEANS_VAL_W, MEANS_PITCH, MEANS_PT, "center",
                                        bold=True, color=COLOR_BGR[ctype]))
    for i, (lab, _) in enumerate(MEANS_ROWS):
        boxes.append(fn.box(lab, lab_left, y_rows + i * MEANS_PITCH, lab_w, MEANS_PITCH, MEANS_PT, "center"))
    return boxes, y_rows + len(MEANS_ROWS) * MEANS_PITCH - top


# Spot rows on movie-pair slides, config fov_numbers.spot_rows (FF 2026-12-02, relayed: "yes" to rolling out the test
# slide TGT_spot_rows_test.pptx v6, made by spot_rows_test.py; "def should be consistent priod" for the counts table):
# 10 rows in three sections from each day's per_movie_last_frame.csv (key = stack), from the top movie's top down to
# the counts table, which ends at the bottom movie's lower edge; a grey line in the middle of the gap above each
# section; the scaling key as one line between the two movies of each side whose movie is not excluded. Wording: the
# director's drafts on the v6 slide.
SPOT_ROWS = [   # ("val", label, kind: "dec" 2 decimals / "pct" percent, csv column) or ("group", label); "Iaway" -> sub
    ("val", "Iaway: last / first", "dec", "away_last_over_first"),
    ("group", "Last frame"),
    ("val", "cell mean / Iaway", "dec", "cell_over_away"),   # the director 2026-12-02 (review fix C)
    ("val", "% of cell area below Iaway − 2X MAD", "pct", "area_below_away"),   # the director 2026-12-02 (FF renames)
    ("val", "brightest 5% / cell mean", "dec", "top5_over_mean"),   # the director 2026-12-02 (FF renames)
    ("group", "Spots above the cell threshold"),   # the director 2026-12-02 (review fix G)
    ("group", "Last frame, I > cell median + 2X MAD"),
    ("val", "% of cell area above threshold", "pct", "own_spot_area"),
    ("val", "spot peak / cell mean", "dec", "own_peak_over_cell"),
    ("val", "spot peak / Iaway", "dec", "own_peak_over_away"),
    ("group", "Spots above the away threshold"),   # the director 2026-12-02 (review fix G)
    ("group", "Last frame, I > Iaway + 2X MAD"),
    ("val", "% of cell area above threshold", "pct", "away_spot_area"),
    ("val", "spot peak / Iaway", "dec", "away_peak_over_away"),
    ("val", "spot peak / cell mean", "dec", "away_peak_over_cell"),
]


FOV_ROW_LABEL = "% above threshold, whole FOV"   # the director 2026-12-02 (FF: "at whole fov level")


SPR_ROWS = [   # bright-spot section (config spot_rows.spr_section: true; the director 2026-12-02, draft)
    ("group", "Bright spots"),
    ("group", "Last frame, I > 10th pct + 3 × (median − 10th pct)"),
    ("val", "% of cell area in bright spots", "pct", "spr_spot_area"),
    ("val", "% in bright spots, whole FOV", "pct", "spr_spot_area_fov"),
    ("val", "spot peak / cell mean", "dec", "spr_peak_over_cell"),
    ("val", "spot peak / Iaway", "dec", "spr_peak_over_away")]


def spot_decimals(spot, day):
    """Counts-table decimals for a day: spot_rows.counts_decimals, a number or {day: number} (combined decks mix EMCCD
    0 and confocal 1)."""
    d = spot.get("counts_decimals", 1)
    if isinstance(d, dict):
        if day not in d:
            sys.exit(f"STOP: spot_rows.counts_decimals has no value for {day}")
        d = d[day]
    return int(d)


def spot_rows_p10(mad, cv=False, fov=False, spr=False, away_on=True):
    """SPOT_ROWS with the cell-threshold section replaced by the 10th-percentile one, first of the two spot sections
    (config fov_numbers.spot_rows.p10_mad, e.g. "3X" or "6X"; the director 2026-12-02, FF: "redo this with the main
    measures now")."""
    head = SPOT_ROWS[:5]
    p10 = [("group", "Spots above the 10th-percentile threshold"),
           ("group", f"Last frame, I > cell's 10th percentile + {mad} MAD"),
           ("val", "% of cell area above threshold", "pct", "p10_spot_area"),
           ("val", "spot peak / cell mean", "dec", "p10_peak_over_cell"),
           ("val", "spot peak / Iaway", "dec", "p10_peak_over_away")]
    away = SPOT_ROWS[-5:]
    assert head[-1][3] == "top5_over_mean" and away[0][1] == "Spots above the away threshold"
    if cv:   # config spot_rows.cv_row: true (the director 2026-12-02: "add the row 'CV under cell' ... two decimals")
        head = head + [("val", "CV under cell", "dec", "cell_cv")]
    if fov:   # config spot_rows.fov_row: true; pooled, area-weighted over the FOV's cells, under the mean-over-cells row
        p10.insert(3, ("val", FOV_ROW_LABEL, "pct", "p10_spot_area_fov"))
    if spr:   # the bright-spot section replaces the 10th-percentile one; the away section stays
        p10 = list(SPR_ROWS)
    if not away_on:   # config spot_rows.away_section: false (the director 2026-12-02, FF: the away section "should go too")
        away = []
    return head + p10 + away


SPOT_LAB_PT, SPOT_LAB_PITCH, SPOT_VAL_PT, SPOT_VAL_PITCH = 14.0, 17.0, 16.0, 19.0   # as v6
SPOT_TIGHT, SPOT_CLEAR = 1.0, 10.0     # pt between rows of a section; rows to the counts table
LEFT_HEAD_H = 34.0   # spot_rows.movies_left: the CAT / FMC line (24 pt) over the table column
MOVIE_LABEL_BAND, MOVIE_LABEL_PT = 26.0, 24.0   # spot_rows.movie_labels: CAT / FMC over each movie (FF 2026-12-02)
TAKEAWAY_PT, TAKEAWAY_GAP = 20.0, 18.0   # bold takeaway line(s) (FF 2026-12-02); pt to the text beside / above it


def takeaway_box(text, left, top, width, height, pt, align="left"):
    """A bold takeaway, word-wrapped in its box, middle-anchored (FF 2026-12-02, relayed: "set every takeaway in bold")."""
    return TextboxSpec(text, left, top, width, height, pt, bold=True, align=align, anchor="middle", font_name=FONT,
                       side_margin_pt=0.0, vert_margin_pt=0.0, line_spacing_pt=1.2 * pt)


def takeaway_lines(text, pt, width):
    return wrapped_lines(text, pt, width, font_path=FONT_FILE_BOLD, insets_pt=0.0, slack=1.05)
SPOT_RULE_PT = 0.75                    # grey section line (v6: A6A6A6, 0.75 pt), drawn as a picture of that grey
SPOT_RULE_PNG = Path(__file__).with_name("rule_grey_A6A6A6.png")
SPOT_KEY, SPOT_KEY_PT, SPOT_KEY_PITCH = "Top: per-movie scaling. Bottom: per-frame scaling", 14.0, 17.0   # v6
SPOT_COUNTS_HEAD = "TGT signal (counts)"   # the director, 2026-12-02; rows and columns as the means table
SPOT_COUNTS_COLS = ("away_first", "away_last", "cells_first", "cells_last")   # movie_slide_table.csv, offset already off


def load_by_stack(csv_by_day):
    """{movie name: row} from one csv per day; the movie name is <day>_<well>_pNN from the columns day and well and the
    stack's trailing _pNN (EMCCD stacks are named e.g. 20250820_CAT_W1_B9_movie_p01, 2026-12-02); a movie twice stops."""
    import csv
    out = {}
    for day, path in csv_by_day.items():
        for r in csv.DictReader(open(path, encoding="utf-8-sig")):
            m = re.search(r"_p(\d+)$", r["stack"])
            key = f"{r['day']}_{r['well']}_p{int(m.group(1)):02d}" if m and r.get("day") and r.get("well") else r["stack"]
            if key in out:
                sys.exit(f"STOP: {path}: movie {key} twice")
            out[key] = r
    return out


def spot_fmt(v, kind):
    """A csv value as shown: "pct" percent with one decimal (the director 2026-12-02: "all percent values with one
    decimal"); "dec" 2 decimals; "" stays ""."""
    v = (v or "").strip()
    if v == "" or v.lower() == "nan":
        return ""
    if kind == "pct":
        p = float(v) * 100
        return f"{p:.1f}%"
    return f"{float(v):.2f}"


def rule_png():
    """The grey section line's picture (8 x 8 px of A6A6A6), written once beside this script."""
    if not SPOT_RULE_PNG.is_file():
        Image.new("RGB", (8, 8), (0xA6, 0xA6, 0xA6)).save(SPOT_RULE_PNG)
    return str(SPOT_RULE_PNG)


def spot_block(sides, gap_l, gap_r, top, bottom, rows=None, compact_gap=None, lab_pt=None, val_pt=None):
    """The spot rows between top and bottom: sides = [(0 left / 1 right, ctype, values or None)], values 10 strings.
    compact_gap (config spot_rows.compact_gap, pt): section gaps at most this, the rows as one block ending at bottom
    (just above the counts table) instead of spread from top to bottom (collab deck, the director 2026-12-02: "make
    the rows compact ... no empty middle"). lab_pt / val_pt: label and value sizes (default SPOT_LAB_PT /
    SPOT_VAL_PT), pitches in proportion (spot_rows.lab_pt / val_pt, the director 2026-12-02). Returns (text boxes, pictures)."""
    import fov_numbers as fn
    SPOT_ROWS = rows or globals()["SPOT_ROWS"]   # rows: spot_rows_p10(...) on the summary decks
    LAB_PT, VAL_PT = float(lab_pt or SPOT_LAB_PT), float(val_pt or SPOT_VAL_PT)
    LAB_PITCH, VAL_PITCH = SPOT_LAB_PITCH * LAB_PT / SPOT_LAB_PT, SPOT_VAL_PITCH * VAL_PT / SPOT_VAL_PT
    boxes, pics = [], []
    val_w, pad = fn.VAL_W, fn.PAD
    lab_left, lab_w = gap_l + val_w + pad, gap_r - gap_l - 2 * (val_w + pad)
    for kind, lab, *_ in SPOT_ROWS:
        width = gap_r - gap_l if kind == "group" else lab_w
        plain = SUBSCRIPT_RE.sub(lambda m: m.group()[:max(1, round(0.6 * len(m.group())))], lab)
        if wrapped_lines(plain, LAB_PT, width, font_path=FONT_FILE_BOLD if kind == "group" else FONT_FILE,
                         insets_pt=0.0) > 1:
            sys.exit(f"STOP: spot row {lab!r} does not fit one line at {LAB_PT:g} pt in {width:.0f} pt")
    n = len(SPOT_ROWS)
    starts = [i for i, r in enumerate(SPOT_ROWS) if i and r[0] == "group" and SPOT_ROWS[i - 1][0] != "group"]
    spare = bottom - top - n * LAB_PITCH - SPOT_TIGHT * (n - 1 - len(starts))
    sec_gap = spare / len(starts)
    if sec_gap < SPOT_RULE_PT + 2 * SPOT_TIGHT:
        sys.exit(f"STOP: spot rows: {SPOT_RULE_PT + 2 * SPOT_TIGHT - sec_gap:.1f} pt missing per section gap")
    y, k = top, 0
    if compact_gap is not None and sec_gap > float(compact_gap):
        y = top + (sec_gap - float(compact_gap)) * len(starts)   # the spare room above the block
        sec_gap = float(compact_gap)
    for i, r in enumerate(SPOT_ROWS):
        if i in starts:
            pics.append(PictureSpec(rule_png(), gap_l, y - sec_gap / 2 - SPOT_RULE_PT / 2, gap_r - gap_l, SPOT_RULE_PT))
        if r[0] == "group":
            boxes.append(fn.box(r[1], gap_l, y, gap_r - gap_l, LAB_PITCH, LAB_PT, "center", bold=True,
                                subs=subscript_ranges(r[1])))
        else:
            boxes.append(fn.box(r[1], lab_left, y, lab_w, LAB_PITCH, LAB_PT, "center",
                                subs=subscript_ranges(r[1])))
            for side, ctype, vals in sides:
                if vals and vals[k]:   # box as tall as the row (rows 1 pt apart never overlap), text at the v6 pitch
                    boxes.append(fn.box(vals[k], gap_l if side == 0 else gap_r - val_w, y, val_w, LAB_PITCH,
                                        VAL_PT, "left" if side == 0 else "right", bold=True,
                                        color=COLOR_BGR[ctype], pitch=VAL_PITCH))
            k += 1
        y += LAB_PITCH + (sec_gap if i + 1 in starts else SPOT_TIGHT)
    return boxes, pics


def pair_slide(spec, make, rows, removed, columns, means=None, offset=0.0, definitions=None, pending_days=(),
               decimals=0, all_labels=False, spot=None):
    """A movie-pairs slide from MovieSlideMaker output (row 1: the movies, row 2: their per-frame versions): row 1 in
    the deck's numbers layout (fov_numbers.numbers_slide) with its numbers and red marks, row 2 the same columns with
    no numbers or marks, and the scaling key in row 2's empty middle column. Returns (SlideSpec, values shown)."""
    import fov_numbers as fn
    from dataclasses import replace
    y0 = min(m.top_pt for m in spec.movies)
    boxes = [tb for tb in spec.textboxes if not (tb.color_rgb == MARK_BGR and tb.top_pt > y0 + make.movie_h + 1)]
    s, shown = fn.numbers_slide(SlideSpec(boxes, [m for m in spec.movies if m.top_pt == y0], spec.pictures), make,
                                rows, removed, columns, definitions=definitions, pending_days=pending_days,
                                all_labels=all_labels, block=spot is None,
                                mark_w=make.movie_w if spot is not None else fn.MARK_W,
                                mark_min=10.5 if spot is not None else 12.0)
    w, h, dy = make.movie_w, make.movie_h, fn.ROWS_TOP - ROWS_TOP
    lefts = [fn.EDGE, SLIDE_W - fn.EDGE - w]
    row2 = [replace(m, left_pt=lefts[0 if m.left_pt < SLIDE_W / 2 else 1], top_pt=m.top_pt + dy)
            for m in spec.movies if m.top_pt != y0]
    gap_l, gap_r = fn.EDGE + w + fn.CLEAR, SLIDE_W - fn.EDGE - w - fn.CLEAR
    for ln in PAIR_KEY:
        if wrapped_lines(ln, PAIR_KEY_PT, gap_r - gap_l, font_path=r"C:\Windows\Fonts\calibrib.ttf", insets_pt=0.0) > 1:
            sys.exit(f"STOP: key line {ln!r} does not fit one line at {PAIR_KEY_PT:g} pt bold")
    key_h = PAIR_KEY_PITCH * len(PAIR_KEY)
    row2_top = fn.ROWS_TOP + h + make.mark_h + ROW_GAP
    if spot is not None:
        return spot_pair_slide(s, shown, row2, make, removed, spot, gap_l, gap_r, row2_top)
    key_top, extra = row2_top + (h - key_h) / 2, ()
    if means is not None:   # the means table, then the key, centered as a group in row 2's gap
        fovs = [(0 if m.left_pt < SLIDE_W / 2 else 1, col_key(Path(m.movie_path).stem),
                 [""] * 4 if Path(m.movie_path).stem in removed else means_for(Path(m.movie_path).stem, means, offset, decimals))
                for m in row2]
        if not any(v for _, _, vals in fovs for v in vals):
            means = None   # every FOV removed: no table, the key stays centered
    if means is not None:
        _, table_h = means_boxes(fovs, gap_l, gap_r, 0.0)
        group_h = table_h + MEANS_KEY_GAP + key_h
        if group_h > h:
            sys.exit(f"STOP: means table and key ({group_h:.0f} pt) are taller than a movie ({h:.0f} pt)")
        table_top = row2_top + (h - group_h) / 2
        extra = tuple(means_boxes(fovs, gap_l, gap_r, table_top)[0])
        key_top = table_top + table_h + MEANS_KEY_GAP
        shown = shown + [vals for _, _, vals in fovs]   # checked against the slide's text with its other values
    key = fn.box("\r".join(PAIR_KEY), gap_l, key_top, gap_r - gap_l, key_h, PAIR_KEY_PT, "center",
                 bold=True, pitch=PAIR_KEY_PITCH)
    return SlideSpec(tuple(s.textboxes) + extra + (key,), tuple(s.movies) + tuple(row2), s.pictures), shown


def spot_pair_slide(s, shown, row2, make, removed, spot, gap_l, gap_r, row2_top):
    """pair_slide with the spot rows (config fov_numbers.spot_rows): the 10 rows from the top movie's top down to the
    counts table, the table ending at the bottom movie's lower edge, the key between the movies of each side whose
    movie is not excluded. spot: {"rows": {stack: row}, "counts": {stack: row}}. Returns (SlideSpec, values shown)."""
    import fov_numbers as fn
    w, h = make.movie_w, make.movie_h
    top1 = min(m.top_pt for m in s.movies)
    fovs = []   # (side, cell type, 10 spot values or None, 4 counts or None)
    for m in row2:
        stem = Path(m.movie_path).stem
        side, ctype = (0 if m.left_pt < SLIDE_W / 2 else 1), col_key(stem)
        if stem in removed:
            fovs.append((side, ctype, None, None))
            continue
        r, c = spot["rows"].get(stem), spot["counts"].get(stem)
        if r is None or c is None:
            sys.exit(f"STOP: {stem}: no row in the spot csv" if r is None else f"STOP: {stem}: no row in the counts csv")
        fovs.append((side, ctype, [spot_fmt(r[x[3]], x[2]) for x in spot.get("rows_def", SPOT_ROWS) if x[0] == "val"],
                     [mean_text(c[col], 0.0, spot.get("counts_decimals", 1)) for col in SPOT_COUNTS_COLS]))
    extra, pics = (), ()
    left = bool(spot.get("movies_left"))   # FF 2026-12-02, relayed: "put movies right next to one another; tables to
    if left:                               # right (text near top not bottom)": CAT and FMC movies side by side at the
        x_fmc = fn.EDGE + w + fn.EDGE      # left, CAT / FMC, the rows and the counts table from the top in the column
        gap_l, gap_r = x_fmc + w + fn.CLEAR, SLIDE_W - fn.EDGE   # right of them (collab deck)
    band = MOVIE_LABEL_BAND if left and spot.get("movie_labels") else 0.0
    if band:   # FF 2026-12-02, relayed: "put CAT and FMC above! make it clear what is what": every movie and the boxes
        from dataclasses import replace   # with them (marks) move down by the label band; the footer stays
        dn = lambda o: replace(o, top_pt=o.top_pt + band) if top1 - 0.5 <= o.top_pt < row2_top + h else o  # noqa: E731
        s = SlideSpec(tuple(dn(t) for t in s.textboxes), tuple(dn(m) for m in s.movies), tuple(dn(pc) for pc in s.pictures))
        row2 = [dn(m) for m in row2]
        top1, row2_top = top1 + band, row2_top + band
        foot_top = min((t.top_pt for t in s.textboxes if t.top_pt >= row2_top + h - 0.5), default=SLIDE_H)
        if row2_top + h > foot_top + 0.5:
            sys.exit(f"STOP: movie labels: the bottom movies reach {row2_top + h:.1f} pt, the footer starts at {foot_top:.1f} pt")
    if any(f[2] for f in fovs):   # every movie excluded: no rows, no table
        counts = [(sd, ct, cn or [""] * 4) for sd, ct, _, cn in fovs]
        _, table_h = means_boxes(counts, gap_l, gap_r, 0.0, head=SPOT_COUNTS_HEAD)
        table_top = row2_top + h - table_h
        rows_top, rows_bottom = top1, table_top - SPOT_CLEAR
        if left:   # the rows as one block under the CAT / FMC line, the table under them
            rd = spot.get("rows_def") or SPOT_ROWS
            n = len(rd)
            n_sec = sum(1 for i, r in enumerate(rd) if i and r[0] == "group" and rd[i - 1][0] != "group")
            if spot.get("compact_gap") is None:
                sys.exit("STOP: spot_rows.movies_left needs compact_gap")
            lab_pt = float(spot.get("lab_pt") or SPOT_LAB_PT)
            rows_h = (n * SPOT_LAB_PITCH * lab_pt / SPOT_LAB_PT + SPOT_TIGHT * (n - 1 - n_sec)
                      + float(spot["compact_gap"]) * n_sec)
            rows_top = top1 + LEFT_HEAD_H
            rows_bottom = rows_top + rows_h
            table_top = rows_bottom + SPOT_CLEAR
        rows_b, pics = spot_block([(sd, ct, v) for sd, ct, v, _ in fovs], gap_l, gap_r, rows_top, rows_bottom,
                                  spot.get("rows_def"), spot.get("compact_gap"), spot.get("lab_pt"), spot.get("val_pt"))
        extra = tuple(means_boxes(counts, gap_l, gap_r, table_top, head=SPOT_COUNTS_HEAD)[0]) + tuple(rows_b)
        if spot.get("takeaway"):   # bold, centered in the column under the counts table (FF 2026-12-02, relayed)
            if not left:
                sys.exit("STOP: spot_rows.takeaways needs movies_left")
            t_pt = float(spot.get("takeaway_pt", TAKEAWAY_PT))
            t_top, t_bot = table_top + table_h + TAKEAWAY_GAP, row2_top + h
            t_h = takeaway_lines(spot["takeaway"], t_pt, gap_r - gap_l) * 1.2 * t_pt
            if t_h > t_bot - t_top:
                sys.exit(f"STOP: the takeaway needs {t_h:.0f} pt under the counts table, {t_bot - t_top:.0f} pt free")
            extra += (takeaway_box(spot["takeaway"], gap_l, t_top + (t_bot - t_top - t_h) / 2, gap_r - gap_l, t_h,
                                   t_pt, align="center"),)
        shown = shown + [v for _, _, v, _ in fovs if v] + [cn for *_, cn in fovs if cn]
    if row2_top - (top1 + h) < SPOT_KEY_PITCH:
        sys.exit("STOP: no room for the key line between the movies")
    if wrapped_lines(SPOT_KEY, SPOT_KEY_PT, w, font_path=FONT_FILE_BOLD, insets_pt=0.0) > 1:
        sys.exit(f"STOP: the key does not fit one line at {SPOT_KEY_PT:g} pt in the movie width {w:.0f} pt")
    if left:   # the right-hand movies and their marks move next to the left ones; CAT / FMC go over the columns
        from dataclasses import replace
        dx = SLIDE_W - fn.EDGE - w - x_fmc
        mv = lambda o: replace(o, left_pt=o.left_pt - dx) if o.left_pt > SLIDE_W / 2 and o.top_pt >= top1 - 0.5 else o  # noqa: E731
        tbs = []
        for tb in s.textboxes:
            if tb.text in CELL_TYPES and tb.top_pt < top1:   # the title band's CAT / FMC
                lc = tb.left_pt + tb.width_pt / 2 < SLIDE_W / 2   # its column (one-type slides: FMC + FMC, Dec 2026)
                tb = replace(tb, left_pt=gap_l if lc else gap_r - tb.width_pt, top_pt=top1,
                             height_pt=LEFT_HEAD_H, align="left" if lc else "right")
                tbs.append(tb)   # placed: not moved with the movies
                continue
            tbs.append(mv(tb))
        s = SlideSpec(tuple(tbs), tuple(mv(m) for m in s.movies), tuple(mv(pc) for pc in s.pictures))
        row2 = [mv(m) for m in row2]
        if band:   # bold, in the cell type's color, centered over each top movie, in the band under the title
            labs = tuple(TextboxSpec(ct, m.left_pt, top1 - band - 2.0, w, band + 2.0, MOVIE_LABEL_PT, bold=True,
                                     align="center", anchor="middle", font_name=FONT, color_rgb=COLOR_BGR[ct],
                                     side_margin_pt=0.0, vert_margin_pt=0.0)
                         for m in s.movies for ct in [col_key(Path(m.movie_path).stem)])
            s = SlideSpec(tuple(s.textboxes) + labs, s.movies, s.pictures)
    mid = (top1 + h + row2_top) / 2
    keys = tuple(fn.box(SPOT_KEY, m.left_pt, mid - SPOT_KEY_PITCH / 2, w, SPOT_KEY_PITCH, SPOT_KEY_PT, "center",
                        bold=True) for m in s.movies if Path(m.movie_path).stem not in removed)
    return SlideSpec(tuple(s.textboxes) + extra + keys, tuple(s.movies) + tuple(row2),
                     tuple(s.pictures) + tuple(pics)), shown


def _pair_file_checks(k, want_top, want_bot, vids):
    """check_pairs, the part that reads the movie files (run in a thread per slide): frame counts top / bottom, the
    embedded movies byte-identical to the files, each still image its own movie's first frame."""
    import hashlib
    import io
    import numpy as np
    md5 = lambda b: hashlib.md5(b).hexdigest()   # noqa: E731
    problems = []
    for a, b_ in zip(want_top, want_bot):
        if a.name != b_.name or b_.parent.parent.name != "frame" or a.parent.parent.name == "frame":
            problems.append(f"slide {k + 1}: {b_} is not the per-frame movie of {a}")
        elif sum(1 for _ in iio.imiter(a)) != sum(1 for _ in iio.imiter(b_)):
            problems.append(f"slide {k + 1}: {a.name}: frame counts differ top / bottom")
    y_top = vids[0][0] if vids else 0
    got_top = [v[2] for v in vids if v[0] == y_top]
    got_bot = [v[2] for v in vids if v[0] != y_top]
    if got_top != [md5(p.read_bytes()) for p in want_top] or got_bot != [md5(p.read_bytes()) for p in want_bot]:
        problems.append(f"slide {k + 1}: embedded movies differ from the files (top {len(got_top)}, "
                        f"bottom {len(got_bot)})")
    # each still image shown before play is its own movie's first frame (2026-11-23: a movie and its per-frame
    # copy shared a poster file name, so the top row showed the per-frame poster)
    for v, p in zip([v for v in vids if v[0] == y_top] + [v for v in vids if v[0] != y_top], want_top + want_bot):
        shown_img = np.asarray(Image.open(io.BytesIO(v[3])).convert("L"), float) if v[3] else None
        first = np.asarray(Image.fromarray(iio.imread(p, index=0)).convert("L"), float)
        if shown_img is None or shown_img.shape != first.shape or np.abs(shown_img - first).mean() > 3.0:
            problems.append(f"slide {k + 1}: the still image of {p.parent.parent.name}/{p.name} is not its "
                            "first frame")
    return problems


def check_pairs(prs, entries, only=None, workers=WORKERS, removed=()):
    """Movie-pairs deck: every FOV once on top and once below, the one below its own per-frame movie (same name, from
    a frame folder, same frame count), each slide's embedded movies byte-identical to those files (top row = the
    movies, bottom row = the per-frame movies), the key on every movie slide. Returns (counts, problem lines).
    only: 0-based slides whose movies are checked (an incremental build: the slides it built; the slides it kept are
    byte-identical to the deck checked before); None = every movie slide. The movie files are read in `workers`
    threads, one slide each (1 = serial)."""
    import hashlib
    from concurrent.futures import ThreadPoolExecutor
    problems, tops, bottoms, jobs = [], [], [], []
    md5 = lambda b: hashlib.md5(b).hexdigest()   # noqa: E731
    movie_slides = [(k, e) for k, e in enumerate(entries) if e[0] == "movie"]
    n_key = 0
    for k, e in movie_slides:
        want_top = [ps[0] for _, ps in e[2] if ps]
        want_bot = [ps[1] for _, ps in e[2] if ps]
        tops += want_top
        bottoms += want_bot
        slide = prs.slides[k]
        n_spot = sum(1 for sh in slide.shapes if sh.has_text_frame and sh.text_frame.text == SPOT_KEY)
        if n_spot:   # spot-rows slide: the key once between the movies of each side whose movie is not excluded
            want_keys = sum(1 for p in want_top if p.stem not in removed)
            if n_spot == want_keys:
                n_key += 1
            else:
                problems.append(f"slide {k + 1}: {n_spot} key lines, expected {want_keys}")
        elif sum(1 for sh in slide.shapes if sh.has_text_frame and sh.text_frame.text == "\n".join(PAIR_KEY)) == 1:
            n_key += 1
        elif not all(p.stem in removed for p in want_top):
            problems.append(f"slide {k + 1}: scaling key not there exactly once")
        if only is not None and k not in only:
            continue
        vids = []   # (top, left, md5 of the embedded movie, still image bytes), read here, in the main thread
        for sh in slide.shapes:
            link = sh._element.xpath(".//a:videoFile/@r:link")
            if link:
                blip = sh._element.xpath(".//a:blip/@r:embed")
                vids.append((sh.top, sh.left, md5(slide.part.related_part(link[0]).blob),
                             slide.part.related_part(blip[0]).blob if blip else b""))
        vids.sort(key=lambda v: (v[0], v[1]))
        jobs.append((k, want_top, want_bot, vids))
    if workers > 1 and len(jobs) > 1:
        with ThreadPoolExecutor(min(workers, len(jobs))) as ex:
            results = list(ex.map(lambda j: _pair_file_checks(*j), jobs))
    else:
        results = [_pair_file_checks(*j) for j in jobs]
    problems += [p for r in results for p in r]
    stems_top, stems_bot = [p.stem for p in tops], [p.stem for p in bottoms]
    if len(set(stems_top)) != len(stems_top) or sorted(stems_top) != sorted(stems_bot):
        problems.append("a FOV is on top more than once, or the top and bottom FOVs differ")
    return {"movie slides": len(movie_slides), "FOVs on top": len(set(stems_top)), "FOVs below": len(set(stems_bot)),
            "key": n_key, "movies checked on slides": len(jobs)}, problems


def movie_notes_for(entry, notes):
    """The config's movie_notes that go on this movie slide: its day matches and a column of that cell type has a
    movie (FF 2026-11-23, relayed: "'20260924 d4' the cat fov here look very weird lots of punctate tgt. this needs to
    be noted"; place: "On d4 movie slides")."""
    return [n for n in (notes or []) if entry[3] == n["day"] and any(c == n["ctype"] and ps for c, ps in entry[2])]


def movie_note_box(text, make, numbers_layout):
    """The note in the red-mark slot under the bottom movie of the left column (empty on a day with no removed FOV),
    grey, one line at the mark size; the same position on every slide."""
    import fov_numbers as fn
    top = (fn.ROWS_TOP if numbers_layout else ROWS_TOP) + 2 * make.movie_h + make.mark_h + ROW_GAP
    left0 = fn.EDGE if numbers_layout else make.left0
    width = fn.MARK_W if numbers_layout else make.movie_w + COL_GAP
    left = min(max(left0 + make.movie_w / 2 - width / 2, 0.0), SLIDE_W - width)
    if wrapped_lines(text, MARK_PT, width, insets_pt=0.0) > 1:
        sys.exit(f"STOP: movie note {text!r} does not fit one line at {MARK_PT:g} pt")
    return TextboxSpec(text, left, top, width, make.mark_h or MARK_H, MARK_PT, bold=False, color_rgb=GREY_BGR,
                       font_name=FONT, anchor="top", side_margin_pt=0.0, vert_margin_pt=0.0)


def title_one_line(title, pt=TITLE_PT):
    """True when a slide title fits one line of the title band (bold, subscripts measured at about 60%)."""
    t = SUBSCRIPT_RE.sub(lambda m: m.group()[:max(1, round(0.6 * len(m.group())))], title)
    return wrapped_lines(t, pt, DT_W, font_path=FONT_FILE_BOLD, slack=1.0) == 1


def split_figures(figs):
    """A figure entry with `split` (a list of {png, p, title_suffix}) becomes one slide per part, the same title,
    bullets and footer on each (EMCCD summary deck, the director 2026-12-02: four day columns as two figures). Each
    part's title gets its title_suffix only when every part's title then fits one line; otherwise all keep the plain
    title (printed). To go back to one figure: drop `split`, give the entry png and side.p."""
    out = []
    for f in figs:
        if "split" not in f:
            out.append(f)
            continue
        base = {k: v for k, v in f.items() if k != "split"}
        titles = [f["title"] + part.get("title_suffix", "") for part in f["split"]]
        plain = not all(title_one_line(t) for t in titles)
        if plain:
            print(f"  '{f['title']}': split titles with suffixes do not fit one line; same title on every part")
        for part, t in zip(f["split"], titles):
            out.append(dict(base, png=part["png"], title=f["title"] if plain else t,
                            side=dict(base.get("side") or {}, p=list(part.get("p", [])))))
    return out


def config_plan(cfg, version="movie", pairs=False):
    """Every slide of the all-days deck, in order: ("slide", SlideSpec) for the title page, details slides and day
    dividers, ("movie", title, columns, day) for movie slides. Movie titles count that day's movie slides.
    cfg["layout"] (optional) holds FF's open layout choices: details_title_pt, one_type, start, day_dividers."""
    layout = cfg.get("layout") or {}
    if cfg.get("columns"):   # one cell type, two wells side by side (December 3 2026)
        apply_columns(cfg["columns"])
    if cfg.get("labels"):   # CAT vs FMC, each well labeled (20261203_d3)
        apply_labels(cfg["labels"])
    tp = cfg.get("title_page")   # optional: a small test deck may have none (threshold trial, director 2026-12-02)
    entries = [("slide", title_page(tp["title"], tp["subtitle"]))] if tp else []
    figs = split_figures(cfg.get("figures") or [])
    for f in figs:
        if "divider" in f:   # a section divider among the figure slides (results deck: one section per experiment)
            continue
        if not (f.get("title") or "").strip():
            sys.exit(f"STOP: metric slide {f.get('png', '')} has no title yet (FF picks it)")
        if "png" in f and not f["png"]:
            sys.exit(f"STOP: metric slide '{f['title']}' has no figure path yet")
        if "png" not in f and "pair" not in f and "grid" not in f and not f.get("bullets"):
            sys.exit(f"STOP: text slide '{f['title']}' has no approved body yet")
    for d in cfg["details"]:
        if not d.get("bullets"):
            sys.exit(f"STOP: text slide '{d['title']}' has no approved body yet")
    # own_bullet_pt: true on a text entry among the figures = sized on its own (own_fit_pt), so that one slide's longer
    # text leaves every other text slide's size alone (the director 2026-11-25, slide 107: "reduce the body text of
    # slide 107 uniformly to the largest size that fits ... if that would go below 14 pt, stop").
    bullet_pt = deck_bullet_pt(list(cfg["details"]) + [f for f in figs if "bullets" in f and not f.get("own_bullet_pt")
                                                       and not f.get("bullet_pt")],
                               float(layout.get("details_pt_min", 22)))
    print(f"details bullets {bullet_pt:g} pt (reference deck 26 pt)")
    details = cfg["details"]
    if pairs:   # movie-pairs deck: a details entry with pairs_split becomes those slides, at the deck's bullet size
        details = [x for d in details for x in (d.get("pairs_split") or [d])]
        for d in details:
            if bullets_height(d["bullets"], bullet_pt) > BUL_H:
                sys.exit(f"STOP: text slide '{d['title']}' does not fit its box at {bullet_pt:g} pt")
    for d in details:
        entries.append(("slide", details_slide(d["title"], d["bullets"], d.get("caption", ""), bullet_pt,
                                               layout.get("details_title_pt", TITLE_PT), d.get("reference", ""))))
    for d in cfg["days"]:
        if d.get("divider"):   # a section divider before this day's movies (e.g. "Confocal Movies")
            entries.append(("slide", divider_slide(d["divider"])))
        for t in d.get("details") or []:   # text slides of this section after its divider (e.g. its acquisition),
            if not t.get("bullets"):        # each sized on its own so the deck's other text slides keep their size
                sys.exit(f"STOP: text slide '{t['title']}' has no body yet")
            entries.append(("slide", details_slide(t["title"], t["bullets"], t.get("caption", ""),
                                                   own_fit_pt(t, bullet_pt, float(t.get("min_bullet_pt", 14))),
                                                   layout.get("details_title_pt", TITLE_PT), t.get("reference", ""))))
        if layout.get("day_dividers"):
            entries.append(("slide", divider_slide(d["day"].replace("_", " "))))
        entries += [("movie", None, cols, d["day"])
                    for cols in day_plan(d["movies_root"], d["day"], version, layout, d.get("wells"), d.get("fovs"))]
    if pairs:   # one slide per row of the current movie slides: (column, [movie, its per-frame movie])
        entries = [x for e in entries for x in ([e] if e[0] != "movie" else pair_entries(e))]
        entries = repair_one_type(entries)
        if COLUMNS:   # each column labeled by its movie's well (config columns / labels)
            entries = [(e[0], e[1], [(col_key(ps[0].stem) if ps else c, ps) for c, ps in e[2]], e[3])
                       if e[0] == "movie" else e for e in entries]
    # first_only on a day: only that day's first movie slide that shows no excluded movie (summary decks, the director
    # 2026-12-02: "slide 6 = the first movie slide of TGT_confocal_Aug_2025.pptx"; EMCCD: "first movie slide without
    # an excluded movie")
    first_only = {d["day"] for d in cfg["days"] if d.get("first_only")}
    gone = set(removed_marks(cfg)) if first_only else set()
    kept = set()
    entries = [e for e in entries if not (e[0] == "movie" and e[3] in first_only and (
        e[3] in kept or any(m.stem in gone for _, ms in e[2] for m in ms) or kept.add(e[3])))]
    for f in figs:   # metric slides at the end (FF 2026-11-23: "quant results ... moved to end")
        if "divider" in f:
            entries.append(("slide", divider_slide(f["divider"])))
        elif "pair" in f:   # an example slide: two figures at one scale, a label over each
            entries.append(("slide", example_pair_slide(f["title"], f["pair"], f.get("note", ""),
                                                        title_raise=float(cfg.get("title_raise", 0.0)))))
        elif "grid" in f:   # several figures on one slide, one scale (grid_slide)
            g = f["grid"]
            entries.append(("slide", grid_slide(f["title"], g["header"], g["rows"], f.get("note", ""),
                                                g.get("key", CELL_TYPES))))
        elif "png" in f:
            # labels_at per figure (e.g. the per-well figures, laid out unlike the per-day ones), else the deck's
            entries.append(("slide", figure_slide(f["title"], f["png"],
                                                  labels_at=None if f.get("side") else f.get("labels_at", cfg.get("figure_labels_at")),
                                                  note=f.get("note", ""),
                                                  label_types=f.get("label_types", CELL_TYPES),
                                                  experiment=f.get("experiment", ""),
                                                  experiment_pt=float(f.get("experiment_pt", HEAD_PT)),
                                                  label_pt=float(f.get("label_pt", HEAD_PT)),
                                                  title_raise=float(cfg.get("title_raise", 0.0)),
                                                  note_beside=bool(f.get("note_beside", False)),
                                                  fit_grow=bool(f.get("fit_grow", False)),
                                                  side_text=f.get("side"), footer=f.get("footer"),
                                                  below_text=f.get("below"),
                                                  takeaway=f.get("takeaway", ""),
                                                  takeaway_pt=float(layout.get("takeaway_pt", TAKEAWAY_PT)))))
        else:   # a text slide among the metric slides (e.g. the definitions slide)
            pt = own_fit_pt(f, bullet_pt, float(f.get("min_bullet_pt", 14))) if f.get("own_bullet_pt") else bullet_pt
            if f.get("bullet_pt"):   # a fixed size (the collab deck's "Major Puzzle" slide, FF 2026-12-02: large)
                pt = float(f["bullet_pt"])
                if bullets_height(f["bullets"], pt) > BUL_H:
                    sys.exit(f"STOP: text slide '{f['title']}' does not fit its box at {pt:g} pt")
            entries.append(("slide", details_slide(f["title"], f["bullets"], f.get("caption", ""), pt,
                                                   layout.get("details_title_pt", TITLE_PT), f.get("reference", ""),
                                                   title_raise=float(cfg.get("title_raise", 0.0)),
                                                   experiment=f.get("experiment", ""),
                                                   experiment_pt=float(f.get("experiment_pt", HEAD_PT)))))
    if layout.get("movies_last"):   # movie slides after the figure slides (collab deck, the director 2026-12-02)
        entries = [e for e in entries if e[0] != "movie"] + [e for e in entries if e[0] == "movie"]
    # Movie titles count that day's movie slides (FF 2026-11-23, relayed: "it should be (slide X of Y) where Y is the
    # number of slides for that particular day"), as the d5 deck read on 11-22: "20260925 d5 (slide 1 of 11)".
    per_day = {}
    for e in entries:
        if e[0] == "movie":
            per_day[e[3]] = per_day.get(e[3], 0) + 1
    fixed = {d["day"]: d["title"] for d in cfg["days"] if d.get("title")}   # a day's own movie title, if set
    seen, out = {}, []
    for e in entries:
        if e[0] == "movie":
            seen[e[3]] = seen.get(e[3], 0) + 1
            e = (e[0], fixed.get(e[3]) or f"{e[3].replace('_', ' ')} (slide {seen[e[3]]} of {per_day[e[3]]})",
                 e[2], e[3])
        out.append(e)
    return out


def check_day_titles(prs, fixed=()):
    """On the saved deck: every slide with a movie has one title "<day> (slide X of Y)"; per day, X runs 1..Y in deck
    order with no gaps and Y equals the number of movie slides of that day. A slide carrying one of the `fixed` titles
    (a day's own title, config days[].title) is skipped. Returns ({day: Y}, problem lines)."""
    title_re = re.compile(r"^(?P<day>.+) \(slide (?P<x>\d+) of (?P<y>\d+)\)$")
    found, problems = [], []
    for k, slide in enumerate(prs.slides, 1):
        if not any(sh._element.xpath(".//a:videoFile") for sh in slide.shapes):
            continue
        if any(sh.has_text_frame and sh.text_frame.text in fixed for sh in slide.shapes):
            continue
        titles = [m for sh in slide.shapes if sh.has_text_frame for m in [title_re.match(sh.text_frame.text)] if m]
        if len(titles) != 1:
            problems.append(f"slide {k}: {len(titles)} '(slide X of Y)' titles")
            continue
        found.append((k, titles[0]["day"], int(titles[0]["x"]), int(titles[0]["y"])))
    counts = {}
    for _, day, _, _ in found:
        counts[day] = counts.get(day, 0) + 1
    seen = {}
    for k, day, x, y in found:
        seen[day] = seen.get(day, 0) + 1
        if x != seen[day] or y != counts[day]:
            problems.append(f"slide {k}: '{day} (slide {x} of {y})', expected slide {seen[day]} of {counts[day]}")
    return counts, problems


def fov_name(well, position, label=None):
    """The FOV's name as its movie caption writes it: ("FMC_W1", 1) -> "FMC W1 FOV1"; with a well label (config
    well_labels, e.g. "FMC C8" for the August 2025 chambers: FF 2026-11-30, relayed: "Yes, C8 and C9") -> "FMC C8 FOV1"."""
    return f"{label or well.replace('_', ' ')} FOV{int(position)}"


def well_label(well_labels, day, well):
    """The config's well_labels[day][well] ("FMC_W8" -> "FMC C8"), else None (the well as the file name writes it)."""
    return ((well_labels or {}).get(day) or {}).get(well)


SUBSCRIPT_RE = re.compile(r"(?<=I)(under|away)\b")   # "Iunder", "Iaway" in slide text: the subscript part


def subscript_ranges(text):
    """1-based (start, length) of each "under" / "away" written as a subscript of I (TextboxSpec.subscripts)."""
    return [(m.start() + 1, len(m.group())) for m in SUBSCRIPT_RE.finditer(text)] or None


def removed_marks(cfg):
    """{movie stem: mark text} from the config's removed_fovs groups (day, well, positions, mark). A mark may hold
    {fov}: the FOV's name as the movie's caption writes it ("FMC W1 FOV1", fov_name), and {value}: that FOV's
    `value_column` from the config's fov_numbers csv, as the csv writes it (read by script)."""
    rows = None
    out = {}
    for g in cfg.get("removed_fovs") or []:
        for p in g["positions"]:
            mark = g["mark"].replace("{fov}", fov_name(g["well"], p, well_label(cfg.get("well_labels"), g["day"],
                                                                                 g["well"])))
            if "{value}" in mark:
                if rows is None:
                    import fov_numbers as fn
                    rows = fn.load_rows(cfg["fov_numbers"]["csv"])   # one csv or a list
                r = rows[(g["day"], g["well"].replace("_", " "), p)]
                if r["removed"] != "yes" or not r[g["value_column"]].strip():
                    sys.exit(f"STOP: {g['day']} {g['well']} p{p:02d}: csv removed={r['removed']}, "
                             f"{g['value_column']}={r[g['value_column']]!r}")
                mark = mark.format(value=r[g["value_column"]].strip())
            out[f"{g['day']}_{g['well']}_p{p:02d}"] = mark
    return out


def check_removed_marks(out, entries, removed, well_labels=None):
    """Exactly the removed movies carry a mark, each mark directly under its own movie, and that movie's embedded
    file byte-identical to the removed stack's mp4. Stops on failure."""
    from pptx import Presentation
    paths = {p.stem: p for e in entries if e[0] == "movie" for _, ps in e[2] for p in ps
             if p.parent.parent.name != "frame"}   # a movie-pairs deck marks only the movie, not its per-frame copy
    want = {s for s in removed if s in paths}
    found = []
    prs = Presentation(str(out))
    for k, slide in enumerate(prs.slides):
        vids = []
        for sh in slide.shapes:
            link = sh._element.xpath(".//a:videoFile/@r:link")
            if link:
                vids.append((sh, slide.part.related_part(link[0]).blob))
        for sh in slide.shapes:
            if not (sh.has_text_frame and sh.text_frame.text in set(removed.values())):
                continue
            above = [(v, blob) for v, blob in vids if abs(v.top + v.height - sh.top) < 12700
                     and v.left < sh.left + sh.width / 2 < v.left + v.width]
            if len(above) != 1:
                sys.exit(f"CHECK FAIL: slide {k + 1}: mark '{sh.text_frame.text}' is not under exactly one movie")
            stem = next((s for s in want if paths[s].read_bytes() == above[0][1]), None)
            if stem is None or removed[stem] != sh.text_frame.text:
                sys.exit(f"CHECK FAIL: slide {k + 1}: mark '{sh.text_frame.text}' is under a movie not listed with it")
            # The mark no longer has to name the movie (FF 2026-12-01, relayed: mark "just excluded."); the movie's
            # burned-in caption right above it names the FOV.
            found.append(stem)
    if sorted(found) != sorted(want):
        sys.exit(f"CHECK FAIL: marked {sorted(found)}, expected {sorted(want)}")
    print(f"CHECK {len(found)} removed movie(s) marked, each under its own stack: PASS")


def definitions_for(numbers, day):
    """The footer definition lines of a day's movie slides: the config's fov_numbers.definitions_by_day[day], else its
    definitions, else None (FF's approved lines, fov_numbers.DEF_LINES)."""
    return ((numbers or {}).get("definitions_by_day") or {}).get(day) or (numbers or {}).get("definitions")


def offset_for(fov_means, day):
    """The camera offset subtracted from a day's means: fov_means.offset, a number or {day: number}."""
    off = (fov_means or {}).get("offset", 0)
    if isinstance(off, dict):
        if day not in off:
            sys.exit(f"STOP: fov_means.offset has no value for {day}")
        off = off[day]
    return float(off)


def deck_specs(entries, make, removed=None, numbers=None, movie_notes=None, pairs=False, fov_means=None):
    """Every slide's SlideSpec, in deck order (no poster is written here), and {slide index: values shown} for the
    per-slide numbers check."""
    shown = {}
    slides = [e[1] if e[0] == "slide" else make(e[1], e[2]) for e in entries]
    means = load_means(fov_means["csv"]) if fov_means else None   # config fov_means: {csv: {day: path}, slides}
    spot = None
    if numbers and numbers.get("spot_rows"):   # config fov_numbers.spot_rows: {csv: {day: path}, counts_csv: {...}}
        if not pairs:
            sys.exit("STOP: fov_numbers.spot_rows needs --pairs")
        spot = {"rows": load_by_stack(numbers["spot_rows"]["csv"]),
                "counts": load_by_stack(numbers["spot_rows"]["counts_csv"]),
                "counts_decimals": numbers["spot_rows"].get("counts_decimals", 1),   # EMCCD: 0 (4-digit counts); or {day: n}
                "compact_gap": numbers["spot_rows"].get("compact_gap"),   # pt; None = rows spread top to bottom
                "movies_left": bool(numbers["spot_rows"].get("movies_left", False)),   # movies side by side, table right
                "movie_labels": bool(numbers["spot_rows"].get("movie_labels", False)),   # CAT / FMC over each movie
                "takeaways": numbers["spot_rows"].get("takeaways") or {},   # {day: bold text}, movies_left only
                "takeaway_pt": float(numbers["spot_rows"].get("takeaway_pt", TAKEAWAY_PT)),
                "lab_pt": numbers["spot_rows"].get("lab_pt"), "val_pt": numbers["spot_rows"].get("val_pt"),   # None = 14 / 16 pt
                "rows_def": (spot_rows_p10(numbers["spot_rows"]["p10_mad"], bool(numbers["spot_rows"].get("cv_row")),
                                           bool(numbers["spot_rows"].get("fov_row")),
                                           bool(numbers["spot_rows"].get("spr_section")),
                                           bool(numbers["spot_rows"].get("away_section", True)))
                             if numbers["spot_rows"].get("p10_mad") else SPOT_ROWS)}
        keep = numbers["spot_rows"].get("rows_keep")   # only these csv columns' rows (collab deck, the director
        if keep:                                        # 2026-12-02); a group heading with no kept row under it goes
            rd = [x for x in spot["rows_def"] if x[0] == "group" or x[3] in keep]
            out = []
            for i, x in enumerate(rd):
                j = i + 1
                while x[0] == "group" and j < len(rd) and rd[j][0] == "group":
                    j += 1
                if x[0] == "val" or (j < len(rd) and rd[j][0] == "val"):
                    out.append(x)
            spot["rows_def"] = out
            if {x[3] for x in spot["rows_def"] if x[0] == "val"} != set(keep):
                sys.exit(f"STOP: spot_rows.rows_keep names column(s) not in the table: {sorted(set(keep) - {x[3] for x in spot['rows_def'] if x[0] == 'val'})}")
        need = {x[3] for x in spot["rows_def"] if x[0] == "val"}
        missing = need - set(next(iter(spot["rows"].values()), {}).keys())
        if missing:
            sys.exit(f"STOP: fov_numbers.spot_rows.csv has no column(s) {sorted(missing)}")
    if numbers:
        import fov_numbers as fn
        rows = fn.load_rows(numbers["csv"])
        for k, e in enumerate(entries):
            if e[0] == "movie":
                if pairs:
                    # 1-based deck slides; a day without a per-frame csv yet (fov_means.csv) gets no table
                    on = means is not None and k + 1 in fov_means.get("slides", [k + 1]) and e[3] in fov_means["csv"]
                    slides[k], shown[k] = pair_slide(slides[k], make, rows, removed or {}, numbers["columns"],
                                                     means if on else None,
                                                     offset_for(fov_means, e[3]) if on else 0.0,
                                                     definitions_for(numbers, e[3]), numbers.get("pending_days", ()),
                                                     (fov_means.get("decimals") or {}).get(e[3], 0) if on else 0,
                                                     all_labels=bool(numbers.get("all_labels")),
                                                     spot=(dict(spot, counts_decimals=spot_decimals(spot, e[3]),
                                                                takeaway=(spot.get("takeaways") or {}).get(e[3], ""))
                                                           if spot and e[3] in numbers["spot_rows"]["csv"] else None))
                else:
                    slides[k], shown[k] = fn.numbers_slide(slides[k], make, rows, removed or {}, numbers["columns"],
                                                           definitions=definitions_for(numbers, e[3]),
                                                           pending_days=numbers.get("pending_days", ()),
                                                           all_labels=bool(numbers.get("all_labels")))
    for k, e in enumerate(entries):   # config movie_notes: one grey line on the movie slides of a day and cell type
        if e[0] == "movie":
            for n in movie_notes_for(e, movie_notes):
                slides[k] = SlideSpec(tuple(slides[k].textboxes) + (movie_note_box(n["text"], make, bool(numbers)),),
                                      slides[k].movies, slides[k].pictures)
    return slides, shown


def check_source_images(out, slides):
    """Every figure picture in the deck byte-identical to its source PNG (PowerPoint downsamples some on save;
    build_movie_deck_via_com(restore_pictures=True) puts the source bytes back). Stops on a mismatch."""
    from pptx import Presentation
    from ppt_image_inserter.movies import _matched_pictures
    prs = Presentation(str(out))
    for k, spec in enumerate(slides):
        for shape, pic in _matched_pictures(prs.slides[k], spec, k):   # by place, not shape order
            if shape.image.blob != Path(pic.image_path).read_bytes():
                sys.exit(f"CHECK FAIL: slide {k + 1} picture is not byte-identical to {pic.image_path}")


def build_entries(entries, out, approved, removed=None, numbers=None, movie_notes=None, pairs=False, base=None,
                  timer=None, fov_means=None, well_labels=None, fixed_titles=()):
    """Build the deck from entries, run the movie/autoplay check and the text checks; returns (the saved deck as a
    python-pptx Presentation, the 0-based slides built this run). removed: {movie stem: mark text} (removed_marks).
    numbers: the config's `fov_numbers` ({csv, columns}): every movie slide then carries each FOV's four values beside
    its movie (fov_numbers.py, the layout FF approved 2026-11-23), checked against the csv after the build.
    base: an existing deck of these entries: build only the changed slides (incremental.update_deck); None: full build,
    which also writes the sidecar a later incremental build reads."""
    timer = timer or StageTimer()
    scratch = Path(make_run_scratch_dir(Path(tempfile.gettempdir()) / "tgt_cat_fmc_posters"))
    try:   # posters in the local temp folder (removed after the build), never next to the movies on Y:
        make = MovieSlideMaker(scratch, removed, mark_room=pairs)
        with timer.stage("slide specs (layout, values, notes)"):
            slides, shown = deck_specs(entries, make, removed, numbers, movie_notes, pairs, fov_means)
        out.parent.mkdir(parents=True, exist_ok=True)
        if base:
            info = incremental.update_deck(slides, str(base), str(out), SLIDE_W, SLIDE_H, loop=True, extra=POSTER_RULE,
                                           prepare=make.write_posters, restore_pictures=True, timer=timer)
            built = [k - 1 for k in info["built"]]
            print(f"INCREMENTAL from {base}: built {len(info['built'])} slide(s) {info['built']}; kept "
                  f"{len(info['kept'])} in place; moved {len(info['moved'])} (old -> new) {info['moved']}; dropped "
                  f"{len(info['dropped'])} {info['dropped']}")
            print("CHECK every kept slide identical to its old slide and every built slide to its fresh build (content "
                  "hash: slide XML, movies, pictures, posters): " + ("PASS" if not info["problems"] else
                  f"FAIL ({len(info['problems'])})" + "".join(f"\n  {p}" for p in info["problems"])))
            n_autoplay = info["autoplay"]
            want_autoplay = sum(1 for k in built if entries[k][0] == "movie")
        else:
            with timer.stage(f"posters ({sum(len(s.movies) for s in slides)} movies)"):
                make.write_posters(slides)
            n_autoplay = build_movie_deck_via_com(slides, str(out), SLIDE_W, SLIDE_H, loop=True,
                                                  restore_pictures=True, timer=timer)
            with timer.stage("write sidecar (slide hashes)"):
                incremental.write_sidecar(str(out), [incremental.spec_hash(s, SLIDE_W, SLIDE_H, True, POSTER_RULE, True)
                                                     for s in slides])
            built = list(range(len(slides)))
            want_autoplay = sum(1 for e in entries if e[0] == "movie")
    finally:
        shutil.rmtree(scratch, ignore_errors=True)
    movies = [e for e in entries if e[0] == "movie"]
    n_movies = sum(len(s.movies) for s in slides)
    expected = sum(len(paths) for e in movies for _, paths in e[2])
    print(f"{out}: {len(slides)} slides ({len(slides) - len(movies)} text, {len(movies)} movie), {n_movies} movies of "
          f"{make.movie_w:.0f} x {make.movie_h:.0f} pt, fps {sorted(make.fps_seen)} (built slides), autoplay set on "
          f"{n_autoplay} built movie slide(s)")
    for k, e in enumerate(entries, 1):
        if e[0] == "movie":
            print(f"  slide {k}: {e[1]} | {describe(e[2], e[3])}")
    if n_autoplay != want_autoplay or n_movies != expected:
        sys.exit(f"CHECK FAIL: expected {expected} movies and autoplay on {want_autoplay} built slide(s)")
    print(f"CHECK {expected} movies, autoplay on {n_autoplay} built movie slide(s): PASS")
    from pptx import Presentation as _P
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    n_pics_expected = sum(len(s.pictures) for s in slides)
    with timer.stage("picture checks"):
        n_pics = sum(1 for sl in _P(str(out)).slides for sh in sl.shapes if sh.shape_type == MSO_SHAPE_TYPE.PICTURE)
        if n_pics != n_pics_expected:
            sys.exit(f"CHECK FAIL: {n_pics} still pictures in the deck, expected {n_pics_expected}")
        if n_pics_expected:
            check_source_images(out, slides)
            print(f"CHECK {n_pics} figure picture(s), each byte-identical to its source PNG: PASS")
    if removed:
        check_removed_marks(out, entries, removed, well_labels)
    # Text checks report, they never stop a build (repo CLAUDE.md). lint_presentation skips slide 1 (title slide).
    text_stage = timer.stage("text, format and value checks")
    text_stage.__enter__()
    from pptx import Presentation
    from ppt_image_inserter.approved_text import deck_strings, load_approved, unapproved
    from ppt_image_inserter.text_lint import lint_presentation
    prs = Presentation(str(out))
    strings = deck_strings(prs)
    if numbers:   # the per-FOV values are csv data, checked against the csv below, not wording
        import fov_numbers as fn
        strings = [(w, t) for w, t in strings if not fn.VALUE_RE.fullmatch(t)]
    problems = lint_presentation(prs) + unapproved(strings, load_approved(approved))
    print(f"TEXT CHECK: {len(problems)} problem(s)" + "".join(f"\n  {p}" for p in problems))
    fmt = check_bullet_format(prs)
    print("CHECK bullet marks, bold main bullets, no 'field' in any form: "
          + ("PASS" if not fmt else f"FAIL ({len(fmt)})" + "".join(f"\n  {p}" for p in fmt)))
    counts, title_problems = check_day_titles(prs, fixed_titles)
    print("CHECK movie titles per day, (slide X of Y) with X = 1..Y and Y = the day's movie slides "
          f"({', '.join(f'{d}: {y}' for d, y in counts.items())}): "
          + ("PASS" if not title_problems else f"FAIL ({len(title_problems)})"
             + "".join(f"\n  {p}" for p in title_problems)))
    sigma = [f"slide {n}: {t!r}" for n, sl in enumerate(prs.slides, 1) for sh in sl.shapes if sh.has_text_frame
             for t in [sh.text_frame.text] if re.search("σ|sigma|labels 3 and 4|Data from Kiet", t, re.I)]
    print(f"CHECK no 'σ', 'sigma', 'labels 3 and 4' or 'Data from Kiet' in the deck text: " + ("PASS" if not sigma else
                                                          f"FAIL ({len(sigma)})" + "".join(f"\n  {p}" for p in sigma)))
    if numbers:
        bad = {k: fn.check_numbers_slide(prs.slides[k], v, definitions_for(numbers, entries[k][3]))
               for k, v in shown.items()}
        bad = {k: v for k, v in bad.items() if v}
        print(f"CHECK on {len(shown)} movie slide(s): every value equals the csv, no text under {fn.MIN_PT:g} pt, "
              "no overlaps: " + ("PASS" if not bad else f"FAIL on {len(bad)} slide(s)" + "".join(
                  f"\n  slide {k + 1}: {p}" for k, ps in bad.items() for p in ps)))
    text_stage.__exit__(None, None, None)
    return prs, built


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    mode = ap.add_mutually_exclusive_group(required=True)
    mode.add_argument("--config", type=Path, help="all-days deck config (YAML)")
    mode.add_argument("--fields", nargs=2, help="two well:position pairs, e.g. W1:1 W1:2")
    mode.add_argument("--full-day", action="store_true", help="every movie of the day, 2 per cell type per slide")
    ap.add_argument("--movies-root", type=Path, help="--fields / --full-day: render output folder")
    ap.add_argument("--day", help="--fields / --full-day: e.g. 20260925_d5")
    ap.add_argument("--version", default="movie", choices=("movie", "day", "frame"))
    ap.add_argument("--out", type=Path, help="deck path (--config: overrides the config's output)")
    ap.add_argument("--slides", help="--config: build only these deck slide numbers, e.g. 1,2,3,4,5,16 (previews)")
    ap.add_argument("--pairs", action="store_true", help="--config: movie-pairs deck (one pair per slide, its "
                    "per-frame movies below; needs --out)")
    ap.add_argument("--from", dest="base", type=Path, help="--config: incremental build of --out from this existing "
                    "deck: only slides whose spec changed are built (needs the deck's sidecar <deck>.slides.json)")
    ap.add_argument("--seed", type=Path, help="--config: check this existing deck against the config's slides and, if "
                    "it matches, write its sidecar so later builds can be incremental; builds nothing")
    args = ap.parse_args()
    timer = StageTimer(EXPECTED_STAGE_S)

    approved = APPROVED_TEXT
    if args.config:
        cfg = yaml.safe_load(args.config.read_text(encoding="utf-8"))
        if cfg.get("stop_build"):   # a config not ready to build says why
            sys.exit(f"STOP: {cfg['stop_build']}")
        out = args.out or Path(cfg["output"])
        approved = args.config.parent / cfg["approved_text"]
    else:
        if not (args.movies_root and args.day and args.out):
            sys.exit("STOP: --fields and --full-day need --movies-root, --day and --out")
        out = args.out
    if (args.base or args.seed) and not args.config:
        sys.exit("STOP: --from and --seed need --config")
    if args.base and args.slides:
        sys.exit("STOP: --from builds the whole deck incrementally; --slides is for preview decks")
    if not args.seed:
        if DECK_DIR not in out.resolve().parents:
            sys.exit(f"STOP: decks go under {DECK_DIR} (PPT_image_inserter output rule), not {out}")
        if out.exists():
            sys.exit(f"STOP: {out} exists and is never overwritten")

    # deck entries in order: ("slide", SlideSpec) or ("movie", title, columns, day)
    if args.config:
        if args.pairs and not args.out and not args.seed:
            sys.exit("STOP: --pairs needs --out (the config's output is the main deck)")
        with timer.stage("plan (config, movie lists)"):
            entries = config_plan(cfg, args.version, pairs=args.pairs)
        if args.slides:   # preview deck: only these deck slides, titles numbered as in the full deck
            keep = {int(n) for n in args.slides.split(",")}
            entries = [e for k, e in enumerate(entries, 1) if k in keep]
    elif args.full_day:
        plan = day_plan(args.movies_root, args.day, args.version)
        entries = [("movie", f"{args.day.replace('_', ' ')} (slide {k} of {len(plan)})", cols, args.day)
                   for k, cols in enumerate(plan, 1)]
    else:
        movie_dir = args.movies_root / args.version / args.day
        cols = [(c, [movie_dir / f"{args.day}_{c}_{w}_p{int(p):02d}.mp4" for w, p in (f.split(":") for f in args.fields)])
                for c in CELL_TYPES]
        entries = [("movie", fields_title(args.day, args.fields), cols, args.day)]

    if args.seed:   # an older deck: check it against its specs, then record its slide hashes
        scratch = Path(make_run_scratch_dir(Path(tempfile.gettempdir()) / "tgt_cat_fmc_posters"))
        try:
            with timer.stage("slide specs (layout, values, notes)"):
                slides, _ = deck_specs(entries, MovieSlideMaker(scratch, removed_marks(cfg), mark_room=args.pairs),
                                       removed_marks(cfg),
                                       cfg.get("fov_numbers"), cfg.get("movie_notes"), args.pairs,
                                       cfg.get("fov_means"))
            with timer.stage("check deck against specs (text, positions, movie and picture bytes), write sidecar"):
                problems = incremental.seed_sidecar(str(args.seed), slides, SLIDE_W, SLIDE_H, True, POSTER_RULE, True)
        finally:
            shutil.rmtree(scratch, ignore_errors=True)
        print(f"CHECK {args.seed.name} matches the config's {len(slides)} slides: " + (
            f"PASS, sidecar written: {incremental.sidecar_path(args.seed)}" if not problems else
            f"FAIL ({len(problems)}), no sidecar written" + "".join(f"\n  {p}" for p in problems[:30])))
        timer.report()
        return 0 if not problems else 1

    prs, built = build_entries(entries, out, approved, removed_marks(cfg) if args.config else None,
                               cfg.get("fov_numbers") if args.config else None,
                               cfg.get("movie_notes") if args.config else None, pairs=args.pairs, base=args.base,
                               fov_means=cfg.get("fov_means") if args.config else None,
                               well_labels=cfg.get("well_labels") if args.config else None, timer=timer,
                               fixed_titles={d["title"] for d in cfg["days"] if d.get("title")} if args.config else ())
    n_read = sum(1 for k in built if entries[k][0] == "movie") if args.pairs else 0
    checks = timer.stage(f"deck checks ({n_read} slides' movies read; pairs, notes, format, labels)")
    checks.__enter__()
    if args.pairs:
        ot = check_one_type(entries)
        print(f"CHECK one-cell-type slides ({sum(1 for e in entries if one_type(e))}): consecutive FOVs of one well, "
              "lower left; a single movie on the left: " + ("PASS" if not ot else f"FAIL ({len(ot)})"
                                                            + "".join(f"\n  {p}" for p in ot)))
        counts, pair_problems = check_pairs(prs, entries, only=set(built),
                                            removed=removed_marks(cfg) if args.config else ())
        print(f"CHECK movie pairs ({', '.join(f'{k} {v}' for k, v in counts.items())}): every FOV once on top and once "
              "below, below = its per-frame movie (same name, frame folder, same frame count), embedded movies "
              "byte-identical to the files, key on every movie slide: "
              + ("PASS" if not pair_problems else f"FAIL ({len(pair_problems)})"
                 + "".join(f"\n  {p}" for p in pair_problems[:20])))
    if args.config and cfg.get("movie_notes"):   # each note on exactly the slides movie_notes_for picks
        for n in cfg["movie_notes"]:
            want = [k for k, e in enumerate(entries, 1) if e[0] == "movie" and movie_notes_for(e, [n])]
            got = [k for k, sl in enumerate(prs.slides, 1)
                   if any(sh.has_text_frame and sh.text_frame.text == n["text"] for sh in sl.shapes)]
            print(f"CHECK note {n['text']!r} on {len(got)} slide(s), the {n['day']} movie slides with a {n['ctype']} "
                  f"FOV ({len(want)}): " + ("PASS" if got == want else f"FAIL (on {got}, expected {want})"))
    if args.slides:   # a preview deck: the whole-deck format and label checks do not apply
        checks.__exit__(None, None, None)
        print(f"deck size {out.stat().st_size / 2**20:.1f} MB (preview of slides {args.slides})")
        timer.report()
        return 0
    # title page and details: every slide before the first movie slide (a pairs_split entry adds slides)
    n_lead = next((k for k, e in enumerate(entries) if e[0] == "movie"), 0) if args.config else 0
    n_fig = len(cfg.get("figures") or []) if args.config else 0   # metric slides, last in the deck
    # (deck index, figures entry) of every metric slide; section dividers among them are not metric slides
    fig_pairs = [(i, f) for i, f in zip(range(len(entries) - n_fig, len(entries)), cfg.get("figures") or [])
                 if "divider" not in f] if args.config else []
    fig_slides = [i for i, _ in fig_pairs]
    text_slides = list(range(1, n_lead)) + fig_slides
    if args.config and all(entries[i][0] == "slide" for i in [0] + text_slides):
        # figure slides: only their title is compared (same band as details)
        fmt_problems = check_against_reference(prs, text_slides, title_only=set(fig_slides))
        print(f"FORMAT CHECK vs {REFERENCE_DECK.name}: {len(fmt_problems)} difference(s)"
              + "".join(f"\n  {p}" for p in fmt_problems))
    pic_slides = [i for i, f in fig_pairs if "png" in f]
    if args.config and pic_slides and cfg.get("figure_labels_at"):
        label_problems = check_figure_labels(prs, pic_slides, {i: f["label_types"] for i, f in fig_pairs
                                                               if "label_types" in f})
        print(f"CHECK CAT/FMC labels and notes on {len(pic_slides)} figure slide(s): "
              + ("PASS" if not label_problems else "FAIL" + "".join(f"\n  {p}" for p in label_problems)))
    for i, f in fig_pairs:
        if "pair" in f:
            pp = check_example_pair_slide(prs, i, f["pair"])
            print(f"CHECK example slide {i + 1}: two figures at one scale, labels over them in their colors, note clear "
                  "of them: " + ("PASS" if not pp else "FAIL" + "".join(f"\n  {p}" for p in pp)))
        if "grid" in f:
            gp = check_grid_slide(prs, i, f["grid"]["rows"])
            print(f"CHECK grid slide {i + 1}: pictures at one scale, inside the slide, no overlaps with each other or "
                  "text: " + ("PASS" if not gp else "FAIL" + "".join(f"\n  {p}" for p in gp)))
    checks.__exit__(None, None, None)
    print(f"deck size {out.stat().st_size / 2**20:.1f} MB")
    timer.report()
    return 0


if __name__ == "__main__":
    sys.exit(main())
