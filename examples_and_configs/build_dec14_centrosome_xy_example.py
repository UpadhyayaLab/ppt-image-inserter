"""12/14 centrosome-slice slides: each cell's x-y slice at the pipeline's centrosome plane, in the single-channels
deck format (add_three_panel_slides of build_h3k27me3_10292026_montage_decks.py), from the three-panel PNGs the
pipeline's writer drew with its arrowhead at the stored centrosome position (render_cent_xy_arrowhead.m), one cell
per slide. Montage session 2026-12-20 (FF: "show the x-y slice where the centroosme is supposed to be. use arrowhead
to point out where pipeline uts centrosome"; example approved: "yes build the decks").

    python build_dec14_centrosome_xy_example.py scale <marker> [<marker> ...] [--base 5.00]
    python build_dec14_centrosome_xy_example.py deck  <marker> --um-per-in X --coarse Y --out <pptx> --manifest <csv> [--png-dir D]
    python build_dec14_centrosome_xy_example.py spots4p <marker> --well W --cell N --out <pptx> --manifest <csv> [--png-dir D]
        [--inplane --dz-below negative|positive [--suffix S] [--panel4-key K] [--csv F] [--count-cols a,b,c,d]
         [--side-png P [--side-key K] [--z-marker up|down]]]
    (all: [--render-root R], default EXP/tests/centrosome_xy_arrowhead_20261220/centexclnuc; spots4p: .../spots4p)

scale: per cell the smallest μm per inch (0.01 steps) at which its tile fits the slide width (beside the id column)
       and height; the distribution; with --base (5.00, montage session 2026-12-20): the coarser scale = the largest
       fitting scale of the cells that do not fit at --base, over all the markers given, and those cells per marker
       (count, %); slides with Hoechst above 20/255 on the window border; windows closer than CENTRE_MARGIN_UM to the
       stored centre on a side that is not the image edge; labels across a window edge. Every well must have its
       cent_xy_arrowhead_cells.csv.
deck:  every drawn cell of the marker's four wells, wells in DEC14_MARKERS order (DMSO 7, Noco 7, DMSO 12, Noco 12
       min), cells by id, one per slide, at --um-per-in; title "<Marker>, slice through pipeline centrosome position,
       <condition> n/N, PRELIMINARY". Writes --manifest (one row per slide: well, cell, source PNG, window, csv
       centre, arrowhead target) for check_cent_xy_deck.py. <out pptx> must lie under Centrin2_noco_cilio_20261214.
       --coarse (montage session 2026-12-20): every cell that does not fit at --um-per-in goes at --coarse, in its
       place in the slide order, footer OWN_FOOT; the list is printed. Stop if a cell does not fit at --coarse, if a
       label crosses a window edge, or if a footer does not fit one line of the footer box (every footer measured).
spots4p: one slide of one cell from its four-panel Cell_<id>_z<NNN>_spots4p.png (montage session, 2026-12-20): see
       the mode's comment. Stops if the arrowhead of any panel is more than 2 px from the csv centre, if a yellow
       circle, the title, a legend, a panel label or the footer does not fit.
A cell is drawn when its csv row has an empty note and its _arrow PNG exists; others are listed as skipped.
Arrowhead: of the pure-white objects of the writer's arrowhead size, the one nearest the csv centre (stop if none,
or a second within 50 px); ruling (b) of the montage session, 2026-12-20. Every build prints the cells checked and
those with a second arrowhead-sized object farther away.
Window (montage session, final window rule, 2026-12-20): the single-channels window (DNA objects + 1.5 μm), grown
until no edge holds smoothed DNA above GROW_LOW (2%), then grown to hold the writer's arrowhead (+ 1.5 μm) and the
csv's stored centre (png_x/png_y_hoechst) plus CENTRE_MARGIN_UM (3.0 μm). The writer's cell-id label is placed from
the writer's code (label_box) and zeroed for DNA detection, so it is no DNA object and does not pull the window; a
label wholly outside the window is not shown; a window that overlaps the label box grows on that side to hold the
whole box (label ruling (a), 2026-12-20; the cells are printed); one still across a window edge stops the build. The csv centre must agree with the arrowhead's own target (tip + the
writer's 5-voxel clearance) within 2 px on every cell, else nothing is built.
"""
import csv
import math
import sys
sys.stdout.reconfigure(encoding="utf-8", errors="replace")
from pathlib import Path
HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parent))
import io
import numpy as np
from PIL import Image
from pptx.enum.text import PP_ALIGN
import build_h3k27me3_10292026_montage_decks as b
import insert_noco_10262026_montage_slides as m

TITLE = "{name}, slice through pipeline centrosome position, "    # the approved example's title (no "three panels")
FOOT = "Arrowhead: pipeline centrosome position. Per-cell contrast. Bars = 5 μm."
# Footer of a cell at its own scale (montage session ruling (b), 2026-12-20: "Shown smaller: 5.83 μm/in (others
# 5.00)"), at FOOT_PT like every other slide
OWN_FOOT = FOOT + " Shown smaller: {own:.2f} μm/in (others {base:.2f})."
FOOT_PT = 18                # m.STRIP_FOOT_FONT_PT, the builder's footer size
# Window (montage session, final window rule, 2026-12-20: "DNA window with grow-low 2%, margin 3.0 μm around the
# stored centrosome position, DNA margin 1.5 μm, the burned-in label not counted as DNA"): the window widens until no
# edge holds smoothed DNA above 2% of the robust max (tp_tile grow_low; the builder's default stays off). Every mode.
GROW_LOW = 0.02
CENTRE_MARGIN_UM = 3.0
LABEL_PAD = 10              # px added around the label for detection: the 3 px Gaussian blur spreads it
PSIZE_UM = 0.065            # resized voxel, Jurkats_Noco_20261214_dataset_common.m:33
A_OFF_VOX = round(0.35 / PSIZE_UM)   # the writer's arrowhead clearance (visualize_..._panels.m:157), 5 voxels
MAX_DIFF_PX = 2.0
RENDER_ROOT = Path(b.DEC14_ROOT) / "tests" / "centrosome_xy_arrowhead_20261220" / "centexclnuc"
SPOTS_ROOT = RENDER_ROOT.parent / "spots4p"
# Four-panel spots example (montage session, 2026-12-20): the fourth panel's label, the right-hand legend and the
# footer, as the montage session gave them
SPOTS_PANEL = "Projection, all planes (Centrin: searched region only)"
SPOTS_LEGEND = [("○ spots averaged", m.YELLOW, None), ("▼ stored position", m.WHITE, "Segoe UI Symbol")]
SPOTS_FOOT = "Stored position = weighted average of the circled spots. Per-cell contrast. Bars = 5 μm."
LEGEND_CLEAR = 0.08         # in: the legends must clear the centred condition label by this much
# In-plane spots example (montage session, 2026-12-20, final wording: one term, "spots found"): panel 4 = the same
# merge slice with the spots found within the plane circled. The legend's "○" is a drawn yellow circle the height of
# the legend text (LEGEND_CIRCLE_*), so PLANE_LEGEND's text starts after it.
PLANE_PANEL = "Merge, spots in this plane circled"
PLANE_LEGEND = [("spots found, in this plane", m.YELLOW, None), ("▼ stored position", m.WHITE, "Segoe UI Symbol")]
PLANE_FOOT = "Stored position = weighted average of all the spots found. Per-cell contrast. Bars = 5 μm."
PLANE_COUNT_ALL = "{n} of {n} spots found are in this plane."
PLANE_COUNT_SOME = "{k} of {n} spots found are in this plane; the others lie from {below} μm below to {above} μm above."
PLANE_COUNT_COLS = ("n_spots_in_plane", "n_spots", "dz_min_um", "dz_max_um")   # the montage session's names
COUNT_PT, COUNT_H = 18, 0.40      # count line: 18 pt regular white, one line, under the panels
SIDE_LABEL = "Side view through stored position, spots in this slice circled"
SIDE_COUNT = "{n} spots found are in this slice."     # montage session, 2026-12-20
SIDE_COUNT_COL = "n_spots_in_side_slice"
SIDE_FOOT_PX = 26                 # bar strip under the side view, as tp_tile's (104 px bar = 5 μm, 2 px in)
LEGEND_CIRCLE_LW = 1.5            # pt, the drawn circle's outline
# Baseline of the legend line below its box top (0.55 in): top inset 0.05 in + Calibri's ascent as PowerPoint sets it
# (calibrated on an exported slide, see legend_circle_d)
LEGEND_BASELINE_EM = 0.952


def legend_circle_d(pt):
    """Diameter in inches of the legend's drawn circle: the ink height of "h" (ascender to baseline) in bold
    Calibri at pt, measured with PIL."""
    from PIL import ImageFont
    f = ImageFont.truetype("C:/Windows/Fonts/calibrib.ttf", pt * 10)
    x0, y0, x1, y1 = f.getbbox("h")
    return (y1 - y0) / 10 / 72


def add_legend_circle(slide, text_start, dia):
    """A yellow open circle (outline LEGEND_CIRCLE_LW pt, outer size dia) one space left of the right legend's text,
    its bottom on the legend's baseline."""
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt
    sp = b.tp_text_w(" ", m.CHAN_FONT_PT)
    base = 0.55 + 0.05 + LEGEND_BASELINE_EM * m.CHAN_FONT_PT / 72
    lw = LEGEND_CIRCLE_LW / 72
    x, y = text_start - sp - dia + lw / 2, base - dia + lw / 2
    c = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(dia - lw), Inches(dia - lw))
    c.fill.background()
    c.line.color.rgb = m.YELLOW
    c.line.width = Pt(LEGEND_CIRCLE_LW)
    c.shadow.inherit = False
    c.name = "legend circle"
    print(f"[legend circle] {dia:.3f} in (ink height of 'h' at {m.CHAN_FONT_PT} pt bold), left {x - lw / 2:.3f} in, "
          f"bottom {base:.3f} in (baseline estimate)")
    return c


def side_tile(im):
    """The side-view crop (a PIL image) unchanged, with a SIDE_FOOT_PX strip below holding a 104 px (5 μm) bar as
    tp_tile's."""
    from PIL import ImageDraw
    bar = round(5 * b.TP_PPU)
    out = Image.new("RGB", (max(im.width, bar + 4), im.height + SIDE_FOOT_PX), (0, 0, 0))
    out.paste(im, (0, 0))
    yb = im.height + SIDE_FOOT_PX - 14
    ImageDraw.Draw(out).rectangle([2, yb, 2 + bar - 1, yb + 5], fill=(255, 255, 255))
    return out


def writer_axes(w, h, pw, ph):
    """The writer's figure layout (set_figure_for_physical_scale.m, as in label_box): axes [20 20 dw dh] px in a
    (dw+40) x (dh+130) px figure printed at 100 dpi into a pw x ph PNG, data w x h voxels at k figure px per voxel
    (axis image), centred. Returns left/top of the data in figure px, k, and the PNG px per figure px sx, sy.
    MATLAB's round (halves away from zero)."""
    rnd = lambda v: int(math.floor(v + 0.5))
    dw, dh = max(50, rnd(w * PSIZE_UM * 20)), max(50, rnd(h * PSIZE_UM * 20))
    fw, fh = dw + 40, dh + 130
    k = min(dw / w, dh / h)
    return dict(left=20 + (dw - k * w) / 2, top=fh - (20 + dh) + (dh - k * h) / 2, k=k, sx=pw / fw, sy=ph / fh)


def count_w(text, pt=COUNT_PT):
    """Width in inches of one line of regular Calibri at pt."""
    from PIL import ImageFont
    return ImageFont.truetype("C:/Windows/Fonts/calibri.ttf", pt * 10).getlength(text) / 10 / 72
AVAIL_W = m.SLIDE_W - 2 * m.MARGIN - b.TP_ID_W
AVAIL_H = b.TP_BOTTOM - b.TP_TOP - b.TP_ROW_GAP


def opt(args, name, default=None):
    if name in args:
        i = args.index(name)
        v = args[i + 1]
        del args[i:i + 2]
        return v
    return default


def drawn_cells(wdir):
    """({cell id: csv row} of the cells the render drew, [(cell id, reason)] skipped). SystemExit without a csv."""
    f = wdir / "cent_xy_arrowhead_cells.csv"
    if not f.exists():
        raise SystemExit(f"[ERROR] {f}: no csv yet (the render writes it when the well is finished)")
    drawn, skipped = {}, []
    for r in csv.DictReader(open(f, encoding="utf-8")):
        cid = int(r["cell"])
        png = wdir / "cells" / f"Cell_{cid}_z{int(r['plane']):03d}_arrow.png" if r["plane"] not in ("", "NaN") else None
        if r["note"].strip():
            skipped.append((cid, r["note"].strip()))
        elif png is None or not png.exists():
            skipped.append((cid, f"no image {png.name if png else '(no plane)'}"))
        else:
            drawn[cid] = dict(r, png=png)
    return dict(sorted(drawn.items())), skipped


def cell_points(r, npan=3, p4key="proj"):
    """The csv centre in the Hoechst panel, 0-based (row, col), and the arrowhead check. SystemExit on a mismatch.
    npan 4 (spots4p): the csv's fourth point (png_x/y_<p4key>) must agree too."""
    a = np.asarray(Image.open(b.long_path(r["png"])).convert("RGB"))
    pw = a.shape[1] // npan
    keys = ("hoechst", "centrin", "merge", p4key)[:npan]
    xs = [float(r[f"png_x_{k}"]) - 1 - q * pw for q, k in enumerate(keys)]
    ys = [float(r[f"png_y_{k}"]) - 1 for k in keys]
    if max(xs) - min(xs) > 0.01 or max(ys) - min(ys) > 0.01:
        raise SystemExit(f"[STOP] {r['png']}: the {npan} panels' csv points differ: rows {ys}, cols {xs}")
    try:
        _, _, _, _, arr, tgt = b.tp_arrow_box(a, pw, A_OFF_VOX * PSIZE_UM * b.TP_PPU, (ys[0], xs[0]))
    except SystemExit as e:
        raise SystemExit(f"{e} in {r['png']}; nothing built")
    d = math.hypot(tgt[0] - ys[0], tgt[1] - xs[0])
    if d > MAX_DIFF_PX:
        raise SystemExit(f"[STOP] {r['png']}: csv centre row {ys[0]:.2f} col {xs[0]:.2f}, arrowhead target row "
                         f"{tgt[0]:.2f} col {tgt[1]:.2f}: {d:.2f} px apart (> {MAX_DIFF_PX}); nothing built")
    others = b.tp_arrow_candidates(a, pw, (ys[0], xs[0]))[1:]
    if others:
        SECOND.append(f"{Path(r['png']).parent.parent.name} cell {r['cell']} ("
                      + ", ".join(f"{len(o[1])} px at {o[0]:.0f} px" for o in others) + ")")
    CHECKED.append(1)
    return (ys[0], xs[0]), tgt, d


CHECKED, SECOND = [], []     # arrowhead search per build: cells checked; cells with a second arrowhead-sized object


def arrow_report():
    print(f"[arrowhead] {len(CHECKED)} cells checked, {len(CHECKED)} passing (nearest arrowhead-sized pure-white "
          f"object, target <= {MAX_DIFF_PX} px from the csv centre, no second one within {b.TP_ARROW_AMBIG_PX} px); "
          f"{len(SECOND)} with a second arrowhead-sized object farther away: {SECOND}")


def fit_upi(tile):
    """The smallest μm/in (0.01 steps) at which this tile fits the one-cell slide."""
    return math.ceil(max(tile.width / AVAIL_W, tile.height / AVAIL_H) / b.TP_PPU * 100) / 100


def label_box(r, pw, ph):
    """The writer's cell-id label in the Hoechst panel, 0-based PNG px (y0, y1, x0, x1), from its code:
    text(a, img_w-3, img_h-3, num2str(cellnum), 9 pt, right/bottom aligned) (visualize_cytoplasmic_channel_with_
    nucleus_panels.m:225-229) in a figure from set_figure_for_physical_scale.m (axes [20 20 dw dh] px, dw =
    max(50, round(crop_w * 0.065 * 20)), figure dw+40 x dh+130 px) printed at 100 dpi, mapped as the writer's
    local_vox2png. The same mapping puts the stored centre within 1.22 px of the csv's png_x/y_hoechst on all 308
    cells; the label's pixels lie 1.4-15.9 px left of and 2.4-11.9 px above the anchor (measured 2026-12-20). The box:
    8.5 px per digit + 3 left, 15 above, 1 right and below."""
    w, h = int(r["crop_w"]), int(r["crop_h"])
    dw, dh = max(50, round(w * PSIZE_UM * 20)), max(50, round(h * PSIZE_UM * 20))
    fw, fh = dw + 40, dh + 130
    sx, sy, k = pw / fw, ph / fh, min(dw / w, dh / h)
    left, top = 20 + (dw - k * w) / 2, fh - (20 + dh) + (dh - k * h) / 2
    ay, ax = (top + (h - 3 - 0.5) * k) * sy - 0.5, (left + (w - 3 - 0.5) * k) * sx - 0.5
    nd = len(str(int(r["cell"])))
    return int(math.floor(ay - 15)), int(math.ceil(ay + 1)) + 1, int(math.floor(ax - 8.5 * nd - 3)), int(math.ceil(ax + 1)) + 1


def cell_window(r, pt, extra=(), npan=3):
    """(tile, points, exclude, label box, label taken in) of one cell under the final window rule. The label box is
    clipped to the panel; a window that overlaps it takes it in whole (label ruling (a), 2026-12-20). extra: more
    (row, col) points the window must hold (+ tp_tile's 1.5 μm); npan: panels in the image."""
    import contextlib
    import io
    a = Image.open(r["png"])
    pw, ph = a.width // npan, a.height
    lb = label_box(r, pw, ph)
    lb = (max(lb[0], 0), min(lb[1], ph), max(lb[2], 0), min(lb[3], pw))
    ex = [(lb[0] - LABEL_PAD, lb[1] + LABEL_PAD, lb[2] - LABEL_PAD, lb[3] + LABEL_PAD)]
    e = (CENTRE_MARGIN_UM - 1.5) * b.TP_PPU          # tp_tile adds 1.5 μm around every point it is given
    pts = [pt] + [(pt[0] + dy, pt[1] + dx) for dy, dx in ((-e, 0), (e, 0), (0, -e), (0, e))] + list(extra)
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        t = b.tp_tile(r["png"], False, GROW_LOW, pts, exclude=ex, include=[lb], n_panels=npan)
    took = [ln for ln in buf.getvalue().splitlines() if ln.startswith("[label taken in]")]
    return t, pts, ex, lb, took


def window_checks(r, pt, win, lb, npan=3):
    """(Hoechst max on the window border outside the label box, sides closer than CENTRE_MARGIN_UM to the centre that are not the image
    edge, label across a window edge, label shown)."""
    a = np.asarray(Image.open(r["png"]).convert("RGB"))
    pw = a.shape[1] // npan
    y0, y1, x0, x1 = win
    x1 = min(x1, pw)
    d = a[:, :pw].max(2).astype(float)
    d[lb[0]:lb[1], lb[2]:lb[3]] = 0          # the label's own white pixels are not DNA
    bm = int(max(d[y0:y1, x0].max(), d[y0:y1, x1 - 1].max(), d[y0, x0:x1].max(), d[y1 - 1, x0:x1].max()))
    mp = CENTRE_MARGIN_UM * b.TP_PPU - 1
    close = [s for s, near, edge in (("top", pt[0] - y0, y0 == 0), ("bottom", y1 - 1 - pt[0], y1 >= a.shape[0]),
                                     ("left", pt[1] - x0, x0 == 0), ("right", x1 - 1 - pt[1], x1 >= pw))
             if near < mp and not edge]
    inter = not (lb[1] <= y0 or lb[0] >= y1 or lb[3] <= x0 or lb[2] >= x1)
    inside = lb[0] >= y0 and lb[1] <= y1 and lb[2] >= x0 and lb[3] <= x1
    return bm, close, inter and not inside, inside


def new_prs():
    """The template with every slide deleted by delete_slides, which also drops the template's orphan slide parts
    (dropping slide ids alone left them, and new slides reused their part names: duplicate zip entries)."""
    import shutil
    import tempfile
    from pptx import Presentation
    from ppt_image_inserter import delete_slides
    tmp = Path(tempfile.mkdtemp()) / "template_copy.pptx"
    shutil.copyfile(b.TEMPLATE, tmp)
    delete_slides(str(tmp), range(len(Presentation(str(tmp)).slides)), backup=False)
    prs = Presentation(str(tmp))
    shutil.rmtree(tmp.parent)
    return prs


def check_out(out):
    if "Centrin2_noco_cilio_20261214" not in out.parts and "scratchpad" not in out.parts:
        raise SystemExit(f"[ERROR] {out}: not under Centrin2_noco_cilio_20261214 (or a scratchpad)")
    print(f"[output folder] {out.parent}")
    lock = out.parent / f"~${out.name}"
    if lock.exists():
        raise SystemExit(f"[ERROR] {lock} exists: the deck is open in PowerPoint")


def save_and_report(prs, out, marker, png_dir):
    from pptx import Presentation
    from ppt_image_inserter import backup_presentation, lint_presentation
    out.parent.mkdir(parents=True, exist_ok=True)
    if out.exists():
        backup_presentation(str(out), backup_base=str(out.parent / "backups"))
    prs.save(str(out))
    print(f"[deck] {len(prs.slides)} slide(s) -> {out}")
    problems = lint_presentation(Presentation(str(out)))
    print(f"[lint] {len(problems)} problem(s) (lint skips slide 1)")
    for p in problems:
        print("  ", p)
    b.split_unapproved(str(out), b.dec14_exp(marker))
    if png_dir:
        from insert_channel_misalignment_slides import export_pngs
        export_pngs(out, Path(png_dir))


def write_manifest(manifest, mrows):
    """One row per slide, for check_cent_xy_deck.py."""
    manifest.parent.mkdir(parents=True, exist_ok=True)
    with open(manifest, "w", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerow(["slide", "well", "cell", "plane", "png", "win_y0", "win_y1", "win_x0", "win_x1", "csv_row0",
                    "csv_col0", "arrow_target_row0", "arrow_target_col0", "dist_px", "um_per_in"])
        w.writerows(mrows)
    print(f"[manifest] {manifest}")


def foot_fits(text, pt=FOOT_PT):
    """Width of one line of the footer (Calibri regular, the footer's font) against the footer box's text width
    (box width minus the 0.05 in side margins). Prints both; SystemExit if it does not fit."""
    from PIL import ImageFont
    wd = ImageFont.truetype("C:/Windows/Fonts/calibri.ttf", pt * 10).getlength(text) / 10 / 72
    room = m.SLIDE_W - 2 * m.MARGIN - 0.2 - 2 * 0.05
    print(f"[footer] {wd:.2f} in of {room:.2f} in at {pt} pt: {text}")
    if wd > room:
        raise SystemExit(f"[STOP] the footer does not fit one line at {pt} pt; nothing built")


def add(prs, marker, cells, points, upi, windows=None, cell_upi=None, cell_foot=None, cell_exclude=None,
        cell_include=None, foot=FOOT, extra_panels=None, legend_right=None):
    if m.STRIP_FOOT_FONT_PT != FOOT_PT:
        raise SystemExit(f"[STOP] the builder's footer is {m.STRIP_FOOT_FONT_PT} pt, not {FOOT_PT}")
    spec = b.DEC14_MARKERS[marker]
    b.DEC14_MARKERS[marker] = dict(spec, tp_grow_low=GROW_LOW)     # this process only; the builder's table is unchanged
    try:
        return b.add_three_panel_slides(prs, marker, fam_suffixes=("_cent_xy",), cells=cells, title_prefix=TITLE,
                                        foot=foot, dna_label="Hoechst", mark_rgb=m.MAGENTA, arrow_points=points,
                                        um_per_in=upi, per_slide=1, windows_out=windows, cell_upi=cell_upi,
                                        cell_foot=cell_foot, cell_exclude=cell_exclude,
                                        cell_include=cell_include, extra_panels=extra_panels,
                                        legend_right=legend_right)
    finally:
        b.DEC14_MARKERS[marker] = spec


def survey(markers):
    """Per drawn cell of the markers' wells: dict(marker, well, cid, r, pt, tgt, d, tile, pts, ex, lb, fit, checks)."""
    out = []
    for marker in markers:
        if marker not in b.DEC14_MARKERS:
            raise SystemExit(f"[ERROR] {marker}: not a 12/14 marker")
        for label, well in b.DEC14_MARKERS[marker]["wells"]:
            drawn, skipped = drawn_cells(root / well)
            for cid, r in drawn.items():
                pt, tgt, d = cell_points(r)
                t, pts, ex, lb, took = cell_window(r, pt)
                out.append(dict(marker=marker, well=well, label=label, cid=cid, r=r, pt=pt, tgt=tgt, d=d, tile=t,
                                pts=pts, ex=ex, lb=lb, took=took, fit=fit_upi(t),
                                checks=window_checks(r, pt, t.info["tp_window"], lb)))
            print(f"[cells] {marker} {well}: {len(drawn)} drawn, {len(skipped)} skipped {skipped}")
    tk = [c for c in out if c["took"]]
    print(f"[label taken in] {len(tk)} cell(s) whose window overlapped the label box, grown to hold it:")
    for c in tk:
        print("   ", c["took"][0].replace("[label taken in] ", ""))
    return out


args = sys.argv[1:]
mode = args.pop(0)
root = opt(args, "--render-root")
root = Path(root) if root else (SPOTS_ROOT if mode == "spots4p" else RENDER_ROOT)
png_dir = opt(args, "--png-dir")

if mode == "scale":
    base = float(opt(args, "--base", "5.00"))
    cs = survey(args)
    u = np.array([c["fit"] for c in cs])
    print(f"[scale] fitting μm/in per cell, {len(u)} cells: min {u.min():.2f}, median {np.median(u):.2f}, "
          f"90th {np.percentile(u, 90):.2f}, 95th {np.percentile(u, 95):.2f}, max {u.max():.2f}")
    big = [c for c in cs if c["fit"] > base]
    top = max(cs, key=lambda c: c["fit"])
    coarse = top["fit"] if big else None
    print(f"[scale] base {base:.2f} μm/in; coarser scale {coarse if coarse is None else f'{coarse:.2f}'}"
          + (f", set by {top['marker']} {top['well']} cell {top['cid']} (tile {top['tile'].width} x {top['tile'].height} px)" if big else ""))
    for marker in args:
        n = sum(1 for c in cs if c["marker"] == marker)
        g = sorted((c for c in big if c["marker"] == marker), key=lambda c: -c["fit"])
        print(f"[coarser group] {marker}: {len(g)} of {n} ({100 * len(g) / n:.1f}%): "
              + ", ".join(f"{c['well']}:{c['cid']} ({c['fit']:.2f})" for c in g))
        bd = [c for c in cs if c["marker"] == marker and c["checks"][0] > 20]
        cl = [c for c in cs if c["marker"] == marker and c["checks"][1]]
        lx = [c for c in cs if c["marker"] == marker and c["checks"][2]]
        li = [c for c in cs if c["marker"] == marker and c["checks"][3]]
        print(f"[window] {marker}: border Hoechst (outside the label box) > 20/255 {len(bd)} " + str([f"{c['well'][:4]} {c['cid']} ({c['checks'][0]})" for c in bd]))
        print(f"[window] {marker}: closer than {CENTRE_MARGIN_UM} μm to the centre on a non-edge side {len(cl)} "
              + str([f"{c['well'][:4]} {c['cid']} {c['checks'][1]}" for c in cl]))
        print(f"[label] {marker}: across a window edge {len(lx)} {[c['well'][:4] + ' ' + str(c['cid']) for c in lx]}; "
              f"wholly inside (shown) {len(li)} {[c['well'][:4] + ' ' + str(c['cid']) for c in li]}")
    arrow_report()

elif mode == "deck":
    marker = args[0]
    upi = float(opt(args, "--um-per-in"))
    coarse = float(opt(args, "--coarse"))
    out = Path(opt(args, "--out"))
    manifest = Path(opt(args, "--manifest"))
    if args[1:]:
        raise SystemExit(f"[ERROR] unknown arguments {args[1:]}")
    if marker not in b.DEC14_MARKERS:
        raise SystemExit(f"[ERROR] {marker}: not a 12/14 marker")
    spec = b.DEC14_MARKERS[marker]
    cs = survey([marker])
    for label, well in spec["wells"]:
        nw = sum(1 for c in cs if c["well"] == well)
        title = f"{TITLE.format(name=spec['name'])}{label} {nw}/{nw}, PRELIMINARY"
        wd = b.tp_text_w(title, 22)
        print(f"[title] {well}: {nw} slides; longest title {wd:.2f} in of {b.TP_TITLE_W:.2f} in at 22 pt"
              f"{'' if wd <= b.TP_TITLE_W else '  [STOP] does not fit one line'}: {title}")
        if wd > b.TP_TITLE_W:
            raise SystemExit("[STOP] a title does not fit one line at 22 pt; nothing built")
    arrow_report()
    lx = [f"{c['well']} cell {c['cid']}" for c in cs if c["checks"][2]]
    if lx:
        raise SystemExit(f"[STOP] the writer's label crosses a window edge: {lx}; nothing built")
    toobig = [f"{c['well']} cell {c['cid']} ({c['fit']:.2f})" for c in cs if c["fit"] > coarse]
    if toobig:
        raise SystemExit(f"[STOP] cell(s) do not fit at {coarse:.2f} μm/in: {toobig}; nothing built")
    own = {(c["well"], c["cid"]): coarse for c in cs if c["fit"] > upi}
    print(f"[coarser group] {len(own)} of {len(cs)} at {coarse:.2f} μm/in: "
          + " ".join(f"{w}:{cid}:{coarse:.2f}" for (w, cid) in own))
    foot_fits(FOOT)
    if own:
        foot_fits(OWN_FOOT.format(own=coarse, base=upi))
    check_out(out)
    prs = new_prs()
    windows = {}
    shown = add(prs, marker, {w: {c["cid"]: c["r"]["png"] for c in cs if c["well"] == w} for _, w in spec["wells"]},
                {(c["well"], c["cid"]): c["pts"] for c in cs}, upi, windows, cell_upi=own,
                cell_foot={k: (OWN_FOOT.format(own=coarse, base=upi), FOOT_PT) for k in own},
                cell_exclude={(c["well"], c["cid"]): c["ex"] for c in cs},
                cell_include={(c["well"], c["cid"]): [c["lb"]] for c in cs})
    byk = {(c["well"], c["cid"]): c for c in cs}
    mrows = []
    for k, (_, well, page) in enumerate(shown, 1):
        for cid in page:
            c = byk[(well, cid)]
            if tuple(windows[(well, cid)]) != tuple(c["tile"].info["tp_window"]):
                raise SystemExit(f"[STOP] {well} cell {cid}: the deck's window differs from the surveyed one")
            pt, tgt = c["pt"], c["tgt"]
            mrows.append([k, well, cid, c["r"]["plane"], str(c["r"]["png"]), *windows[(well, cid)], f"{pt[0]:.3f}",
                          f"{pt[1]:.3f}", f"{tgt[0]:.3f}", f"{tgt[1]:.3f}", f"{c['d']:.3f}", own.get((well, cid), upi)])
    write_manifest(manifest, mrows)
    save_and_report(prs, out, marker, png_dir)

elif mode == "spots4p":
    # One four-panel slide (montage session, 2026-12-20): Hoechst | Centrin + marker | Merge | a fourth panel with
    # the averaged spots circled in pure yellow, one window for all four panels under the final window rule, also
    # grown to hold every yellow circle (the pure-yellow bounding box of the fourth panel, its two corners given as
    # points, + tp_tile's 1.5 μm), at the smallest scale (0.01 μm/in steps) at which this cell fits.
    # Default: the projection example (panel 4 = projection of all planes; superseded, kept reproducible).
    # --inplane (montage session, 2026-12-20, FF: "same slice, circles on in-plane spots only"): panel 4 = the same
    # merge slice with the in-plane spots circled; PLANE_* wording; the legend's circle drawn as a yellow circle
    # shape the height of the legend text; the count line from the csv (--count-cols, --dz-below as the image's
    # maker gives it) under the panels; optional side view (--side-png, its csv point png_x/y_<--side-key>,
    # [--z-marker up|down] as the maker gives the direction) under panel 4 at the same μm/in, never resampled.
    inplane = "--inplane" in args
    if inplane:
        args.remove("--inplane")
    marker = args[0]
    well = opt(args, "--well")
    cid = int(opt(args, "--cell"))
    out = Path(opt(args, "--out"))
    manifest = Path(opt(args, "--manifest"))
    suffix = opt(args, "--suffix", "_spots4p")
    p4key = opt(args, "--panel4-key", "proj")
    csvf = opt(args, "--csv")
    count_cols = opt(args, "--count-cols", ",".join(PLANE_COUNT_COLS)).split(",")
    dz_below = opt(args, "--dz-below")
    side_png = opt(args, "--side-png")
    side_key = opt(args, "--side-key", "side")
    z_marker = opt(args, "--z-marker")
    if args[1:]:
        raise SystemExit(f"[ERROR] unknown arguments {args[1:]}")
    if not inplane and (side_png or dz_below):
        raise SystemExit("[ERROR] --side-png / --dz-below need --inplane")
    if inplane and dz_below not in ("negative", "positive"):
        raise SystemExit("[ERROR] --inplane needs --dz-below negative|positive: the sign of dz that means 'below', "
                         "as the image's maker gives it (never guessed)")
    if z_marker not in (None, "up", "down"):
        raise SystemExit("[ERROR] --z-marker up|down")
    if marker not in b.DEC14_MARKERS:
        raise SystemExit(f"[ERROR] {marker}: not a 12/14 marker")
    spec = b.DEC14_MARKERS[marker]
    label = dict((w, lab) for lab, w in spec["wells"])[well]
    csvf = Path(csvf) if csvf else root / well / "cent_xy_arrowhead_cells.csv"
    rows = {int(r["cell"]): r for r in csv.DictReader(open(b.long_path(csvf), encoding="utf-8"))}
    r = dict(rows[cid])
    if r["note"].strip():
        raise SystemExit(f"[STOP] {well} cell {cid}: csv note {r['note']!r}")
    r["png"] = root / well / "cells" / f"Cell_{cid}_z{int(r['plane']):03d}{suffix}.png"
    print(f"[source] {r['png']}\n[csv] {csvf}")
    panel4 = PLANE_PANEL if inplane else SPOTS_PANEL
    foot = PLANE_FOOT if inplane else SPOTS_FOOT
    legend = PLANE_LEGEND if inplane else SPOTS_LEGEND
    count = None
    if inplane:
        miss = [c for c in count_cols if c not in r or str(r[c]).strip() in ("", "NaN")]
        if miss:
            raise SystemExit(f"[STOP] csv column(s) missing or empty: {miss} (columns: {list(r)}); nothing built")
        k_in, n_all = int(float(r[count_cols[0]])), int(float(r[count_cols[1]]))
        dzmin, dzmax = float(r[count_cols[2]]), float(r[count_cols[3]])
        if k_in == n_all:
            count = PLANE_COUNT_ALL.format(n=n_all)
        else:
            below, above = (-dzmin, dzmax) if dz_below == "negative" else (dzmax, -dzmin)
            if not (0 <= k_in < n_all) or below <= 0 or above <= 0:
                raise SystemExit(f"[STOP] {count_cols} = {k_in}, {n_all}, {dzmin}, {dzmax} with 'below' = "
                                 f"{dz_below} dz: the count line's wording does not fit these values; nothing built")
            count = PLANE_COUNT_SOME.format(k=k_in, n=n_all, below=f"{below:.1f}", above=f"{above:.1f}")
        print(f"[count] {count_cols} = {k_in}, {n_all}, {dzmin}, {dzmax}; 'below' = {dz_below} dz: {count}")
    pt, tgt, d = cell_points(r, npan=4, p4key=p4key)
    from pptx.util import Inches, Pt
    a = np.asarray(Image.open(b.long_path(r["png"])).convert("RGB"))
    pw = a.shape[1] // 4
    # Arrowhead per panel: each panel on its own (repeated three times for tp_arrow_box's three-panel search).
    # --inplane, panel 4 (ruling (b) of "EGFP-Centrin2 Jurkat nocodazole montage slides", 2026-12-20, after a circle
    # covered the arrowhead's tip): panel 4 = panel 3 except pure-yellow px, panel 3's arrowhead passes the normal
    # rule (below), and the csv's panel-4 point = the merge point + one panel width within 2 px.
    if inplane:
        p3_, p4_ = a[:, 2 * pw:3 * pw], a[:, 3 * pw:4 * pw]
        diff = np.any(p3_ != p4_, axis=2)
        ally = bool(np.all(p4_[diff] == (255, 255, 0)))
        dxy = (float(r[f"png_x_{p4key}"]) - float(r["png_x_merge"]) - pw, float(r[f"png_y_{p4key}"]) - float(r["png_y_merge"]))
        print(f"[arrowhead] panel 4 (ruling b): {int(diff.sum())} px differ from panel 3, all pure yellow: {ally}; csv "
              f"png_x/y_{p4key} - (png_x/y_merge + {pw}): {dxy[0]:+.3f}, {dxy[1]:+.3f} px")
        if not ally or math.hypot(*dxy) > MAX_DIFF_PX:
            raise SystemExit("[STOP] panel 4 is not panel 3 plus pure-yellow circles, or its csv point is off; nothing built")
    for q in range(3 if inplane else 4):
        p = a[:, q * pw:(q + 1) * pw]
        try:
            _, _, _, _, arr, tq = b.tp_arrow_box(np.concatenate([p, p, p], axis=1), pw, A_OFF_VOX * PSIZE_UM * b.TP_PPU, pt)
        except SystemExit as e:
            raise SystemExit(f"{e} in panel {q + 1} of {r['png']}; nothing built")
        dq = math.hypot(tq[0] - pt[0], tq[1] - pt[1])
        print(f"[arrowhead] panel {q + 1}: rows {arr[0]}-{arr[1]}, cols {arr[2]}-{arr[3]}, target ({tq[0]:.2f}, "
              f"{tq[1]:.2f}), csv centre ({pt[0]:.2f}, {pt[1]:.2f}): {dq:.2f} px")
        if dq > MAX_DIFF_PX:
            raise SystemExit(f"[STOP] panel {q + 1}: arrowhead target {dq:.2f} px from the csv centre; nothing built")
    yel = np.all(a[:, 3 * pw:4 * pw] == (255, 255, 0), axis=2)
    if not yel.any():
        raise SystemExit("[STOP] no pure-yellow pixel in panel 4; nothing built")
    yy, yx = np.nonzero(yel)
    ybox = (int(yy.min()), int(yy.max()), int(yx.min()), int(yx.max()))
    print(f"[yellow] panel 4: {int(yel.sum())} pure-yellow px, bounding box rows {ybox[0]}-{ybox[1]}, cols "
          f"{ybox[2]}-{ybox[3]} (panels 1-3: {[int(np.all(a[:, q * pw:(q + 1) * pw] == (255, 255, 0), axis=2).sum()) for q in range(3)]} px)")
    t, pts, ex, lb, took = cell_window(r, pt, extra=[(ybox[0], ybox[2]), (ybox[1], ybox[3])], npan=4)
    win = t.info["tp_window"]
    print(f"[window] rows {win[0]}-{win[1] - 1}, cols {win[2]}-{win[3] - 1}; {took or 'label box not taken in'}")
    bm, close, cross, shown_lb = window_checks(r, pt, win, lb, npan=4)
    print(f"[window] border Hoechst (outside the label box) {bm}/255; sides closer than {CENTRE_MARGIN_UM} μm to the "
          f"centre {close}; label across an edge {cross}; label shown {shown_lb}")
    if cross:
        raise SystemExit("[STOP] the writer's label crosses a window edge; nothing built")
    if not (win[0] <= ybox[0] and ybox[1] < win[1] and win[2] <= ybox[2] and ybox[3] < win[3]):
        raise SystemExit("[STOP] a yellow circle lies outside the window; nothing built")
    upi = fit_upi(t)
    ppi = upi * b.TP_PPU
    print(f"[scale] {upi:.2f} μm/in (the smallest at which this cell fits; tile {t.width} x {t.height} px, "
          f"{t.width / ppi:.2f} x {t.height / ppi:.2f} in, room {AVAIL_W:.2f} x {AVAIL_H:.2f} in)")
    title = f"{TITLE.format(name=spec['name'])}{label} 1/1, PRELIMINARY"
    wd = b.tp_text_w(title, 22)
    print(f"[title] {wd:.2f} in of {b.TP_TITLE_W:.2f} in at 22 pt: {title}")
    if wd > b.TP_TITLE_W:
        raise SystemExit("[STOP] the title does not fit one line at 22 pt; nothing built")
    # Legend line: left legend (tp_legend, box inset 0.1 in) and right legend (tp_legend_right, right inset 0.1 in;
    # --inplane: plus the drawn circle and a space left of it) against the condition label centred on the slide, all
    # bold Calibri at CHAN_FONT_PT
    pt_l = m.CHAN_FONT_PT
    left_end = m.MARGIN + 0.1 + b.tp_text_w(f"Hoechst  {b.TP_MARK_LABEL.format(name=spec['name'])}", pt_l)
    cw = b.tp_text_w(label, 20)
    c0, c1 = m.SLIDE_W / 2 - cw / 2, m.SLIDE_W / 2 + cw / 2
    text_start = m.SLIDE_W - m.MARGIN - 0.1 - b.tp_legend_right_w(legend, pt_l)
    circ_d = legend_circle_d(pt_l) if inplane else 0
    right_start = text_start - (b.tp_text_w(" ", pt_l) + circ_d if inplane else 0)
    print(f"[legend] left legend ends {left_end:.2f} in, condition label {c0:.2f}-{c1:.2f} in, right legend starts "
          f"{right_start:.2f} in{' (drawn circle %.3f in)' % circ_d if inplane else ''}: gaps {c0 - left_end:.2f} and "
          f"{right_start - c1:.2f} in (need {LEGEND_CLEAR})")
    if c0 - left_end < LEGEND_CLEAR or right_start - c1 < LEGEND_CLEAR:
        raise SystemExit("[STOP] a legend does not clear the condition label; nothing built")
    foot_fits(foot)
    side = None
    if side_png:
        # The side view (montage session, 2026-12-20): the writer's x-z figure of the same crop, "z at x's physical
        # scale". Mapped with the writer's figure layout (writer_axes): cropped to the window's columns (each x-y
        # column onto the same side column to under 0.5 px, else stop) and to the rows of its z data; never resampled
        # (its px size within 0.5% of the x-y panels', else stop); every circle, the arrowhead and every non-black
        # pixel must lie in the crop.
        sa = np.asarray(Image.open(b.long_path(side_png)).convert("RGB"))
        lxy = writer_axes(int(r["crop_w"]), int(r["crop_h"]), pw, a.shape[0])
        lsd = writer_axes(int(r["side_crop_w"]), int(r["side_crop_h"]), sa.shape[1], sa.shape[0])
        qx = lambda c: (lsd["left"] + ((c + 0.5) / lxy["sx"] - lxy["left"]) / lxy["k"] * lsd["k"]) * lsd["sx"] - 0.5
        pred = qx(pt[1])
        spr, spc = float(r[f"png_y_{side_key}"]) - 1, float(r[f"png_x_{side_key}"]) - 1
        print(f"[side] {side_png}: {sa.shape[1]} x {sa.shape[0]} px; csv point row {spr:.2f} col {spc:.2f}; the layout "
              f"puts the x-y centre column {pt[1]:.3f} at side column {pred:.3f}")
        if abs(pred - spc) > 0.05:
            raise SystemExit(f"[STOP] the writer layout does not reproduce the csv's side column ({pred:.3f} vs {spc:.3f}); nothing built")
        cols = np.arange(win[2], win[3])
        dev = qx(cols) - cols
        rx = lsd["k"] * lsd["sx"] / (lxy["k"] * lxy["sx"])
        rz = lsd["k"] * lsd["sy"] / (lxy["k"] * lxy["sx"])
        print(f"[side] x-y column -> side column offset over the window {dev.min():+.3f} to {dev.max():+.3f} px; side px "
              f"size / x-y px size: x {1 / rx:.4f}, z {1 / rz:.4f}")
        if np.abs(dev).max() >= 0.5:
            raise SystemExit("[STOP] the window's columns do not map onto the side view column for column; nothing built")
        if abs(rx - 1) > 0.005 or abs(rz - 1) > 0.005:
            raise SystemExit("[STOP] the side view's pixels differ from the x-y panels' by over 0.5%: the same physical "
                             "scale needs resampling, which needs a ruling; nothing built")
        z0 = lsd["top"] * lsd["sy"] - 0.5
        z1 = (lsd["top"] + lsd["k"] * int(r["side_crop_h"])) * lsd["sy"] - 0.5
        sr0, sr1 = int(math.floor(z0 + 0.5)), int(math.ceil(z1 - 0.5)) + 1        # rows sr0:sr1, partial rows kept
        sc0, sc1 = win[2], win[3]
        lit = sa.max(2) > 0
        yel_s = np.all(sa == (255, 255, 0), axis=2)
        wht_s = np.all(sa == 255, axis=2)
        out_rows = int(lit[:sr0].sum() + lit[sr1:].sum())
        out_mark = int((yel_s | wht_s).sum() - (yel_s | wht_s)[sr0:sr1, sc0:sc1].sum())
        print(f"[side] z data rows {z0:.2f}-{z1:.2f} -> crop rows {sr0}-{sr1 - 1}, cols {sc0}-{sc1 - 1}; non-black px "
              f"outside the crop rows {out_rows}; yellow/white px outside the crop {out_mark} (of {int(yel_s.sum())} "
              f"yellow, {int(wht_s.sum())} white)")
        if out_rows or out_mark:
            raise SystemExit("[STOP] the side crop would cut z data, a circle or the arrowhead; nothing built")
        crop = np.ascontiguousarray(sa[sr0:sr1, sc0:sc1])
        try:
            _, _, _, _, sarr, stg = b.tp_arrow_box(np.concatenate([crop] * 3, axis=1), crop.shape[1],
                                                   A_OFF_VOX * PSIZE_UM * b.TP_PPU, (spr - sr0, spc - sc0))
        except SystemExit as e:
            raise SystemExit(f"{e} in the side view; nothing built")
        sd = math.hypot(stg[0] + sr0 - spr, stg[1] + sc0 - spc)
        print(f"[side] arrowhead rows {sarr[0] + sr0}-{sarr[1] + sr0}, cols {sarr[2] + sc0}-{sarr[3] + sc0}: target "
              f"{sd:.2f} px from the csv point")
        if sd > MAX_DIFF_PX:
            raise SystemExit("[STOP] the side view's arrowhead target is over 2 px from the csv point; nothing built")
        n_side = int(float(r[SIDE_COUNT_COL]))
        if n_side == 1:
            raise SystemExit("[STOP] 1 spot in the side slice: SIDE_COUNT's wording is plural; nothing built")
        side_count = SIDE_COUNT.format(n=n_side)
        side = side_tile(Image.fromarray(crop))
        print(f"[side] tile {side.width} x {side.height} px (crop + {SIDE_FOOT_PX} px bar strip) = "
              f"{side.width / ppi:.2f} x {side.height / ppi:.2f} in; {SIDE_COUNT_COL} {n_side}: {side_count}")
    check_out(out)
    prs = new_prs()
    windows = {}
    add(prs, marker, {well: {cid: r["png"]}}, {(well, cid): pts}, upi, windows,
        cell_exclude={(well, cid): ex}, cell_include={(well, cid): [lb]}, foot=foot,
        extra_panels=[(panel4, m.WHITE)], legend_right=legend)
    if tuple(windows[(well, cid)]) != tuple(win):
        raise SystemExit("[STOP] the deck's window differs from the surveyed one")
    extra_cols, extra = [], []
    if inplane:
        slide = prs.slides[0]
        add_legend_circle(slide, text_start, circ_d)
        pic = [s for s in slide.shapes if s.shape_type == 13][0]
        px_l, px_t, px_w, px_h = (v / 914400 for v in (pic.left, pic.top, pic.width, pic.height))
        y = px_t + px_h + 0.06
        cwid = count_w(count)
        room = m.SLIDE_W - m.MARGIN - px_l - 0.1
        print(f"[count line] 18 pt white, left-aligned under the panels at {px_l:.2f} in, top {y:.2f} in: "
              f"{cwid:.2f} in of {room:.2f} in")
        if cwid > room:
            raise SystemExit("[STOP] the count line does not fit one line under the panels; nothing built")
        box = m.add_textbox(slide, count, px_l, y, room + 0.1, COUNT_H, font_pt=COUNT_PT, color=m.WHITE)
        box.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
        y += COUNT_H
        free = b.TP_BOTTOM - (px_t + px_h)
        print(f"[free] below the x-y panels: {free:.2f} in = {free * upi:.1f} μm (tile bottom {px_t + px_h:.2f} in, "
              f"limit {b.TP_BOTTOM} in); after the count line {b.TP_BOTTOM - y:.2f} in")
        if side is not None:
            # Under panel 4, x column for column; label above it on two lines (broken after the comma), centred over
            # the panel; "z" with its arrow and the side count right-aligned to the left of the picture
            sw, sh = side.width / ppi, side.height / ppi
            p4l = px_l + 3 * (win[3] - win[2] + 8) / ppi
            lab = SIDE_LABEL.replace(", ", ",\n", 1)
            lw = max(b.tp_text_w(x) for x in lab.split("\n")) + 0.1
            ll = p4l + sw / 2 - max(lw, sw) / 2
            lab_top = px_t + px_h + 0.04
            top = lab_top + 0.24 + m.TILE_LABEL_H
            cnt_end = px_l + 0.05 + cwid
            print(f"[side] under panel 4 at {p4l:.2f} in (x-y panel 4 left), {sw:.2f} x {sh:.2f} in, top {top:.2f}, "
                  f"bottom {top + sh:.2f} in (limit {b.TP_BOTTOM}); label lines {[round(b.tp_text_w(x), 2) for x in lab.split(chr(10))]} in, "
                  f"box {ll:.2f}-{ll + max(lw, sw):.2f} in; count line ends {cnt_end:.2f} in")
            if top + sh > b.TP_BOTTOM:
                raise SystemExit(f"[STOP] the side view does not fit below the panels: bottom {top + sh:.2f} in, limit "
                                 f"{b.TP_BOTTOM} in, over by {top + sh - b.TP_BOTTOM:.2f} in; nothing built")
            if ll < cnt_end + 0.08 or ll + max(lw, sw) > m.SLIDE_W - m.MARGIN:
                raise SystemExit("[STOP] the side label collides with the count line or runs off the slide; nothing built")
            lb_ = m.add_textbox(slide, lab, ll, lab_top, max(lw, sw), 2 * m.TILE_LABEL_H, font_pt=14, color=m.WHITE,
                                bold=True)
            for para in lb_.text_frame.paragraphs:
                para.alignment = PP_ALIGN.CENTER
                for run in para.runs:
                    run.font.size, run.font.bold, run.font.color.rgb = Pt(14), True, m.WHITE
            buf = io.BytesIO()
            side.save(buf, "PNG")
            buf.seek(0)
            slide.shapes.add_picture(buf, Inches(p4l), Inches(top), Inches(sw), Inches(sh))
            ih = (side.height - SIDE_FOOT_PX) / ppi
            zt = "z ↑" if z_marker == "up" else "z ↓"
            for text, yy_, bold in ([(zt, top, True)] if z_marker else []) + [(side_count, top + ih - COUNT_H, False)]:
                wt = (b.tp_text_w(text, COUNT_PT) if bold else count_w(text)) + 0.1
                if p4l - 0.05 - wt < cnt_end + 0.08 and yy_ < y:
                    raise SystemExit(f"[STOP] {text!r} collides with the count line; nothing built")
                tb_ = m.add_textbox(slide, text, p4l - 0.05 - wt, yy_, wt, COUNT_H, font_pt=COUNT_PT, color=m.WHITE,
                                    bold=bold)
                tb_.text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
                print(f"[side text] {text!r} {COUNT_PT} pt {'bold' if bold else 'regular'}, right edge {p4l - 0.05:.2f} in, "
                      f"top {yy_:.2f} in")
            extra_cols = ["side_png", "side_r0", "side_r1", "side_c0", "side_c1", "side_point_row0", "side_point_col0"]
            extra = [side_png, sr0, sr1, sc0, sc1, f"{spr:.3f}", f"{spc:.3f}"]
    manifest.parent.mkdir(parents=True, exist_ok=True)
    with open(manifest, "w", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerow(["slide", "well", "cell", "plane", "png", "win_y0", "win_y1", "win_x0", "win_x1", "csv_row0",
                    "csv_col0", "arrow_target_row0", "arrow_target_col0", "dist_px", "um_per_in"] + extra_cols)
        w.writerow([1, well, cid, r["plane"], str(r["png"]), *win, f"{pt[0]:.3f}", f"{pt[1]:.3f}", f"{tgt[0]:.3f}",
                    f"{tgt[1]:.3f}", f"{d:.3f}", upi] + extra)
    print(f"[manifest] {manifest}")
    save_and_report(prs, out, marker, png_dir)

elif mode == "multi":
    # One slide of one cell from N x-y panels taken from one or more source PNGs (montage session, 2026-12-20: the
    # in-plane spots example plus a panel with contrast set outside the nucleus), laid out in the rows the spec gives,
    # and the side view at its full source width (rows cut to its z data only, black outside them, checked). All
    # wording, panel order, sources and csv columns come from the spec (JSON):
    #   marker, well, cell, csv (the main csv: plane, crop, count and side columns), out, manifest, [png_dir]
    #   window_png, window_npan: the image the final window rule runs on (its panel 1 = the DNA panel)
    #   panels: [{png, npan, q (1-based panel of png), key (png_x/y_<key> in csv), [csv], label, color (m.<NAME>),
    #             check: "arrow" | "circles_on:<slide panel number>" | "csv_only"}] in slide order
    #   [range_line]: one more plain line under the count line, "{<csv column>}" filled with that value rounded
    #   rows: [[slide panel numbers], ...]; side_place: "below" | "right" | "auto"; [side_under: slide panel number]
    #   dz_below, count_cols, side_png, side_key, side_count_col, z_marker
    # Every panel: the same panel size and the same csv point (arrow panels within 0.01 px of each other; a circles
    # panel within 2 px, as ruling (b)); arrow panels: arrowhead by the usual rule, no pure-yellow px; circles panels:
    # the usual rule tried and reported, then = the named panel except pure-yellow px (ruling (b)), every yellow px
    # inside the window; csv_only panels (director, 2026-12-20: the arrowhead on the saturated nucleus cannot be found):
    # csv point within 2 px, no arrowhead search, no pure-yellow px. The scale: the smallest μm/in
    # (0.01 steps) at which the whole layout fits (rows, labels, count line, side view and its texts, no overlaps).
    import json
    dry = "--dry-run" in args
    if dry:
        args.remove("--dry-run")
    spec_f = Path(args[0])
    S = json.load(open(spec_f, encoding="utf-8"))
    print(f"[spec] {spec_f}")
    marker, well, cid = S["marker"], S["well"], int(S["cell"])
    out, manifest = Path(S["out"]), Path(S["manifest"])
    png_dir = S.get("png_dir") or png_dir
    if marker not in b.DEC14_MARKERS:
        raise SystemExit(f"[ERROR] {marker}: not a 12/14 marker")
    if S["dz_below"] not in ("negative", "positive"):
        raise SystemExit("[ERROR] dz_below negative|positive, as the image's maker gives it")
    spec = b.DEC14_MARKERS[marker]
    label = dict((w, lab) for lab, w in spec["wells"])[well]
    csvf = Path(S["csv"])
    rows_csv = {}

    def csv_row(f):
        f = str(f)
        if f not in rows_csv:
            rows_csv[f] = {int(x["cell"]): x for x in csv.DictReader(open(b.long_path(f), encoding="utf-8"))}
        return dict(rows_csv[f][cid])
    r = csv_row(csvf)
    if r["note"].strip():
        raise SystemExit(f"[STOP] {well} cell {cid}: csv note {r['note']!r}")
    P = S["panels"]
    N = len(P)
    layout_rows = S["rows"]
    if sorted(q for row in layout_rows for q in row) != list(range(1, N + 1)):
        raise SystemExit(f"[ERROR] rows {layout_rows} must hold every slide panel 1..{N} once")
    imgs = {}
    for p in P:
        if p["png"] not in imgs:
            imgs[p["png"]] = np.asarray(Image.open(b.long_path(p["png"])).convert("RGB"))
    wa = imgs.setdefault(S["window_png"], np.asarray(Image.open(b.long_path(S["window_png"])).convert("RGB")))
    pw, ph = wa.shape[1] // int(S["window_npan"]), wa.shape[0]
    pan = []                       # per slide panel: its pixels (ph x pw) and its csv point (row, col), 0-based
    for i, p in enumerate(P, 1):
        a_ = imgs[p["png"]]
        pwi = a_.shape[1] // int(p["npan"])
        if (pwi, a_.shape[0]) != (pw, ph) or a_.shape[1] != pwi * int(p["npan"]):
            raise SystemExit(f"[STOP] panel {i} ({p['png']}): {a_.shape[1]} x {a_.shape[0]} px in {p['npan']} panels, "
                             f"not {pw} x {ph} px each: the one window cannot apply; nothing built")
        rr = csv_row(p.get("csv", csvf))
        q = int(p["q"]) - 1
        pt_i = (float(rr[f"png_y_{p['key']}"]) - 1, float(rr[f"png_x_{p['key']}"]) - 1 - q * pw)
        pan.append(dict(px=a_[:, q * pw:(q + 1) * pw], pt=pt_i, **p))
        print(f"[panel {i}] {Path(p['png']).name} panel {q + 1} of {p['npan']}, csv point png_x/y_{p['key']} -> panel "
              f"row {pt_i[0]:.3f} col {pt_i[1]:.3f}; check {p['check']}; label {p['label']!r} ({p['color']})")
    arrow_p = [x for x in pan if x["check"] == "arrow"]
    pt = arrow_p[0]["pt"]
    for i, x in enumerate(pan, 1):
        dd = math.hypot(x["pt"][0] - pt[0], x["pt"][1] - pt[1])
        print(f"[csv point] panel {i}: {dd:.3f} px from panel 1's")
        if dd > (0.01 if x["check"] == "arrow" else MAX_DIFF_PX):
            raise SystemExit(f"[STOP] panel {i}: csv point {dd:.3f} px from panel 1's; nothing built")
    clear = A_OFF_VOX * PSIZE_UM * b.TP_PPU
    tgt = None
    for i, x in enumerate(pan, 1):
        nyel = int(np.all(x["px"] == (255, 255, 0), axis=2).sum())
        if x["check"] == "arrow":
            try:
                _, _, _, _, arr, tq = b.tp_arrow_box(np.concatenate([x["px"]] * 3, axis=1), pw, clear, pt)
            except SystemExit as e:
                raise SystemExit(f"{e} in slide panel {i}; nothing built")
            dq = math.hypot(tq[0] - pt[0], tq[1] - pt[1])
            tgt = tgt or tq
            print(f"[arrowhead] panel {i}: rows {arr[0]}-{arr[1]}, cols {arr[2]}-{arr[3]}, target ({tq[0]:.2f}, "
                  f"{tq[1]:.2f}), csv centre ({pt[0]:.2f}, {pt[1]:.2f}): {dq:.2f} px; pure-yellow px {nyel}")
            if dq > MAX_DIFF_PX or nyel:
                raise SystemExit(f"[STOP] panel {i}: arrowhead {dq:.2f} px from the csv centre, or {nyel} pure-yellow px; "
                                 "nothing built")
        elif x["check"] == "csv_only":
            print(f"[csv only] panel {i}: no arrowhead search; pure-yellow px {nyel}")
            if nyel:
                raise SystemExit(f"[STOP] panel {i}: {nyel} pure-yellow px; nothing built")
        elif x["check"].startswith("circles_on:"):
            try:
                _, _, _, _, arr, tq = b.tp_arrow_box(np.concatenate([x["px"]] * 3, axis=1), pw, clear, pt)
                dq = math.hypot(tq[0] - pt[0], tq[1] - pt[1])
                print(f"[arrowhead] panel {i} (usual rule, tried): rows {arr[0]}-{arr[1]}, cols {arr[2]}-{arr[3]}, "
                      f"target {dq:.2f} px from the csv centre: {'passes' if dq <= MAX_DIFF_PX else 'fails'}")
            except SystemExit as e:
                print(f"[arrowhead] panel {i} (usual rule, tried): {e}; ruling (b) applies")
            j = int(x["check"].split(":")[1])
            base = pan[j - 1]["px"]
            diff = np.any(x["px"] != base, axis=2)
            ally = bool(np.all(x["px"][diff] == (255, 255, 0)))
            print(f"[circles] panel {i}: {int(diff.sum())} px differ from panel {j}, all pure yellow: {ally}; "
                  f"{nyel} pure-yellow px")
            if not ally or not nyel or pan[j - 1]["check"] != "arrow":
                raise SystemExit(f"[STOP] panel {i} is not panel {j} (an arrow panel) plus pure-yellow circles; nothing built")
        else:
            raise SystemExit(f"[ERROR] panel {i}: check {x['check']!r}")
    yel = [(y_, x_) for x in pan if x["check"].startswith("circles") for y_, x_ in zip(*np.nonzero(np.all(x["px"] == (255, 255, 0), axis=2)))]
    yy, yx = np.array([v[0] for v in yel]), np.array([v[1] for v in yel])
    ybox = (int(yy.min()), int(yy.max()), int(yx.min()), int(yx.max()))
    rw = dict(r, png=S["window_png"])
    t, pts, ex, lb, took = cell_window(rw, pt, extra=[(ybox[0], ybox[2]), (ybox[1], ybox[3])], npan=int(S["window_npan"]))
    win = t.info["tp_window"]
    print(f"[window] rows {win[0]}-{win[1] - 1}, cols {win[2]}-{win[3] - 1}; yellow box rows {ybox[0]}-{ybox[1]}, cols "
          f"{ybox[2]}-{ybox[3]}; {took or 'label box not taken in'}")
    bm, close, cross, shown_lb = window_checks(rw, pt, win, lb, npan=int(S["window_npan"]))
    print(f"[window] border Hoechst (outside the label box) {bm}/255; sides closer than {CENTRE_MARGIN_UM} μm to the "
          f"centre {close}; label across an edge {cross}; label shown {shown_lb}")
    if cross:
        raise SystemExit("[STOP] the writer's label crosses a window edge; nothing built")
    y0, y1, x0, x1 = win
    wpx = x1 - x0
    bar = round(5 * b.TP_PPU)

    def row_tile(idx):
        """The row's panels through the window, 8 px apart, with tp_tile's 26 px strip and 104 px bar."""
        o = Image.new("RGB", (len(idx) * wpx + (len(idx) - 1) * 8, (y1 - y0) + 26), (0, 0, 0))
        for j, q in enumerate(idx):
            o.paste(Image.fromarray(np.ascontiguousarray(pan[q - 1]["px"][y0:y1, x0:x1])), (j * (wpx + 8), 0))
        yb = (y1 - y0) + 26 - 14
        from PIL import ImageDraw
        ImageDraw.Draw(o).rectangle([2, yb, 2 + bar - 1, yb + 5], fill=(255, 255, 255))
        return o
    tiles = [row_tile(row) for row in layout_rows]
    # count line, from the csv as in spots4p --inplane
    cc = S.get("count_cols", list(PLANE_COUNT_COLS))
    miss = [c for c in cc if c not in r or str(r[c]).strip() in ("", "NaN")]
    if miss:
        raise SystemExit(f"[STOP] csv column(s) missing or empty: {miss}; nothing built")
    k_in, n_all, dzmin, dzmax = int(float(r[cc[0]])), int(float(r[cc[1]])), float(r[cc[2]]), float(r[cc[3]])
    if k_in == n_all:
        count = PLANE_COUNT_ALL.format(n=n_all)
    else:
        below, above = (-dzmin, dzmax) if S["dz_below"] == "negative" else (dzmax, -dzmin)
        if not (0 <= k_in < n_all) or below <= 0 or above <= 0:
            raise SystemExit(f"[STOP] {cc} = {k_in}, {n_all}, {dzmin}, {dzmax}: the count line's wording does not fit; nothing built")
        count = PLANE_COUNT_SOME.format(k=k_in, n=n_all, below=f"{below:.1f}", above=f"{above:.1f}")
    print(f"[count] {cc} = {k_in}, {n_all}, {dzmin}, {dzmax}; 'below' = {S['dz_below']} dz: {count}")
    rng = None
    if S.get("range_line"):
        import re
        cols_ = re.findall(r"\{(\w+)\}", S["range_line"])
        vals = {c: int(math.floor(float(r[c]) + 0.5)) for c in cols_}
        rng = S["range_line"].format(**vals)
        print(f"[range line] {[(c, r[c]) for c in cols_]} rounded: {rng}")
    # side view: full source width, rows cut to the z data (only black outside them, checked)
    sp = S["side_png"]
    sa = np.asarray(Image.open(b.long_path(sp)).convert("RGB"))
    lxy = writer_axes(int(r["crop_w"]), int(r["crop_h"]), pw, ph)
    lsd = writer_axes(int(r["side_crop_w"]), int(r["side_crop_h"]), sa.shape[1], sa.shape[0])
    qx = lambda c: (lsd["left"] + ((c + 0.5) / lxy["sx"] - lxy["left"]) / lxy["k"] * lsd["k"]) * lsd["sx"] - 0.5
    skey = S.get("side_key", "side")
    spr, spc = float(r[f"png_y_{skey}"]) - 1, float(r[f"png_x_{skey}"]) - 1
    if abs(qx(pt[1]) - spc) > 0.05:
        raise SystemExit(f"[STOP] the writer layout does not reproduce the csv's side column ({qx(pt[1]):.3f} vs {spc:.3f}); nothing built")
    rx = lsd["k"] * lsd["sx"] / (lxy["k"] * lxy["sx"])
    rz = lsd["k"] * lsd["sy"] / (lxy["k"] * lxy["sx"])
    dcols = np.arange(int(lxy["left"] * lxy["sx"]), int(math.ceil((lxy["left"] + lxy["k"] * int(r["crop_w"])) * lxy["sx"])))
    dev = qx(dcols) - dcols
    print(f"[side] {sp}: {sa.shape[1]} x {sa.shape[0]} px; side px / x-y px: x {1 / rx:.4f}, z {1 / rz:.4f}; x-y column "
          f"-> side column offset over the data columns {dcols[0]}-{dcols[-1]}: {dev.min():+.3f} to {dev.max():+.3f} px")
    if abs(rx - 1) > 0.005 or abs(rz - 1) > 0.005:
        raise SystemExit("[STOP] the side view's pixels differ from the x-y panels' by over 0.5%; nothing built")
    woff = float(np.mean(qx(np.arange(x0, x1)) - np.arange(x0, x1)))     # side column = x-y column + woff, on average
    wdev = qx(np.arange(x0, x1)) - np.arange(x0, x1) - woff
    print(f"[side] aligned by the mean offset {woff:+.3f} px over the window's columns: residual offset over the window's columns {x0}-{x1 - 1} "
          f"{wdev.min():+.3f} to {wdev.max():+.3f} px")
    if np.abs(wdev).max() >= 0.5:
        raise SystemExit("[STOP] the window's columns do not map onto the side view column for column; nothing built")
    z0 = lsd["top"] * lsd["sy"] - 0.5
    z1 = (lsd["top"] + lsd["k"] * int(r["side_crop_h"])) * lsd["sy"] - 0.5
    sr0, sr1 = int(math.floor(z0 + 0.5)), int(math.ceil(z1 - 0.5)) + 1
    sc0, sc1 = 0, sa.shape[1]
    lit = sa.max(2) > 0
    out_rows = int(lit[:sr0].sum() + lit[sr1:].sum())
    print(f"[side] z data rows {z0:.2f}-{z1:.2f} -> rows {sr0}-{sr1 - 1}, all {sa.shape[1]} columns; non-black px outside "
          f"those rows {out_rows}")
    if out_rows:
        raise SystemExit("[STOP] the side view has non-black px outside its z data rows; nothing built")
    scrop = np.ascontiguousarray(sa[sr0:sr1])
    try:
        _, _, _, _, sarr, stg = b.tp_arrow_box(np.concatenate([scrop] * 3, axis=1), scrop.shape[1], clear, (spr - sr0, spc))
    except SystemExit as e:
        raise SystemExit(f"{e} in the side view; nothing built")
    sd = math.hypot(stg[0] + sr0 - spr, stg[1] - spc)
    print(f"[side] arrowhead rows {sarr[0] + sr0}-{sarr[1] + sr0}, cols {sarr[2]}-{sarr[3]}: target {sd:.2f} px from the csv point")
    if sd > MAX_DIFF_PX:
        raise SystemExit("[STOP] the side view's arrowhead target is over 2 px from the csv point; nothing built")
    n_side = int(float(r[S.get("side_count_col", SIDE_COUNT_COL)]))
    if n_side == 1:
        raise SystemExit("[STOP] 1 spot in the side slice: SIDE_COUNT's wording is plural; nothing built")
    side_count = SIDE_COUNT.format(n=n_side)
    side = side_tile(Image.fromarray(scrop))
    zt = {"up": "z ↑", "down": "z ↓", None: None}[S.get("z_marker")]
    side_lab = SIDE_LABEL.replace(", ", ",\n", 1)
    LBL = 14

    def text_h(nl, pt_):
        """Inked height of nl lines of pt_ text in a box: 0.05 in inset, baseline at 0.952 em, 1.2 em per extra line."""
        return 0.05 + 0.952 * pt_ / 72 + (nl - 1) * 1.2 * pt_ / 72

    def breaks(text):
        """The text on one line, then each single break PowerPoint text may take: after ', ', before ' (', after ' + '."""
        out_ = [text]
        if ", " in text:
            out_.append(text.replace(", ", ",\n", 1))
        if " (" in text:
            out_.append(text.replace(" (", "\n(", 1))
        if " + " in text:
            out_.append(text.replace(" + ", " +\n", 1))
        return out_

    def row_labels(idx, pitch):
        """Label text per panel of the row: one line unless two neighbours' centred labels would come closer than
        0.08 in (centres one pitch apart), then the wider one broken (the break giving the narrowest widest line)."""
        lab = {q: P[q - 1]["label"] for q in idx}
        wid = lambda s: max(b.tp_text_w(x, LBL) for x in s.split("\n"))
        while True:
            bad = [(a_, c_) for a_, c_ in zip(idx, idx[1:]) if (wid(lab[a_]) + wid(lab[c_])) / 2 + 0.08 > pitch]
            if not bad:
                return lab
            a_, c_ = bad[0]
            for q in sorted((a_, c_), key=lambda q: -wid(lab[q])):
                if "\n" not in lab[q] and len(breaks(lab[q])) > 1:
                    lab[q] = min(breaks(lab[q])[1:], key=wid)
                    break
            else:
                raise NoFit(f"labels {lab[a_]!r} and {lab[c_]!r} collide at pitch {pitch:.2f} in")

    class NoFit(Exception):
        pass

    def layout(upi_, place):
        """Every element's box (inches) at upi_ with the side view 'below' the count line (aligned column for column
        under a panel of the last row) or 'right' of the last row; NoFit if anything does not fit or overlaps."""
        ppi_ = upi_ * b.TP_PPU
        pitch = (wpx + 8) / ppi_
        el = []                                    # (kind, x, y, w, h, extra)
        th = [t_.height / ppi_ for t_ in tiles]
        tw = [t_.width / ppi_ for t_ in tiles]
        sw_, sh_ = side.width / ppi_, side.height / ppi_
        ztw = (b.tp_text_w(zt, COUNT_PT) + 0.1) if zt else 0
        sctw = count_w(side_count) + 0.1
        txt_w = max(ztw, sctw)
        labs = [row_labels(row, pitch) for row in layout_rows]
        extent = max(tw)
        if place == "right":
            extent = max(tw[:-1] + [tw[-1] + 0.08 + txt_w + 0.05 + sw_])
        cx = m.MARGIN + b.TP_ID_W + (AVAIL_W - extent) / 2
        if cx < m.MARGIN + b.TP_ID_W:
            raise NoFit(f"rows {extent:.2f} in wide, room {AVAIL_W:.2f} in")
        y = b.TP_TOP
        tops = []
        for i_, row in enumerate(layout_rows):
            two = any("\n" in s for s in labs[i_].values()) or (place == "right" and i_ == len(layout_rows) - 1)
            if i_:
                y += 0.06 + 0.24
            y += m.TILE_LABEL_H if two else 0
            tops.append(y)
            el.append(("tile", cx, y, tw[i_], th[i_], i_))
            for j_, q in enumerate(row):
                s_ = labs[i_][q]
                nl = s_.count("\n") + 1
                lw_ = max(max(b.tp_text_w(x, LBL) for x in s_.split("\n")) + 0.1, wpx / ppi_)
                hh = m.TILE_LABEL_H * nl
                el.append(("label", cx + j_ * pitch + (wpx / ppi_ - lw_) / 2, y - 0.24 - (hh - m.TILE_LABEL_H), lw_, hh,
                           (s_, P[q - 1]["color"])))
            y += th[i_]
        yc = y + 0.06
        cwid = count_w(count)
        el.append(("count", cx, yc, cwid + 0.1, COUNT_H, count))
        y_after = yc + COUNT_H
        if rng:
            el.append(("range", cx, y_after, count_w(rng) + 0.1, COUNT_H, rng))
            y_after += COUNT_H
        if place == "below":
            # under any panel (every panel column lies above it), the rightmost that fits first
            pos = {q: cx + row.index(q) * pitch for row in layout_rows for q in row}
            cands = [S["side_under"]] if S.get("side_under") else sorted(pos, key=lambda q: (-pos[q], q))
            for q in cands:
                pl = pos[q]
                sl = pl - (x0 + woff) / ppi_                # side column x0 + woff under the panel's first column
                if sl - 0.05 - txt_w >= m.MARGIN and sl + sw_ <= m.SLIDE_W - m.MARGIN:
                    break
            else:
                raise NoFit("the side view (with its texts left of it) fits under no panel")
            under = q
            lab_top = y_after
            stop_ = lab_top + 0.24 + m.TILE_LABEL_H
        else:
            under = None
            sl = cx + tw[-1] + 0.08 + txt_w + 0.05
            stop_ = tops[-1]
            lab_top = stop_ - 0.24 - m.TILE_LABEL_H
        slw = max(b.tp_text_w(x, LBL) for x in side_lab.split("\n")) + 0.1
        el.append(("side_label", sl + sw_ / 2 - max(slw, sw_) / 2, lab_top, max(slw, sw_), 2 * m.TILE_LABEL_H, side_lab))
        el.append(("side", sl, stop_, sw_, sh_, under))
        ih = (side.height - SIDE_FOOT_PX) / ppi_
        if zt:
            el.append(("z", sl - 0.05 - ztw, stop_, ztw, COUNT_H, zt))
        el.append(("side_count", sl - 0.05 - sctw, stop_ + ih - COUNT_H, sctw, COUNT_H, side_count))
        el.append(("id", cx - b.TP_ID_W, tops[0] + th[0] / 2 - 0.36, b.TP_ID_W, 0.38, str(cid)))
        el.append(("zid", cx - b.TP_ID_W, tops[0] + th[0] / 2 - 0.36 + 0.38, b.TP_ID_W, 0.3, f"z {int(r['plane']):03d}"))
        # ink boxes: pictures whole; text from its inset to its last baseline, its measured width
        ink = []
        for kind, x_, y_, w_, h_, ex_ in el:
            if kind in ("tile", "side"):
                ink.append((kind, x_, y_, x_ + w_, y_ + h_))
            else:
                s_ = ex_[0] if kind == "label" else ex_
                pt_ = {"label": LBL, "side_label": LBL, "id": 18, "zid": 14}.get(kind, COUNT_PT)
                ww = max((b.tp_text_w(x, pt_) if kind not in ("count", "range", "side_count") else count_w(x, pt_)) for x in s_.split("\n"))
                xc = x_ + w_ / 2 if kind in ("label", "side_label") else (x_ + w_ - 0.05 - ww if kind in ("z", "side_count") else x_ + 0.05)
                xl = xc - ww / 2 if kind in ("label", "side_label") else xc
                ink.append((kind, xl, y_ + 0.05, xl + ww, y_ + text_h(s_.count("\n") + 1, pt_)))
        for kind, a0, b0, a1, b1 in ink:
            if a0 < m.MARGIN - 1e-9 or a1 > m.SLIDE_W - m.MARGIN + 1e-9 or b1 > b.TP_BOTTOM + 1e-9:
                raise NoFit(f"{kind} runs off the slide area (x {a0:.2f}-{a1:.2f}, bottom {b1:.2f} in, limit {b.TP_BOTTOM})")
        for i_ in range(len(ink)):
            for j_ in range(i_ + 1, len(ink)):
                A, B = ink[i_], ink[j_]
                if A[1] < B[3] and B[1] < A[3] and A[2] < B[4] and B[2] < A[4]:
                    raise NoFit(f"{A[0]} and {B[0]} overlap")
        return el

    places = ["below", "right"] if S.get("side_place", "auto") == "auto" else [S["side_place"]]
    best = None
    u0 = math.ceil(max(max(t_.width for t_ in tiles) / AVAIL_W, sum(t_.height for t_ in tiles) / (b.TP_BOTTOM - b.TP_TOP)) / b.TP_PPU * 100) / 100
    for place in places:
        u_ = u0
        why = {}
        while u_ < (best[0] if best else 30):
            try:
                el = layout(u_, place)
                break
            except NoFit as e:
                why.setdefault(str(e).split(" at pitch")[0].split(" (")[0], u_)
                u_ = round(u_ + 0.01, 2)
        else:
            print(f"[layout] rows {layout_rows}, side view {place}: no fit up to 30 μm/in (failures, first μm/in: {why})")
            continue
        print(f"[layout] rows {layout_rows}, side view {place}: {u_:.2f} μm/in (from {u0:.2f}; last failure below it: {why})")
        if best is None or u_ < best[0]:
            best = (u_, place, el)
    if best is None:
        raise SystemExit("[STOP] no layout fits; nothing built")
    upi, place, el = best
    ppi = upi * b.TP_PPU
    print(f"[scale] {upi:.2f} μm/in, side view {place}; cell {wpx} x {y1 - y0} px = {wpx / ppi:.2f} x {(y1 - y0) / ppi:.2f} in")
    title = f"{TITLE.format(name=spec['name'])}{label} 1/1, PRELIMINARY"
    if b.tp_text_w(title, 22) > b.TP_TITLE_W:
        raise SystemExit("[STOP] the title does not fit one line at 22 pt; nothing built")
    legend = PLANE_LEGEND
    pt_l = m.CHAN_FONT_PT
    left_end = m.MARGIN + 0.1 + b.tp_text_w(f"Hoechst  {b.TP_MARK_LABEL.format(name=spec['name'])}", pt_l)
    cw_ = b.tp_text_w(label, 20)
    c0, c1 = m.SLIDE_W / 2 - cw_ / 2, m.SLIDE_W / 2 + cw_ / 2
    text_start = m.SLIDE_W - m.MARGIN - 0.1 - b.tp_legend_right_w(legend, pt_l)
    circ_d = legend_circle_d(pt_l)
    right_start = text_start - b.tp_text_w(" ", pt_l) - circ_d
    if c0 - left_end < LEGEND_CLEAR or right_start - c1 < LEGEND_CLEAR:
        raise SystemExit("[STOP] a legend does not clear the condition label; nothing built")
    foot_fits(PLANE_FOOT)
    for kind, x_, y_, w_, h_, ex_ in el:
        print(f"[place] {kind}: x {x_:.2f}-{x_ + w_:.2f}, y {y_:.2f}-{y_ + h_:.2f} in"
              + (f": {ex_[0]!r}" if kind == "label" else f": {ex_!r}" if isinstance(ex_, str) else ""))
    if dry:
        raise SystemExit("[dry run] nothing written")
    check_out(out)
    from pptx.util import Inches, Pt
    prs = new_prs()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    m.set_slide_background(slide, m.BLACK)
    m.add_textbox(slide, title, m.MARGIN, 0.08, m.SLIDE_W - 2 * m.MARGIN, 0.45, font_pt=22, color=m.WHITE, bold=True)
    b.tp_legend(slide, [("Hoechst", m.CYAN), (b.TP_MARK_LABEL.format(name=spec["name"]), m.MAGENTA)], m)
    b.tp_legend_right(slide, legend, m)
    m.add_textbox(slide, label, m.MARGIN, 0.55, m.SLIDE_W - 2 * m.MARGIN, 0.4, font_pt=20, color=m.WHITE, bold=True)

    def put_text(text, x_, y_, w_, h_, pt_, rgb, bold, align):
        bx = m.add_textbox(slide, text, x_, y_, w_, h_, font_pt=pt_, color=rgb, bold=bold)
        for para in bx.text_frame.paragraphs:
            para.alignment = align
            for run in para.runs:
                run.font.size, run.font.bold, run.font.color.rgb = Pt(pt_), bold, rgb
        return bx
    for kind, x_, y_, w_, h_, ex_ in el:          # pictures in slide order: rows, then the side view
        if kind in ("tile", "side"):
            im_ = tiles[ex_] if kind == "tile" else side
            buf = io.BytesIO()
            im_.save(buf, "PNG")
            buf.seek(0)
            slide.shapes.add_picture(buf, Inches(x_), Inches(y_), Inches(w_), Inches(h_))
    for kind, x_, y_, w_, h_, ex_ in el:
        if kind == "label":
            put_text(ex_[0], x_, y_, w_, h_, LBL, getattr(m, ex_[1]), True, PP_ALIGN.CENTER)
        elif kind == "side_label":
            put_text(ex_, x_, y_, w_, h_, LBL, m.WHITE, True, PP_ALIGN.CENTER)
        elif kind in ("count", "range"):
            put_text(ex_, x_, y_, w_, h_, COUNT_PT, m.WHITE, False, PP_ALIGN.LEFT)
        elif kind in ("z", "side_count"):
            put_text(ex_, x_, y_, w_, h_, COUNT_PT, m.WHITE, kind == "z", PP_ALIGN.RIGHT)
        elif kind in ("id", "zid"):
            put_text(ex_, x_, y_, w_, h_, 18 if kind == "id" else 14, m.WHITE, True, PP_ALIGN.LEFT)
    add_legend_circle(slide, text_start, circ_d)
    fb = m.add_textbox(slide, PLANE_FOOT, m.MARGIN + 0.1, m.SLIDE_H - m.HULL_FOOT_H + 0.02, m.SLIDE_W - 2 * m.MARGIN - 0.2,
                       m.HULL_FOOT_H - 0.05, font_pt=FOOT_PT, color=m.GRAY)
    fb.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
    under = [e_ for e_ in el if e_[0] == "side"][0][5]
    manifest.parent.mkdir(parents=True, exist_ok=True)
    with open(manifest, "w", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerow(["slide", "well", "cell", "plane", "png", "win_y0", "win_y1", "win_x0", "win_x1", "csv_row0",
                    "csv_col0", "arrow_target_row0", "arrow_target_col0", "dist_px", "um_per_in", "side_png", "side_r0",
                    "side_r1", "side_c0", "side_c1", "side_point_row0", "side_point_col0", "panels", "rows",
                    "side_under", "side_x0_col"])
        w.writerow([1, well, cid, r["plane"], S["window_png"], *win, f"{pt[0]:.3f}", f"{pt[1]:.3f}", f"{tgt[0]:.3f}",
                    f"{tgt[1]:.3f}", f"{math.hypot(tgt[0] - pt[0], tgt[1] - pt[1]):.3f}", upi, sp, sr0, sr1, sc0, sc1,
                    f"{spr:.3f}", f"{spc:.3f}",
                    json.dumps([{k_: p[k_] for k_ in ("png", "npan", "q", "key", "check", "label")} | ({"csv": p["csv"]} if p.get("csv") else {}) for p in P]),
                    "|".join(",".join(map(str, row)) for row in layout_rows), under or "", f"{x0 + woff:.3f}"])
    print(f"[manifest] {manifest}")
    save_and_report(prs, out, marker, png_dir)

else:
    raise SystemExit(f"[ERROR] mode {mode!r}: scale | deck | spots4p | multi (one and slides retired 2026-12-20 with "
                     f"the final window rule)")
