"""Independent check of "MT, conditions side by side, fixed contrast, 20261219.pptx" (report only; exit 1 on any FAIL).

    python check_mt_side_by_side_fixed_deck.py [<deck.pptx>] [--counts <DMSO per slide> <ciliobrevin per slide>]

--counts (off by default; montage session 2026-12-21, rebuild with both conditions on every slide), e.g.
--counts 17,16,16 10,9,9: every view's slides must show exactly these cells per condition, in slide order, and both
conditions on every slide with no exception.

Montage session order 2026-12-21 (FF: "we need more cells in each slide ... both conditions in same slides"). The deck
is built elsewhere ("Standing go await instructions", the conditions-side-by-side builder); this script reads only
the deck and the pipeline files. Per slide, the view comes from its key line ("Side view" / "Top view"), each
picture's condition from the condition label on its half of the slide, its cell id from the nearest id text above it.
Checks:
- every picture's image region pixel-identical to a window of its fixedclim file (side MT_xz_nolines_fixedclim, top
  MT_bz_fixedclim); a bar strip under the image (with_scalebar) is allowed and checked separately;
- pixels above TS_LEVEL (15) of the file outside that window: top view 0 (the 60 x 50 px id corner not counted);
  side view (montage session ruling a): the window must equal the by-well cut (ts_box on the per-cell MT_xz_nolines
  file); px above the coverslip cut outside it (blobs xz_tile drops) reported per cell, not failed;
- every GbA1 and GbA2 cell exactly once per view; excluded_cells.csv rows (GbA2 10, 17, 24, 29) on no slide;
- both conditions on every slide, except slides after the last ciliobrevin cell of that view;
- one scale per view (px per inch of every picture), the 5 μm bar (strip bar, or a bar shape under the picture)
  equal to 5 μm at it;
- the key's contrast window equal to fixclim.py's output (xz side, xy top); lint 0; no U+00B5.
"""
import io
import re
import subprocess
import sys
from pathlib import Path

import numpy as np
from PIL import Image
from pptx import Presentation

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parent))
sys.stdout.reconfigure(encoding="utf-8", errors="replace")
import build_h3k27me3_10292026_montage_decks as b
import build_h3k27me3_10292026_compare_decks as cmp
from ppt_image_inserter import lint_presentation

b.dec14_path_args(["--exp", "20261219"])
ARGS = sys.argv[1:]
COUNTS = None
if "--counts" in ARGS:
    i = ARGS.index("--counts")
    COUNTS = [[int(x) for x in ARGS[i + 1].split(",")], [int(x) for x in ARGS[i + 2].split(",")]]
    del ARGS[i:i + 3]
DECK = Path(ARGS[0]) if ARGS else Path(b.dec14_deck_dir("MT")) / \
    "MT, conditions side by side, fixed contrast, 20261219.pptx"
EMU = 914400
FAM = {"side": "MT_xz_nolines_fixedclim", "top": "MT_bz_fixedclim"}
spec = b.DEC14_MARKERS["btub"]
WELLS = [w for _, w in spec["wells"]]                       # [GbA1 (DMSO), GbA2 (ciliobrevin)]
LABEL = {lab: w for lab, w in spec["wells"]}
BAR_PX = round(5 * b.TP_PPU)
rc = 0


def fail(msg):
    global rc
    rc = 1
    print(f"[FAIL] {msg}")


def fixclim(view):
    out = subprocess.run([sys.executable, str(HERE / "fixclim.py"), "xz" if view == "side" else "xy"],
                         capture_output=True, text=True, check=True).stdout.split()
    return f"{out[0]}\u2013{out[1]}"


WIN = {v: fixclim(v) for v in FAM}
print(f"deck {DECK}\nkey windows from fixclim.py: side {WIN['side']}, top {WIN['top']}")
prs = Presentation(str(DECK))
SW = prs.slide_width / EMU
files = {v: {w: b.tile_cells(w, f) for w in WELLS} for v, f in FAM.items()}
excl = {w: set(b.dec14_excluded(w)) for w in WELLS}
seen = {v: {w: [] for w in WELLS} for v in FAM}
ppi = {v: [] for v in FAM}
order = {v: [] for v in FAM}                                 # per view, the wells on each slide, in slide order
side_out = []
per_slide = {}                                               # {(view, slide): {well: pictures}}
n_pic = n_same = 0
for si, s in enumerate(prs.slides, 1):
    texts = [sh for sh in s.shapes if sh.has_text_frame]
    alltx = " ".join(sh.text_frame.text for sh in texts)
    view = "side" if "Side view" in alltx else "top" if "Top view" in alltx else None
    pics = [sh for sh in s.shapes if sh.shape_type == 13]
    if view is None:
        if pics:
            fail(f"slide {si}: {len(pics)} picture(s) but no 'Side view' / 'Top view' key")
        continue
    if f"MT contrast {WIN[view]}" not in alltx:
        fail(f"slide {si}: {view} key lacks 'MT contrast {WIN[view]}' (text: {alltx[:160]!r})")
    labs = [(sh, LABEL[sh.text_frame.text.strip()]) for sh in texts if sh.text_frame.text.strip() in LABEL]
    ids = [sh for sh in texts if re.fullmatch(r"\d+", sh.text_frame.text.strip())]
    wells_here = set()
    for p in pics:
        n_pic += 1
        pcx = (p.left + p.width / 2) / EMU
        half = [w for sh, w in labs if ((sh.left + sh.width / 2) / EMU < SW / 2) == (pcx < SW / 2)]
        if len(half) != 1:
            fail(f"slide {si}: picture at x {pcx:.2f} in: condition labels on its half {half}")
            continue
        well = half[0]
        wells_here.add(well)
        per_slide.setdefault((view, si), {}).setdefault(well, 0)
        per_slide[(view, si)][well] += 1
        above = [i for i in ids if i.top <= p.top + 1000 and abs((i.left + i.width / 2) - (p.left + p.width / 2)) < p.width]
        if not above:
            above = ids
        idb = min(above, key=lambda i: abs(p.top - (i.top + i.height)) + abs(i.left - p.left) / 2)
        cid = int(idb.text_frame.text.strip())
        seen[view][well].append(cid)
        src = files[view][well].get(cid)
        if src is None:
            fail(f"slide {si}: {view} {well[:4]} cell {cid}: no {FAM[view]} file (or excluded)")
            continue
        t = np.asarray(Image.open(io.BytesIO(p.image.blob)).convert("RGB"))
        a0 = np.asarray(Image.open(b.long_path(src)).convert("RGB"))
        ppi[view].append(t.shape[1] / (p.width / EMU))
        # a with_scalebar strip (18 + 14 px, white bar from x 4) under the image: split it off
        strip = None
        for cut in (0, 32):
            body = t[:t.shape[0] - cut] if cut else t
            if body.shape[0] > a0.shape[0] or body.shape[1] > a0.shape[1]:
                continue
            try:
                x0, y0, x1, y1 = b.ts_locate(a0, body)
            except SystemExit:
                continue
            if np.array_equal(a0[y0:y1, x0:x1], body):
                strip = t[t.shape[0] - cut:] if cut else None
                break
        else:
            fail(f"slide {si}: {view} {well[:4]} cell {cid}: picture is not a pixel-identical window of {src.name}")
            continue
        n_same += 1
        lit = a0.max(axis=-1) > b.TS_LEVEL
        if view == "top":
            lit[a0.shape[0] - cmp.XY_ID_BOX[1]:, a0.shape[1] - cmp.XY_ID_BOX[0]:] = False
        else:
            a = a0.copy()
            cmp.m.blank_xz_ids(a)
            lit = a.max(axis=-1) > b.TS_LEVEL
        above_n = int(lit[:y1].sum() - lit[y0:y1, x0:x1].sum())
        below_n = int(lit[y1:].sum())
        if view == "top" and above_n + below_n:
            fail(f"slide {si}: top {well[:4]} cell {cid}: {above_n + below_n} px above {b.TS_LEVEL} outside the window")
        if view == "side":
            # montage session ruling (a), 2026-12-21: the side box is the by-well cut (ts_box on the per-cell
            # MT_xz_nolines file); fail only if the window differs from it; px above the cut outside it reported
            pc = b.tile_cells(well, "MT_xz_nolines").get(cid)
            want = b.ts_box("btub", "MT_xz_nolines", pc, well, cid, Path(b.DEC14_ROOT) / b.DEC14_PROG) if pc else None
            if want != (x0, y0, x1, y1):
                fail(f"slide {si}: side {well[:4]} cell {cid}: window {(x0, y0, x1, y1)}, by-well cut {want}")
            if above_n:
                side_out.append((well[:4], cid, above_n))
        # the 5 μm bar: in the strip, or a filled rectangle shape just under the picture
        if strip is not None:
            run = np.nonzero(strip.max(axis=-1).max(axis=0) > 200)[0]
            blen = run.max() - run.min() + 1 if run.size else 0
            if blen != BAR_PX + 1 and blen != BAR_PX:
                fail(f"slide {si}: {view} {well[:4]} cell {cid}: strip bar {blen} px, want {BAR_PX}")
        else:
            bars = [sh for sh in s.shapes if sh.shape_type == 1 and abs(sh.top - (p.top + p.height)) < 0.3 * EMU
                    and abs(sh.left - p.left) < 0.05 * EMU]
            if len(bars) != 1:
                fail(f"slide {si}: {view} {well[:4]} cell {cid}: {len(bars)} bar shape(s) under the picture")
            else:
                um = bars[0].width / EMU * ppi[view][-1] / b.TP_PPU
                if abs(um - 5) > 0.05:
                    fail(f"slide {si}: {view} {well[:4]} cell {cid}: bar {um:.3f} μm at the picture's scale")
    order[view].append((si, sorted(wells_here)))
print(f"pictures {n_pic}; pixel-identical windows of their fixedclim files {n_same}")
for v in FAM:
    if not ppi[v]:
        fail(f"{v} view: no slides")
        continue
    lo, hi = min(ppi[v]), max(ppi[v])
    ok = (hi - lo) / hi < 0.002                       # picture sizes are EMU-rounded
    print(f"{'OK  ' if ok else 'FAIL'} {v}: one scale per view, {lo / b.TP_PPU:.3f}-{hi / b.TP_PPU:.3f} μm/in "
          f"over {len(ppi[v])} pictures")
    rc |= not ok
    for w in WELLS:
        want = sorted(files[v][w])
        got = seen[v][w]
        ok = sorted(got) == want and len(got) == len(set(got))
        bad = sorted(set(got) & excl[w])
        print(f"{'OK  ' if ok and not bad else 'FAIL'} {v} {w[:4]}: shown {len(got)}, files {len(want)}, each once: "
              f"{len(got) == len(set(got))}; excluded {sorted(excl[w])} on a slide: {bad}")
        rc |= (not ok) or bool(bad)
    last_cilio = max((si for si, ws in order[v] if WELLS[1] in ws), default=0)
    one = [(si, ws) for si, ws in order[v] if len(ws) != 2 and (COUNTS or not (ws == [WELLS[0]] and si > last_cilio))]
    cnt = [[per_slide.get((v, si), {}).get(w, 0) for si, _ in order[v]] for w in WELLS]
    print(f"{v}: cells per slide (slides {[si for si, _ in order[v]]}): {WELLS[0][:4]} {cnt[0]}, {WELLS[1][:4]} {cnt[1]}")
    if COUNTS is not None:
        okc = cnt == COUNTS
        print(f"{'OK  ' if okc else 'FAIL'} {v}: per-slide counts {cnt}, want {COUNTS}")
        rc |= not okc
    rule = "no exception (--counts)" if COUNTS else f"DMSO-only allowed after the last ciliobrevin slide {last_cilio}"
    print(f"{'OK  ' if not one else 'FAIL'} {v}: both conditions on every slide ({rule}); other: {one}")
    rc |= bool(one)
if side_out:
    print(f"NOTE side: {len(side_out)} cells with px above {b.TS_LEVEL} outside the window above the coverslip cut "
          f"(blobs xz_tile drops; ids blanked; not a failure, ruling a); (well, cell, px): {side_out}")
text = "".join(sh.text_frame.text for s in prs.slides for sh in s.shapes if sh.has_text_frame)
lint = lint_presentation(prs)
print(f"{'OK  ' if not lint else 'FAIL'} lint: {len(lint)} {lint[:5]}")
print(f"{'OK  ' if chr(0xB5) not in text else 'FAIL'} U+00B5 in slide text: {text.count(chr(0xB5))}")
rc |= bool(lint) or chr(0xB5) in text
print(f"slides {len(prs.slides)}; rc {rc}")
sys.exit(rc)
