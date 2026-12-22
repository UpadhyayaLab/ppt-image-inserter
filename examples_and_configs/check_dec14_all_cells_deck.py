"""Check a tile-layout "<Marker>, all cells by well, 20261214.pptx" deck (report only; exit 1 on any FAIL).

    python check_dec14_all_cells_deck.py <marker> [<tile root> | <well prefix>=<folder> ...] [--prog-root <folder>]
        [--out-dir <folder>] [--wells <prefix> ...] [--crop-cut | --crop-all]

Checks, per (view, well) block: the slide ids equal the well's per-cell files, each once, in id order; at most 6
cells per slide; every tile on a slide of several fits a 6-per-slide slot at the view's scale, and every tile that
does not is alone on its slide; the pages are the builder's (b.ts_pages: 6 per page, an oversized tile on its own page
in id order); the title's "cells a–b" (or "cell a" on a one-cell slide) matches the slide's ids; every picture's bytes
equal its file's (no pixel altered; the picture's cell is found by its bytes); its PowerPoint crop equals the box
b.ts_boxes gives (default: top views the fixed window clipped to the file, side views the "conditions side by side"
cut; --crop-cut: the cut for both; --crop-all: rule c); top views: one window size per marker, ts_window_px at the
held scale, and every window centered on a slot center; one scale per view, the marker's held value (b.ts_um_per_in);
the cell id above and a 5 μm bar under every picture (top views: under the window) at the same offset; every picture
inside the slide; no picture, id or bar overlaps the title, key or footer box. check_dec14_crop_outside.py counts the signal outside the boxes. Arguments as in build_h3k27me3_10292026_montage_decks.py.
"""
import hashlib, re, sys
from pathlib import Path
sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_h3k27me3_10292026_montage_decks as b
from pptx import Presentation
argv = b.dec14_path_args(sys.argv[1:])
for flag, mode in (("--crop-cut", "cut"), ("--crop-all", "all")):
    if flag in argv:
        argv.remove(flag)
        b.TS_CROP = mode
wells_arg = argv[argv.index("--wells") + 1:] if "--wells" in argv else None
argv = argv[:argv.index("--wells")] if "--wells" in argv else argv
mk = argv[0]
ROOT = b.tp_root_arg(argv[1:])
exp = b.dec14_exp(mk, wells_arg)
spec = b.DEC14_MARKERS[mk]
EMU = 914400
prs = Presentation(str(Path(exp["out_dir"]) / exp["out"]))
labels = {lab: w for lab, w, _ in exp["wells"]}
views = {"Side view": [f for f, _ in exp["families"] if b.ts_view(f) == "side"][0],
         "Top view": [f for f, _ in exp["families"] if b.ts_view(f) == "top"][0]}
all_wells = [(lab, w) for lab, w in spec["wells"]
             if Path(b.long_path(Path(b.DEC14_ROOT) / b.DEC14_PROG / w)).is_dir()]
BOX = {f: b.ts_boxes(mk, f, all_wells, ROOT) for f, _ in exp["families"]}
UM = {f: b.ts_um_per_in(mk, f, BOX[f])[0] for f in BOX}
# --tile-pair (off by default): a slide whose key says "contrast lo–hi" is the fixed twin; its pictures are the fixed
# family's files, with the per-cell twin's boxes (b.ts_fixed_boxes) at the view's one scale
PAIRF = {}   # {per-cell family: fixed family}
for f, _ in exp["families"]:
    pr = b.DEC14_TILE_PAIR.get(b.ts_view(f))
    if pr:
        PAIRF[f] = pr["fam"]
        BOX[pr["fam"]] = b.ts_fixed_boxes(f, BOX[f], pr["fam"], ROOT)
        UM[pr["fam"]] = UM[f]
FIXED_SI = {}   # {slide index: per-cell family} of the fixed slides
SLOT_W, ROW_H, TILE_H = b.ts_slot()
import insert_noco_10262026_montage_slides as m
import build_h3k27me3_10292026_compare_decks as cmp
# slot centers (inches): the fixed window's center must sit on one
CX = [m.MARGIN + c * (SLOT_W + b.TS_GAP_X) + SLOT_W / 2 for c in range(b.TS_COLS)]
CY = [b.TS_TOP + r * (ROW_H + b.TS_GAP_Y) + b.TS_ID_H + TILE_H / 2 for r in range(b.TS_ROWS)]
rc = 0
seen, per_slide, scale, offsets, winsize, md5s = {}, {}, {}, set(), {}, {}
id_corner = {}   # top views: windows that reach the file's id-digit corner (cmp XY_ID_BOX), reported


def fail(msg):
    global rc
    print("[FAIL]", msg)
    rc = 1


md5 = lambda data: hashlib.md5(data).hexdigest()
for si, s in enumerate(prs.slides, 1):
    if si == 1:
        continue
    texts = [sh for sh in s.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
    title = texts[0].text_frame.text
    key = next((t.text_frame.text for t in texts if t.text_frame.text.startswith(("Side view", "Top view"))), "")
    fam = views.get(key.split(":")[0].split(",")[0])
    if fam in PAIRF:
        pr = b.DEC14_TILE_PAIR[b.ts_view(fam)]
        if f"contrast {pr['lo']}\u2013{pr['hi']}" in key:
            FIXED_SI[si] = fam
            fam = PAIRF[fam]
    # "cells a–b" for several cells, "cell a" for one (montage session ruling, 2026-12-19)
    mo = re.fullmatch(r"(.+), (?:cells (\d+)–(\d+)|cell (\d+))(?:, PRELIMINARY)?", title)
    if mo:
        lab_t, a, z = mo.group(1), int(mo.group(2) or mo.group(4)), int(mo.group(3) or mo.group(4))
    if not fam or not mo or lab_t not in labels:
        fail(f"slide {si}: title {title!r} / key {key!r} not understood")
        continue
    well = labels[lab_t]
    files = b.tile_cells(well, fam, ROOT)
    u = UM[fam]
    pics = [sh for sh in s.shapes if sh.shape_type == 13]
    ids = [sh for sh in s.shapes if sh.has_text_frame and re.fullmatch(r"\d+", sh.text_frame.text.strip())]
    bars = [sh for sh in s.shapes if sh.shape_type == 1]
    if (fam, well) not in md5s:
        md5s[(fam, well)] = {md5(Path(b.long_path(f)).read_bytes()): c for c, f in files.items()}
    got = []
    for p in pics:
        cid = md5s[(fam, well)].get(md5(p.image.blob))
        if cid is None:
            fail(f"slide {si}: a picture's bytes equal no {fam} file of {well}")
            continue
        got.append(cid)
        W, H = p.image.size
        x0, y0, x1, y1 = BOX[fam][well][cid][2]
        crop = (round(p.crop_left * W), round(p.crop_top * H), round((1 - p.crop_right) * W),
                round((1 - p.crop_bottom) * H))
        if crop != (x0, y0, x1, y1):
            fail(f"slide {si} cell {cid}: crop {crop}, content box {(x0, y0, x1, y1)}")
        scale.setdefault(fam, set()).add(round(p.width / EMU / (x1 - x0), 5))
        for got_in, px in ((p.width / EMU, x1 - x0), (p.height / EMU, y1 - y0)):
            if abs(got_in - px / (u * b.TP_PPU)) > 1e-4:
                fail(f"slide {si} cell {cid}: {got_in:.4f} in for {px} px, want {px / (u * b.TP_PPU):.4f}")
        # the box the id and bar go with: the fixed window (top views, default) or the picture
        lx, ly, lh = p.left / EMU, p.top / EMU, p.height / EMU
        view = b.ts_view(FIXED_SI.get(si, fam))       # a fixed family's view is its per-cell twin's
        win = b.TS_WIN.get(str(files[cid])) if b.TS_CROP == "window" and view == "top" else None
        if win:
            X0, Y0, X1, Y1 = win
            ppi = u * b.TP_PPU
            winsize.setdefault(fam, set()).add((X1 - X0, Y1 - Y0))
            lx, ly, lh = lx - (x0 - X0) / ppi, ly - (y0 - Y0) / ppi, (Y1 - Y0) / ppi
            wcx, wcy = lx + (X1 - X0) / ppi / 2, ly + lh / 2
            if min(abs(wcx - c) for c in CX) > 2e-3 or min(abs(wcy - c) for c in CY) > 2e-3:
                fail(f"slide {si} cell {cid}: window center ({wcx:.4f}, {wcy:.4f}) in is not a slot center")
            if x1 > W - cmp.XY_ID_BOX[0] and y1 > H - cmp.XY_ID_BOX[1]:
                id_corner.setdefault((fam, well), []).append(cid)
        idb = [i for i in ids if abs(i.left / EMU - lx) < 2e-3 and abs((i.top + i.height) / EMU - ly) < 2e-3]
        if len(idb) != 1 or idb[0].text_frame.text.strip() != str(cid):
            fail(f"slide {si} cell {cid}: id above its {'window' if win else 'picture'} "
                 f"{[i.text_frame.text for i in idb]}")
        bar = [r for r in bars if abs(r.left / EMU - lx) < 2e-3 and 0 <= r.top / EMU - (ly + lh) < 0.3]
        if len(bar) != 1 or abs(bar[0].width / EMU - 5 / u) > 1e-4:
            fail(f"slide {si} cell {cid}: bar {[round(r.width / EMU, 4) for r in bar]} in, want {5 / u:.4f}")
        else:
            offsets.add(round(bar[0].top / EMU - ly - lh, 3))
        if p.left < 0 or p.top < 0 or p.left + p.width > prs.slide_width or p.top + p.height > prs.slide_height:
            fail(f"slide {si} cell {cid}: picture off the slide")
    # no tile, id or bar overlaps the title, the key line or the footer (text box rectangles)
    texts_fixed = [t for t in texts if t.text_frame.text in (title, key, b.TS_FOOT)]
    for sh in pics + ids + bars:
        for t in texts_fixed:
            if (sh.left < t.left + t.width and t.left < sh.left + sh.width and sh.top < t.top + t.height
                    and t.top < sh.top + sh.height):
                fail(f"slide {si}: {sh.name} overlaps the text box {t.text_frame.text[:30]!r}")
    if len(texts_fixed) != 3:
        fail(f"slide {si}: title, key and footer not all found ({len(texts_fixed)})")
    if (len(got) == 1) != bool(mo.group(4)):
        fail(f"slide {si}: title {title!r} for {len(got)} cell(s); want 'cell a' for one, 'cells a–b' for more")
    if got != sorted(got) or (got and (got[0], got[-1]) != (a, z)):
        fail(f"slide {si}: ids {got} vs title cells {a}–{z}")
    seen.setdefault((fam, well), []).extend(got)
    per_slide.setdefault((fam, well), []).append(got)
for fam, _ in exp["families"]:
    for lab, well, _ in exp["wells"]:
        want = list(b.tile_cells(well, fam, ROOT))
        got = seen.get((fam, well), [])
        pages = per_slide.get((fam, well), [])
        ppi = UM[fam] * b.TP_PPU
        fits = {c: b.ts_fits(BOX[fam][well][c][2], ppi, SLOT_W, TILE_H) for c in want}
        bad = [pg for pg in pages if len(pg) > 6 or (len(pg) > 1 and not all(fits.get(c, False) for c in pg))]
        big = [c for c in want if not fits[c]]
        alone = all([c] in pages for c in big)
        same = pages == b.ts_pages(BOX[fam][well], ppi)
        ok = got == want and not bad and alone and same
        print(f"{'OK  ' if ok else 'FAIL'} {fam:24s} {well[:4]} cells shown {len(got)} files {len(want)}, "
              f"per slide {[len(pg) for pg in pages]}; oversized (own slide) {big}"
              + ("" if not bad else f"; pages over 6 or with an oversized tile {bad}")
              + ("" if alone else "; an oversized tile shares a slide") + ("" if same else "; pages differ from b.ts_pages"))
        rc |= not ok
def sig(sl):
    """Every shape as (type, name, box, text, crop) with the key line's text and picture bytes left out."""
    out = []
    for sh in sl.shapes:
        t = sh.text_frame.text if sh.has_text_frame else None
        if t and t.startswith(("Side view", "Top view")):
            t = "<KEY>"
        crop = (sh.crop_left, sh.crop_top, sh.crop_right, sh.crop_bottom) if sh.shape_type == 13 else None
        out.append((sh.shape_type, sh.name, sh.left, sh.top, sh.width, sh.height, t, crop))
    return out


for pc, pf in PAIRF.items():   # --tile-pair: each fixed slide right before its per-cell twin, the same apart from
    slides = list(prs.slides)  # the key's text and the picture bytes; the fixed pages are the per-cell pages whose
    bad = []                   # cells all have a fixed image
    for si in sorted(i for i, f in FIXED_SI.items() if f == pc):
        nxt = si + 1
        if nxt in FIXED_SI or nxt > len(slides) or sig(slides[si - 1]) != sig(slides[nxt - 1]):
            bad.append(si)
    for lab, well, _ in exp["wells"]:
        fp = per_slide.get((pf, well), [])
        want = [pg for pg in per_slide.get((pc, well), []) if all(c in BOX[pf][well] for c in pg)]
        nf = sorted(set(BOX[pc][well]) - set(BOX[pf][well]))
        ok = fp == want
        print(f"{'OK  ' if ok else 'FAIL'} {pf:24s} {well[:4]} fixed slides {len(fp)}, want {len(want)} (the per-cell "
              f"pages whose cells all have a fixed image); cells without one {nf}")
        rc |= not ok
    sc_f, sc_p = scale.get(pf, set()), scale.get(pc, set())
    print(f"{'OK  ' if not bad else 'FAIL'} {pf}: every fixed slide is followed by its per-cell twin, the same apart "
          f"from the key text and picture bytes; problems at slides {bad}; scale {'same' if sc_f == sc_p else 'DIFFERS'}")
    rc |= bool(bad) or sc_f != sc_p
if b.DEC14_TILE_PAIR and not PAIRF:
    print("NOTE --tile-pair given, but no view of this deck matched it")
for fam, sc in scale.items():
    u = UM[fam]
    print(f"{fam}: slide inches per tile px {sorted(sc)} ({'one scale' if len(sc) == 1 else 'SEVERAL SCALES'}), "
          f"{u} μm/in, bar {5 / u:.4f} in = {5 / u * 144:.1f} px at 1920")
    rc |= len(sc) != 1
for fam, ws in winsize.items():
    want = b.TS_WIN_PX.get(fam) or b.ts_window_px(UM[fam])   # ts_top_window all_signal: its own size
    print(f"{fam}: window sizes {sorted(ws)} px, want {want} ({'OK' if ws == {want} else 'FAIL'})")
    rc |= ws != {want}
if spec.get("ts_top_window") == "all_signal":   # btub (off for every other marker): no above-level pixel outside
    for fam, _ in exp["families"]:                # the window, for every top-view cell
        if b.ts_view(fam) != "top":
            continue
        n, bad = 0, []
        for _, well, _ in exp["wells"]:
            for cid, pth in b.tile_cells(well, fam, ROOT).items():
                sb = b.ts_signal_box(pth)
                X0, Y0, X1, Y1 = b.TS_WIN[str(pth)]
                n += 1
                if sb is not None and (sb[0] < X0 or sb[1] < Y0 or sb[2] > X1 or sb[3] > Y1):
                    bad.append((well[:4], cid))
        print(f"{'OK  ' if not bad else 'FAIL'} {fam}: cells with above-level signal (> {b.TS_LEVEL}, id corner blanked) "
              f"outside the window: {len(bad)} of {n} {bad}")
        rc |= bool(bad)
for (fam, well), cids in id_corner.items():
    print(f"{fam} {well[:4]}: {len(cids)} window(s) reach the file's id-digit corner (digit shown): {cids}")
if b.DEC14_EXP:   # --exp sets only (off by default; montage session 2026-12-21, 12/19 MT): title slide and keys
    shown = prs.slides[0].shapes.title.text_frame.text.strip()
    want_t = b.dec14_title(spec["name"])
    print(f"{'OK  ' if shown == want_t else 'FAIL'} title slide {shown!r} (want {want_t!r})")
    rc |= shown != want_t
    nkey, badk = 0, []
    for si, s in enumerate(prs.slides, 1):
        if si == 1:
            continue
        for sh in s.shapes:
            if not sh.has_text_frame:
                continue
            for pa in sh.text_frame.paragraphs:
                t = "".join(r.text for r in pa.runs)
                if "Centrin" in t or "centrin" in t:
                    badk.append((si, t))
                if t.startswith(("Side view", "Top view")):
                    fam = views[t.split(":")[0].split(",")[0]]
                    want = b.ts_key(fam, spec["name"], m, spec)
                    if si in FIXED_SI:
                        pr = b.DEC14_TILE_PAIR[b.ts_view(fam)]
                        want = b.ts_fixed_key(want, spec, pr["lo"], pr["hi"])
                    got = [(r.text, r.font.color.rgb) for r in pa.runs]
                    if got != [(x, c) for x, c in want]:
                        badk.append((si, got))
                    nkey += 1
    print(f"{'OK  ' if not badk else 'FAIL'} keys as b.ts_key gives them (text and colors) on {nkey} slides, no "
          f"'Centrin'; problems {badk[:5]}")
    rc |= bool(badk)
    if b.DEC14_COMPILATION is None:
        print(f"NOTE well order not checked against a compilation W table (none for --exp {b.DEC14_EXP})")
    for _, w, _ in exp["wells"]:   # exclude_csv: the left-out cells are on no slide
        ex = b.dec14_excluded(w)
        if ex:
            hit = sorted({c for (f, ww), ids in seen.items() if ww == w for c in ids} & set(ex))
            print(f"{'OK  ' if not hit else 'FAIL'} {w[:4]} left out {sorted(ex)} (excluded_cells.csv: "
                  f"{'; '.join(sorted(set(ex.values())))}); on a slide: {hit}")
            rc |= bool(hit)
print(f"bar offset below each picture (top views, default crop: below its window): {sorted(offsets)} in")
print(f"slides {len(prs.slides)}; picture files identical, crops equal to the content boxes unless FAIL above")
sys.exit(rc)
