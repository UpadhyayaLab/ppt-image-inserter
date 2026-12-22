"""Check a "<Marker>, single channels, 20261214.pptx" deck (report only; exit 1 on any FAIL).

    python check_dec14_single_channels_deck.py <marker> [<tile root> | <well prefix>=<folder> ...]
        [--prog-root <folder>] [--out-dir <folder>] [--exp 20261219] [--tag "<text>"]
        [--pair <family suffix> <fixed family> <lo> <hi> ...]

Checks: cell ids per well equal the cell images (one picture per id), every title names one plane, each "z NNN"
equals its file name's z at >= 14 pt, whole-cell (NFAT) panels pixel-identical to the source images, each bar
104 px = 5 μm, pictures inside the tile area. <tile root> as in build_dec14_single_channels_deck.py.
--crop-signal (as given to the builder; off by default): whole-cell panels pixel-identical to the crop window of the
source image (in place of the whole panel), and no pixel above TS_LEVEL outside it (DNA-panel id corner not counted).
--pair (as given to the builder; off by default): also each fixed-contrast slide's panels pixel-identical to its fixed
image, each followed by its per-cell twin (same title, cells and z; every other shape identical except the legend's
marker entry, the footer and the picture bytes), every paired cell shown twice, legend and footer per form.
"""
import sys, re, io, os
sys.stdout.reconfigure(encoding="utf-8", errors="replace")   # μ and – survive a redirect without PYTHONIOENCODING
sys.path.insert(0, str(__import__("pathlib").Path(__file__).resolve().parent))
import build_h3k27me3_10292026_montage_decks as b
from pptx import Presentation
from PIL import Image
import numpy as np
argv = b.dec14_path_args(sys.argv[1:])   # --prog-root, --out-dir as in the builder
ROOT = b.tp_root_arg(argv[1:])
mk = argv[0]; spec = b.DEC14_MARKERS[mk]; name = spec["name"]
prs = Presentation(str(b.single_channels_path(mk)))
labels = {w: lab for lab, w in spec["wells"]}
EMU = 914400
seen = {}; bars = []; rc = 0; cell0 = None; titles = []; nz_ok = 0; whole_ok = 0; crop_stats = []; crop_win = {}
MLAB = b.tp_mark_label(spec)
FIXLEG = {suf: f"{MLAB} contrast {pr['lo']}\u2013{pr['hi']}" for suf, pr in b.DEC14_PAIR.items()}
kind = {}                                   # --pair: slide number -> (family suffix, "fixed" | "per-cell")
for si, s in enumerate(prs.slides, 1):
    t = next((sh.text_frame.text for sh in s.shapes if sh.has_text_frame), "")
    if " and DNA, " not in t: continue
    planes = ("slice through deepest invagination" in t) + ("broadest slice" in t)
    if planes != 1: print(f"[FAIL] slide {si}: title does not name one plane: {t!r}"); rc = 1
    if spec.get("tp_title_drop_all") == "always" and ", three panels" in t:   # one title form, phrase dropped
        print(f"[FAIL] slide {si}: ', three panels' in the title (tp_title_drop_all always): {t!r}"); rc = 1
    titles.append(t)
    suf = "_nuc_3p_bz" if "broadest slice" in t else "_nuc_3p"
    fam = spec["mark"] + suf
    if b.DEC14_PAIR:                        # --pair: the legend's marker entry says which image family the slide shows
        legs = [r.text.strip() for sh in s.shapes if sh.has_text_frame for pa in sh.text_frame.paragraphs
                for r in pa.runs]
        if suf in FIXLEG and FIXLEG[suf] in legs:
            fam = b.DEC14_PAIR[suf]["fam"]; kind[si] = (suf, "fixed")
        else:
            kind[si] = (suf, "per-cell")
    cond = [sh.text_frame.text for sh in s.shapes if sh.has_text_frame and sh.text_frame.text in labels.values()]
    well = [w for w, l in labels.items() if l == cond[0]][0]
    pics = [sh for sh in s.shapes if sh.shape_type == 13]
    ids = [sh for sh in s.shapes if sh.has_text_frame and re.fullmatch(r"\d+", sh.text_frame.text.strip())]
    if len(pics) != len(ids): print(f"[FAIL] slide {si}: {len(pics)} pictures, {len(ids)} ids"); rc = 1
    for p in pics:
        idbox = min(ids, key=lambda i: abs((i.top + i.height/2) - (p.top + p.height/2)) + abs(i.left + i.width - p.left))
        cid = int(idbox.text_frame.text)
        zs = [sh for sh in s.shapes if sh.has_text_frame and re.fullmatch(r"z \d{3}", sh.text_frame.text)]
        zbox = min(zs, key=lambda z: abs(z.top - idbox.top) + abs(z.left - idbox.left)) if zs else None
        src = b.tp_cells(well, fam, ROOT)[cid]
        if zbox is None or int(zbox.text_frame.text[2:]) != b.tp_z(src):
            print(f"[FAIL] slide {si} cell {cid}: z label {zbox.text_frame.text if zbox else None}, file {src.name}"); rc = 1
        else: nz_ok += 1
        if any(r.font.size.pt < 14 for sh in (idbox, zbox) if sh for para in sh.text_frame.paragraphs for r in para.runs):
            print(f"[FAIL] slide {si} cell {cid}: id or z under 14 pt"); rc = 1
        if b.tp_crop_sig(spec):   # whole_cell + --crop-signal (12/19 MT), or the marker's tp_crop_signal (12/19 H3K27me3)
            # --crop-signal: the three kept panels pixel-identical to one window of the pipeline image (the window from
            # tp_tile, then checked against the picture); no pixel above TS_LEVEL in any panel outside it (DNA-panel id
            # corner 60 x 50 px not counted)
            import build_h3k27me3_10292026_compare_decks as cmp
            o = np.asarray(Image.open(b.long_path(src)).convert("RGB")); t3 = np.asarray(Image.open(io.BytesIO(p.image.blob)).convert("RGB"))
            pw = o.shape[1] // 3
            twin = None
            if suf in b.DEC14_PAIR:             # --pair: the box covers the cell's fixed and per-cell images
                ofam = b.DEC14_PAIR[suf]["fam"] if fam == spec["mark"] + suf else spec["mark"] + suf
                try:
                    twin = b.tp_cells(well, ofam, ROOT).get(cid)
                except (OSError, SystemExit):
                    twin = None
            y0, y1, x0, x1 = b.tp_tile(src, spec.get("whole_cell", False), crop_signal=True, crop_also=twin).info["tp_window"]
            crop_win.setdefault((well, suf, cid), set()).add((y0, y1, x0, x1))
            w3 = x1 - x0
            same = t3.shape[0] - 26 == y1 - y0 and t3.shape[1] == 3 * w3 + 16 and all(
                np.array_equal(t3[:y1 - y0, q*(w3+8):q*(w3+8)+w3], o[y0:y1, q*pw+x0:q*pw+x1]) for q in range(3))
            outside = 0
            for q in range(3):
                lit = o[:, q*pw:(q+1)*pw].max(axis=-1) > b.TS_LEVEL
                if q == 0:
                    lit[o.shape[0] - cmp.XY_ID_BOX[1]:, pw - cmp.XY_ID_BOX[0]:] = False
                lit[y0:y1, x0:x1] = False
                outside += int(lit.sum())
            crop_stats.append((si, well, cid, w3, y1 - y0, outside))
            if outside: print(f"[FAIL] slide {si} cell {cid}: {outside} px above {b.TS_LEVEL} outside the crop box"); rc = 1
            if not same: print(f"[FAIL] slide {si} cell {cid}: kept panels differ from the pipeline image window"); rc = 1
            else: whole_ok += 1
        elif spec.get("whole_cell"):
            o = np.asarray(Image.open(b.long_path(src)).convert("RGB")); t3 = np.asarray(Image.open(io.BytesIO(p.image.blob)).convert("RGB"))
            pw = o.shape[1] // 3
            same = all(np.array_equal(t3[:o.shape[0], q*(pw+8):q*(pw+8)+pw], o[:, q*pw:(q+1)*pw]) for q in range(3))
            if not same: print(f"[FAIL] slide {si} cell {cid}: panels differ from the pipeline image"); rc = 1
            else: whole_ok += 1
        seen.setdefault((fam, well), []).append(cid)
        im = Image.open(io.BytesIO(p.image.blob)).convert("L"); a = np.asarray(im)
        row = a[-14 + 2]                       # bar row in the foot
        run = np.nonzero(row[:200] > 200)[0]
        px_bar = run.max() - run.min() + 1 if run.size else 0
        if px_bar != round(5 * b.TP_PPU): print(f"[FAIL] slide {si} cell {cid}: bar {px_bar} px"); rc = 1
        bars.append(p.width / EMU * px_bar / im.width)
        if (p.top + p.height) / EMU > 7.06 or p.left < 0 or (p.left + p.width) / EMU > 13.34: print(f"[FAIL] slide {si} cell {cid}: picture outside the tile area"); rc = 1
        if fam.endswith("_nuc_3p") and well.startswith("GaA1") and cid == 0:
            w3 = (im.width - 16) / 3              # one panel's width in the tile
            nuc_px = w3 - 2 * round(1.5 * b.TP_PPU)
            cell0 = (si, nuc_px * (p.width / EMU) / im.width * 1920 / (prs.slide_width / EMU))
for lab, w in spec["wells"]:
    for fam in (spec["mark"] + "_nuc_3p", spec["mark"] + "_nuc_3p_bz"):
        if not os.path.isdir(b.long_path(b.Path(b.DEC14_ROOT) / b.DEC14_PROG / w)): print(f'skip {w[:4]}: not analyzed'); continue
        want = sorted(b.tp_cells(w, fam, ROOT)); got = seen.get((fam, w), [])
        ok = sorted(got) == want and len(got) == len(set(got))
        print(f"{'OK  ' if ok else 'FAIL'} {fam:22s} {w[:4]} shown {len(got)} images {len(want)}")
        rc |= not ok
        sf = fam[len(spec["mark"]):]
        if sf in b.DEC14_PAIR:              # --pair: every cell with a fixed image shown once on a fixed slide
            ffam = b.DEC14_PAIR[sf]["fam"]
            try:
                fwant = sorted(set(b.tp_cells(w, ffam, ROOT)) & set(want))
            except (OSError, SystemExit):
                fwant = []
            fgot = seen.get((ffam, w), [])
            ok = sorted(fgot) == fwant and len(fgot) == len(set(fgot))
            print(f"{'OK  ' if ok else 'FAIL'} {ffam:22s} {w[:4]} shown {len(fgot)} fixed images {len(fwant)} "
                  f"(cells with both images)")
            rc |= not ok
print(f"titles: {len(titles)}, each names one plane unless FAIL above; longest {max(b.tp_text_w(x, 22) for x in titles):.2f} in (room {b.TP_TITLE_W:.2f})")
print(f"z labels matching the file name: {nz_ok}; whole-cell panels pixel-identical to the pipeline image: {whole_ok}")
print(f"bar length on slide: {min(bars):.4f}-{max(bars):.4f} in = {min(bars)*144:.1f}-{max(bars)*144:.1f} px ({len(bars)} cells); slides {len(prs.slides)}")
if crop_stats:   # --crop-signal
    nout = sum(x[5] > 0 for x in crop_stats)
    print(f"{'OK  ' if not nout else 'FAIL'} --crop-signal: {len(crop_stats)} cells, {nout} with signal outside the box; "
          f"kept panels pixel-identical: {whole_ok}; box (panel px) width {min(x[3] for x in crop_stats)}-"
          f"{max(x[3] for x in crop_stats)}, height {min(x[4] for x in crop_stats)}-{max(x[4] for x in crop_stats)}")
    rc |= bool(nout)
    if b.DEC14_PAIR:   # --pair: a cell's fixed slide and its per-cell twin cut through one box
        split = [k for k, v in crop_win.items() if len(v) != 1]
        print(f"{'OK  ' if not split else 'FAIL'} --crop-signal + --pair: one crop box per cell across its fixed and "
              f"per-cell slides ({len(crop_win)} cell-planes); differing: {split}")
        rc |= bool(split)
if cell0: print(f"Nup153 GaA1 cell 0: slide {cell0[0]}, nucleus about {cell0[1]:.0f} px wide on the 1920 px slide")
if b.DEC14_EXP:   # --exp sets only (off by default; montage session 2026-12-21, 12/19 bTub)
    from pptx.dml.color import RGBColor
    lab = b.tp_mark_label(spec)
    rgb = RGBColor(*spec["mark_rgb"]) if "mark_rgb" in spec else RGBColor(0xFF, 0, 0)
    shown = prs.slides[0].shapes.title.text_frame.text.strip()
    want_title = b.dec14_title(name)
    print(f"{'OK  ' if shown == want_title else 'FAIL'} title slide {shown!r} (want {want_title!r})")
    rc |= shown != want_title
    nbad = nlab = 0
    for si, s in enumerate(prs.slides, 1):
        t = next((sh.text_frame.text for sh in s.shapes if sh.has_text_frame), "")
        if " and DNA, " not in t: continue
        runs = [r for sh in s.shapes if sh.has_text_frame for p in sh.text_frame.paragraphs for r in p.runs]
        mine = [r for r in runs if r.text.strip() == lab]
        cent = [r for r in runs if "Centrin" in r.text]
        wrong = [r for r in mine if r.font.color.rgb != rgb]
        npic = sum(sh.shape_type == 13 for sh in s.shapes)
        if not mine or wrong or cent or (spec.get("whole_cell") and npic != 1):
            print(f"[FAIL] slide {si}: '{lab}' runs {len(mine)} ({len(wrong)} not {rgb}), 'Centrin' runs {len(cent)}, "
                  f"pictures {npic}"); nbad += 1
        nlab += len(mine)
    print(f"{'OK  ' if not nbad else 'FAIL'} '{lab}' in {rgb} on every three-panel slide ({nlab} runs), no 'Centrin'"
          + (", one cell per slide" if spec.get("whole_cell") else ""))
    rc |= bool(nbad)
    if spec.get("tp_fit"):   # one deck scale (tp_fit_scale, recomputed from the same tiles): every bar 5 μm at it
        upi = b.tp_fit_scale(mk, ROOT)
        ok_bar = all(abs(x - 5 / upi) < 0.002 for x in bars)
        print(f"{'OK  ' if ok_bar else 'FAIL'} bars {min(bars):.4f}-{max(bars):.4f} in = 5 μm at the deck scale {upi} μm/in "
              f"({5 / upi:.4f} in)")
        rc |= not ok_bar
    if spec.get("tp_center"):   # gap under the tile = shift from the uncentred top (whole_cell, or one cell per slide)
        off = []
        top0 = b.TP_TOP + (b.TP_ID_ROW if spec.get("whole_cell") else 0)
        for si, s in enumerate(prs.slides, 1):
            pics = [sh for sh in s.shapes if sh.shape_type == 13]
            if len(pics) != 1: continue
            p = pics[0]; top, bot = p.top / EMU, (p.top + p.height) / EMU
            d = (top - top0) - (b.TP_BOTTOM - bot)
            if abs(d) > 0.005 or bot > b.TP_BOTTOM + 0.005: off.append((si, round(d, 4)))
        print(f"{'OK  ' if not off else 'FAIL'} cell block centred below the legend (shift = gap under the tile) on every "
              f"cell slide; off: {off}")
        rc |= bool(off)
    if b.DEC14_COMPILATION is None:
        print(f"NOTE well order not checked against a compilation W table (none for --exp {b.DEC14_EXP}); "
              f"order as set: {[w for _, w in spec['wells']]}")
    for _, w in spec["wells"]:   # exclude_csv: the left-out cells are on no slide
        ex = b.dec14_excluded(w)
        if ex:
            hit = sorted({c for (f, ww), ids in seen.items() if ww == w for c in ids} & set(ex))
            print(f"{'OK  ' if not hit else 'FAIL'} {w[:4]} left out {sorted(ex)} (excluded_cells.csv: "
                  f"{'; '.join(sorted(set(ex.values())))}); on a slide: {hit}")
            rc |= bool(hit)
if b.DEC14_PAIR:   # --pair (off by default; montage session 2026-12-21, the October paired form)
    def sig(sl):
        """Every shape as (type, box, runs), with the two legend forms, the two footers and picture bytes left out."""
        out = []
        for sh in sl.shapes:
            runs = []
            if sh.has_text_frame:
                for pa in sh.text_frame.paragraphs:
                    for r in pa.runs:
                        tx = r.text
                        for v in list(FIXLEG.values()) + [f"{MLAB} per-cell contrast"]:
                            tx = tx.replace(v, "<LEGEND>")
                        tx = "<FOOT>" if tx in (b.TP_FOOT, b.TP_FIX_FOOT) else tx
                        runs.append((tx, r.font.size, r.font.bold, str(r.font.color.rgb) if r.font.color and
                                     r.font.color.type is not None else None))
            out.append((sh.shape_type, sh.left, sh.top, sh.width, sh.height, tuple(runs)))
        return out
    def texts(sl):
        return [r.text.strip() for sh in sl.shapes if sh.has_text_frame for pa in sh.text_frame.paragraphs
                for r in pa.runs]
    sl = list(prs.slides); npair = 0; bad = []
    for si, (suf, kd) in sorted(kind.items()):
        tx = texts(sl[si - 1])
        pleg = f"{MLAB} per-cell contrast"
        if suf in FIXLEG:
            want_leg, want_foot = (FIXLEG[suf], b.TP_FIX_FOOT) if kd == "fixed" else (pleg, b.TP_FOOT)
            if want_leg not in tx or want_foot not in tx:
                bad.append((si, f"{kd}: legend {want_leg!r} or footer {want_foot!r} missing"))
        if kd != "fixed":
            continue
        nx = kind.get(si + 1)
        if nx != (suf, "per-cell"):
            bad.append((si, f"fixed slide not followed by its per-cell twin (next: {nx})")); continue
        if sig(sl[si - 1]) != sig(sl[si]):
            bad.append((si, "fixed and per-cell twin differ beyond legend, footer and picture bytes")); continue
        npair += 1
    # a per-cell slide of a paired family whose cells all have a fixed image must follow its fixed slide
    for si, (suf, kd) in sorted(kind.items()):
        if kd == "per-cell" and suf in FIXLEG and kind.get(si - 1) != (suf, "fixed"):
            t = next((sh.text_frame.text for sh in sl[si - 1].shapes if sh.has_text_frame), "")
            print(f"NOTE slide {si}: per-cell slide without a fixed twin before it ({t[-40:]!r})")
    print(f"{'OK  ' if not bad else 'FAIL'} paired form: {npair} fixed slide(s), each followed by its per-cell twin, "
          f"identical except legend ({', '.join(FIXLEG.values())} / {MLAB} per-cell contrast), footer "
          f"({b.TP_FIX_FOOT!r} / {b.TP_FOOT!r}) and picture bytes; problems: {bad}")
    for suf in ("_nuc_3p", "_nuc_3p_bz"):
        if suf not in FIXLEG:
            print(f"NOTE {spec['mark'] + suf}: no --pair for this family; per-cell slides only")
    rc |= bool(bad)
sys.exit(rc)
