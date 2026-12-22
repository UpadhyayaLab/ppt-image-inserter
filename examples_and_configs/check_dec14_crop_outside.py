"""Count signal that the "all cells by well" crop leaves outside (report only; changes nothing).

    python check_dec14_crop_outside.py [--crop window|all|cut] [--speck N] [--prog-root <folder>] [--markers nup153 h3k27me3 nfat]

For every tile of the 12/14 tile decks, with the crop box the builder computes (ts_boxes; --crop window = top views
through the fixed window, the builder's default; --crop cut = the "conditions side by side" cut of ruling B; --crop
all = rule c) and the cut's level (15) and id-digit
blanking (top views: cmp.XY_ID_BOX at the bottom right; side views: m.blank_xz_ids, id box and top gutter):
- top views: red-channel pixels above the level outside the crop box, per tile; "more than a speck" = more than N such
  pixels (--speck, default 50; this cutoff is the check's, not the pipeline's); for those, whether the outside signal
  belongs to a connected red component that also lies inside the box (cut) or only to components wholly outside it
  (left out);
- side views: pixels above the level (any channel) outside the box, above the coverslip cut (the cut below the
  coverslip is kept by both rules);
- the top-view scale (μm per slide inch, as ts_scale) with the box around all above-level pixels (rule c);
- top views, per marker: tiles with above-level pixels in any channel beyond the box, and the distance in μm from
  the nucleus center (the window's center; else the box's) to the nearest such pixel, and to the nearest piece
  (8-connected above-level component) with more than N pixels beyond the box: smallest and median over those tiles.
Exit 1 if any tile has above-level signal outside its box. NFAT top views are read from the whole-cell-contrast
re-render, as the deck is built.
"""
import math, sys
from pathlib import Path
sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.path.insert(0, str(Path(__file__).resolve().parent))
import numpy as np
from scipy import ndimage
import build_h3k27me3_10292026_montage_decks as b
import build_h3k27me3_10292026_compare_decks as cmp

args = b.dec14_path_args(sys.argv[1:])   # --prog-root (a re-analysis); --out-dir is not used here
SPECK = int(args[args.index("--speck") + 1]) if "--speck" in args else 50
b.TS_CROP = args[args.index("--crop") + 1] if "--crop" in args else b.TS_CROP
MARKERS = args[args.index("--markers") + 1:] if "--markers" in args else ["nup153", "h3k27me3", "nfat"]
MARKERS = [x for x in MARKERS if not x.startswith("--")][:3]
LEVEL, (IDW, IDH), PAD = b.TS_LEVEL, cmp.XY_ID_BOX, 4
ROOTS = {"nfat": "L:/FF/Nucleus_centrosome/12142026_egfpCentrin2jurkats_nocoAndCilio_aCD3_7and12min_p561LP45_"
                 "abAndCentrin488LP45_h405LP40_/tests/nfat_3p_cellcontrast_20261219"}
PER = b.TS_COLS * b.TS_ROWS
rows, big, side_rows, dist_rows = [], [], [], []
rc = 0
for mk in MARKERS:
    spec = b.DEC14_MARKERS[mk]
    wells = [(lab, w) for lab, w in spec["wells"]
             if Path(b.long_path(Path(b.DEC14_ROOT) / b.DEC14_PROG / w)).is_dir()]
    fam = f"{spec['mark']}_nuc_bz"
    boxes = b.ts_boxes(mk, fam, wells, ROOTS.get(mk))
    side = b.ts_boxes(mk, "actin_cent_xz_nolines", wells, None)
    # side views: above-level pixels outside the box, above the coverslip cut
    for lab, w in wells:
        n_tiles = n_px = 0
        for cid, (pth, (W, H), (x0, y0, x1, y1)) in side[w].items():
            with b.ts_open(pth) as im:
                a = np.asarray(im.convert("RGB")).copy()
            cmp.m.blank_xz_ids(a)
            sig = a[:y1].max(axis=-1) > LEVEL
            sig[y0:y1, x0:x1] = False
            if sig.any():
                n_tiles += 1
                n_px += int(sig.sum())
        side_rows.append((spec["name"], lab, len(side[w]), n_tiles, n_px))
        rc |= n_tiles > 0
    # slide numbers as the builder pages (b.ts_pages at the view's scale)
    pages = lambda boxes_w, f, bx: b.ts_pages(boxes_w, b.ts_um_per_in(mk, f, bx)[0] * b.TP_PPU)
    slide = 2 + sum(len(pages(side[w], "actin_cent_xz_nolines", side)) for _, w in wells)   # first top-view slide
    allbox = {}
    d_px, d_piece, n_tiles_any = [], [], 0
    for lab, w in wells:
        n_any = n_big = 0
        allbox[w] = {}
        pg = pages(boxes[w], fam, boxes)
        slide_of = {c: slide + i for i, p in enumerate(pg) for c in p}
        for cid, (pth, (W, H), (x0, y0, x1, y1)) in boxes[w].items():
            with b.ts_open(pth) as im:
                a = np.asarray(im.convert("RGB")).copy()
            a[H - IDH:, W - IDW:] = 0
            red = a[..., 0] > LEVEL
            inside = np.zeros_like(red)
            inside[y0:y1, x0:x1] = True
            out = red & ~inside
            n_out = int(out.sum())
            sig = a.max(axis=-1) > LEVEL
            beyond = sig & ~inside
            if beyond.any():
                n_tiles_any += 1
                win = b.TS_WIN.get(str(pth)) if b.TS_CROP == "window" else None
                cx, cy = ((win[0] + win[2]) / 2, (win[1] + win[3]) / 2) if win else ((x0 + x1) / 2, (y0 + y1) / 2)
                yy, xx = np.nonzero(beyond)
                dist = np.hypot(xx - cx, yy - cy) / b.TP_PPU
                d_px.append(float(dist.min()))
                lab_s, _ = ndimage.label(sig, structure=np.ones((3, 3)))
                pieces = np.bincount(lab_s[beyond])
                big_ids = np.nonzero(pieces > SPECK)[0]
                big_ids = big_ids[big_ids > 0]
                if len(big_ids):
                    sel = np.isin(lab_s[beyond], big_ids)
                    d_piece.append(float(dist[sel].min()))
            ys, xs = np.nonzero(a.max(axis=-1) > LEVEL)
            allbox[w][cid] = (pth, (W, H), (max(0, xs.min() - PAD), max(0, ys.min() - PAD),
                                             min(W, xs.max() + 1 + PAD), min(H, ys.max() + 1 + PAD)))
            if not n_out:
                continue
            n_any += 1
            if n_out > SPECK:
                n_big += 1
                lab_r, _ = ndimage.label(red)
                comps = set(np.unique(lab_r[out])) - {0}
                cut_px = int(sum((lab_r[out] == c).sum() for c in comps if (lab_r[inside] == c).any()))
                kind = ("cut" if cut_px == n_out else "left out" if cut_px == 0 else
                        f"cut {cut_px} px + left out {n_out - cut_px} px")
                big.append((spec["name"], lab, cid, slide_of[cid], n_out, kind))
        rows.append((spec["name"], lab, len(boxes[w]), n_any, n_big))
        rc |= n_any > 0
        slide += len(pg)
    med = lambda v: f"{min(v):.1f} / {float(np.median(v)):.1f} μm over {len(v)} tiles" if v else "none"
    n_top = sum(len(boxes[w]) for _, w in wells)
    dist_rows.append(f"{spec['name']}: {n_tiles_any} of {n_top} tiles with above-level pixels beyond the box; nearest "
                     f"pixel smallest / median {med(d_px)}; nearest piece over {SPECK} px smallest / median {med(d_piece)}")
    print(f"{spec['name']}: top-view scale with this crop ({b.TS_CROP}) {b.ts_scale(boxes)} μm/in; "
          f"with the box around all above-level pixels {b.ts_scale(allbox)} μm/in; side view {b.ts_scale(side)} μm/in")
print(f"\ncrop: {b.TS_CROP}")
print(f"top views: marker, well, tiles, tiles with red above {LEVEL} outside the box, of which more than {SPECK} px")
for r in rows:
    print(" | ".join(map(str, r)))
print(f"\ntop views, more than {SPECK} px outside: marker, well, cell, slide, px outside, cut or left out")
for r in big:
    print(" | ".join(map(str, r)))
print(f"\ntop views, any channel above {LEVEL} beyond the box, distance from the nucleus center:")
for r in dist_rows:
    print(r)
print(f"\nside views: marker, well, tiles, tiles with any pixel above {LEVEL} outside the box above the coverslip, px")
for r in side_rows:
    print(" | ".join(map(str, r)))
sys.exit(rc)
