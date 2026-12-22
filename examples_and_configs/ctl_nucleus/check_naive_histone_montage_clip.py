"""Measure how much of each nucleus lies in the bottom strip the montage tiles blank (figure-reviewer, 2026-12-09).

For the first 12 kept cells of every condition in naive_histone_montages.yaml, opens the raw TCell 3-panel render
(<mark>_nuc_3p_bz) and, per panel, counts the largest blob's pixels inside the bottom mr.SPLIT_ID_BOX[1] rows (the
strip that full-width blanking erases) and whether the blob touches the panel's left, right or top edge. Prints
(slide, experiment, condition, cell id, panel 0-2, px in strip, blob px, touches edge) for each hit.
It measures the raw renders, so after a fix that keeps nucleus pixels in the strip it still lists the same cells:
use it to know which tiles to look at, then check those tiles on the rebuilt slides.

Usage (base miniforge python):
    python examples_and_configs/ctl_nucleus/check_naive_histone_montage_clip.py           raw renders (above)
    python examples_and_configs/ctl_nucleus/check_naive_histone_montage_clip.py --tiles   builder blanking, old vs new
"""
import sys
from pathlib import Path
sys.path.insert(0, "K:/FF/Code/Scripts/PPT_image_inserter/examples_and_configs")
sys.stdout.reconfigure(encoding="utf-8")
import build_naive_histone_montage_deck as b
import build_mrtfa_gels_deck as mr, insert_noco_10262026_montage_slides as m
import numpy as np, yaml
from scipy import ndimage
from PIL import Image
cfg = yaml.safe_load(open("K:/FF/Code/Scripts/PPT_image_inserter/examples_and_configs/configs/live/ctl_nucleus/naive_histone_montages.yaml", encoding="utf-8"))
def raw_mode():
  s = 0; hits = []; sizes=set()
  for exp in cfg["experiments"]:
    conds = b.read_compile(Path(cfg["compile_configs"]) / exp["compile"])
    fam = f"{exp['mark']}_nuc_3p_bz"
    for c in exp["conditions"]:
        s += 1
        folder, _ = conds[c]
        keep = b.kept_ids(folder)
        files = m.percell_files(folder.parent / "prog_fixed_cells/physical_scale_images" / fam / "cells")
        ids = sorted(x for x in files if x in keep)[:12]
        for cid in ids:
            a = np.asarray(Image.open(m._winlong(files[cid])).convert("RGB"))
            h, w = a.shape[:2]; t = w // 3; sizes.add((w % 3, h))
            strip = h - mr.SPLIT_ID_BOX[1]
            for k in range(3):
                p = a[:, k*t:(k+1)*t].max(-1)
                lab, n = ndimage.label(p > mr.BLOB_LEVEL)
                if not n: continue
                big = lab == 1 + int(np.bincount(lab.ravel())[1:].argmax())
                ys, xs = np.nonzero(big)
                lost = int(big[strip:].sum())
                edge = xs.min() == 0 or xs.max() == t-1 or ys.min() == 0
                if lost > 20 or edge:
                    hits.append((s, exp['key'], c, cid, k, lost, int(big.sum()), edge))
  for hh in hits: print(hh)
  print("w%3,h:", sorted(sizes)[:10])


# ---- --tiles mode (2026-12-09): the blanking the BUILDER applies, old (full strip) vs new (blank_id_only) ----
def tiles_mode():
    """For every tile on the 56 slides: nucleus pixels blanked (nucleus = each panel's largest blob above
    mr.BLOB_LEVEL on the raw render, all three panels) under b.blank_burned_id(id_only=False) and (id_only=True);
    and whether the id glyph is gone: in the DNA panel's bottom strip, pieces above level 15 not connected to the
    nucleus blob, before blanking (glyph found) and after (must be 0)."""
    worst = None
    tot = {"old": 0, "new": 0, "tiles_old": 0, "tiles_new": 0, "no_glyph": [], "glyph_left": [], "n": 0}
    s = 0
    for exp in cfg["experiments"]:
        conds = b.read_compile(Path(cfg["compile_configs"]) / exp["compile"])
        fam = f"{exp['mark']}_nuc_3p_bz"
        for c in exp["conditions"]:
            s += 1
            folder, _ = conds[c]
            keep = b.kept_ids(folder)
            files = m.percell_files(folder.parent / "prog_fixed_cells/physical_scale_images" / fam / "cells")
            for cid in sorted(x for x in files if x in keep)[:12]:
                raw = np.asarray(Image.open(m._winlong(files[cid])).convert("RGB")).copy()
                h, w = raw.shape[:2]; t = w // 3; st = h - mr.SPLIT_ID_BOX[1]
                nuc = np.zeros((h, w), bool)
                for k in range(3):
                    bl = b.largest_blob(raw[:, k*t:(k+1)*t], mr.BLOB_LEVEL)
                    if bl is not None:
                        nuc[:, k*t:(k+1)*t] = bl
                def glyph(a):
                    lab, n = ndimage.label(a[:, :t].max(-1) > 15)
                    con = np.unique(lab[nuc[:, :t]])
                    pieces = set(np.unique(lab[st:, :]).tolist()) - set(con.tolist()) - {0}
                    return len(pieces)
                g0 = glyph(raw)
                tot["n"] += 1
                res = {}
                for mode, flag in (("old", False), ("new", True)):
                    a = b.blank_burned_id(raw.copy(), flag)
                    lost = int((nuc & (raw.max(-1) > 0) & (a.max(-1) == 0)).sum())
                    res[mode] = lost
                    tot[mode] += lost
                    tot["tiles_" + mode] += lost > 0
                    if flag and glyph(a):
                        tot["glyph_left"].append((s, exp["key"], c, cid))
                if g0 == 0:
                    tot["no_glyph"].append((s, exp["key"], c, cid))
                if worst is None or res["old"] > worst[0]:
                    worst = (res["old"], res["new"], s, exp["key"], c, cid)
                if exp["key"] == "h3k27me3_0219_naive" and c == "gel3_25hr" and cid == 4:
                    print(f"0219 1.5 kPa 25hr cell 4 (slide {s}): nucleus px blanked old {res['old']}, new {res['new']}; "
                          f"id glyph pieces before {g0}, after new {glyph(b.blank_burned_id(raw.copy(), True))}")
    print(f"nucleus px blanked, all {tot['n']} tiles: old {tot['old']} ({tot['tiles_old']} tiles), "
          f"new {tot['new']} ({tot['tiles_new']} tiles)")
    print(f"worst old: {worst[0]} px (new {worst[1]}), slide {worst[2]} {worst[3]} {worst[4]} cell {worst[5]}")
    print(f"tiles with no separate id glyph found in the strip (glyph touching the nucleus, or none): {tot['no_glyph']}")
    print(f"tiles with id glyph left after the new blanking: {tot['glyph_left']}")


if __name__ == "__main__":
    tiles_mode() if "--tiles" in sys.argv else raw_mode()
