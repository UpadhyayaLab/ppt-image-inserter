"""12/14 Nup153, five named Noco 12 min cells (well GcA3), one cell per slide, in the single-channels deck format
(add_three_panel_slides of build_h3k27me3_10292026_montage_decks.py, unchanged): DNA | Centrin + Nup153 | Merge from
the pipeline's three-panel tiles, cells in FF's order (lowest Nup153 near the deepest invagination first).
Montage session 2026-12-20 (FF: "yes the five. tell me your planned order. I want xy deepest invag slice first";
on the plan: "yes go").

    python build_dec14_low_cells_deck.py scale
    python build_dec14_low_cells_deck.py deck --slice deepest|broadest --um-per-in X --out <pptx> --manifest <csv>
        [--center] [--src <folder> --outline-rgb R,G,B --arrow-rgb R,G,B [--no-arrow 15,4]]
    python build_dec14_low_cells_deck.py check --manifest <csv> --deck <pptx>

--center (montage session 2026-12-20, "place the row in the vertical middle of these one-cell slides"): after the
       shared builder lays out each slide, the tile, its id/z boxes and its panel labels move down together so the
       tile's middle is the middle of the tile area (b.TP_TOP to b.TP_BOTTOM). Position only; the shared builder is
       unchanged.
--src (montage session 2026-12-20, mask-outline tiles from "Incoming instructions"; deepest slice only): the five
       tiles are <folder>/Cell_<id>_z<NNN>.png in place of NPC_nuc_3p/cells, each on the same z as the pipeline's
       NPC_nuc_3p tile (else stop). --outline-rgb/--arrow-rgb are the writer's mark colors (never hard-coded):
       legend entries OUTLINE_LEGEND and ARROW_LEGEND in those colors, title OUTLINE_TITLE; the window also holds
       every pixel of either color (tp_tile's include, plus 1.5 μm), and the deck stops if the legends would touch
       the condition label. A cell without an outline pixel stops the build; a cell without an arrowhead pixel stops
       it unless --no-arrow names it (the image maker's list: deepest point not in this plane), and then its legend
       shows only OUTLINE_LEGEND; a named cell that has arrowhead pixels stops it. Per cell the build prints the
       window against the deepest deck's (NPC_nuc_3p tile) window.

scale: per cell and slice the smallest μm per inch (0.01 steps) at which its tile fits one slide (beside the id
       column); the largest over both slices is the one scale for both decks.
deck:  title slide from "Nup153, single channels, 20261214.pptx", then one slide per cell in CELLS order; titles as
       the single-channels deck with k/5 (deepest: "..., slice through deepest invagination, ...", as that deck
       prints it; broadest: "..., three panels, broadest slice, ..."). <out> must lie under decision_examples_20261220;
       an existing deck is backed up first. Writes --manifest (slide, cell, source PNG, window, scale).
check: per slide: title, id, "z NNN" (= the file name's z), one picture whose three panels are byte-identical to the
       source PNG crop at the manifest window, scale on the slide, the 104 px (5 μm) bar and its length; then lint and
       unapproved lines. Exit 1 on any failure.
"""
import csv
import io
import re
import sys
from pathlib import Path
sys.stdout.reconfigure(encoding="utf-8", errors="replace")
HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parent))
import numpy as np
from PIL import Image
import build_h3k27me3_10292026_montage_decks as b
import insert_noco_10262026_montage_slides as m

MARKER = "nup153"
WELL = "GcA3_nup153_noco10um_12min_"
CELLS = [20, 25, 16, 15, 4]          # FF's order (montage session 2026-12-20)
SLICES = {"deepest": ("NPC_nuc_3p", "{name} and DNA, slice through deepest invagination, "),
          "broadest": ("NPC_nuc_3p_bz", "{name} and DNA, three panels, broadest slice, ")}
OUT_DIR = "decision_examples_20261220"
GAP, BAR_PX = 8, round(5 * b.TP_PPU)
# Mask-outline deck wording: PROPOSED, not yet approved (montage session 2026-12-20 proposed the legend labels)
OUTLINE_TITLE = "{name} and DNA, deepest invagination, mask outline, "   # one line at 22 pt (12.43 of 13.03 in)
OUTLINE_LEGEND = "nucleus mask outline"
ARROW_LEGEND = "\u25bc deepest point"
SYM_FONT = "Segoe UI Symbol"                # ▼ in its own run (Calibri lacks it), as tp_legend_right does
LEGEND_CLEAR = 0.08                         # in: legends clear the centred condition label (centrosome x-y example)


def tiles(fam):
    allc = b.tp_cells(WELL, fam)
    return {cid: allc[cid] for cid in CELLS}


def src_tiles(folder):
    """{cell id: path} of Cell_<id>_z<NNN>.png in folder for CELLS; stop unless exactly one per cell and on the same
    z as the pipeline's NPC_nuc_3p tile (the same plane as the deepest-invagination deck)."""
    folder = Path(folder)
    ref = tiles(SLICES["deepest"][0])
    out, bad = {}, []
    for cid in CELLS:
        hits = [folder / f for f in sorted(__import__("os").listdir(b.long_path(folder)))
                if re.fullmatch(rf"Cell_{cid}_z\d+\.png", f)]
        if len(hits) != 1:
            bad.append(f"cell {cid}: {len(hits)} file(s)")
        elif b.tp_z(hits[0]) != b.tp_z(ref[cid]):
            bad.append(f"cell {cid}: z {b.tp_z(hits[0])} here, z {b.tp_z(ref[cid])} in NPC_nuc_3p")
        else:
            out[cid] = hits[0]
    if bad:
        sys.exit("[STOP] source tiles: " + "; ".join(bad) + "; nothing built")
    return out


def rgb_arg(s):
    v = tuple(int(x) for x in s.split(","))
    if len(v) != 3 or not all(0 <= x <= 255 for x in v):
        sys.exit(f"[ERROR] color must be R,G,B (0-255): {s}")
    return v


def mark_box(png, colors):
    """(y0, y1, x0, x1) in panel px around every pixel exactly equal to one of colors in any of the three panels,
    plus 1.5 μm (clipped), and the pixel count per color; None when there is none."""
    a = np.asarray(Image.open(b.long_path(png)).convert("RGB"))
    pw = a.shape[1] // 3
    hit = np.zeros((a.shape[0], pw), bool)
    counts = {}
    for c in colors:
        eq = (a[:, :3 * pw] == c).all(2)
        counts[c] = int(eq.sum())
        hit |= eq.reshape(a.shape[0], 3, pw).any(1)
    if not hit.any():
        return None, counts
    ys, xs = np.nonzero(hit)
    mg = round(1.5 * b.TP_PPU)
    return (max(ys.min() - mg, 0), min(ys.max() + mg + 1, a.shape[0]), max(xs.min() - mg, 0),
            min(xs.max() + mg + 1, pw)), counts


def center_rows(prs):
    """Move each cell slide's tile, id/z boxes and panel labels down together so the tile's middle is the middle of
    the tile area; returns the shift per slide (in)."""
    shifts = []
    for s in list(prs.slides)[1:]:
        pics = [sh for sh in s.shapes if sh.shape_type == 13]
        if len(pics) != 1:
            sys.exit(f"[ERROR] centering: {len(pics)} pictures on a cell slide")
        p = pics[0]
        top, h = p.top / 914400, p.height / 914400
        dy = (b.TP_TOP + b.TP_BOTTOM) / 2 - (top + h / 2)
        if dy < -1e-6:
            sys.exit("[ERROR] centering would move the tile up")
        lo = top - 0.3                                # panel labels sit right above the tile
        moved = [sh for sh in s.shapes if lo <= sh.top / 914400 < top + h]
        if len(moved) != 6:                           # tile, id, z and the three panel labels
            sys.exit(f"[ERROR] centering: {len(moved)} shapes in the row, expected 6")
        for sh in moved:
            sh.top = int(round((sh.top / 914400 + dy) * 914400))
        shifts.append(dy)
    return shifts


def scale():
    spec = b.DEC14_MARKERS[MARKER]
    tw = m.SLIDE_W - 2 * m.MARGIN - b.TP_ID_W
    fh = b.TP_BOTTOM - b.TP_TOP - b.TP_ROW_GAP
    worst = 0
    for key, (fam, _) in SLICES.items():
        for cid, pth in tiles(fam).items():
            t = b.tp_tile(pth, False, spec.get("tp_grow_low"), None, n_panels=3)
            need = max(t.width / (b.TP_PPU * tw), t.height / (b.TP_PPU * fh))
            need = np.ceil(need * 100) / 100
            worst = max(worst, need)
            print(f"{key} cell {cid} ({Path(pth).name}): tile {t.width} x {t.height} px, fits at >= {need:.2f} μm/in")
    print(f"one scale for both decks: {worst:.2f} μm/in (single-channels deck: {b.TP_UM_PER_IN} μm/in)")


def deck(sl, upi, out, manifest, center=False, src=None, outline_rgb=None, arrow_rgb=None, no_arrow=()):
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    import insert_noco_10262026_montage_slides as mm
    from ppt_image_inserter import backup_presentation
    out = Path(out)
    if out.parent.name != OUT_DIR or "Centrin2_noco_cilio_20261214" not in str(out):
        sys.exit(f"[ERROR] output must lie in Centrin2_noco_cilio_20261214\\{OUT_DIR}: {out}")
    if src and (sl != "deepest" or not (outline_rgb and arrow_rgb)):
        sys.exit("[ERROR] --src needs --slice deepest, --outline-rgb and --arrow-rgb")
    if set(no_arrow) - set(CELLS) or (no_arrow and not src):
        sys.exit(f"[ERROR] --no-arrow needs --src and cells from {CELLS}: {sorted(no_arrow)}")
    print(f"[low cells] output folder: {out.parent}")
    fam, title = SLICES[sl]
    lab = dict(b.DEC14_MARKERS[MARKER]["wells"][i][::-1] for i in range(4))[WELL]
    legend, include, ref_win, arrow = None, None, {}, {}
    if src:
        title = OUTLINE_TITLE
        cells = {WELL: src_tiles(src)}
        legend = [(OUTLINE_LEGEND, RGBColor(*outline_rgb), None), (ARROW_LEGEND, RGBColor(*arrow_rgb), SYM_FONT)]
        include = {}
        for cid, pth in cells[WELL].items():
            box, counts = mark_box(pth, [tuple(outline_rgb), tuple(arrow_rgb)])
            print(f"[marks] cell {cid}: outline px {counts[tuple(outline_rgb)]}, arrowhead px "
                  f"{counts[tuple(arrow_rgb)]}, box rows/cols {box}")
            if not counts[tuple(outline_rgb)]:
                sys.exit(f"[STOP] cell {cid}: no pixel of the outline color; nothing built")
            n_arr = counts[tuple(arrow_rgb)]
            if not n_arr and cid not in no_arrow:
                sys.exit(f"[STOP] cell {cid}: no arrowhead pixel and not named in --no-arrow; nothing built")
            if n_arr and cid in no_arrow:
                sys.exit(f"[STOP] cell {cid}: named in --no-arrow but has {n_arr} arrowhead pixel(s); nothing built")
            arrow[cid] = "present" if n_arr else "absent"
            include[(WELL, cid)] = [box]
        # the usual window: the existing deepest deck's, from the pipeline's NPC_nuc_3p tile (no marks)
        spec = b.DEC14_MARKERS[MARKER]
        for cid, pth in tiles(SLICES["deepest"][0]).items():
            ref_win[cid] = b.tp_tile(pth, False, spec.get("tp_grow_low"), None, n_panels=3).info["tp_window"]
        pt = mm.CHAN_FONT_PT
        left_end = mm.MARGIN + 0.1 + b.tp_text_w(f"DNA  {b.TP_MARK_LABEL.format(name='Nup153')}", pt)
        cw = b.tp_text_w(lab, 20)
        c0, c1 = mm.SLIDE_W / 2 - cw / 2, mm.SLIDE_W / 2 + cw / 2
        r0 = mm.SLIDE_W - mm.MARGIN - 0.1 - b.tp_legend_right_w(legend, pt)
        print(f"[legend] left ends {left_end:.2f} in, condition label {c0:.2f}-{c1:.2f} in, right legend starts "
              f"{r0:.2f} in: gaps {c0 - left_end:.2f} and {r0 - c1:.2f} in (need {LEGEND_CLEAR})")
        if c0 - left_end < LEGEND_CLEAR or r0 - c1 < LEGEND_CLEAR:
            sys.exit("[STOP] a legend does not clear the condition label; nothing built")
    else:
        cells = {WELL: tiles(fam)}
    for k in range(1, len(CELLS) + 1 if src else 1):
        t = title.format(name="Nup153") + f"{lab} {k}/{len(CELLS)}, PRELIMINARY"
        if b.tp_text_w(t, 22) > b.TP_TITLE_W:
            sys.exit(f"[STOP] title wider than one line at 22 pt: {t}; nothing built")
    out.parent.mkdir(exist_ok=True)
    if out.exists():
        backup_presentation(str(out), backup_base=str(out.parent / "backups"))
    prs = Presentation(str(b.single_channels_path(MARKER)))
    ids = prs.slides._sldIdLst
    for sld in list(ids)[1:]:                      # keep only the title slide
        prs.part.drop_rel(sld.rId)
        ids.remove(sld)
    win = {}
    b.add_three_panel_slides(prs, MARKER, fam_suffixes=(fam[len("NPC"):],), cells=cells, title_prefix=title,
                             um_per_in=upi, per_slide=1, windows_out=win, cell_include=include,
                             legend_right=legend)
    for k, cid in enumerate(CELLS):
        if src:
            (y0, y1, x0, x1), (r0, r1, q0, q1) = win[(WELL, cid)], ref_win[cid]
            grew = (q0 - x0, x1 - q1, r0 - y0, y1 - r1)
            print(f"[window] cell {cid}: " + ("same as the deepest deck's" if not any(grew) else
                  "px vs the deepest deck's window: left %+d, right %+d, top %+d, bottom %+d" % grew)
                  + f"; arrowhead {arrow[cid]}" + (" (declared by the image maker)" if cid in no_arrow else ""))
        if arrow.get(cid) == "absent":            # legend: the outline entry only (montage session 2026-12-20)
            s = list(prs.slides)[k + 1]
            boxes = [sh for sh in s.shapes if sh.has_text_frame and ARROW_LEGEND in sh.text_frame.text]
            if len(boxes) != 1:
                sys.exit(f"[ERROR] cell {cid}: {len(boxes)} legend boxes with the arrowhead entry")
            para = boxes[0].text_frame.paragraphs[0]
            runs = para.runs
            keep = [ru for ru in runs if ru.text == OUTLINE_LEGEND]
            for ru in runs:
                if ru not in keep:
                    para._p.remove(ru._r)
            if para.text != OUTLINE_LEGEND:
                sys.exit(f"[ERROR] cell {cid}: legend reads {para.text!r} after removing the arrowhead entry")
    if center:
        print("[center] shift per slide (in): " + ", ".join(f"{d:.3f}" for d in center_rows(prs)))
    prs.save(str(out))
    with open(manifest, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["slide", "well", "cell", "png", "win_y0", "win_y1", "win_x0", "win_x1", "um_per_in", "title",
                    "centered", "outline_rgb", "arrow_rgb", "arrow", "no_arrow_declared", "ref_y0", "ref_y1", "ref_x0",
                    "ref_x1"])
        for k, cid in enumerate(CELLS, 1):
            w.writerow([k + 1, WELL, cid, cells[WELL][cid], *win[(WELL, cid)], upi,
                        title.format(name="Nup153") + f"{lab} {k}/{len(CELLS)}, PRELIMINARY", int(center),
                        ",".join(map(str, outline_rgb)) if src else "", ",".join(map(str, arrow_rgb)) if src else "",
                        arrow.get(cid, ""), int(cid in no_arrow), *(ref_win.get(cid) or ("",) * 4)])
    rc = b.finish_title_slide(str(out), b.dec14_exp(MARKER)["title"])
    print(f"[low cells] {len(CELLS)} slides after the title slide -> {out}; manifest {manifest}")
    return rc


def run_check(manifest, deck_path):
    from pptx import Presentation
    from ppt_image_inserter import lint_presentation
    from ppt_image_inserter.approved_text import deck_strings, load_approved, unapproved
    rows = list(csv.DictReader(open(manifest, encoding="utf-8")))
    prs = Presentation(deck_path)
    slides = list(prs.slides)
    fail = []
    print(f"deck {deck_path}: {len(slides)} slides (expect {1 + len(rows)})")
    if len(slides) != 1 + len(rows):
        fail.append(f"{len(slides)} slides, expected {1 + len(rows)}")
    for r in rows:
        k, cid = int(r["slide"]), int(r["cell"])
        s = slides[k - 1]
        tx = [sh.text_frame.text.strip() for sh in s.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
        z_file = int(re.search(r"_z(\d+)\.png$", r["png"]).group(1))
        ok_title = tx and tx[0] == r["title"]
        ids = [t for t in tx if re.fullmatch(r"\d+", t)]
        zs = [t for t in tx if re.fullmatch(r"z \d+", t)]
        ok_id = ids == [str(cid)]
        ok_z = zs == [f"z {z_file:03d}"]
        pics = [sh for sh in s.shapes if sh.shape_type == 13]
        src = np.asarray(Image.open(b.long_path(r["png"])).convert("RGB"))
        pw = src.shape[1] // 3
        y0, y1, x0, x1 = (int(r[c]) for c in ("win_y0", "win_y1", "win_x0", "win_x1"))
        ok_pix = ok_scale = ok_bar = False
        got_u = bar_px = bar_in = float("nan")
        if len(pics) == 1:
            t = np.asarray(Image.open(io.BytesIO(pics[0].image.blob)).convert("RGB"))
            wd = x1 - x0
            ok_pix = all(np.array_equal(t[:y1 - y0, q * (wd + GAP):q * (wd + GAP) + wd],
                                        src[y0:y1, q * pw + x0:q * pw + x1]) for q in range(3))
            ppi = t.shape[1] / (pics[0].width / 914400)
            ppi_v = t.shape[0] / (pics[0].height / 914400)
            got_u = ppi / b.TP_PPU
            want = float(r["um_per_in"])
            ok_scale = abs(got_u - want) <= 0.005 and abs(ppi_v - ppi) / ppi < 1e-3
            runs = []
            for row in (t[y1 - y0:] == 255).all(2):
                e = np.flatnonzero(np.diff(np.r_[0, row.astype(int), 0]))
                runs.append(int((e[1::2] - e[0::2]).max()) if e.size else 0)
            bar_px = max(runs) if runs else 0
            bar_in = bar_px / ppi
            ok_bar = bar_px == BAR_PX and abs(bar_in - 5 / want) <= 0.005
        print(f"slide {k}: cell {cid} title {'OK' if ok_title else 'FAIL'} | id {ids} {'OK' if ok_id else 'FAIL'} | "
              f"{zs} vs file z{z_file:03d} {'OK' if ok_z else 'FAIL'} | pictures {len(pics)}, pixels identical "
              f"{ok_pix} | {got_u:.3f} μm/in {'OK' if ok_scale else 'FAIL'} | bar {bar_px} px = {bar_in:.3f} in "
              f"{'OK' if ok_bar else 'FAIL'}")
        extra = []
        if r.get("centered") == "1" and len(pics) == 1:
            mid = (pics[0].top + pics[0].height / 2) / 914400
            ok = abs(mid - (b.TP_TOP + b.TP_BOTTOM) / 2) <= 0.005
            print(f"   centered: tile middle {mid:.3f} in, area middle {(b.TP_TOP + b.TP_BOTTOM) / 2:.3f} in "
                  f"{'OK' if ok else 'FAIL'}")
            extra.append(("centered", ok))
        if r.get("outline_rgb") and len(pics) == 1:
            absent = r.get("arrow") == "absent"
            print(f"   arrowhead {r.get('arrow')}, absence declared: {'yes' if r.get('no_arrow_declared') == '1' else 'no'}"
                  + ("" if not absent or r.get("no_arrow_declared") == "1" else " FAIL"))
            extra.append(("undeclared arrowhead absence", not absent or r.get("no_arrow_declared") == "1"))
            if r.get("ref_y0"):
                (a0, a1, a2, a3), (e0, e1, e2, e3) = (y0, y1, x0, x1), (int(r[c]) for c in ("ref_y0", "ref_y1", "ref_x0", "ref_x1"))
                g = (e2 - a2, a3 - e3, e0 - a0, a1 - e1)
                print("   window vs the deepest deck's: " + ("same" if not any(g) else
                      "left %+d, right %+d, top %+d, bottom %+d px" % g))
            for key, text in (("outline_rgb", OUTLINE_LEGEND), ("arrow_rgb", ARROW_LEGEND)):
                c = tuple(int(x) for x in r[key].split(","))
                runs = [ru for sh in s.shapes if sh.has_text_frame for pa in sh.text_frame.paragraphs
                        for ru in pa.runs if ru.text.strip() and ru.text.strip() in (text, text[0], text[1:].strip())]
                cols = {tuple(ru.font.color.rgb) for ru in runs}
                n_pic = int((t[:y1 - y0] == c).all(2).sum())
                n_src = int((src[:, :3 * pw] == c).all(2).sum())
                if key == "arrow_rgb" and absent:   # outline-only legend, and no arrowhead pixel anywhere
                    ok_leg, ok_px = not runs, n_pic == n_src == 0
                    print(f"   {text!r}: legend entry {'absent OK' if ok_leg else 'present FAIL'} | pixels of exactly "
                          f"{c}: {n_pic} on the slide, {n_src} in the source tile {'OK' if ok_px else 'FAIL'}")
                    extra += [(f"legend {text}", ok_leg), (f"mark pixels {text}", ok_px)]
                    continue
                ok_leg = "".join(ru.text for ru in runs).strip() == text and cols == {c}
                ok_px = n_pic > 0 and n_pic == n_src
                print(f"   {text!r}: legend color(s) {sorted(cols)} vs mark {c} {'OK' if ok_leg else 'FAIL'} | "
                      f"pixels of exactly {c}: {n_pic} on the slide, {n_src} in the source tile "
                      f"{'OK (all inside the crop)' if ok_px else 'FAIL'}")
                extra += [(f"legend {text}", ok_leg), (f"mark pixels {text}", ok_px)]
        for name, v in [("title", ok_title), ("id", ok_id), ("z", ok_z), ("pixels", ok_pix), ("scale", ok_scale),
                        ("bar", ok_bar)] + extra:
            if not v:
                fail.append(f"slide {k} {name}")
    lint = lint_presentation(prs)
    exp = b.dec14_exp(MARKER)
    bad = unapproved(deck_strings(prs), load_approved(exp["approved_text"]))
    print(f"lint problems: {len(lint)}")
    for p in lint:
        print("  ", p)
    print(f"unapproved lines: {len(bad)}")
    for x in bad:
        print("  ", x)
    print("FAIL: " + "; ".join(fail) if fail else "ALL CHECKS PASS")
    return 1 if fail else 0


if __name__ == "__main__":
    a = sys.argv[1:]
    center = "--center" in a
    a = [x for x in a if x != "--center"]
    opt = {a[i]: a[i + 1] for i in range(1, len(a) - 1) if a[i].startswith("--")}
    if a[0] == "scale":
        scale()
    elif a[0] == "deck":
        sys.exit(deck(opt["--slice"], float(opt["--um-per-in"]), opt["--out"], opt["--manifest"], center,
                      opt.get("--src"), opt.get("--outline-rgb") and rgb_arg(opt["--outline-rgb"]),
                      opt.get("--arrow-rgb") and rgb_arg(opt["--arrow-rgb"]),
                      tuple(int(x) for x in opt["--no-arrow"].split(",")) if opt.get("--no-arrow") else ()))
    elif a[0] == "check":
        sys.exit(run_check(opt["--manifest"], opt["--deck"]))
    else:
        sys.exit(__doc__)
