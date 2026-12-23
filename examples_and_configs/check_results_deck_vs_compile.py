"""Independent check of a fixed-cell results deck against its compile folder. Read only. Exit 1 on any FAIL.
Mode 1 (12/19 decks, config-based):
    python check_results_deck_vs_compile.py <config.yaml> <compile folder> [extra folder ...]
Mode 2 (cross-day comparisons-mode compiles, 2026-12-22): the expected slide list is worked out here from the
reference (12/19) results deck and the compile, never from the builder's config.
    python check_results_deck_vs_compile.py --crossday --ref-deck <12/19 deck.pptx> --ref-compile <12/19 compile>
        [--ref-extra <folder> ...] --compile <cross-day compile> --marker NFAT [--suffix <grid_panels subfolder>]
        [--keep-centrosome] [--deck <built deck.pptx>] [--out <log file>] [--caveat-lines <yaml>]
  Each reference slide after the title slide is classed by where its picture came from (sha256 match):
    kept                      its cross-day counterpart exists (violins: grid_panels/<suffix>/<metric>.png,
                              everything else the same relative path)
    dropped as centrosome     path or metric names the centrosome (unless --keep-centrosome)
    missing from the compile  a compile figure whose cross-day counterpart does not exist
    not in a cross-day compile  the picture is under pairwise_plots/ (correlations, off in cross-day configs) or in a
                              --ref-extra folder (a separate tests run, e.g. seed depth)
    not a compile figure      found in no compile or extra folder (e.g. the stats placeholder); expected as the same bytes
  With --deck: slide list and order (new first slide + kept slides), each title equal to the reference slide's text,
  every picture byte-equal to its compile file, no centrosome figure, no slide of the absent classes, first slide:
  each well's cell_counts.csv FilteredCells number on the same line as its day token and its label or condition name
  on the slide, the stored config's report_caveats verbatim, "cannot be separated" when the wells span days (other
  compile caveats from key_evidence.json are notes); whole deck: no U+00B5, no "fold", lint.
  --caveat-lines replaces "report_caveats verbatim" with the approved slide lines per caveat (one yaml per deck):
      caveat_lines:
        - caveat: "Wells from different days"        # start of the stored report_caveat it stands for
          lines: ["Wells from different days are separate groups, never pooled"]
  Each line must be a slide-1 paragraph exactly once, a caveat's lines consecutive and in order; a stored caveat
  with no entry fails, an entry with no stored caveat fails; each stored caveat is printed as a NOTE.
  Rulings 2026-12-22: a --ref-extra figure whose name minus its date suffix ('_Dec_19,_2026') exists in the
  cross-day compile is classed "left out: <--separate-run-reason>" (default: the pocket profile's reason) and fails
  if present; with --keep-separate-run it is kept at its reference position instead (class "kept (separate-run
  figure ...)"); --drop-phrase
  (default "Partial cells left out") is removed from every expected subtitle, the changed subtitles are listed,
  and the phrase anywhere in the deck fails.
  Output (--out) goes under L:/FF/Nucleus_centrosome/crossday_compilations/tests/."""
import sys, os, re, hashlib
import yaml
from pptx import Presentation
sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.path.insert(0, r"K:/FF/Code/Scripts/PPT_image_inserter")
from ppt_image_inserter import lint_presentation


def crossday(argv):
    import argparse, csv
    ap = argparse.ArgumentParser()
    ap.add_argument("--ref-deck", required=True)
    ap.add_argument("--ref-compile", required=True)
    ap.add_argument("--ref-extra", nargs="*", default=[])
    ap.add_argument("--compile", required=True)
    ap.add_argument("--marker", required=True)
    ap.add_argument("--suffix")
    ap.add_argument("--keep-centrosome", action="store_true")
    ap.add_argument("--deck")
    ap.add_argument("--out")
    ap.add_argument("--caveat-lines")
    ap.add_argument("--drop-phrase", nargs="*", default=["Partial cells left out"])
    ap.add_argument("--keep-separate-run", action="store_true")
    ap.add_argument("--separate-run-reason", default="figure text says 'pocket' and its edge line is one value across "
                    "both days; needs a plotter change")
    a = ap.parse_args(argv)
    log = open(a.out, "w", encoding="utf-8", newline="\r\n") if a.out else None
    def say(*m):
        s = " ".join(str(x) for x in m)
        print(s)
        if log:
            log.write(s + "\n")
    rc = 0
    def fail(m):
        nonlocal rc
        rc = 1
        say("[FAIL]", m)
    H = lambda b: hashlib.sha256(b).hexdigest()
    def lp(p):
        s = os.path.abspath(str(p)).replace("/", "\\")
        return s if s.startswith("\\\\?\\") else "\\\\?\\" + s
    def index(root):   # sha -> [relpath], every png/tif under root
        out = {}
        for r, _, fs in os.walk(lp(root)):
            for f in fs:
                if f.lower().endswith((".png", ".tif", ".tiff")):
                    full = os.path.join(r, f)
                    out.setdefault(H(open(full, "rb").read()), []).append(
                        os.path.relpath(full, lp(root)).replace("\\", "/"))
        return out
    def texts(slide):
        return [sh.text_frame.text for sh in slide.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
    def title_of(slide):
        if slide.shapes.title is not None:
            return slide.shapes.title.text_frame.text
        t = texts(slide)
        return t[0] if t else None
    def pics(slide):
        return [H(sh.image.blob) for sh in sorted((sh for sh in slide.shapes if sh.shape_type == 13),
                                                  key=lambda sh: (sh.left, sh.top))]
    # Named mappings, one ruling each (not a general rule): (marker, reference grid metric) -> cross-day grid metric.
    # 2026-12-22, montage session on "Incoming instructions"' word: in an MT-only dataset the 12/19 "Centrosome-synapse
    # distance" figure is the same values and y-label as centrosome_from_MT_z_cell_bottom_distance
    # (unify_centrosome_synapse_dist.m lines 16-17), so that slide is kept, showing the cross-day file of that name.
    NAMED_MAP = {("MT", "centrosome_center_z_rel_bottom_actin_plane"): "centrosome_from_MT_z_cell_bottom_distance"}
    CENT = re.compile(r"(^|[_/])cent(_|$|rosome)|near_cent|bycent|profiles/centrosome", re.I)
    MICRO, MU = chr(0xB5), chr(0x3BC)

    gp = os.path.join(a.compile, "grid_panels")
    if a.suffix is None:
        subs = [d for d in os.listdir(gp) if os.path.isdir(os.path.join(gp, d))]
        if len(subs) != 1:
            fail(f"grid_panels has {subs}; pass --suffix")
            return 1
        a.suffix = subs[0]
    say(f"reference deck  {a.ref_deck}\nreference compile {a.ref_compile}\nref extras {a.ref_extra}")
    say(f"cross-day compile {a.compile}\nmarker {a.marker}; grid suffix {a.suffix}; keep centrosome {a.keep_centrosome}")
    ref_idx = index(a.ref_compile)
    extra_idx, extra_rel = {}, {}
    for e in a.ref_extra:
        for h, ps in index(e).items():
            extra_idx.setdefault(h, []).extend(e.rstrip("/\\") + "/" + p for p in ps)
            extra_rel.setdefault(h, []).extend(ps)
    DATE = re.compile(r"_[A-Z][a-z]{2}_\d{1,2},?_\d{4}(?=\.\w+$)")   # '_Dec_19,_2026' / '_Dec_19_2026' before the extension
    new_idx = index(a.compile)
    say(f"png/tif files: reference compile {sum(map(len, ref_idx.values()))}, cross-day compile "
        f"{sum(map(len, new_idx.values()))}, extras {sum(map(len, extra_idx.values()))}")

    # ---- expected table from the reference deck
    ref = list(Presentation(a.ref_deck).slides)
    rows = []   # (ref slide no, title, class, expected file rel to compile or None, ref source, expected sha)
    def classify(h):   # one reference picture -> (class, cross-day file, reference source, expected sha)
        if h in ref_idx:
            srcs = ref_idx[h]
            grid = [p for p in srcs if re.fullmatch(r"grid_panels/[^/]+_per_experiment_grid\.png", p)]
            src = grid[0] if grid else srcs[0]
            if src.startswith("pairwise_plots/"):
                return ("not in a cross-day compile (correlations)", None, src, None)
            if grid:
                metric = grid[0][len("grid_panels/"):-len("_per_experiment_grid.png")]
                metric = NAMED_MAP.get((a.marker, metric), metric)
                want = f"grid_panels/{a.suffix}/{metric}.png"
            elif "_per_experiment_grid" in src:
                return ("missing from the compile (violin with no grid_panels twin in the reference)",
                        None, " | ".join(srcs), None)
            else:
                # the same bytes sit under several names (raw family file with a date in its name, curated copy in
                # <marker>_loc_wrto_invag/); expect the first name the cross-day compile also has, curated first
                pref = sorted(srcs, key=lambda p: (not p.startswith(f"{a.marker}_loc_wrto_invag/"), p))
                have = [p for p in pref if os.path.exists(os.path.join(lp(a.compile), p.replace("/", "\\")))]
                want = have[0] if have else pref[0]
                metric = os.path.basename(want)
            if not a.keep_centrosome and (CENT.search(src) or CENT.search(metric)):
                return ("dropped as centrosome", want, " | ".join(srcs), None)
            full = os.path.join(lp(a.compile), want.replace("/", "\\"))
            if os.path.exists(full):
                return ("kept", want, " | ".join(srcs), H(open(full, "rb").read()))
            return ("missing from the compile", want, " | ".join(srcs), None)
        if h in extra_idx:
            # ruling (a) 2026-12-22: a separate-run figure whose name, minus the date suffix, exists in the cross-day
            # compile; left out by default with its own reason (later ruling), kept with --keep-separate-run
            same = [DATE.sub("", p) for p in extra_rel[h]
                    if DATE.search(p) and os.path.exists(os.path.join(lp(a.compile), DATE.sub("", p).replace("/", "\\")))]
            if same and not (not a.keep_centrosome and CENT.search(same[0])) and not a.keep_separate_run:
                return (f"left out: {a.separate_run_reason}", same[0], extra_idx[h][0], None)
            if same and not (not a.keep_centrosome and CENT.search(same[0])):
                full = os.path.join(lp(a.compile), same[0].replace("/", "\\"))
                return ("kept (separate-run figure, same name in the compile)", same[0], extra_idx[h][0],
                        H(open(full, "rb").read()))
            return ("not in a cross-day compile (separate run)", None, extra_idx[h][0], None)
        return ("not a compile figure (same bytes expected)", None, "in no compile", h)

    # a slide with several pictures takes their common class; mixed classes count as missing. Expected shas are a
    # list, left to right as the reference slide places them
    for i, s in enumerate(ref[1:], 2):
        t = title_of(s)
        cs = [classify(h) for h in pics(s)]
        if not cs:
            fail(f"reference slide {i}: no picture")
            continue
        cls = {c[0] for c in cs}
        c0 = cs[0][0] if len(cls) == 1 else f"missing from the compile (pictures of different classes: {sorted(cls)})"
        if len(cs) > 1:
            say(f"reference slide {i}: {len(cs)} pictures, classes {[c[0] for c in cs]}")
        rows.append((i, t, c0, " + ".join(c[1] for c in cs if c[1]) or None, " + ".join(c[2] for c in cs),
                     [c[3] for c in cs]))
    say("\nEXPECTED TABLE (reference slide | class | cross-day file | reference source)")
    for i, t, c, w, src, _ in rows:
        say(f"  {i:>3} {t!r}\n        {c} | {w or '-'} | {src}")
    counts = {}
    for r in rows:
        k = r[2].split(" (")[0].split(":")[0]
        counts[k] = counts.get(k, 0) + 1
    say("COUNTS: " + "; ".join(f"{k} {v}" for k, v in counts.items()) + f"; reference image slides {len(ref) - 1}")
    kept = [r for r in rows if r[2].startswith("kept") or r[2].startswith("not a compile figure")]
    absent_titles = {r[1] for r in rows if r not in kept}
    say("kept under the separate-run rule: " + (", ".join(f"{r[0]} {r[3]}" for r in rows if r[2].startswith("kept (")) or "none"))
    # ruling 2 2026-12-22: phrases dropped from every cross-day subtitle (e.g. apply_partial_exclusions = false)
    def drop(text):
        if text is None or "\n" not in text:
            return text
        head, sub = text.split("\n", 1)
        parts = [p for p in sub.split(", ") if p not in a.drop_phrase]
        return head + ("\n" + ", ".join(parts) if parts else "")
    changed = [(r[0], r[1], drop(r[1])) for r in kept if drop(r[1]) != r[1]]
    say(f"subtitles changed by dropping {a.drop_phrase} (changed wording, not a failure): {len(changed)}")
    for i, old, new in changed:
        say(f"  ref {i}: {old!r} -> {new!r}")

    if not a.deck:
        say("\nno --deck given: expected table only")
        say("rc", rc)
        return rc

    # ---- the built deck
    prs = Presentation(a.deck)
    sl = list(prs.slides)
    say(f"\nDECK {a.deck}: {len(sl)} slides; expected {1 + len(kept)} (first slide + {len(kept)} kept)")
    if len(sl) != 1 + len(kept):
        fail(f"{len(sl)} slides, expected {1 + len(kept)}")
    new_by_h = new_idx
    for j, s in enumerate(sl[1:], 2):
        t = title_of(s)
        got = pics(s)
        where = [new_by_h.get(g, ["NOT IN THE CROSS-DAY COMPILE"])[0] for g in got]
        exp = kept[j - 2] if j - 2 < len(kept) else None
        problems = []
        if exp is None:
            problems.append("extra slide")
        else:
            if t != drop(exp[1]):
                problems.append(f"title {t!r}, expected {drop(exp[1])!r} (12/19 {exp[1]!r})")
            if got != exp[5]:
                problems.append(f"picture {where}, expected {exp[3] or 'the reference bytes'}")
        if t in absent_titles or t in {drop(x) for x in absent_titles}:
            cls = [r[2] for r in rows if r not in kept and t in (r[1], drop(r[1]))]
            problems.append(f"a slide that must be absent: {cls}")
        td = [w for w in where if "top_differences" in w]
        if td and not any(r[3] and "top_differences" in r[3] for r in kept):
            problems.append(f"top_differences figure {td}, not in the reference slide list")
        cent = [w for w in where if CENT.search(w)]
        if cent and not a.keep_centrosome:
            problems.append(f"centrosome figure {cent}")
        if t and re.search("centrosome", t, re.I) and not a.keep_centrosome:
            problems.append("centrosome in the title")
        say(f"{'OK  ' if not problems else 'FAIL'} slide {j} (ref {exp[0] if exp else '-'}): {t!r} | {where}")
        for p in problems:
            fail(f"slide {j}: {p}")

    # first slide
    first = "\n".join(texts(sl[0]))
    say("\nFIRST SLIDE TEXT:\n" + first)
    t0 = title_of(sl[0]) or ""
    if not t0.startswith(a.marker + ", "):
        fail(f"first-slide title {t0!r} does not follow the 12/19 pattern '{a.marker}, ...'")
    norm = lambda x: x.replace(MICRO, MU)
    paras = [p for p in first.split("\n") if p.strip()]
    days = set()
    with open(os.path.join(a.compile, "cell_counts.csv"), encoding="utf-8") as f:
        for r in csv.DictReader(f):
            n, cond, lab = r["FilteredCells"], r["Condition"], norm(r["Label"])
            m = re.match(r"([A-Za-z]{3})(\d+)_", cond)
            mon, d = m.group(1), str(int(m.group(2)))
            days.add((mon, d))
            day_re = rf"\b({mon}\w*\.?\s+{d}\b|12/{d}\b)"
            # the number on the same line as the well's day token; the wording is the builder's (ruling 2026-12-22)
            hit = [p for p in paras if re.search(rf"(?<![\d.]){n}(?![\d.])", re.sub(day_re, " ", p))
                   and re.search(day_re, p)]
            named = lab in first or cond in first
            ok = bool(hit) and named
            say(f"{'OK  ' if ok else 'FAIL'} well {cond} ({lab}): n = {n}; line with n and day: {hit}; "
                f"label or condition name on slide 1: {named}")
            if not ok:
                fail(f"first slide: well {cond} n = {n} with its day and label not found")
    spec_all = yaml.safe_load(open(a.caveat_lines, encoding="utf-8")) if a.caveat_lines else {}
    if "separation_line" in spec_all:
        # per deck (ruling 2026-12-22): the exact line once, or none at all ("cannot be separated" must not appear)
        sl_ = spec_all["separation_line"]
        if sl_:
            k = [p.strip() for p in paras].count(sl_)
            say(f"{'OK  ' if k == 1 else 'FAIL'} separation line {sl_!r} on slide 1: x{k}")
            if k != 1:
                fail(f"first slide: separation line {sl_!r} present {k} times (need 1)")
        else:
            k = first.count("cannot be separated")
            say(f"{'OK  ' if not k else 'FAIL'} no separation line expected; 'cannot be separated' on slide 1: x{k}")
            if k:
                fail("first slide: 'cannot be separated' present, but this deck has no separation line")
    elif len(days) > 1:
        sep = "cannot be separated" in first
        say(f"{'OK  ' if sep else 'FAIL'} wells span {len(days)} days; 'cannot be separated' stated: {sep}")
        if not sep:
            fail("first slide: wells span days but 'cannot be separated' is not stated")
    try:
        import h5py
        with h5py.File(os.path.join(a.compile, "all_data.mat"), "r") as f5:
            cav = ["".join(map(chr, f5[ref_][()].ravel())) for ref_ in f5["config"]["report_caveats"][()].ravel()]
    except Exception as e:
        cav = None
        fail(f"could not read report_caveats from all_data.mat: {e}")
    flat = re.sub(r"\s+", " ", first)
    if a.caveat_lines:
        # approved slide lines per stored caveat (ruling 2026-12-22): each line once, exact, a caveat's lines
        # consecutive and in order; every stored caveat needs an entry, every entry a stored caveat
        spec = yaml.safe_load(open(a.caveat_lines, encoding="utf-8"))["caveat_lines"]
        say(f"caveat lines from {a.caveat_lines}")
        pl = [p.strip() for p in paras]
        used = set()
        for c in cav or []:
            ents = [k for k, e in enumerate(spec) if norm(c).startswith(norm(e["caveat"]))]
            say(f"NOTE stored caveat: {norm(c)!r}")
            if len(ents) != 1:
                fail(f"first slide: stored caveat matched by {len(ents)} caveat_lines entries (need 1): {norm(c)[:80]!r}")
                continue
            used.add(ents[0])
            lines = spec[ents[0]]["lines"]
            pos = []
            for ln in lines:
                k = [i for i, p in enumerate(pl) if p == ln]
                say(f"  {'OK  ' if len(k) == 1 else 'FAIL'} slide line x{len(k)}: {ln!r}")
                if len(k) != 1:
                    fail(f"first slide: line present {len(k)} times (need 1): {ln!r}")
                pos.append(k[0] if len(k) == 1 else None)
            if None not in pos and pos != list(range(pos[0], pos[0] + len(pos))):
                fail(f"first slide: lines for this caveat are not consecutive in order (paragraphs {pos})")
        for k, e in enumerate(spec):
            if k not in used:
                fail(f"caveat_lines entry matches no stored report_caveat: {e['caveat']!r}")
    else:
        for c in cav or []:
            ok = re.sub(r"\s+", " ", norm(c)) in flat
            say(f"{'OK  ' if ok else 'FAIL'} caveat on slide 1: {c[:80]!r}...")
            if not ok:
                fail(f"first slide: caveat not stated verbatim: {norm(c)!r}")
    # caveats the compile adds itself (e.g. QC retention spread): a note, not a failure
    try:
        import json, glob
        ke = sorted(glob.glob(os.path.join(a.compile, f"{a.marker}_loc_wrto_invag", "key_evidence.json")))
        extra_cav = [c for c in json.load(open(ke[0], encoding="utf-8")).get("caveats", []) if c not in (cav or [])] \
            if ke else []
    except Exception as e:
        extra_cav = []
        say(f"NOTE could not read key_evidence.json caveats: {e}")
    for c in extra_cav:
        on = re.sub(r"\s+", " ", norm(c)) in flat
        say(f"NOTE compile caveat not in report_caveats (not required), on slide 1: {on}: {norm(c)!r}")

    # whole deck text
    alltext = "\n".join(t for s in sl for t in texts(s))
    nm = alltext.count(MICRO)
    say(f"{'OK  ' if not nm else 'FAIL'} micro sign U+00B5 in the deck text: {nm}; real mu U+03BC: {alltext.count(MU)}")
    if nm:
        fail(f"{nm} micro sign(s) U+00B5")
    fold = re.findall(r"[^\n]*\bfold[^\n]*", alltext, re.I)
    say(f"{'OK  ' if not fold else 'FAIL'} 'fold' in the deck text: {fold}")
    if fold:
        fail("'fold' in the deck text")
    for ph_ in a.drop_phrase:
        k = alltext.count(ph_)
        say(f"{'OK  ' if not k else 'FAIL'} dropped phrase {ph_!r} in the deck text: {k}")
        if k:
            fail(f"dropped phrase {ph_!r} appears {k} time(s)")
    lint = lint_presentation(prs)
    say(f"{'OK  ' if not lint else 'FAIL'} lint: {len(lint)} problem(s)")
    for x in lint:
        fail(f"lint: {x}")
    say("rc", rc)
    return rc


if len(sys.argv) > 1 and sys.argv[1] == "--crossday":
    sys.exit(crossday(sys.argv[2:]))
cfg_path, C, EXTRA = sys.argv[1], sys.argv[2], sys.argv[3:]
cfg = yaml.safe_load(open(cfg_path, encoding="utf-8"))
B = cfg["base_dir"]
deck = cfg["output_path"]
rc = 0
def fail(m):
    global rc
    rc = 1
    print("[FAIL]", m)
sha = lambda data: hashlib.sha256(data).hexdigest()
def lp(p):
    s = str(p).replace("/", "\\")
    return "\\\\?\\" + s if not s.startswith("\\\\?\\") else s
# every png in the compile folder, by hash
comp = {}
for root, _, files in (x for R in [C] + EXTRA for x in os.walk(lp(R))):
    for f in files:
        if f.lower().endswith((".png", ".tif", ".tiff")):
            full = os.path.join(root, f)
            comp.setdefault(sha(open(full, "rb").read()), []).append(os.path.relpath(full, lp(C) if full.startswith(lp(C)) else lp(EXTRA[0])).replace("\\", "/"))
print(f"compile folder {C}: {sum(map(len, comp.values()))} png files")
plan = []
for e in cfg["images"]:
    e = e if isinstance(e, dict) else {"path": e}
    pv = e["path"] if "path" in e else e["images"]
    paths = pv if isinstance(pv, list) else [pv]
    plan.append((e.get("title"), e.get("subtitle"), paths))
prs = Presentation(deck)
slides = list(prs.slides)
print(f"deck {deck}: {len(slides)} slides; plan {len(plan)} image slides + title slide")
title0 = slides[0].shapes.title.text_frame.text if slides[0].shapes.title is not None else ""
print(f"slide 1 (title slide): {title0!r} (config title_slide_text {cfg.get('title_slide_text')!r})")
if title0 != cfg.get("title_slide_text"):
    fail("title slide text differs from the config")
if len(slides) - 1 != len(plan):
    fail(f"{len(slides) - 1} image slides, plan {len(plan)}")
for i, (s, (title, sub, paths)) in enumerate(zip(slides[1:], plan), 2):
    texts = [sh.text_frame.text for sh in s.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
    st = s.shapes.title.text_frame.text if s.shapes.title is not None else (texts[0] if texts else None)  # a text box title
    pics = sorted([sh for sh in s.shapes if sh.shape_type == 13], key=lambda sh: (sh.left, sh.top))
    got = [sha(p.image.blob) for p in pics]
    want = []
    for p in paths:
        src_c = os.path.join(lp(C), p.replace("/", "\\"))
        src_b = os.path.join(lp(B), p.replace("/", "\\"))
        hc = sha(open(src_c, "rb").read()) if os.path.exists(src_c) else None
        hb = sha(open(src_b, "rb").read()) if os.path.exists(src_b) else None
        if hc is None:
            fail(f"slide {i}: {p} not in the compile folder")
        if hb != hc:
            fail(f"slide {i}: staged copy {p} differs from the compile folder's file (or is missing)")
        want.append(hc)
    ok_pics = got == [w for w in want if w]   # left-to-right order as the config lists them
    in_comp = all(h in comp for h in got)
    where = [comp.get(h, ["NOT IN COMPILE"])[0] for h in got]
    ok_title = st == title or (sub is not None and st == f"{title}\n{sub}")
    nmark = [t for t in texts if re.search(r"\bn\s*=", t)]
    print(f"{'OK  ' if ok_pics and in_comp and ok_title else 'FAIL'} slide {i}: {st!r} | {where}"
          + (f" | subtitle/text {[t for t in texts if t != st]}" if [t for t in texts if t != st] else "")
          + (f" | n stated: {nmark}" if nmark else ""))
    if not ok_title:
        fail(f"slide {i}: title {st!r}, config {title!r}")
    if not ok_pics:
        fail(f"slide {i}: pictures {where} are not the config's {paths}")
    if not in_comp:
        fail(f"slide {i}: a picture is not byte-identical to any png in the compile folder")
    if any("outside_hull" in w for w in where):
        fail(f"slide {i}: an outside_hull figure")
alltext = "".join(sh.text_frame.text for s in slides for sh in s.shapes if sh.has_text_frame)
MICRO = chr(0xB5)
print(f"{'OK  ' if MICRO not in alltext else 'FAIL'} micro sign U+00B5 in the deck text: {alltext.count(MICRO)}")
rc |= MICRO in alltext
lint = lint_presentation(prs)
print(f"{'OK  ' if not lint else 'FAIL'} lint: {len(lint)} problem(s) {lint[:5]}")
rc |= bool(lint)
absent = []  # retired 2026-12-21: montage session confirmed "Min curvature near vs away" belongs (min before mean)
KEYS = ("outside_hull", "in_hull", "inhull", "hull", "mfi", "centrin", "mask", "relative", "invag")
for _t, _s, _ps in plan:
    for _p in _ps:
        _hit = [k for k in KEYS if k in _p.lower() or k in (_t or "").lower()]
        if _hit: print(f"KEYWORD {_hit}: {_t!r} | {_p}")
print("base_dir == compile folder:", os.path.normcase(os.path.normpath(B)) == os.path.normcase(os.path.normpath(C)))
print(f"{'OK  ' if not absent else 'FAIL'} expected-absent slides present: {absent}; 'outside_hull' in config paths: "
      f"{[p for _, _, ps in plan for p in ps if 'outside_hull' in p]}")
rc |= bool(absent)
# one experiment only in this compile: the day folders the compile wrote
for sub in ("by_day_panels", "pairwise_plots"):
    d = os.path.join(lp(C), sub)
    if os.path.isdir(d):
        print(f"{sub}: {sorted(x for x in os.listdir(d) if os.path.isdir(os.path.join(d, x)))}")
print("rc", rc)
sys.exit(rc)
