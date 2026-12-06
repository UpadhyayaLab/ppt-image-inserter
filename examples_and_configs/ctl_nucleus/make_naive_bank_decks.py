#!/usr/bin/env python
"""Templates, configs and approved text for the three naive feature-bank Cliff's δ decks (size, shape, chromatin).

FF 2026-12-05 (relayed by chromatin-analysis-f2): "make a similar set of 3 ppt. overall we need the 70 features in the
bank. however, since this would lead to a huge ppt, break it up into 3 - one for each of the categories"; "alll default.
go". Defaults: each deck = slides 1-4 of naive_cliffs_delta (title, overview, excluded cells, Cliff's δ), then the
category's features with their one-line descriptions (the bank PDF's text), then 4 slides per feature (Cliff's δ dot
plot with the same side text, then its violins: all conditions / across stiffness / across timepoint).

Features, order, categories, labels and descriptions: chromatin-analysis configs/feature_bank.csv through
dev/feature_bank/build_bank_pdf.py (CATEGORY, label(), desc(), no_slice()), the text of the shared bank PDF.
Plots: chromatin-analysis nucleus_morphology_grids.m + naive_delta_summary.m into .../bank70_fixed (same settings as
pc5_fixed, 4 h dropped). A feature whose plots are missing is listed and left out of its deck.

Writes, per category: K:/FF/PPT/PPT_autogeneration/CTL_Nucleus/<OUT[deck]>/<OUT[deck]>_template.pptx and, in this repo,
configs/live/ctl_nucleus/<deck>_deck.yaml + <deck>_approved_text.yaml. Then build each deck with
    python examples_and_configs/batch_insert_images.py examples_and_configs/configs/live/ctl_nucleus/<deck>_deck.yaml

Usage:
    python examples_and_configs/ctl_nucleus/make_naive_bank_decks.py
"""
import csv
import sys
from pathlib import Path

import yaml

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import make_naive_cliffs_delta_template as T  # noqa: E402

CHROM = Path("C:/Users/Upadhyaya_Lab/Code/chromatin-analysis")
sys.path.insert(0, str(CHROM / "dev" / "feature_bank"))
import build_bank_pdf as B  # noqa: E402

CFG = HERE.parent / "configs" / "live" / "ctl_nucleus"
PPT = "K:/FF/PPT/PPT_autogeneration/CTL_Nucleus"
PLOTS = (f"{PPT}/cross_experiment_naive/nucleus_morphology_naive_0129_0219_0318_0422_0708_0729_1211/bank70_fixed")
DECKS = {"Nuclear size": "naive_bank_size", "Nuclear shape": "naive_bank_shape",
         "Chromatin distribution": "naive_bank_chromatin"}
# Output folder and deck name per config (FF 2026-12-05 renames, relayed by chromatin-analysis-f2: "ok sounds good")
OUT = {"naive_bank_size": "naive_7expt_nuclear_size", "naive_bank_shape": "naive_7expt_nuclear_shape",
       "naive_bank_chromatin": "naive_7expt_chromatin_distribution"}
INTRO = ("“3D” features are measured on the whole nucleus; “slice” features on its widest z-slice (the XY plane with "
         "the largest nuclear area).")   # the bank PDF's intro line, word for word
LIST_PT = 18
CHARS_PER_LINE = 100       # 18 pt Calibri across the full-width text box, after the bullet indent (measured on the size deck: ~105)
BUDGET_PT = 500            # estimated pt per list slide; the estimate runs ~24% over the real height, so ~400 of the 439 pt body
# Title slide text, FF 2026-12-05 (relayed by chromatin-analysis-f2: "FF approved these title-slide wordings")
TITLES = {"Nuclear size": "Nuclear Size in Naive CTLs: 7 Experiments",
          "Nuclear shape": "Nuclear Shape in Naive CTLs: 7 Experiments",
          "Chromatin distribution": "Chromatin Distribution in Naive CTLs: 7 Experiments"}
VIOLINS = [("", "all conditions"), ("_stiffness", "comparisons across stiffness"),
           ("_timepoint", "comparisons across timepoint")]

S_BANK = ("feature bank PDF text, build_bank_pdf.py label()/desc() (FF 2026-12-05: 'proofread everything overall'); "
          "μ as U+03BC; FF 2026-12-05 bank decks: 'alll default. go' (relayed by chromatin-analysis-f2)")
S_TITLE = ("titles as in naive_cliffs_delta (FF 2026-12-05: 'A: full names'; violin titles 'for now') with the bank "
           "label (build_bank_pdf.py label()); FF 2026-12-05 bank decks: 'alll default. go' (relayed by "
           "chromatin-analysis-f2)")
S_DECKTITLE = "FF 2026-12-05 approved title-slide wording (relayed by chromatin-analysis-f2: 'FF approved these title-slide wordings')"


def mu(s):
    return s.replace("\u00b5", "\u03bc")


def lines_needed(text):
    return -(-len(text) // CHARS_PER_LINE)


def list_slides(category, items):
    """Feature-list slides: bold label + description per bullet, the intro line first. As few slides as the estimated
    height allows, the features spread evenly over them (in bank order)."""
    title = f"{category} ({len(items)})"   # the bank PDF's section heading
    h = [lines_needed(f"{lab}: {d}") * 1.2 * LIST_PT + 6 for lab, d in items]
    h0 = lines_needed(INTRO) * 1.2 * LIST_PT + 6
    n = 1
    while True:                              # smallest n whose even split (by height) fits every slide
        target = (h0 + sum(h)) / n
        cuts, acc = [], h0
        for i, x in enumerate(h):
            if acc + x / 2 > target * (len(cuts) + 1) and len(cuts) < n - 1:
                cuts.append(i)
            acc += x
        bounds = [0] + cuts + [len(items)]
        parts = [items[a:b] for a, b in zip(bounds, bounds[1:])]
        heights = [sum(h[a:b]) + (h0 if k == 0 else 0) for k, (a, b) in enumerate(zip(bounds, bounds[1:]))]
        if max(heights) <= BUDGET_PT:
            break
        n += 1
    return [((title, [([(0, INTRO)] if k == 0 else []) + [(0, f"**{lab}:** {d}") for lab, d in part]]), LIST_PT)
            for k, part in enumerate(parts)]


def main():
    rows = list(csv.DictReader(open(CHROM / "configs" / "feature_bank.csv", encoding="utf-8")))
    assert len(rows) == 70, len(rows)
    tags = {}
    idx = Path(PLOTS) / "delta" / "delta_index.csv"
    if idx.exists():
        tags = {r["field"]: r["tag"] for r in csv.DictReader(open(idx, encoding="utf-8"))}
    base = yaml.safe_load(open(CFG / "naive_cliffs_delta_deck.yaml", encoding="utf-8"))
    old_ok = yaml.safe_load(open(CFG / "naive_cliffs_delta_approved_text.yaml", encoding="utf-8"))
    old_src = {e["text"]: e["source"] for e in old_ok["exact"]}
    reading = base["reading"]
    missing = []
    for category, deck in DECKS.items():
        feats = [r for r in rows if B.CATEGORY[r["group"]] == category]
        items = [(mu(B.label(r["label"])), mu(B.no_slice(B.desc(r)))) for r in feats]
        out_dir = f"{PPT}/{OUT[deck]}"
        tmpl = f"{out_dir}/{OUT[deck]}_template.pptx"
        n_text = T.build_template(tmpl, list_slides(category, items))
        pic, wide = n_text + 1, n_text + 2
        images, new = [], {}
        for r, (lab, _) in zip(feats, items):
            f = r["column"]
            paths = [f"delta_B2_{tags.get(f, '?')}.png"] + [f"../violin_all_curated/grid_{f}{s}.png" for s, _ in VIOLINS]
            gone = [p for p in paths if not (Path(PLOTS) / "delta" / p).exists()]
            if gone:
                missing.append(f"{deck}: {f} ({len(gone)} of 4 plots)")
                continue
            images.append({"path": paths[0], "title": f"{lab}: Cliff’s δ", "side_text": reading})
            new[f"{lab}: Cliff’s δ"] = S_TITLE
            for p, (_, what) in zip(paths[1:], VIOLINS):
                images.append({"path": p, "title": f"{lab} violins: {what}", "template_slide": wide})
                new[f"{lab} violins: {what}"] = S_TITLE
        title = TITLES[category]
        cfg = {
            "presentation": tmpl, "output_path": f"{out_dir}/{OUT[deck]}.pptx",
            "template_slide": pic, "preserve_slides": list(range(wide + 1)), "remove_template_slide": True,
            "title_slide_text": title, "title_slide_size": base["title_slide_size"],
            "base_dir": f"{PLOTS}/delta", "auto_position": True, "add_label": False, "title_size": 32,
            "approved_text": f"{deck}_approved_text.yaml", "images": images,
        }
        head = (f"# GENERATED by examples_and_configs/ctl_nucleus/make_naive_bank_decks.py: edit that script, not this "
                f"file.\n# Naive CTL feature bank deck, {category}: {len(feats)} features ({len(images) // 4} with "
                f"plots), 4 slides each.\n")
        (CFG / f"{deck}_deck.yaml").write_text(head + yaml.safe_dump(cfg, allow_unicode=True, sort_keys=False,
                                                                    width=1000), encoding="utf-8")
        # Approved text: the intro slides' lines keep their naive_cliffs_delta sources; the rest is new (sources above)
        new[title] = S_DECKTITLE
        new[f"{category} ({len(items)})"] = "feature bank PDF section heading (build_bank_pdf.py); " + S_BANK
        new[INTRO] = "feature bank PDF intro line, word for word; " + S_BANK
        for lab, d in items:
            new[f"{lab}: {d}"] = S_BANK
        from pptx import Presentation
        sys.path.insert(0, str(HERE.parents[1]))
        from ppt_image_inserter.approved_text import deck_strings
        exact = []
        for _, text in deck_strings(Presentation(tmpl)):
            if text in old_src and text not in [e["text"] for e in exact]:
                exact.append({"text": text, "source": old_src[text]})
        exact += [{"text": t, "source": old_src[t]} for t in (x if isinstance(x, str) else x["text"] for x in reading)]
        exact += [{"text": t, "source": s} for t, s in new.items()]
        seen, uniq = set(), []
        for e in exact:
            if e["text"] not in seen:
                seen.add(e["text"])
                uniq.append(e)
        head = (f"# GENERATED by examples_and_configs/ctl_nucleus/make_naive_bank_decks.py. Approved slide text for "
                f"{deck}_deck.yaml (ppt_image_inserter.approved_text).\n")
        (CFG / f"{deck}_approved_text.yaml").write_text(
            head + yaml.safe_dump({"exact": uniq, "title_prefixes": [], "title_labels": []}, allow_unicode=True,
                                  sort_keys=False, width=1000), encoding="utf-8")
        print(f"{deck}: {len(feats)} features, {len(images) // 4} with plots, {n_text - 3} feature-list slide(s)")
    if missing:
        print(f"\n{len(missing)} feature(s) left out, plots missing:")
        print("\n".join("  " + m for m in missing))


if __name__ == "__main__":
    main()
