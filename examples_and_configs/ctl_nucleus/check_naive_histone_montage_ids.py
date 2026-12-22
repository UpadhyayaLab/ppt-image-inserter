"""Check the naive histone-mark montage deck's cell ids and counts (figure-reviewer, 2026-12-09).

For every slide of the combined deck (config naive_histone_montages.yaml), compares the shown tile ids with the first
12 kept ids from an independent apply_cell_qc run on the full chromatin_features.csv (which also reads the
qc_nucleus_touches_border column), and lists any shown id that is in excluded_cells.csv, border_cells.csv or the
border-flag column. Prints one line per slide with the footer text, so the "n of N kept" numbers can be compared.

Usage (base miniforge python):
    python examples_and_configs/ctl_nucleus/check_naive_histone_montage_ids.py
"""
import sys, csv, re
from pathlib import Path
sys.path.insert(0, "K:/FF/Code/Scripts/PPT_image_inserter/examples_and_configs")
sys.stdout.reconfigure(encoding="utf-8")
import build_naive_histone_montage_deck as b
from chromatin_analysis.feature_analysis.cell_qc import apply_cell_qc, BORDER_FLAG
import pandas as pd, yaml
from pptx import Presentation
cfg = yaml.safe_load(open("K:/FF/Code/Scripts/PPT_image_inserter/examples_and_configs/configs/live/ctl_nucleus/naive_histone_montages.yaml", encoding="utf-8"))
prs = Presentation(cfg["output"])
# Condition slides only (divider slides carry no pictures), in the combined deck's order (config sections).
slides = [sl for sl in prs.slides if any(sh.shape_type == 13 for sh in sl.shapes)]
_by = {e['key']: e for e in cfg['experiments']}
ORDER = [_by[k] for sec in cfg['sections'] for k in sec['experiments']] if cfg.get('sections') else cfg['experiments']
def rows(p):
    lines = [l for l in open(p, encoding="utf-8") if not l.startswith("#") and l.strip()]
    return list(csv.DictReader(lines))
exc = rows("C:/Users/Upadhyaya_Lab/Code/chromatin-analysis/configs/excluded_cells.csv")
bor = rows("C:/Users/Upadhyaya_Lab/Code/chromatin-analysis/configs/border_cells.csv")
def bad(folder, r):
    out = set()
    for x in r:
        pat = x.get("source_folder") or x.get("condition_folder")
        if pat and pat in folder: out.add(int(x["cell_id"]))
    return out
i = 0
for exp in ORDER:
    conds = b.read_compile(Path(cfg["compile_configs"]) / exp["compile"])
    allc = list(conds)
    if set(allc) != set(exp["conditions"]): print("COND SET MISMATCH", exp["key"], allc, exp["conditions"])
    for c in exp["conditions"]:
        folder, label = conds[c]
        df = pd.read_csv(folder / "chromatin_features.csv")
        src = folder.parents[1].name
        df["source"] = src
        kept, info = apply_cell_qc(df, verbose=False)
        kfull = sorted(set(kept["cell_id"].astype(int)))
        kb = sorted(b.kept_ids(folder))
        excl = bad(src, exc); brd = bad(src, bor)
        flagcol = BORDER_FLAG in df.columns
        flagged = set(df.loc[pd.to_numeric(df[BORDER_FLAG], errors="coerce").fillna(0)!=0, "cell_id"].astype(int)) if flagcol else set()
        s = slides[i]; i += 1
        texts = [sh.text_frame.text for sh in s.shapes if sh.has_text_frame]
        ids = [int(t) for t in texts if t.isdigit()]
        foot = [t for t in texts if t.startswith("Left to right")][0]
        heading = [t for t in texts if t in {l for _, l in conds.values()}][0]
        shown_bad = sorted(set(ids) & (excl | brd | flagged))
        exp12 = kfull[:12]
        print(f"s{i:02d} {exp['key']} {c} [{heading}] src={src} n_csv={len(df)} kept_full={len(kfull)} kept_builder={len(kb)} flagcol={flagcol} nflag={len(flagged)} ids={ids} expected={exp12} match={ids==exp12} bad_shown={shown_bad} | {foot}")
