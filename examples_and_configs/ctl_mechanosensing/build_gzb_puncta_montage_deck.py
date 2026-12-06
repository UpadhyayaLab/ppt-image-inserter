#!/usr/bin/env python
"""Build the GzB puncta montage deck (Supp Fig 5 rework, plan step 2, "Stop 1") from the implementers' manifest.

One slide per cell: GzB (raw) | A: peak finding | B: thresholding, gels in order 1.5, 6, 12 kPa, cells in manifest
order within a gel. With --mask-key and the manifest's spot_mask_png / objects_mask_png columns, each cell slide is
followed by its mask slide (raw tile reused, then the two punctum-mask tiles; FF 2026-12-05: "the montages should show
real masks too. as additional slides"). Then one threshold-sensitivity slide per candidate, if its PNG exists beside
the manifest (--no-sensitivity leaves them out).

Steps (one command):
  1. manifest CSV -> configs/live/ctl_mechanosensing/gzb_puncta_montage_deck.yaml (+ its approved-text file)
  2. batch_insert_images.py on that config (lint + approved-text report; never stops the build)
  3. export every slide to PNG (1920x1080) in <deck folder>/slide_png/<deck stem>/ for the review page

Manifest columns (one row per cell): gel, cell_id, raw_png, spot_png, objects_png, n_spot, n_objects,
threshold_spot, threshold_objects, scalebar_um. gel is 1p5kPa / 6kPa / 12kPa. Relative PNG paths are read from
the manifest's folder.

Slide text approved by FF 2026-12-05 via director "Figure 5 supplement description": headers "option 1.", the rest
"go on all". The two sensitivity titles and the mask-slide titles and key line are the director's, shown to FF,
not yet approved (reported as unapproved until FF's OK is added here).

Usage:
    C:/Users/Upadhyaya_Lab/miniforge3/python.exe examples_and_configs/ctl_mechanosensing/build_gzb_puncta_montage_deck.py
        --manifest <...>/manifest.csv --key "Cyan: synapse outline. Red: actin foci. Yellow: GzB puncta."
        [--mask-key "Cyan: synapse outline. Red: actin foci. Yellow: GzB punctum masks."] [--no-sensitivity]
    (--out-pptx <path> for a test build elsewhere; --no-export to skip the PNG export)
"""
import argparse
import csv
import os
import re
import subprocess
import sys
from pathlib import Path

import yaml

REPO = Path(__file__).resolve().parents[2]
TEMPLATE = "K:/FF/PPT/PPT_autogeneration/actin_foci_ctl_mechanosensing paper/gzb_puncta_montage_template.pptx"
OUT_PPTX = "K:/FF/PPT/PPT_autogeneration/actin_foci_ctl_mechanosensing paper/gzb_puncta_montage_20240620.pptx"
CONFIG = REPO / "examples_and_configs/configs/live/ctl_mechanosensing/gzb_puncta_montage_deck.yaml"
APPROVED = CONFIG.with_name("gzb_puncta_montage_approved_text.yaml")
PY = "C:/Users/Upadhyaya_Lab/miniforge3/python.exe"   # base env: python-pptx, PyYAML, pywin32 (text_clear, export)
EXPORT_SCRIPT = REPO / "examples_and_configs/cellpose_qc/export_deck_pngs.py"

GELS = {"1p5kPa": "1.5 kPa", "6kPa": "6 kPa", "12kPa": "12 kPa"}   # manifest value -> slide label, in slide order
TITLE_SLIDE = "GzB puncta: two candidates, 20240620"
HEADERS = ["GzB (raw)", "A: peak finding", "B: thresholding"]      # drawn in the template
SENSITIVITY = [("20240620_sensitivity_spot.png", "A: peak finding, three thresholds"),
               ("20240620_sensitivity_objects.png", "B: thresholding, three thresholds")]
COLUMNS = ["gel", "cell_id", "raw_png", "spot_png", "objects_png", "n_spot", "n_objects",
           "threshold_spot", "threshold_objects", "scalebar_um"]
MASK_COLUMNS = ["spot_mask_png", "objects_mask_png"]
SRC_HEADERS = 'FF 2026-12-05 via director: "option 1."'
SRC_REST = 'FF 2026-12-05 via director: "go on all"'


def read_manifest(path: Path):
    with open(path, newline="", encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))
    missing = [c for c in COLUMNS if c not in (rows[0].keys() if rows else [])]
    if missing:
        sys.exit(f"[ERROR] manifest {path} lacks columns {missing}")
    bad = sorted({r["gel"] for r in rows} - set(GELS))
    if bad:
        sys.exit(f"[ERROR] manifest gel values {bad} not in {list(GELS)}")
    for col in ("n_spot", "n_objects"):
        blank = [r["cell_id"] for r in rows if r[col].strip().lower() in ("", "nan")]
        if blank:
            print(f"[WARN] {col} not filled for {len(blank)} cell(s), e.g. {blank[:3]}")
    return rows


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--manifest", required=True, type=Path)
    ap.add_argument("--key", required=True, help="color key line, colors checked against a tile")
    ap.add_argument("--mask-key", help="key line for the mask slides; adds one mask slide after each cell slide")
    ap.add_argument("--no-sensitivity", action="store_true", help="leave out the two threshold-sensitivity slides")
    ap.add_argument("--out-pptx", default=OUT_PPTX)
    ap.add_argument("--no-export", action="store_true")
    args = ap.parse_args()

    root = args.manifest.parent
    rows = read_manifest(args.manifest)
    if args.mask_key:
        lack = [c for c in MASK_COLUMNS if c not in rows[0]]
        if lack:
            sys.exit(f"[ERROR] --mask-key given but the manifest lacks columns {lack}")

    def full(p):
        return str(Path(p) if os.path.isabs(p) else root / p).replace("\\", "/")

    entries, titles = [], []
    for gel, label in GELS.items():
        for r in (r for r in rows if r["gel"] == gel):          # manifest order within a gel
            cell = re.sub(r"^cell", "", r["cell_id"])           # manifest writes "cell17"; title "cell 17"
            title = f"{label}, cell {cell}"
            titles.append(title)
            entries.append({"images": [full(r["raw_png"]), full(r["spot_png"]), full(r["objects_png"])],
                            "title": title, "bottom_text": args.key})
            if args.mask_key:
                entries.append({"images": [full(r["raw_png"]), full(r["spot_mask_png"]),
                                           full(r["objects_mask_png"])],
                                "title": f"{title}, masks", "bottom_text": args.mask_key})
    for name, title in SENSITIVITY:
        if args.no_sensitivity:
            break
        if (root / name).exists():
            entries.append({"images": [full(name)], "title": title, "template_slide": 2,
                            "bottom_text": args.key})
        else:
            print(f"[WARN] no {root / name}; its slide is left out")

    config = {
        "presentation": TEMPLATE, "output_path": args.out_pptx,
        # The wide template (slide 2) is kept only when a sensitivity slide uses it; an unkept slide is dropped
        "template_slide": 1, "remove_template_slide": True,
        "preserve_slides": [0, 1] + ([2] if any(e.get("template_slide") == 2 for e in entries) else []),
        "title_slide_text": TITLE_SLIDE, "base_dir": str(root).replace("\\", "/"),
        "auto_position": True, "add_label": False, "title_size": 32,
        "bottom_text_size": 18, "bottom_text_align": "center",
        "approved_text": APPROVED.name, "images": entries,
    }
    approved = {"exact": [{"text": t, "source": SRC_HEADERS} for t in HEADERS]
                + [{"text": t, "source": SRC_REST} for t in [TITLE_SLIDE, args.key] + titles]}
    CONFIG.parent.mkdir(parents=True, exist_ok=True)
    gen = f"# GENERATED by examples_and_configs/ctl_mechanosensing/{Path(__file__).name}: edit that script, not this file.\n"
    CONFIG.write_text(gen + yaml.safe_dump(config, sort_keys=False, allow_unicode=True), encoding="utf-8")
    APPROVED.write_text(gen + yaml.safe_dump(approved, sort_keys=False, allow_unicode=True), encoding="utf-8")
    n_mask = len(titles) if args.mask_key else 0
    print(f"wrote {CONFIG} ({len(titles)} cell slides, {n_mask} mask slides, "
          f"{len(entries) - len(titles) - n_mask} sensitivity)")

    build = subprocess.run([PY, str(REPO / "examples_and_configs/batch_insert_images.py"), str(CONFIG)])
    if build.returncode != 0:
        sys.exit(f"[ERROR] build failed (exit {build.returncode})")
    if not args.no_export:
        out = Path(args.out_pptx).parent / "slide_png"
        subprocess.run([PY, str(EXPORT_SCRIPT), "--out", str(out), args.out_pptx], check=True)


if __name__ == "__main__":
    main()
