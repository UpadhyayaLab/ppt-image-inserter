"""Build and export only the "<Marker>, single channels, 20261214.pptx" deck of a 12/14 marker (title slide taken
from its existing "all cells by well" deck), without rebuilding the sheets deck.

    python build_dec14_single_channels_deck.py <marker> [<tile root> | <well prefix>=<folder> ...]
        [--prog-root <folder>] [--out-dir <folder>] [--no-export] [--reviewed]

<marker>: nup153 | h3k27me3 | nfat | h3k9me3 | h3k27ac. <tile root>: optional folder holding
<well>/physical_scale_images/<fam>/cells in place of the prog root (e.g. EXP/tests/nfat_3p_cellcontrast_20261219).
--prog-root / --out-dir: as in build_h3k27me3_10292026_montage_decks.py (both decks are read and written in the
--out-dir folder). Slide PNGs go to EXP/deck_png_<today>/[<out-dir name>/]<deck stem> unless --no-export. Check the
result with check_dec14_single_channels_deck.py (same arguments). --reviewed (off by default; montage session
2026-12-21, full two-well MT decks): titles without the ", PRELIMINARY" tail. --crop-signal (off by default; read
by dec14_path_args): whole_cell tiles cut to the signal extent plus 1.5 μm (tp_tile crop_signal).
"""
import sys
sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.path.insert(0, str(__import__("pathlib").Path(__file__).resolve().parent))
import build_h3k27me3_10292026_montage_decks as b
from pathlib import Path
from insert_channel_misalignment_slides import export_pngs
argv = b.dec14_path_args(sys.argv[1:])
export = "--no-export" not in argv
reviewed = "--reviewed" in argv
argv = [a for a in argv if a not in ("--no-export", "--reviewed")]
marker = argv[0]
exp = b.dec14_exp(marker)
sheets = Path(exp["out_dir"]) / exp["out"]
ROOT = b.tp_root_arg(argv[1:])   # tile folder(s) in place of the prog root (see tp_root_arg, tp_cells)
rc = b.build_single_channels(marker, exp, str(sheets), prelim=not reviewed, tile_root=ROOT)
sc = b.single_channels_path(marker)
if rc == 0 and export:
    export_pngs(sc, b.dec14_png_dir(sc))
print("rc", rc)
