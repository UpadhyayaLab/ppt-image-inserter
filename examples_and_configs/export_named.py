"""Export a deck's slides to an exact folder: python export_named.py <deck> <out folder>"""
import sys
from pathlib import Path
sys.path.insert(0, r"K:/FF/Code/Scripts/PPT_image_inserter/examples_and_configs")
from insert_channel_misalignment_slides import export_pngs
out = Path(sys.argv[2])
export_pngs(Path(sys.argv[1]), out)
print("PNGs:", out, len(list(out.glob("*.png"))))
