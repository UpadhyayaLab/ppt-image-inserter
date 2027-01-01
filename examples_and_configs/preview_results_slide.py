#!/usr/bin/env python
"""
A one-slide preview deck of a proposed results slide, drawn by the December decks' own results-slide code
(build_noco_shared_deck_two_experiments.plot_slide on its SHARED deck, as build_cilio_shared_deck_10292026.build_btub
does for every results slide), so it looks exactly like the deck's results slides. Nothing is inserted into any deck.
Director 2026-12-29, FF: "showo me the slides you would add firat as new artifact"; "use existing formats period".

Usage (base miniforge python):
    python examples_and_configs/preview_results_slide.py <picture> "<title>" "<subtitle or ''>" <out.pptx>
then: python examples_and_configs/export_deck_slides.py <out.pptx> <out dir>
"""

import sys
from pathlib import Path

from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import build_noco_shared_deck_two_experiments as n  # noqa: E402
from ppt_image_inserter.slide_utils import fast_image_lookup  # noqa: E402


def main() -> int:
    if len(sys.argv) != 5:
        print(__doc__)
        return 1
    picture, title, subtitle, out = sys.argv[1], sys.argv[2], sys.argv[3] or None, Path(sys.argv[4])
    if out.resolve() == Path(n.SHARED).resolve():
        print("[STOP] out is the source deck")
        return 1
    prs = Presentation(str(n.SHARED))       # opened read-only; saved only to out
    fast_image_lookup(prs)
    lst = prs.slides._sldIdLst
    own = list(lst)
    new = n.plot_slide(prs, title, subtitle, [picture])
    for el in own:                          # keep only the new slide (and the deck's master and layouts)
        prs.part.drop_rel(el.rId)
        lst.remove(el)
    n.drop_sections(prs)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    print(f"{len(prs.slides)} slide -> {out}")
    return 0 if list(lst) == [new] else 1


if __name__ == "__main__":
    sys.exit(main())
