"""Add the representative-image slides to the naive histone findings deck (FF 2026-12-10: "ok add them i and show me
findings deck pls"). Step run AFTER the findings deck is rebuilt (batch_insert_images.py rebuilds it without them).

Each slide of naive_histone_rep_images.pptx is copied unchanged (ctl_mechanosensing/deck_common.copy_slide, no
re-render) and placed before its mark's plots: before the first "<mark> level in ..." slide (FF 2026-12-10: "pls put
rep images before the corresponding plots").
The deck is backed up first (backups/ beside it). Refuses to run twice on the same build.

Rebuild sequence (base miniforge python, from the repo root):
    python examples_and_configs/batch_insert_images.py examples_and_configs/configs/live/ctl_nucleus/naive_histone_findings_deck.yaml
    python examples_and_configs/build_naive_histone_montage_deck.py examples_and_configs/configs/live/ctl_nucleus/naive_histone_montages.yaml --rep-picks   (only if the rep slides change)
    python examples_and_configs/ctl_nucleus/add_rep_images_to_findings_deck.py
    python examples_and_configs/export_deck_slides.py <findings deck> <deck folder>/slide_png 2000
"""
import argparse
import sys
from pathlib import Path

from pptx import Presentation

HERE = Path(__file__).resolve().parent
REPO = HERE.parents[1]
sys.path.insert(0, str(REPO))
sys.path.insert(0, str(HERE.parent / "ctl_mechanosensing"))
from ppt_image_inserter import backup_presentation, deck_strings, lint_presentation, load_approved, unapproved  # noqa: E402
from deck_common import copy_slide  # noqa: E402

FINDINGS = "K:/FF/PPT/PPT_autogeneration/CTL_Nucleus/naive_histone_mark_findings/naive_histone_mark_findings.pptx"
REP = "K:/FF/PPT/PPT_autogeneration/CTL_Nucleus/naive_histone_rep_images/naive_histone_rep_images.pptx"
CONFIGS = REPO / "examples_and_configs/configs/live/ctl_nucleus"
FINDINGS_APPROVED = CONFIGS / "naive_histone_findings_approved_text.yaml"
REP_APPROVED = CONFIGS / "naive_histone_montages_approved_text.yaml"   # the rep slides' own approved text
MARKS = ("H3K27me3", "H3K9me3", "H3K27ac")


def slide_texts(slide):
    return [sh.text_frame.text for sh in slide.shapes if sh.has_text_frame and sh.text_frame.text.strip()]


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--deck", default=FINDINGS)
    ap.add_argument("--rep", default=REP)
    ap.add_argument("--at", type=int, default=None,
                    help="put the rep slides, in order, from this 1-based slide on (by-metric deck: --at 2); "
                         "default: before each mark's first '<mark> level in' slide")
    a = ap.parse_args(argv)
    deck = Path(a.deck)
    if (deck.parent / f"~${deck.name}").exists():
        print(f"{deck.name} is open in PowerPoint: close it and rerun (nothing changed)")
        return 1
    prs, rep = Presentation(str(deck)), Presentation(a.rep)
    rep_titles = {t for s in rep.slides for t in slide_texts(s) if t.startswith("Naive CTLs, ")}
    if any(t in rep_titles for s in prs.slides for t in slide_texts(s)):
        print(f"{deck.name} already holds the rep-image slides: rebuild it first (nothing changed)")
        return 1
    added = []
    sources = list(rep.slides)
    if a.at is not None:   # one block: in MARKS order (H3K27me3, H3K9me3, H3K27ac)
        sources.sort(key=lambda sl: min([MARKS.index(t) for t in slide_texts(sl) if t in MARKS] or [99]))
    for src in sources:
        mark = [t for t in slide_texts(src) if t in MARKS]
        if len(mark) != 1:
            raise SystemExit(f"rep slide: expected one mark label, found {mark}")
        mark = mark[0]
        if a.at is not None:
            at = a.at - 1 + len(added)
        else:
            section = [i for i, s in enumerate(prs.slides) if slide_texts(s)[:1] and
                       slide_texts(s)[0].startswith(f"{mark} level in ")]
            if not section:
                raise SystemExit(f"no '{mark} level in ...' slide in {deck.name}")
            at = section[0]
        copy_slide(src, prs, at)
        added = [i + (i >= at) for i in added] + [at]
        print(f"{mark} rep slide -> slide {at + 1}")
    backup_presentation(str(deck))
    prs.save(str(deck))
    print(f"saved {deck} ({len(prs.slides)} slides)")
    prs = Presentation(str(deck))
    lint = lint_presentation(prs)
    print(f"lint: {len(lint)} problem(s)")
    for p in lint:
        print("  " + p)
    new = {f"slide {i + 1}" for i in added}
    strings = deck_strings(prs, normalize=True)
    bad = (unapproved([s for s in strings if s[0] in new], load_approved(REP_APPROVED)) +
           unapproved([s for s in strings if s[0] not in new], load_approved(FINDINGS_APPROVED)))
    print(f"approved text: {len(bad)} line(s) not approved (added slides vs {REP_APPROVED.name}, "
          f"others vs {FINDINGS_APPROVED.name})")
    return 0


if __name__ == "__main__":
    sys.exit(main())
