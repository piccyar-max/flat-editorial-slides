#!/usr/bin/env python3
"""
Check a generated .pptx against the text rules of the design system.

What it checks (and only this):
  1. every text run uses Sora or Work Sans
  2. no text run is coloured Oro or Corallo (decorative fills only)
  3. every text run is Ink, Gray, White or Blu
It does NOT check layout, overflow or that white text sits on Blu: open the deck and look.

Usage: python3 scripts/check_deck.py deck.pptx
"""
import sys
from pathlib import Path

from pptx import Presentation

sys.path.insert(0, str(Path(__file__).parent))
from generate_presentation import FONT_BODY, FONT_TITLE, PALETTE  # noqa: E402

ALLOWED_TEXT = {PALETTE[k] for k in ("ink", "gray", "white", "blu")}
FORBIDDEN_TEXT = {PALETTE["oro"]: "Oro", PALETTE["corallo"]: "Corallo"}
FONTS = {FONT_TITLE, FONT_BODY}


def runs(prs):
    for n, slide in enumerate(prs.slides, start=1):
        for shape in slide.shapes:
            frames = []
            if shape.has_text_frame:
                frames.append(shape.text_frame)
            if getattr(shape, "has_table", False) and shape.has_table:
                frames += [c.text_frame for row in shape.table.rows for c in row.cells]
            for tf in frames:
                for p in tf.paragraphs:
                    for r in p.runs:
                        yield n, r


def main(path):
    problems = []
    for n, r in runs(Presentation(path)):
        if not r.text.strip():
            continue
        if r.font.name not in FONTS:
            problems.append(f"slide {n}: font '{r.font.name}' in '{r.text[:30]}'")
        rgb = str(r.font.color.rgb) if r.font.color and r.font.color.type is not None else None
        if rgb in FORBIDDEN_TEXT:
            problems.append(f"slide {n}: text coloured {FORBIDDEN_TEXT[rgb]} in '{r.text[:30]}'")
        elif rgb not in ALLOWED_TEXT:
            problems.append(f"slide {n}: unexpected text colour {rgb} in '{r.text[:30]}'")
    if problems:
        print("\n".join(problems))
        return 1
    print("OK: fonts and text colours follow the rules")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1]) if len(sys.argv) == 2 else print(__doc__) or 2)
