#!/usr/bin/env python3
"""Print WCAG 2.x contrast ratios for every text/background pairing used by the design system."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
from generate_presentation import PALETTE  # noqa: E402


def lum(hexs):
    def ch(v):
        v /= 255
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
    r, g, b = (int(hexs[i:i + 2], 16) for i in (0, 2, 4))
    return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b)


def ratio(a, b):
    la, lb = sorted((lum(PALETTE[a]), lum(PALETTE[b])), reverse=True)
    return (la + 0.05) / (lb + 0.05)


# (text, background, used?)  used=False documents pairings the generator avoids on purpose
PAIRS = [
    ("ink", "cream", True), ("gray", "cream", True), ("ink", "white", True), ("gray", "white", True),
    ("blu", "cream", True), ("blu", "white", True), ("white", "blu", True),
    ("ink", "oro", True), ("ink", "corallo", True), ("ink", "gray_light", True),
    ("white", "oro", False), ("white", "corallo", False),
]

print(f"{'text':<8} {'on':<11} {'ratio':>6}  AA text  AA large  used")
for t, b, used in PAIRS:
    r = ratio(t, b)
    print(f"{t:<8} {b:<11} {r:6.2f}  {'pass' if r >= 4.5 else 'FAIL':<8} {'pass' if r >= 3 else 'FAIL':<9} {'yes' if used else 'never (fails)'}")
