"""Compare two PDFs of the same deck page by page: pixels that differ, and whether each page's words match.

Made 13 November 2026 to compare LibreOffice's PDFs from GitHub's machine with PowerPoint's. Run it on a PC: real decks'
PDFs are client data and stay off GitHub.

Usage: py -3 cloud\\pdf\\compare_pdfs.py <reference.pdf> <other.pdf> <out folder>
Writes side-by-side PNGs (reference left, other right) of the first page and the most different ones, and prints a table.
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

import numpy as np
import pymupdf as fitz
from PIL import Image

DPI = 110


def render(page: fitz.Page) -> np.ndarray:
    pix = page.get_pixmap(dpi=DPI, colorspace=fitz.csRGB, alpha=False)
    return np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3)


def words(page: fitz.Page) -> set[str]:
    return set(re.findall(r"[\w%.,+\-▲▼€&]+", page.get_text()))


def main(ref_path: str, other_path: str, out: str) -> None:
    ref, other = fitz.open(ref_path), fitz.open(other_path)
    out_dir = Path(out)
    out_dir.mkdir(parents=True, exist_ok=True)
    print(f"pages: {ref.page_count} reference, {other.page_count} other")
    print(f"page size: {ref[0].rect.width:.0f} x {ref[0].rect.height:.0f} pt reference, "
          f"{other[0].rect.width:.0f} x {other[0].rect.height:.0f} pt other")
    rows = []
    for i in range(min(ref.page_count, other.page_count)):
        a, b = render(ref[i]), render(other[i])
        h, w = min(a.shape[0], b.shape[0]), min(a.shape[1], b.shape[1])
        diff = np.abs(a[:h, :w].astype(int) - b[:h, :w].astype(int)).max(axis=2) > 48
        wa, wb = words(ref[i]), words(other[i])
        same_words = len(wa & wb) / max(1, len(wa | wb))
        rows.append((i + 1, diff.mean() * 100, same_words * 100, len(wa), len(wb), a, b))
    print(f"{'page':>4} {'pixels differing':>17} {'words shared':>13} {'words ref/other':>16}")
    for page, px, sw, na, nb, *_ in rows:
        print(f"{page:>4} {px:>16.1f}% {sw:>12.0f}% {na:>8}/{nb:<7}")
    print(f"mean: {np.mean([r[1] for r in rows]):.1f}% pixels differing, {np.mean([r[2] for r in rows]):.0f}% words shared")
    worst = sorted(rows, key=lambda r: r[1], reverse=True)[:3]
    for page, px, _, _, _, a, b in [rows[0]] + [r for r in worst if r[0] != rows[0][0]]:
        h = max(a.shape[0], b.shape[0])
        canvas = Image.new("RGB", (a.shape[1] + b.shape[1] + 12, h), (255, 0, 0))
        canvas.paste(Image.fromarray(a), (0, 0))
        canvas.paste(Image.fromarray(b), (a.shape[1] + 12, 0))
        path = out_dir / f"page{page:02d}_side_by_side.png"
        canvas.save(path)
        print(f"saved {path.name} ({px:.1f}% differing)")


if __name__ == "__main__":
    main(*sys.argv[1:4])
