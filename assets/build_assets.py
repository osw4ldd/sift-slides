#!/usr/bin/env python3
"""Regenerate assets/before.png and assets/after.png (contact sheets).

Run from anywhere: python assets/build_assets.py
Needs PyMuPDF (pip install pymupdf).
"""
from pathlib import Path

import pymupdf

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "assets"
REMOVED = {3, 4, 5, 6, 10, 12, 13}  # pages SIFT drops from examples/demo.pdf

NAVY = (0x1B / 255, 0x2A / 255, 0x41 / 255)
ORANGE = (0xF0 / 255, 0x8A / 255, 0x24 / 255)
RED = (0.82, 0.12, 0.12)
BG = (0.94, 0.95, 0.96)
WHITE = (1, 1, 1)

CELL_W, CELL_H, GAP = 320, 180, 16


def badge(page, x, y, text, fill, w):
    r = pymupdf.Rect(x, y, x + w, y + 22)
    page.draw_rect(r, color=None, fill=fill)
    tw = pymupdf.get_text_length(text, fontname="hebo", fontsize=12)
    page.insert_text((x + (w - tw) / 2, y + 16), text, fontsize=12,
                     fontname="hebo", color=WHITE)


def sheet(src, dst, cols, removed):
    doc = pymupdf.open(src)
    n = len(doc)
    rows = -(-n // cols)
    W = cols * CELL_W + (cols + 1) * GAP
    H = rows * CELL_H + (rows + 1) * GAP
    out = pymupdf.open()
    pg = out.new_page(width=W, height=H)
    pg.draw_rect(pg.rect, color=None, fill=BG)
    for i in range(n):
        x = GAP + (i % cols) * (CELL_W + GAP)
        y = GAP + (i // cols) * (CELL_H + GAP)
        r = pymupdf.Rect(x, y, x + CELL_W, y + CELL_H)
        pg.show_pdf_page(r, doc, i)
        gone = (i + 1) in removed
        if gone:
            pg.draw_rect(r, color=None, fill=RED, fill_opacity=0.38)
        pg.draw_rect(r, color=RED if gone else (0.7, 0.72, 0.75), fill=None,
                     width=2 if gone else 0.8)
        badge(pg, x + CELL_W - 34, y + 6, str(i + 1), RED if gone else ORANGE, 28)
        if gone:
            badge(pg, x + CELL_W - 78, y + CELL_H - 28, "removed", RED, 70)
    pix = pg.get_pixmap(alpha=False)
    pix.save(str(dst))
    print(f"{dst.name}: {pix.width}x{pix.height}, {dst.stat().st_size // 1024} KB")


if __name__ == "__main__":
    sheet(ROOT / "examples" / "demo.pdf", OUT / "before.png", 4, REMOVED)
    sheet(ROOT / "examples" / "demo_sifted.pdf", OUT / "after.png", 3, set())
