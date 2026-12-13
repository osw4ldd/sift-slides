#!/usr/bin/env python3
"""Generate examples/visual_demo.pdf: 17 pages that test image and figure handling.

Needs only PyMuPDF. Expected SIFT result: pages 2, 3, 7, 8, 14 are removed
(17 -> 12 pages). Pages 5/6 (same text, different picture), 10/11 (highlight
moves) and 12/13 (chart values change) must all be kept, although their text
is identical. SIFT 1.0 removed 5, 10 and 12 and lost those visuals.

  page  1  title
  pages 2-4   "Pipeline": vector boxes appear one by one      -> keep 4
  pages 5-6   "Result": same caption, picture X then picture Y -> keep both
  pages 7-9   no text: three pictures appear one by one         -> keep 9
  pages 10-11 "Agenda": highlight bar moves from item 1 to 2    -> keep both
  pages 12-13 "Chart": same labels, bar heights change          -> keep both
  pages 14-15 "Photo": exact duplicate pages                    -> keep 15
  pages 16-17 picture alone, then picture plus explanation       -> keep both
"""
import os
import sys

try:
    import pymupdf as fitz
except ImportError:
    import fitz

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
OUT = os.path.join(ROOT, "examples", "visual_demo.pdf")

W, H = 960, 540
NAVY = (0.12, 0.23, 0.37)
ACCENT = (0.88, 0.48, 0.12)
TEXT = (0.13, 0.17, 0.21)
HL = (1.0, 0.92, 0.55)


def picture(seed, w=120, h=80):
    """A deterministic synthetic 'photo' as PNG bytes."""
    buf = bytearray(w * h * 3)
    for y in range(h):
        for x in range(w):
            o = 3 * (y * w + x)
            buf[o] = (x * (3 + seed) + y * seed * 2) % 256
            buf[o + 1] = (y * (2 + seed) + 40 * seed) % 256
            buf[o + 2] = ((x + y) * (seed + 1)) % 256
    pix =fitz.Pixmap(fitz.csRGB, w, h, bytes(buf), 0)
    return pix.tobytes("png")


PICS = {k: picture(k) for k in (1, 2, 3, 4, 5, 6, 7)}


def new_page(doc, title=None):
    p = doc.new_page(width=W, height=H)
    p.draw_rect(fitz.Rect(0, 0, W, 8), color=None, fill=ACCENT)
    if title:
        p.insert_text((60, 80), title, fontsize=34, color=NAVY, fontname="helv")
    p.insert_text((60, H - 24), "Visual demo", fontsize=11, color=(0.45, 0.48, 0.52))
    return p


def text(p, y, s, size=22):
    p.insert_text((80, y), s, fontsize=size, color=TEXT, fontname="helv")


def boxes(p, k):
    for i in range(k):
        r = fitz.Rect(90 + i * 280, 220, 90 + i * 280 + 200, 340)
        p.draw_rect(r, color=NAVY, fill=(0.85, 0.9, 0.97), width=3)
        if i:
            p.draw_line((r.x0 - 75, 280), (r.x0 - 5, 280), color=ACCENT, width=4)


def bars(p, heights):
    for i, h in enumerate(heights):
        p.draw_rect(fitz.Rect(150 + i * 140, 470 - h, 230 + i * 140, 470),
                    color=None, fill=NAVY if i % 2 == 0 else ACCENT)


def agenda(p, hl):
    p.draw_rect(fitz.Rect(60, 150 + hl * 60 - 34, 900, 150 + hl * 60 + 14), color=None, fill=HL)
    for i, s in enumerate(["Motivation", "Method", "Results"]):
        text(p, 150 + i * 60, "%d.  %s" % (i + 1, s), 26)


def main():
    doc = fitz.open()
    p = new_page(doc)
    p.insert_text((60, 260), "SIFT visual demo", fontsize=44, color=NAVY)
    p.insert_text((60, 310), "Figures, pictures and highlights", fontsize=22, color=TEXT)

    for k in (1, 2, 3):                                         # 2-4
        p = new_page(doc, "Pipeline")
        text(p, 140, "Data flows left to right.")
        boxes(p, k)

    for seed in (1, 2):                                         # 5-6
        p = new_page(doc, "Result")
        text(p, 140, "Output of the model:")
        p.insert_image(fitz.Rect(300, 180, 660, 420), stream=PICS[seed])

    for k in (1, 2, 3):                                         # 7-9
        p = new_page(doc)
        for j in range(k):
            p.insert_image(fitz.Rect(60 + j * 300, 150, 300 + j * 300, 310), stream=PICS[3 + j])

    for hl in (0, 1):                                           # 10-11
        p = new_page(doc, "Agenda")
        agenda(p, hl)

    for hs in ((120, 200, 80, 160), (60, 240, 200, 40)):        # 12-13
        p = new_page(doc, "Chart")
        text(p, 140, "Sales per quarter: Q1  Q2  Q3  Q4")
        bars(p, hs)

    for _ in range(2):                                          # 14-15
        p = new_page(doc, "Photo")
        text(p, 140, "Field site, 2026.")
        p.insert_image(fitz.Rect(300, 180, 660, 420), stream=PICS[6])

    p = new_page(doc)                                           # 16
    p.insert_image(fitz.Rect(300, 120, 660, 360), stream=PICS[7])
    p = new_page(doc)                                           # 17
    p.insert_image(fitz.Rect(300, 120, 660, 360), stream=PICS[7])
    text(p, 420, "The picture shows the sensor layout.")

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    doc.save(OUT, garbage=3, deflate=True)
    print(OUT, doc.page_count, "pages")


if __name__ == "__main__":
    sys.exit(main())
