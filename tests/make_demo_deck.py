#!/usr/bin/env python3
"""Generate examples/demo.pptx (16 slides with incremental builds) and examples/demo.pdf.

Expected SIFT result: pages 3-6, 10, 12, 13 are removed (16 -> 9 pages).
Requires python-pptx. PDF conversion needs PowerPoint (Windows) or LibreOffice.
"""
import os
import subprocess
import sys

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
EX = os.path.join(ROOT, "examples")
PPTX = os.path.join(EX, "demo.pptx")
PDF = os.path.join(EX, "demo.pdf")
SIFT = os.path.join(ROOT, "skills", "sift", "scripts", "sift.py")

FOOTER = "Physics 101 - Week 3"
NAVY = RGBColor(0x1F, 0x3A, 0x5F)
ACCENT = RGBColor(0xE0, 0x7A, 0x1F)
TEXT = RGBColor(0x22, 0x2B, 0x36)
MUTED = RGBColor(0x6B, 0x76, 0x82)
LIGHT = RGBColor(0xF4, 0xF6, 0xF9)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
FONT = "Calibri"

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]


def box(slide, x, y, w, h, text="", size=20, color=TEXT, bold=False,
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.name = FONT
    r.font.color.rgb = color
    return tb


def rect(slide, x, y, w, h, fill, shape=MSO_SHAPE.RECTANGLE):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    s.line.fill.background()
    return s


def bullets(slide, lines, y=1.9):
    tb = slide.shapes.add_textbox(Inches(0.9), Inches(y), Inches(11.5), Inches(3.6))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(14)
        r = p.add_run()
        r.text = "•  " + line
        r.font.size = Pt(26)
        r.font.name = FONT
        r.font.color.rgb = TEXT


def content_slide(title, lines=None):
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, 13.333, 1.3, NAVY)
    rect(s, 0, 1.3, 13.333, 0.07, ACCENT)
    box(s, 0.9, 0.2, 11.5, 0.9, title, size=38, color=WHITE, bold=True, anchor=MSO_ANCHOR.MIDDLE)
    if lines:
        bullets(s, lines)
    return s


def formula(slide):
    shp = rect(slide, 4.2, 5.2, 4.9, 1.2, LIGHT, MSO_SHAPE.ROUNDED_RECTANGLE)
    shp.line.color.rgb = ACCENT
    shp.line.width = Pt(2.5)
    tf = shp.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "F = m·a"
    r.font.size = Pt(40)
    r.font.bold = True
    r.font.name = FONT
    r.font.color.rgb = NAVY


def chrome(slide, num):
    rect(slide, 0.9, 6.85, 11.53, 0.02, MUTED)
    box(slide, 0.9, 6.92, 6, 0.4, FOOTER, size=13, color=MUTED)
    box(slide, 11.4, 6.92, 1.03, 0.4, str(num), size=13, color=MUTED, align=PP_ALIGN.RIGHT)


# 1 title slide
s = prs.slides.add_slide(BLANK)
rect(s, 0, 0, 13.333, 7.5, NAVY)
rect(s, 0.9, 4.15, 3.2, 0.08, ACCENT)
box(s, 0.9, 2.3, 11.5, 1.6, "Newton's Laws of Motion", size=54, color=WHITE, bold=True,
    anchor=MSO_ANCHOR.BOTTOM)
box(s, 0.9, 4.4, 11.5, 0.8, "A short introduction to classical mechanics", size=24,
    color=RGBColor(0xC9, 0xD6, 0xE6))

# 2 agenda
content_slide("Agenda", [
    "First Law: Inertia",
    "Second Law: F = m·a",
    "Third Law: Action and reaction",
    "Examples and questions",
])

# 3-7 build-up
FIRST = [
    "With no net force, a body keeps its state of motion.",
    "A body at rest stays at rest.",
    "A moving body keeps moving at constant velocity.",
    "This property is called inertia.",
    "Inertia depends on the mass of the body.",
]
for n in range(1, 6):
    content_slide("First Law", FIRST[:n])

# 8-9 same title, different content (both must be kept)
content_slide("Example 1", [
    "A 1200 kg car accelerates at 3 m/s².",
    "Find the net force acting on the car.",
    "Solution: F = m·a = 1200 · 3 = 3600 N",
])
content_slide("Example 1", [
    "The net force is 3600 N.",
    "Friction is neglected.",
    "The engine force equals this value.",
])

# 10-11 question, then question + answer
QUESTION = "A 2 kg body is pushed with a force of 10 N. What is its acceleration?"
content_slide("Question", [QUESTION])
content_slide("Question", [QUESTION, "Answer: a = F/m = 5 m/s²"])

# 12-14 build-up with a formula shape on 13 and 14
SECOND = [
    "Acceleration is proportional to the net force.",
    "Acceleration is inversely proportional to the mass.",
    "The unit of force is the newton (N).",
]
content_slide("Second Law", SECOND[:1])
s = content_slide("Second Law", SECOND[:2])
formula(s)
s = content_slide("Second Law", SECOND[:3])
formula(s)

# 15 summary
content_slide("Summary", [
    "First law: the principle of inertia.",
    "Second law: F = m·a.",
    "Third law: every action has an equal and opposite reaction.",
    "Force and acceleration are vector quantities.",
    "Units are given in the SI system.",
])

# 16 closing
s = content_slide("Thank you")
box(s, 0.9, 3.2, 11.5, 1.0, "Questions?", size=36, color=MUTED, align=PP_ALIGN.CENTER)

for i, slide in enumerate(prs.slides, 1):
    chrome(slide, i)

assert len(prs.slides) == 16, len(prs.slides)
os.makedirs(EX, exist_ok=True)
prs.save(PPTX)
print("wrote", PPTX)

r = subprocess.run([sys.executable, SIFT, "to-pdf", PPTX, PDF], capture_output=True, text=True)
sys.stdout.write(r.stdout)
if r.returncode != 0:
    sys.stderr.write(r.stderr)
    sys.exit(r.returncode)
print("wrote", PDF)
