#!/usr/bin/env python3
"""Build the labelled visual benchmark used to calibrate SIFT's visual checks.

Writes, next to this file:
  bench.pdf         Beamer/TikZ deck (needs pdflatex with beamer, tikz, pgfplots)
  bench_scan.pdf    the same deck as noisy, slightly jittered scans (no text layer)
  labels.json       expected decision per page for both decks

Every page has a label: "remove" (redundant: the next page shows all of it),
"keep" (removing it would lose something) or "either" (a matter of taste, not
scored). The last page of each frame is "keep" unless stated otherwise.
If pdflatex is missing, bench.pdf must already exist; only the scan is rebuilt.
"""
import json
import os
import random
import shutil
import subprocess
import sys
import tempfile

try:
    import pymupdf as fitz
except ImportError:
    import fitz

HERE = os.path.dirname(os.path.abspath(__file__))
BENCH = os.path.join(HERE, "bench.pdf")
SCAN = os.path.join(HERE, "bench_scan.pdf")
LABELS = os.path.join(HERE, "labels.json")

# (frame name, labels of its pages in order, LaTeX body)
# For the scanned deck a label may differ: (vector_label, scan_label).
FRAMES = []


def frame(name, labels, body, title=None, opts=""):
    FRAMES.append((name, labels, body, title if title is not None else name, opts))


PREAMBLE = r"""
\documentclass[aspectratio=169]{beamer}
\usetheme{default}
\setbeamertemplate{navigation symbols}{}
\setbeamertemplate{footline}{\hfill\tiny SIFT bench \quad \insertframenumber\hspace{2mm}\vspace{1mm}}
\usepackage{tikz}
\usetikzlibrary{arrows.meta,positioning,shapes,calc}
\tikzset{invisible/.style={opacity=0},visible on/.style={alt={#1{}{invisible}}},
  alt/.code args={<#1>#2#3}{\alt<#1>{\pgfkeysalso{#2}}{\pgfkeysalso{#3}}}}
\usepackage{pgfplots}
\pgfplotsset{compat=1.16}
\graphicspath{{%s/}}
\tikzset{box/.style={draw=blue!60!black,fill=blue!10,thick,minimum width=2.2cm,minimum height=1cm,rounded corners}}
\begin{document}
"""

frame("Title", ["keep"], r"\titlepage", title="")

frame("Flow build with labels", ["remove", "remove", "remove", "keep"], r"""
\begin{tikzpicture}[node distance=1.2cm]
\node[box] (a) {Input};
\node[box,right=of a,visible on=<2->] (b) {Parse};
\node[box,right=of b,visible on=<3->] (c) {Check};
\node[box,right=of c,visible on=<4->] (d) {Output};
\draw[-{Latex},thick,visible on=<2->] (a) -- (b);
\draw[-{Latex},thick,visible on=<3->] (b) -- (c);
\draw[-{Latex},thick,visible on=<4->] (c) -- (d);
\end{tikzpicture}
""")

frame("Shapes only", ["remove", "remove", "keep"], r"""
\begin{tikzpicture}
\fill[orange!70] (0,0) circle (1);
\fill<2->[teal!70] (3,0) rectangle +(2,2);
\fill<3->[purple!60] (7,0) -- (8,2) -- (9,0) -- cycle;
\end{tikzpicture}
""")

frame("Figure swap", ["keep", "keep"], r"""
\begin{center}
\begin{tikzpicture}
\only<1>{\fill[red!60] (0,0) circle (1.5);}
\only<2>{\fill[red!60] (-1.5,-1.5) rectangle (1.5,1.5);}
\end{tikzpicture}
\end{center}
""")

frame("Alert walk-through", ["either", "either", "either"], r"""
\begin{itemize}
\item \alert<1>{Collect the data}
\item \alert<2>{Clean the data}
\item \alert<3>{Fit the model}
\end{itemize}
""")

frame("Covered transparent", [("remove", "either"), ("remove", "either"), "keep"], r"""
\setbeamercovered{transparent}
\begin{itemize}
\item<1-> Kinetic energy
\item<2-> Potential energy
\item<3-> Conservation
\end{itemize}
""")

frame("Curve changes", ["keep", "keep", "keep"], r"""
\begin{center}
\begin{tikzpicture}
\begin{axis}[width=8cm,height=5cm,xmin=0,xmax=6.3,ymin=-2.2,ymax=2.2]
\only<1>{\addplot[blue,thick,domain=0:6.3,samples=80]{sin(deg(x))};}
\only<2>{\addplot[blue,thick,domain=0:6.3,samples=80]{2*sin(deg(x))};}
\only<3>{\addplot[blue,thick,domain=0:6.3,samples=80]{sin(deg(2*x))};}
\end{axis}
\end{tikzpicture}
\end{center}
""")

frame("Curves added", ["remove", "remove", "keep"], r"""
\begin{center}
\begin{tikzpicture}
\begin{axis}[width=8cm,height=5cm,xmin=0,xmax=6.3,ymin=-2.2,ymax=2.2]
\addplot[blue,thick,domain=0:6.3,samples=80]{sin(deg(x))};
\only<2->{\addplot[red,thick,domain=0:6.3,samples=80]{cos(deg(x))};}
\only<3->{\addplot[green!50!black,thick,domain=0:6.3,samples=80]{0.5*sin(deg(3*x))};}
\end{axis}
\end{tikzpicture}
\end{center}
""")

frame("Annotated photo", ["remove", "keep"], r"""
\begin{center}
\begin{tikzpicture}
\node[inner sep=0] (img) {\includegraphics[width=7cm]{photo1.png}};
\draw<2->[-{Latex},line width=2pt,red] (img.north east) ++(1,0) -- (img.center);
\node<2->[red,font=\small] at (img.north east) [above right] {defect};
\end{tikzpicture}
\end{center}
""")

frame("Photo replaced", ["keep", "keep"], r"""
\begin{center}
Sample under the microscope:\par\medskip
\only<1>{\includegraphics[width=7cm]{photo1.png}}%
\only<2>{\includegraphics[width=7cm]{photo2.png}}
\end{center}
""")

frame("Table fills", ["remove", "remove", "keep"], r"""
\begin{center}
\begin{tabular}{|l|c|c|}\hline
Method & Accuracy & Time \\\hline
Baseline & 71\% & 2 s \\\hline
\uncover<2->{Ours} & \uncover<2->{84\%} & \uncover<2->{3 s} \\\hline
\uncover<3->{Ours+} & \uncover<3->{88\%} & \uncover<3->{5 s} \\\hline
\end{tabular}
\end{center}
""")

frame("Value corrected", ["keep", "keep"], r"""
\begin{center}
\begin{tabular}{|l|c|}\hline
Item & Value \\\hline
Mass & \only<1>{12.5 kg}\only<2>{15.0 kg} \\\hline
Speed & 3 m/s \\\hline
\end{tabular}
\end{center}
""")

frame("Box highlight moves", ["keep", "keep", "keep"], r"""
\begin{center}
\begin{tikzpicture}[node distance=1.2cm]
\node[box] (a) {Fetch};
\node[box,right=of a] (b) {Decode};
\node[box,right=of b] (c) {Execute};
\draw[-{Latex},thick] (a) -- (b); \draw[-{Latex},thick] (b) -- (c);
\draw<1>[red,line width=3pt] (a.south west) ++(-0.2,-0.2) rectangle ($(a.north east)+(0.2,0.2)$);
\draw<2>[red,line width=3pt] (b.south west) ++(-0.2,-0.2) rectangle ($(b.north east)+(0.2,0.2)$);
\draw<3>[red,line width=3pt] (c.south west) ++(-0.2,-0.2) rectangle ($(c.north east)+(0.2,0.2)$);
\end{tikzpicture}
\end{center}
""")

frame("Element disappears", ["keep", "either"], r"""
\begin{center}
\begin{tikzpicture}
\fill[blue!50] (0,0) rectangle (2,2);
\fill<1>[orange] (3,0) rectangle (5,2);
\only<2>{\fill[blue!50,opacity=0] (0,0) circle (0.1);}
\fill[blue!50] (6,0) rectangle (8,2);
\end{tikzpicture}
\end{center}
""")

frame("Arrow moves", ["keep", "keep"], r"""
\begin{center}
\begin{tikzpicture}
\foreach \x in {0,3,6} \fill[gray!40] (\x,0) rectangle +(2,2);
\draw<1>[-{Latex},line width=3pt,red] (1,3.5) -- (1,2.2);
\draw<2>[-{Latex},line width=3pt,red] (7,3.5) -- (7,2.2);
\end{tikzpicture}
\end{center}
""")

frame("State colour", ["keep", "keep"], r"""
\begin{center}
\begin{tikzpicture}
\node[circle,minimum size=2.5cm,fill=red!70,visible on=<1>] at (0,0) {};
\node[circle,minimum size=2.5cm,fill=green!60!black,visible on=<2>] at (0,0) {};
\node at (0,-2) {Server status};
\end{tikzpicture}
\end{center}
""")

frame("Small dot added", ["remove", "keep"], r"""
\begin{center}
\begin{tikzpicture}
\draw[thick] (0,0) -- (8,0); \draw[thick] (0,0) -- (0,4);
\foreach \p in {(1,1),(2,1.6),(3,2.1),(4,2.4)} \fill[blue] \p circle (2.5pt);
\fill<2>[red] (6,3.6) circle (2.5pt);
\end{tikzpicture}
\end{center}
""")

frame("Line restyled", ["either", "either"], r"""
\begin{center}
\begin{tikzpicture}
\draw[line width=1pt,visible on=<1>] (0,0) -- (8,3);
\draw[line width=1.6pt,visible on=<2>] (0,0) -- (8,3);
\end{tikzpicture}
\end{center}
""")

frame("Repeated slide", ["remove"], r"""
\begin{center}
\begin{tikzpicture}
\fill[cyan!40] (0,0) rectangle (4,3); \fill[magenta!40] (5,0) circle (1.5);
\end{tikzpicture}
\end{center}
""")
frame("Repeated slide", ["either"], FRAMES[-1][2])

frame("Photo background", ["remove", "remove", "keep"], r"""
\begin{tikzpicture}[remember picture,overlay]
\node[opacity=1] at (current page.center) {\includegraphics[width=\paperwidth,height=\paperheight]{photo3.png}};
\end{tikzpicture}
\begin{itemize}
\item<1-> \colorbox{white}{First observation}
\item<2-> \colorbox{white}{Second observation}
\item<3-> \colorbox{white}{Third observation}
\end{itemize}
""")

frame("Dark theme", ["remove", "remove", "keep"], r"""
\begin{tikzpicture}[remember picture,overlay]
\fill[black!90] (current page.south west) rectangle (current page.north east);
\end{tikzpicture}
\begin{center}
\begin{tikzpicture}
\fill[yellow!80] (0,0) circle (1);
\fill<2->[cyan!70] (3,-1) rectangle +(2,2);
\fill<3->[white] (7,-1) -- (8,1) -- (9,-1) -- cycle;
\end{tikzpicture}
\end{center}
""", title="")

frame("Gradient background", ["remove", "keep"], r"""
\begin{tikzpicture}[remember picture,overlay]
\shade[top color=blue!25,bottom color=white] (current page.south west) rectangle (current page.north east);
\end{tikzpicture}
\begin{center}
\begin{tikzpicture}
\fill[orange] (0,0) rectangle (2,2);
\fill<2->[blue!70!black] (4,0) rectangle (6,2);
\end{tikzpicture}
\end{center}
""")

frame("Zoom in", ["either", "keep"], r"""
\begin{center}
\only<1>{\includegraphics[width=5cm]{photo2.png}}%
\only<2>{\includegraphics[width=9cm]{photo2.png}}
\end{center}
""")

frame("Text reflow with figure", ["remove", "remove", "keep"], r"""
\begin{columns}
\column{0.5\textwidth}
\begin{itemize}
\item<1-> Short point
\item<2-> A second, longer point that wraps
\item<3-> Third point
\end{itemize}
\column{0.5\textwidth}
\includegraphics[width=\linewidth]{photo1.png}
\end{columns}
""")

frame("Quiz answer", ["remove", "keep"], r"""
Which shape has the largest area?\par\medskip
\begin{tikzpicture}
\fill[gray!50] (0,0) rectangle (2,2); \fill[gray!50] (4,1) circle (1.3); \fill[gray!50] (7,0) -- (9,0) -- (8,2.5) -- cycle;
\draw<2>[green!50!black,line width=3pt] (4,1) circle (1.6);
\end{tikzpicture}
""")


def make_photos(outdir):
    """Three synthetic photos (smooth shading plus shapes), saved as PNG."""
    specs = {
        "photo1.png": [((0.2, 0.4, 0.7), (60, 60), 50), ((0.9, 0.7, 0.2), (220, 130), 70),
                       ((0.3, 0.7, 0.3), (330, 70), 40)],
        "photo2.png": [((0.7, 0.2, 0.3), (120, 140), 80), ((0.2, 0.6, 0.8), (300, 90), 60),
                       ((0.95, 0.95, 0.3), (60, 40), 30)],
        "photo3.png": [((0.85, 0.9, 0.95), (100, 100), 140), ((0.6, 0.75, 0.6), (380, 180), 160),
                       ((0.95, 0.85, 0.7), (250, 40), 90)],
    }
    for name, circles in specs.items():
        doc = fitz.open()
        p = doc.new_page(width=400, height=225)
        for k in range(45):
            t = k / 44.0
            p.draw_rect(fitz.Rect(0, k * 5, 400, k * 5 + 5), color=None,
                        fill=(0.35 + 0.4 * t, 0.45 + 0.3 * t, 0.55 + 0.2 * (1 - t)))
        for col, (x, y), r in circles:
            p.draw_circle((x, y), r, color=None, fill=col, fill_opacity=0.85)
        p.get_pixmap(dpi=96).save(os.path.join(outdir, name))


def build_tex(tmp):
    make_photos(tmp)
    parts = [PREAMBLE % tmp.replace("\\", "/")]
    for name, labels, body, title, opts in FRAMES:
        if not title:
            parts.append("\\begin{frame}%s\n%s\n\\end{frame}\n" % (opts, body))
        else:
            parts.append("\\begin{frame}%s{%s}\n%s\n\\end{frame}\n" % (opts, title, body))
    parts[0] = parts[0].replace("\\begin{document}",
                                "\\title{SIFT visual benchmark}\\author{}\\date{}\n\\begin{document}")
    parts.append("\\end{document}\n")
    tex = os.path.join(tmp, "bench.tex")
    with open(tex, "w", encoding="utf-8") as f:
        f.write("".join(parts))
    for _ in range(2):
        r = subprocess.run(["pdflatex", "-interaction=nonstopmode", "-halt-on-error", "bench.tex"],
                           cwd=tmp, capture_output=True, text=True)
        if r.returncode != 0:
            sys.stderr.write(r.stdout[-3000:])
            raise SystemExit("pdflatex failed")
    shutil.copyfile(os.path.join(tmp, "bench.pdf"), BENCH)


def scan(src, out, seed=7, dpi=110, noise=10, jitter=1):
    """Re-create each page as a noisy JPEG 'scan' with pixel jitter and no text layer.

    Needs numpy (development only; SIFT itself does not).
    """
    import numpy as np
    rng = np.random.default_rng(seed)
    doc = fitz.open(src)
    res = fitz.open()
    for page in doc:
        pix = page.get_pixmap(dpi=dpi, alpha=False)
        a = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3)
        dx, dy = rng.integers(-jitter, jitter + 1, size=2)
        a = np.roll(a, (int(dy), int(dx)), axis=(0, 1)).astype(np.int16)
        a += rng.integers(-noise, noise + 1, size=a.shape[:2], dtype=np.int16)[..., None]
        a = np.clip(a, 0, 255).astype(np.uint8)
        img = fitz.Pixmap(fitz.csRGB, pix.width, pix.height, a.tobytes(), 0)
        np_ = res.new_page(width=page.rect.width, height=page.rect.height)
        np_.insert_image(np_.rect, stream=img.tobytes("jpeg", jpg_quality=70))
    res.save(out, garbage=3, deflate=True)


def labels_for(scan_deck):
    out = []
    for name, labels, *_ in FRAMES:
        for lab in labels:
            if isinstance(lab, tuple):
                lab = lab[1] if scan_deck else lab[0]
            out.append({"frame": name, "label": lab})
    return out


def main():
    if shutil.which("pdflatex"):
        tmp = tempfile.mkdtemp(prefix="sift-bench-")
        try:
            build_tex(tmp)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
    elif not os.path.isfile(BENCH):
        raise SystemExit("pdflatex not found and bench.pdf missing")
    vec = labels_for(False)
    n = fitz.open(BENCH).page_count
    if n != len(vec):
        raise SystemExit("bench.pdf has %d pages but labels list %d" % (n, len(vec)))
    scan(BENCH, SCAN)
    with open(LABELS, "w", encoding="utf-8") as f:
        json.dump({"bench.pdf": vec, "bench_scan.pdf": labels_for(True)}, f, indent=1)
    print("bench.pdf / bench_scan.pdf: %d pages" % n)


if __name__ == "__main__":
    main()
