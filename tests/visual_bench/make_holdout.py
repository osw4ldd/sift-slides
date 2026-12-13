#!/usr/bin/env python3
"""Held-out visual benchmark: scenarios and scan settings that were NOT used to
tune SIFT's thresholds. Run it to check the tuning generalises.

Writes holdout.pdf, holdout_scan.pdf (150 dpi, lighter noise, 2 px jitter)
and holdout_labels.json next to this file.
"""
import json
import os
import shutil
import tempfile

import make_bench as mb

HERE = mb.HERE
mb.FRAMES.clear()
frame = mb.frame

frame("Title", ["keep"], r"\titlepage", title="")

frame("Bars added", ["remove", "remove", "keep"], r"""
\begin{center}\begin{tikzpicture}
\draw (0,0) -- (7,0);
\fill[blue!60] (0.5,0) rectangle +(1,2.0);
\fill<2->[blue!60] (2.5,0) rectangle +(1,3.0);
\fill<3->[blue!60] (4.5,0) rectangle +(1,1.5);
\end{tikzpicture}\end{center}
""")

frame("Bar value changes", ["keep", "keep"], r"""
\begin{center}\begin{tikzpicture}
\draw (0,0) -- (7,0);
\fill[teal!70] (0.5,0) rectangle +(1,2.0);
\fill<1>[teal!70] (2.5,0) rectangle +(1,1.6);
\fill<2>[teal!70] (2.5,0) rectangle +(1,3.2);
\fill[teal!70] (4.5,0) rectangle +(1,1.0);
\end{tikzpicture}\end{center}
""")

frame("Crop into detail", ["keep", "keep"], r"""
\begin{center}
\only<1>{\includegraphics[width=6cm]{photo2.png}}%
\only<2>{\includegraphics[width=6cm,trim=0 60 200 0,clip]{photo2.png}}
\end{center}
""")

frame("Ticks appear", ["remove", "remove", "keep"], r"""
\begin{itemize}
\item Backup configured \only<2->{\textcolor{green!50!black}{$\checkmark$}}
\item Alerts enabled \only<3->{\textcolor{green!50!black}{$\checkmark$}}
\end{itemize}
\begin{center}\begin{tikzpicture}
\draw[gray] (0,0) rectangle (6,1.5);
\fill<2->[green!60!black] (0.5,0.5) circle (0.25);
\fill<3->[green!60!black] (1.5,0.5) circle (0.25);
\end{tikzpicture}\end{center}
""")

frame("Node recoloured", ["keep", "keep"], r"""
\begin{center}\begin{tikzpicture}[node distance=1.5cm]
\node[draw,thick,minimum width=2cm,minimum height=1cm,fill=blue!30,visible on=<1>] (a) at (0,0) {};
\node[draw,thick,minimum width=2cm,minimum height=1cm,fill=red!40,visible on=<2>] at (0,0) {};
\node[draw,thick,minimum width=2cm,minimum height=1cm,fill=gray!20] at (4,0) {};
\end{tikzpicture}\end{center}
""")

frame("Underline added", ["remove", "keep"], r"""
\begin{center}\begin{tikzpicture}
\fill[orange!60] (0,0) rectangle (3,2);
\fill[orange!60] (4,0) rectangle (7,2);
\draw<2>[red,line width=1.5pt] (4,-0.3) -- (7,-0.3);
\end{tikzpicture}\end{center}
""")

frame("Second picture", ["remove", "keep"], r"""
\begin{center}
\includegraphics[width=5cm]{photo1.png}\hspace{5mm}%
\uncover<2->{\includegraphics[width=5cm]{photo3.png}}
\end{center}
""")

frame("Look-alike picture", ["keep", "keep"], r"""
\begin{center}
\only<1>{\includegraphics[width=7cm]{photo1.png}}%
\only<2>{\includegraphics[width=7cm]{photo1b.png}}
\end{center}
""")

frame("Pie slices", ["remove", "remove", "keep"], r"""
\begin{center}\begin{tikzpicture}
\fill[red!60] (0,0) -- (0:2) arc (0:120:2) -- cycle;
\fill<2->[blue!60] (0,0) -- (120:2) arc (120:250:2) -- cycle;
\fill<3->[yellow!80!black] (0,0) -- (250:2) arc (250:360:2) -- cycle;
\end{tikzpicture}\end{center}
""")

frame("Callout covers figure", ["keep", "keep"], r"""
\begin{center}\begin{tikzpicture}
\foreach \x in {0,1,...,8} \fill[blue!50] (\x,0) rectangle +(0.7,{0.4+0.3*\x});
\node<2>[fill=yellow!40,draw,minimum width=4cm,minimum height=1.6cm] at (5.5,1.6) {};
\end{tikzpicture}\end{center}
""")

frame("Map pins", ["remove", "remove", "keep"], r"""
\begin{center}\begin{tikzpicture}
\fill[green!15] (0,0) rectangle (9,4);
\draw[blue!50,line width=3pt] (0,1) .. controls (3,3) and (6,0) .. (9,2.5);
\fill[red] (2,2) circle (3pt);
\fill<2->[red] (5,1.3) circle (3pt);
\fill<3->[red] (7.5,3) circle (3pt);
\end{tikzpicture}\end{center}
""")

frame("Dots move", ["keep", "keep"], r"""
\begin{center}\begin{tikzpicture}
\draw[thick] (0,0) rectangle (8,4);
\foreach \p in {(1,1),(2,3),(5,2)} \fill<1>[black] \p circle (3pt);
\foreach \p in {(1.5,1),(2.5,3),(5.5,2)} \fill<2>[black] \p circle (3pt);
\end{tikzpicture}\end{center}
""")


def make_lookalike(tmp):
    """photo1b.png: photo1 with one circle a slightly different colour."""
    import fitz
    doc = fitz.open()
    p = doc.new_page(width=400, height=225)
    for k in range(45):
        t = k / 44.0
        p.draw_rect(fitz.Rect(0, k * 5, 400, k * 5 + 5), color=None,
                    fill=(0.35 + 0.4 * t, 0.45 + 0.3 * t, 0.55 + 0.2 * (1 - t)))
    for col, (x, y), r in [((0.2, 0.4, 0.7), (60, 60), 50), ((0.9, 0.45, 0.2), (220, 130), 70),
                           ((0.3, 0.7, 0.3), (330, 70), 40)]:
        p.draw_circle((x, y), r, color=None, fill=col, fill_opacity=0.85)
    p.get_pixmap(dpi=96).save(os.path.join(tmp, "photo1b.png"))


def main():
    out_pdf = os.path.join(HERE, "holdout.pdf")
    out_scan = os.path.join(HERE, "holdout_scan.pdf")
    tmp = tempfile.mkdtemp(prefix="sift-holdout-")
    try:
        make_lookalike(tmp)
        mb.BENCH = out_pdf
        mb.build_tex(tmp)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    labels = mb.labels_for(False)
    import fitz
    n = fitz.open(out_pdf).page_count
    if n != len(labels):
        raise SystemExit("holdout.pdf has %d pages but labels list %d" % (n, len(labels)))
    mb.scan(out_pdf, out_scan, seed=11, dpi=150, noise=6, jitter=2)
    with open(os.path.join(HERE, "holdout_labels.json"), "w", encoding="utf-8") as f:
        json.dump({"holdout.pdf": labels, "holdout_scan.pdf": mb.labels_for(True)}, f, indent=1)
    print("holdout.pdf / holdout_scan.pdf: %d pages" % n)


if __name__ == "__main__":
    main()
