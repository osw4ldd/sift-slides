#!/usr/bin/env python3
"""Final held-out set: written after tuning stopped and scored once, as is.

Writes holdout3.pdf, holdout3_scan.pdf (130 dpi, noise 12, 1 px jitter) and
holdout3_labels.json next to this file.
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

frame("Step plot", ["remove", "remove", "keep"], r"""
\begin{center}\begin{tikzpicture}
\draw[->] (0,0) -- (8,0); \draw[->] (0,0) -- (0,3);
\draw[very thick,blue] (0,0.5) -- (2,0.5);
\draw<2->[very thick,blue] (2,0.5) -- (2,1.5) -- (4,1.5);
\draw<3->[very thick,blue] (4,1.5) -- (4,2.5) -- (6,2.5);
\end{tikzpicture}\end{center}
""")

frame("Logo swap", ["keep", "keep"], r"""
\begin{center}
\only<1>{\includegraphics[width=2.5cm]{photo1.png}}%
\only<2>{\includegraphics[width=2.5cm]{photo3.png}}
\end{center}
""")

frame("Circle grows", ["keep", "keep"], r"""
\begin{center}\begin{tikzpicture}
\draw[gray] (-3,-2) rectangle (3,2);
\fill<1>[orange] (0,0) circle (0.8);
\fill<2>[orange] (0,0) circle (1.4);
\end{tikzpicture}\end{center}
""")

frame("Network", ["remove", "remove", "keep"], r"""
\begin{center}\begin{tikzpicture}
\foreach \n/\p in {a/{(0,0)},b/{(3,1)},c/{(6,0)},d/{(3,-1.5)}} \node[circle,fill=blue!50,minimum size=6mm] (\n) at \p {};
\draw<2->[thick] (a) -- (b); \draw<2->[thick] (b) -- (c);
\draw<3->[thick] (a) -- (d); \draw<3->[thick] (d) -- (c);
\end{tikzpicture}\end{center}
""")

frame("Brace added", ["remove", "keep"], r"""
\begin{center}\begin{tikzpicture}
\fill[teal!50] (0,0) rectangle (1,2); \fill[teal!50] (1.5,0) rectangle (2.5,3); \fill[teal!50] (3,0) rectangle (4,1.5);
\draw<2>[thick,decorate] (-0.3,0) -- (-0.3,3);
\draw<2>[thick] (-0.3,0) -- (-0.5,0); \draw<2>[thick] (-0.3,3) -- (-0.5,3);
\end{tikzpicture}\end{center}
""")

frame("Heatmap changes", ["keep", "keep"], r"""
\begin{center}\begin{tikzpicture}
\foreach \x in {0,1,2,3} \foreach \y in {0,1,2} \fill[red!\the\numexpr 15+20*\x+10*\y\relax] (\x,\y) rectangle +(0.95,0.95);
\fill<2>[blue!60] (2,1) rectangle +(0.95,0.95);
\end{tikzpicture}\end{center}
""")

frame("Cross over box", ["remove", "keep"], r"""
\begin{center}\begin{tikzpicture}
\fill[gray!40] (0,0) rectangle (3,2); \fill[gray!40] (4,0) rectangle (7,2);
\draw<2>[red,thick] (4,0) -- (7,2); \draw<2>[red,thick] (4,2) -- (7,0);
\end{tikzpicture}\end{center}
""")

frame("Mask lifted", ["remove", "keep"], r"""
\begin{center}\begin{tikzpicture}
\foreach \x in {0,...,7} \fill[purple!50] (\x,0) rectangle +(0.6,{0.5+0.25*\x});
\fill<1>[white] (3.8,-0.1) rectangle (8,3);
\only<2>{\fill[white,opacity=0] (0,0) circle (0.1);}
\end{tikzpicture}\end{center}
""")

frame("Shade darker", ["keep", "keep"], r"""
\begin{center}\begin{tikzpicture}
\fill<1>[gray!30] (0,0) rectangle (3,2);
\fill<2>[gray!50] (0,0) rectangle (3,2);
\fill[gray!30] (4,0) rectangle (7,2);
\end{tikzpicture}\end{center}
""")


def main():
    out_pdf = os.path.join(HERE, "holdout3.pdf")
    out_scan = os.path.join(HERE, "holdout3_scan.pdf")
    tmp = tempfile.mkdtemp(prefix="sift-holdout3-")
    try:
        mb.BENCH = out_pdf
        mb.build_tex(tmp)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    import fitz
    labels = mb.labels_for(False)
    n = fitz.open(out_pdf).page_count
    if n != len(labels):
        raise SystemExit("holdout3.pdf has %d pages but labels list %d" % (n, len(labels)))
    mb.scan(out_pdf, out_scan, seed=31, dpi=130, noise=12, jitter=1)
    with open(os.path.join(HERE, "holdout3_labels.json"), "w", encoding="utf-8") as f:
        json.dump({"holdout3.pdf": labels, "holdout3_scan.pdf": mb.labels_for(True)}, f, indent=1)
    print("holdout3.pdf / holdout3_scan.pdf: %d pages" % n)


if __name__ == "__main__":
    main()
