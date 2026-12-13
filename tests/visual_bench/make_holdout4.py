#!/usr/bin/env python3
"""Fourth held-out set, written after the pale-fill fix that holdout3 prompted
(so holdout3 is no longer untouched). Labelled before the first run and
scored once, as is.

Writes holdout4.pdf, holdout4_scan.pdf (160 dpi, noise 9, 1 px jitter) and
holdout4_labels.json next to this file.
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

frame("Pale highlight moves", ["keep", "keep"], r"""
\begin{center}\begin{tikzpicture}
\fill<1>[yellow!25] (-0.2,1.7) rectangle (6.2,2.3);
\fill<2>[yellow!25] (-0.2,0.7) rectangle (6.2,1.3);
\node[anchor=west] at (0,2) {Measure the baseline};
\node[anchor=west] at (0,1) {Change one variable};
\node[anchor=west] at (0,0) {Compare the results};
\end{tikzpicture}\end{center}
""")

frame("Light bars build", ["remove", "remove", "keep"], r"""
\begin{center}\begin{tikzpicture}
\draw (0,0) -- (7,0);
\fill[blue!20] (0.5,0) rectangle (1.5,1.5);
\fill<2->[blue!20] (2.5,0) rectangle (3.5,2.2);
\fill<3->[blue!20] (4.5,0) rectangle (5.5,1.1);
\end{tikzpicture}\end{center}
""")

frame("Pale to strong", ["keep", "keep"], r"""
\begin{center}\begin{tikzpicture}
\fill<1>[blue!15] (0,0) rectangle (4,2);
\fill<2>[blue!60] (0,0) rectangle (4,2);
\draw (5,0) rectangle (8,2);
\end{tikzpicture}\end{center}
""")

frame("Arrow grows", ["keep", "keep"], r"""
\begin{center}\begin{tikzpicture}
\draw[gray] (0,-1) rectangle (8,1);
\draw<1>[->,very thick,red] (1,0) -- (3,0);
\draw<2>[->,very thick,red] (1,0) -- (6,0);
\end{tikzpicture}\end{center}
""")

frame("Scatter points added", ["remove", "keep"], r"""
\begin{center}\begin{tikzpicture}
\draw[->] (0,0) -- (7,0); \draw[->] (0,0) -- (0,4);
\foreach \x/\y in {1/1, 2/1.6, 3/2.1, 4/2.4} \fill[black] (\x,\y) circle (0.08);
\only<2>{\foreach \x/\y in {5/2.9, 6/3.3} \fill[red] (\x,\y) circle (0.08);}
\end{tikzpicture}\end{center}
""")

frame("Middle box removed", ["keep", "keep"], r"""
\begin{center}\begin{tikzpicture}
\fill[green!50!black] (0,0) rectangle (2,1.5);
\fill<1>[green!50!black] (3,0) rectangle (5,1.5);\only<2>{}
\fill[green!50!black] (6,0) rectangle (8,1.5);
\end{tikzpicture}\end{center}
""")

frame("Checkmarks appear", ["remove", "remove", "keep"], r"""
\begin{center}\begin{tikzpicture}
\node[anchor=west] at (0,2) {Parse input};
\node[anchor=west] at (0,1) {Validate};
\node[anchor=west] at (0,0) {Store};
\draw[very thick,green!60!black] (4,2) -- (4.2,1.8) -- (4.6,2.3);
\draw<2->[very thick,green!60!black] (4,1) -- (4.2,0.8) -- (4.6,1.3);
\draw<3->[very thick,green!60!black] (4,0) -- (4.2,-0.2) -- (4.6,0.3);
\end{tikzpicture}\end{center}
""")

frame("Panel with bullets", ["remove", "keep"], r"""
\begin{center}\begin{tikzpicture}
\fill[gray!15] (0,0) rectangle (8,3);
\node[anchor=west] at (0.3,2.3) {First point inside a panel};
\node<2>[anchor=west] at (0.3,1.3) {Second point inside a panel};
\end{tikzpicture}\end{center}
""")

frame("Pale panel removed", ["keep", "keep"], r"""
\begin{center}\begin{tikzpicture}
\fill<1>[orange!15] (0,0) rectangle (8,3);\only<2>{}
\node[anchor=west] at (0.3,1.5) {Text that stays the same};
\draw[thick] (6,0.5) circle (0.4);
\end{tikzpicture}\end{center}
""")

frame("Pie slice added", ["remove", "keep"], r"""
\begin{center}\begin{tikzpicture}
\fill[red!70] (0,0) -- (0:1.5) arc (0:120:1.5) -- cycle;
\fill[blue!70] (0,0) -- (120:1.5) arc (120:220:1.5) -- cycle;
\fill<2>[green!60!black] (0,0) -- (220:1.5) arc (220:360:1.5) -- cycle;
\end{tikzpicture}\end{center}
""")


def main():
    out_pdf = os.path.join(HERE, "holdout4.pdf")
    out_scan = os.path.join(HERE, "holdout4_scan.pdf")
    tmp = tempfile.mkdtemp(prefix="sift-holdout4-")
    try:
        mb.BENCH = out_pdf
        mb.build_tex(tmp)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    import fitz
    labels = mb.labels_for(False)
    n = fitz.open(out_pdf).page_count
    if n != len(labels):
        raise SystemExit("holdout4.pdf has %d pages but labels list %d" % (n, len(labels)))
    mb.scan(out_pdf, out_scan, seed=47, dpi=160, noise=9, jitter=1)
    with open(os.path.join(HERE, "holdout4_labels.json"), "w", encoding="utf-8") as f:
        json.dump({"holdout4.pdf": labels, "holdout4_scan.pdf": mb.labels_for(True)}, f, indent=1)
    print("wrote", out_pdf, out_scan, "(%d pages)" % n)


if __name__ == "__main__":
    main()
