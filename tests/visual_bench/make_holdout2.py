#!/usr/bin/env python3
"""Second held-out set, built after tuning finished: a final, untouched check.

Writes holdout2.pdf, holdout2_scan.pdf (200 dpi, noise 8, 1 px jitter) and
holdout2_labels.json next to this file.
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

frame("Legend added", ["remove", "keep"], r"""
\begin{center}\begin{tikzpicture}
\draw[blue,thick] (0,0) -- (2,1) -- (4,0.5) -- (6,2);
\draw[red,thick] (0,1.5) -- (2,0.3) -- (4,1.8) -- (6,1);
\draw<2>[gray] (7,0.5) rectangle (9,2);
\draw<2>[blue,thick] (7.2,1.6) -- (7.8,1.6);
\draw<2>[red,thick] (7.2,0.9) -- (7.8,0.9);
\end{tikzpicture}\end{center}
""")

frame("Venn build", ["remove", "remove", "keep"], r"""
\begin{center}\begin{tikzpicture}
\fill[red,opacity=0.4] (0,0) circle (1.5);
\fill<2->[blue,opacity=0.4] (1.8,0) circle (1.5);
\fill<3->[green!60!black,opacity=0.4] (0.9,1.5) circle (1.5);
\end{tikzpicture}\end{center}
""")

frame("Row highlight", ["keep", "keep"], r"""
\begin{center}\begin{tikzpicture}
\fill<1>[yellow!50] (-0.2,1.8) rectangle (6.2,2.6);
\fill<2>[yellow!50] (-0.2,0.8) rectangle (6.2,1.6);
\foreach \y in {0,1,2} \fill[gray!60] (0,\y+0.1) rectangle (6,\y+0.5);
\end{tikzpicture}\end{center}
""")

frame("Gantt progress", ["keep", "keep"], r"""
\begin{center}\begin{tikzpicture}
\fill[gray!25] (0,1) rectangle (8,1.6); \fill[gray!25] (0,0) rectangle (8,0.6);
\fill<1>[green!60!black] (0,1) rectangle (3,1.6);
\fill<2>[green!60!black] (0,1) rectangle (5.5,1.6);
\fill[green!60!black] (0,0) rectangle (2,0.6);
\end{tikzpicture}\end{center}
""")

frame("Arrows between boxes", ["remove", "remove", "keep"], r"""
\begin{center}\begin{tikzpicture}
\fill[orange!40] (0,0) rectangle (2,1.2); \fill[orange!40] (4,0) rectangle (6,1.2); \fill[orange!40] (8,0) rectangle (10,1.2);
\draw<2->[-{Latex},very thick] (2,0.6) -- (4,0.6);
\draw<3->[-{Latex},very thick] (6,0.6) -- (8,0.6);
\end{tikzpicture}\end{center}
""")

frame("Colour swap", ["keep", "keep"], r"""
\begin{center}\begin{tikzpicture}
\fill<1>[red!70] (0,0) rectangle (2,2); \fill<1>[blue!70] (3,0) rectangle (5,2);
\fill<2>[blue!70] (0,0) rectangle (2,2); \fill<2>[red!70] (3,0) rectangle (5,2);
\end{tikzpicture}\end{center}
""")

frame("Watermark build", ["remove", "remove", "keep"], r"""
\begin{tikzpicture}[remember picture,overlay]
\node[opacity=0.15] at (current page.center) {\includegraphics[width=6cm]{photo2.png}};
\end{tikzpicture}
\begin{center}\begin{tikzpicture}
\fill[teal] (0,0) circle (0.6);
\fill<2->[teal] (3,0) circle (0.6);
\fill<3->[teal] (6,0) circle (0.6);
\end{tikzpicture}\end{center}
""")

frame("Shape removed", ["keep", "either"], r"""
\begin{center}\begin{tikzpicture}
\fill[purple!50] (0,0) rectangle (2,2);
\fill<1>[purple!50] (3,0) -- (4,2) -- (5,0) -- cycle;
\only<2>{\fill[purple!50,opacity=0] (0,0) circle (0.1);}
\fill[purple!50] (6,1) circle (1);
\end{tikzpicture}\end{center}
""")

frame("Annotation ring", ["either", "keep"], r"""
\begin{center}\begin{tikzpicture}
\node[inner sep=0] {\includegraphics[width=7cm]{photo3.png}};
\draw<2>[red,line width=2pt] (1,0.3) circle (0.8);
\end{tikzpicture}\end{center}
""")

frame("Grid fills", ["remove", "remove", "keep"], r"""
\begin{center}\begin{tikzpicture}
\draw[step=1,gray] (0,0) grid (6,3);
\fill[blue!40] (0,0) rectangle (1,1);
\fill<2->[blue!40] (2,1) rectangle (3,2);
\fill<3->[blue!40] (4,2) rectangle (5,3);
\end{tikzpicture}\end{center}
""")


def main():
    out_pdf = os.path.join(HERE, "holdout2.pdf")
    out_scan = os.path.join(HERE, "holdout2_scan.pdf")
    tmp = tempfile.mkdtemp(prefix="sift-holdout2-")
    try:
        mb.BENCH = out_pdf
        mb.build_tex(tmp)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    import fitz
    labels = mb.labels_for(False)
    n = fitz.open(out_pdf).page_count
    if n != len(labels):
        raise SystemExit("holdout2.pdf has %d pages but labels list %d" % (n, len(labels)))
    mb.scan(out_pdf, out_scan, seed=23, dpi=200, noise=8, jitter=1)
    with open(os.path.join(HERE, "holdout2_labels.json"), "w", encoding="utf-8") as f:
        json.dump({"holdout2.pdf": labels, "holdout2_scan.pdf": mb.labels_for(True)}, f, indent=1)
    print("holdout2.pdf / holdout2_scan.pdf: %d pages" % n)


if __name__ == "__main__":
    main()
