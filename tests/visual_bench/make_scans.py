#!/usr/bin/env python3
"""Rebuild the simulated scans (*_scan.pdf) from the committed vector decks.

The scans are not stored in the repository (about 4 MB). Each one is made with
the same seed and settings its make_*.py script uses, so scores are
reproducible (up to the JPEG encoder of your PyMuPDF build). Needs numpy.
"""
import os

import make_bench as mb

HERE = mb.HERE
SETS = [   # vector deck, scan, seed, dpi, noise, jitter
    ("bench.pdf", "bench_scan.pdf", 7, 110, 10, 1),
    ("holdout.pdf", "holdout_scan.pdf", 11, 150, 6, 2),
    ("holdout2.pdf", "holdout2_scan.pdf", 23, 200, 8, 1),
    ("holdout3.pdf", "holdout3_scan.pdf", 31, 130, 12, 1),
    ("holdout4.pdf", "holdout4_scan.pdf", 47, 160, 9, 1),
]


def main():
    for src, out, seed, dpi, noise, jitter in SETS:
        mb.scan(os.path.join(HERE, src), os.path.join(HERE, out),
                seed=seed, dpi=dpi, noise=noise, jitter=jitter)
        print("wrote", out)


if __name__ == "__main__":
    main()
