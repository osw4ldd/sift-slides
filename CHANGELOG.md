# Changelog

## 1.2.0 - 2026-12-13

Trained visual check. 1.1 compared pages as one picture; 1.2 compares them object by object and was tuned and tested on a labelled benchmark (see README, "Visual accuracy").

- New engine: ink on page A is split into objects (boxes, arrows, bars, dots, pictures); each must be found on page B, unchanged, where the layout moved it. Catches what 1.1 missed: a small dot or tick that moved, a highlight that moved to the next row while the rows stayed, two colours that swapped, a circle that became a square, a bar that grew, three circles that became two, an underline removed next to a box edge.
- Not counted as loss: anti-aliasing, figures re-centred by the layout, thin arrows or circles drawn over a figure, translucent layers (Venn diagrams), a pale watermark under a new shape.
- Pale fills (light grey panels, faint highlights, watermarks) are compared on pages with a text layer; a light box that turns darker is a change.
- Scans (pages without a text layer) are rendered at 640 px and matched more strictly for small marks; their removals are never high confidence.
- `vdiff` change map: lost objects are framed in red; orange marks content hidden under a thin new stroke.
- `detect` and `verify` report `lost_components`; `verify` checks a removed page only against a kept page with the same title.
- Faint text (Beamer's transparent "covered" text) no longer counts as visible content.
- About 0.4 s per page pair.
- New benchmark `tests/visual_bench/`: generators for a tuning deck and four held-out decks (Beamer/TikZ, LaTeX needed), simulated scans (`make_scans.py`, numpy needed), labels, and `score.py`.

## 1.1.0 - 2026-12-13

Visual awareness: pictures, figures and highlights are now detected and protected, not only text.

- Fix: pages with identical text but a different picture, a moved highlight or changed chart values were treated as "exact duplicates" and removed. They now go to `review` and are kept.
- New: visual containment check. Pages are rendered small, text lines are masked, and a page is only removable if its figures, shapes and highlights are unchanged on the next page and all its pictures are still there.
- New: image-only and diagram builds (no text change, shapes or pictures added step by step) are detected as builds, with high confidence when nothing visual is lost.
- New: `slides.json` lists each page's embedded pictures (`images`: content digest and bbox).
- New: `verify` reports `lost_images` and `visual_lost`; `ok` now covers text, pictures and figures. `--text-only` restores the 1.0 behaviour.
- New: `vdiff` subcommand: metrics plus a side-by-side PNG (page A, page B, change map: red lost, green added).
- New: `skills/sift/references/visual-checks.md`, the agents' guide to reading slide visuals; analyzer and editor use it and `vdiff`.
- `auto` restores pages that would lose pictures or figures and reports why each page was restored.
- New test deck `examples/visual_demo.pdf` (`tests/make_visual_deck.py`, PyMuPDF only) and 12 visual tests.

## 1.0.0 - 2026-11-18

Initial release.

- Claude Code skill `sift` that orchestrates three subagents (analyzer, editor, exporter) to condense slide decks.
- Subagents: `sift-analyzer` (detects redundant pages), `sift-editor` (verifies integrity, restores pages), `sift-exporter` (writes the clean PDF).
- Helper script `sift.py` with subcommands `to-pdf`, `extract`, `detect`, `verify`, `build`.
- Detects incremental builds (each page adds lines to the previous one) and exact duplicates, with high/medium confidence.
- `verify` reports lost lines and lost titles (`titles_preserved`, `missing_titles`).
- PPTX/PPT input: converted via PowerPoint on Windows, LibreOffice elsewhere (or as a fallback).
- Standalone `auto` mode runs the full pipeline without Claude, never overwriting the input.
- Unicode-safe text normalization (including Turkish dotted/dotless I).
- Demo deck generator and unittest suite.
