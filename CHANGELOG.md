# Changelog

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
