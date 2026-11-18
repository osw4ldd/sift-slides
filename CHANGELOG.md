# Changelog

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
