<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="assets/banner-dark.svg">
    <source media="(prefers-color-scheme: light)" srcset="assets/banner-light.svg">
    <img alt="SIFT - Trim incremental build slides. Keep the essence." src="assets/banner-light.svg" width="100%">
  </picture>
</p>

<p align="center">
  <b>Slide Incremental-Frame Trimmer.</b> Removes build-up pages from lecture decks, checks that nothing is lost, and exports a clean PDF.
</p>

<p align="center">
  <a href="LICENSE"><img alt="License: MIT" src="https://img.shields.io/badge/license-MIT-F08A24"></a>
  <img alt="Version 1.0.0" src="https://img.shields.io/badge/version-1.0.0-1B2A41">
  <img alt="Python 3.9+" src="https://img.shields.io/badge/python-3.9%2B-1B2A41">
  <img alt="Claude Code plugin" src="https://img.shields.io/badge/Claude%20Code-plugin-F08A24">
  <img alt="PDF and PPTX" src="https://img.shields.io/badge/input-PDF%20%7C%20PPTX-1B2A41">
</p>

## Why

Lecture decks often reveal a slide bullet by bullet: the same slide appears on five pages, and the last page shows everything. For reading, printing or revision, only that last page matters. SIFT keeps it and drops the rest, plus exact duplicates.

```
page 1:  • A                      (drop)
page 2:  • A  • B                 (drop)
page 3:  • A  • B  • C            keep  <- complete page
```

## Before / After

<table>
  <tr>
    <th align="center">Before: 16 pages</th>
    <th align="center">After: 9 pages</th>
  </tr>
  <tr>
    <td><img src="assets/before.png" alt="Contact sheet of the 16-page demo deck, removed pages tinted red"></td>
    <td><img src="assets/after.png" alt="Contact sheet of the 9-page result"></td>
  </tr>
</table>

<p align="center"><b>16 pages → 9 pages, nothing lost.</b></p>

Removed in the demo: pages 3-6 (build-up of "First Law"), page 10 (question only; page 11 shows the answer), pages 12-13 (build-up of "Second Law"). Both "Example 1" pages stay because their content differs. Files: [`examples/demo.pdf`](examples/demo.pdf), [`examples/demo_sifted.pdf`](examples/demo_sifted.pdf).

## How it works

Inside Claude Code, SIFT runs as a small agent team. The lead only plans; each worker does one job.

```mermaid
flowchart LR
    U([deck.pdf / .pptx]) --> L{{"Lead<br/>plans only"}}
    L --> A["sift-analyzer<br/>detect + visual confirm"]
    A -->|"slides.json · thumbs/ · candidates.json"| AJ[/"analysis.json"/]
    AJ --> E["sift-editor<br/>verify + restore"]
    E --> FP[/"final_plan.json"/]
    FP --> X["sift-exporter<br/>build + page count"]
    X --> O([deck_sifted.pdf])
    classDef agent fill:#1B2A41,stroke:#F08A24,color:#fff;
    class A,E,X agent;
```

| Agent | Model | Job |
| --- | --- | --- |
| `sift-analyzer` | Sonnet | Extracts text and thumbnails, runs detection, confirms every candidate visually, writes `analysis.json`. |
| `sift-editor` | Sonnet | Verifies no content or title is lost, checks the deck still flows, may restore pages, writes `final_plan.json`. |
| `sift-exporter` | Haiku | Builds the PDF and verifies the page count. Never overwrites the input. |

**Detection rules**

- A page is removable when the next page directly follows it, has the same title, contains at least 95% of its lines, and grows the content (incremental build).
- Exact duplicate pages are removed.
- Image-only near-duplicates and partial overlaps are review-only: flagged for the analyzer, never removed automatically.
- Integrity check: any page whose text would be lost is restored.

## Install

Plugin marketplace:

```
/plugin marketplace add osw4ldd/sift-slides
/plugin install sift@sift-slides
/reload-plugins
```

Manual: copy `skills/sift` to `~/.claude/skills/sift` and `agents/*.md` to `~/.claude/agents/`.

Requirements:

- Python 3.9+ and `pip install pymupdf`
- PPTX/PPT input also needs Microsoft PowerPoint (Windows) or LibreOffice (macOS/Linux)

## Usage

```
/sift:sift path/to/deck.pdf
```

For manual installs the command is plain `/sift`. You can also just ask in natural language:

> Remove the redundant build-up slides from lectures/week3.pptx and keep only the essential pages.

The input is never modified; the result is written next to it as `<name>_sifted.pdf`. Expect a short report like:

```
deck.pdf: 16 pages -> 9 pages  (deck_sifted.pdf)
Removed:  3-6   build-up of "First Law"
          10    question only; page 11 has the answer
          12-13 build-up of "Second Law"
Restored: none
Kept:     8, 9 ("Example 1": content differs)
```

## Standalone CLI

No Claude needed. `auto` runs detection, integrity check and export in one go (high-confidence removals only):

```
python skills/sift/scripts/sift.py auto deck.pdf
```

| Subcommand | Usage | Purpose |
| --- | --- | --- |
| `to-pdf` | `to-pdf INPUT OUTPUT` | Convert PPTX/PPT to PDF (PowerPoint on Windows, else LibreOffice). |
| `extract` | `extract INPUT WORKDIR [--thumb-width N]` | Write per-page text and thumbnails to `WORKDIR/slides.json` (default width 480). |
| `detect` | `detect SLIDES [--out FILE]` | Find redundant build runs from `slides.json`. |
| `verify` | `verify SLIDES [--remove "3-5,9"]` | Check that removing pages loses no content or titles. |
| `build` | `build INPUT OUTPUT [--remove "3-5,9"]` | Write a PDF without the removed pages. |
| `auto` | `auto INPUT [-o OUTPUT] [--include-medium] [--workdir DIR]` | Run the whole pipeline without Claude. |

## Limitations

- In-slide PowerPoint animations already export as one page, so there is nothing to trim.
- Image-only or scanned decks rely on the analyzer's visual check; `auto` mode will not remove them.
- The LibreOffice conversion path is untested on macOS/Linux.
- Detection heuristics are text-based.

## Related projects

SIFT builds on a familiar idea; these tools solve the same problem in other ways:

- [pdftl `unpause`](https://pdftl.readthedocs.io/en/stable/operations/unpause.html): pixel-based PDF operation.
- [handouter](https://github.com/sirexeclp/handouter)
- [OkBeamer](https://github.com/LiTO773/OkBeamer)
- Beamer's `handout` class option, if you have the LaTeX sources.

SIFT differs by adding agent review, an integrity check that restores lost content, and PPTX input.

## Development

```
python tests/make_demo_deck.py && python -m unittest discover -s tests -v
claude plugin validate .
python assets/build_assets.py     # regenerate before/after images
```

## License

[MIT](LICENSE) © 2026 osw4ldd
