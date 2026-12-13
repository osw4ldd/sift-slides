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
  <img alt="Version 1.2.0" src="https://img.shields.io/badge/version-1.2.0-1B2A41">
  <img alt="Python 3.9+" src="https://img.shields.io/badge/python-3.9%2B-1B2A41">
  <img alt="Claude Code plugin" src="https://img.shields.io/badge/Claude%20Code-plugin-F08A24">
  <img alt="PDF and PPTX" src="https://img.shields.io/badge/input-PDF%20%7C%20PPTX-1B2A41">
</p>

## Why

Lecture decks often reveal a slide bullet by bullet: the same slide appears on five pages, and the last page shows everything. For reading, printing or revision, only that last page matters. SIFT keeps it and drops the rest, plus exact duplicates. Since 1.1 the same goes for visuals: diagrams drawn box by box and pictures added one at a time are trimmed too, and pages whose pictures, highlights or charts differ are never mistaken for duplicates.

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

### Visuals

[`examples/visual_demo.pdf`](examples/visual_demo.pdf) (17 pages → 12) tests pictures and figures:

| Pages | What changes | Result |
| --- | --- | --- |
| 2-4 | Diagram boxes appear one by one | keep 4 |
| 7-9 | No text, pictures appear one by one | keep 9 |
| 14-15 | Exact duplicate with a photo | keep 15 |
| 5-6 | Same caption, different picture | keep both (1.0 dropped 5) |
| 10-11 | Same agenda, highlight moves | keep both (1.0 dropped 10) |
| 12-13 | Same labels, chart values change | keep both (1.0 dropped 12) |

`vdiff` shows why. Page A, page B, and a change map (red: lost if A is removed, green: new on B, grey: unchanged, pale blue: text, which is checked separately):

```
python skills/sift/scripts/sift.py vdiff examples/visual_demo.pdf 10 11 --out diff.png
```

### Visual accuracy

Since 1.2 the visual check works object by object: each box, arrow, bar, dot and picture on a page must still be on the next page, unchanged, where the layout put it. It was trained on a labelled benchmark in [`tests/visual_bench/`](tests/visual_bench/): Beamer/TikZ decks covering builds, highlights, moved and reshaped shapes, swapped pictures, overlays, watermarks, pale fills and more, each also as a simulated scan (no text layer, JPEG noise, pixel jitter). Thresholds were tuned on the first set, then checked on held-out sets that were written later and not used for tuning until they had been scored once.

| Set | Pages | Danger (must-keep page removed) | Redundant pages found | `verify` misses |
| --- | --- | --- | --- | --- |
| bench (tuning) | 61 | 0 | 100% | 0 |
| holdout | 29 | 0 | 100% | 0 |
| holdout2 | 25 | 0 | 100% | 0 |
| holdout3 | 21 | 0 (first run: 1) | 100% | 0 (first run: 2) |
| holdout4 (scored once, untouched) | 23 | 0 | 100% | 1 * |
| Simulated scans, all five sets | 159 | 0 at high confidence; 2 at medium (pale shades) | 100% (medium) | 5 (pale shades, removed box) |

\* The page after a box disappears. Everything on it is on the page before, so `verify` sees no loss; only "the box is gone" is new. The earlier sets label such pages "either"; holdout4 labels them "keep" and is reported as labelled.

Holdout3's first run found the real gap: a light grey box (`gray!30`) that turns darker was invisible to 1.1/early 1.2 because pale fills were below the ink threshold. Pale fills are now objects of their own on pages with a text layer. On scans they stay below the noise floor, which is one reason scanned pages are never removed at high confidence.

On five real lecture decks (464 pages), 1.2 removes exactly the same pages as 1.0 and 1.1: the visual check only stops removals that would lose something.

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
| `sift-analyzer` | Sonnet | Extracts text, pictures and thumbnails, runs detection, confirms every candidate visually (with `vdiff` where figures change), writes `analysis.json`. |
| `sift-editor` | Sonnet | Verifies no text, title, picture or figure is lost, checks the deck still flows, may restore pages, writes `final_plan.json`. |
| `sift-exporter` | Haiku | Builds the PDF and verifies the page count. Never overwrites the input. |

**Detection rules**

- A page is removable when the next page directly follows it, has the same title, contains at least 95% of its lines, **and is visually contained in it**: every picture is still there (matched by content hash) and every figure, shape and highlight outside the text is unchanged. The next page must grow the content (more text or more visuals).
- Visual containment: both pages are rendered small, text lines are masked out, and pixels that differ from the background on page A must be unchanged on page B (high: ≤ 0.5% changed, medium: ≤ 2%).
- Image-only builds (no text, pictures or shapes added) count like text builds.
- Exact duplicate pages are removed.
- Same text with different visuals (other picture, moved highlight, changed chart), noisy image-only near-duplicates and partial text overlaps are review-only: flagged for the analyzer, never removed automatically.
- Integrity check: any page whose text, picture or figure would be lost is restored.

The agents' rules for reading visuals are in [`skills/sift/references/visual-checks.md`](skills/sift/references/visual-checks.md).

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
| `verify` | `verify SLIDES [--remove "3-5,9"] [--text-only]` | Check that removing pages loses no text, titles, pictures (`lost_images`) or figures (`visual_lost`). |
| `vdiff` | `vdiff INPUT A B [--out PNG] [--width N]` | Compare two pages visually: metrics plus a side-by-side change map. |
| `build` | `build INPUT OUTPUT [--remove "3-5,9"]` | Write a PDF without the removed pages. |
| `auto` | `auto INPUT [-o OUTPUT] [--include-medium] [--workdir DIR]` | Run the whole pipeline without Claude. |

## Limitations

- In-slide PowerPoint animations already export as one page, so there is nothing to trim.
- Scanned decks: builds are detected, but never at high confidence, so `auto` leaves them unless `--include-medium` is given. Pale colours (light fills, faint shades) are below the scanner noise and are not compared.
- Highlight walk-throughs are kept page by page by default. Ask the agent if you want only the last one.
- Visual checks compare pages of the same size, rendered 256 px wide (640 px for scans); changes smaller than about a pixel at that size are not seen. A change that only removes something (a box disappears) leaves a page that is a subset of the one before; SIFT keeps it unless told otherwise.
- The LibreOffice conversion path is untested on macOS/Linux.

## Related projects

SIFT builds on a familiar idea; these tools solve the same problem in other ways:

- [pdftl `unpause`](https://pdftl.readthedocs.io/en/stable/operations/unpause.html): pixel-based PDF operation.
- [handouter](https://github.com/sirexeclp/handouter)
- [OkBeamer](https://github.com/LiTO773/OkBeamer)
- Beamer's `handout` class option, if you have the LaTeX sources.

SIFT differs by adding agent review, an integrity check that restores lost content, and PPTX input.

## Development

```
python tests/make_demo_deck.py && python tests/make_visual_deck.py
python -m unittest discover -s tests -v
python tests/visual_bench/make_scans.py               # visual benchmark (numpy needed)
python tests/visual_bench/score.py --labels holdout4_labels.json
claude plugin validate .
python assets/build_assets.py     # regenerate before/after images
```

## License

[MIT](LICENSE) © 2026 osw4ldd
