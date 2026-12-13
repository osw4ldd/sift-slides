---
name: sift
description: Clean up and condense slide decks (PDF, PPTX, PPT). Removes incremental build, animation and overlay pages (bullet-by-bullet reveals, Beamer overlays, diagrams and pictures revealed step by step) and exact duplicates while keeping the complete final page, checks that no text, picture or figure is lost, then exports a clean PDF. Use for requests like "remove the redundant slides", "keep only the essential slides", "shorten these lecture slides", "drop the build-up pages", "condense this presentation".
allowed-tools: Bash(python ${CLAUDE_SKILL_DIR}/scripts/sift.py *), Bash(python3 ${CLAUDE_SKILL_DIR}/scripts/sift.py *)
---

# sift

Goal: remove intermediate pages that show the same content several times. Example: a 5-bullet slide revealed one bullet per page, ending with a page that shows all five. Only the complete page stays. The same applies to visuals: a diagram drawn box by box, or pictures added one at a time. Order and content (text, pictures, figures, highlights) are preserved, and the result is a PDF.

Visuals are checked, not assumed. Two pages with the same text but a different picture, a moved highlight or changed chart values are different pages, and both stay. The rules for reading visuals are in `${CLAUDE_SKILL_DIR}/references/visual-checks.md`; pass its absolute path to the analyzer and editor as `VISUAL_GUIDE: <path>`.

## Hard rules for the lead

- The main session (lead) only plans, coordinates and decides.
- The lead writes no code and does not run the pipeline itself. Trivial checks such as `ls` are allowed.
- Each step goes to a subagent via the Agent tool, sequentially. Pass explicit absolute paths.

Helper script: `SCRIPT = python "${CLAUDE_SKILL_DIR}/scripts/sift.py"` (use `python3` on macOS/Linux). Resolve it to an absolute path first and pass it in every agent prompt as `SCRIPT: <path>`.
Dependency: PyMuPDF (`pip install pymupdf`). PPTX/PPT input also needs PowerPoint (Windows) or LibreOffice.

## 1. Input

Ask for a `.pdf`, `.pptx` or `.ppt` path if none was given. Collect optional preferences, for example "be aggressive" (allow medium-confidence removals) or "also drop the title slide".

## 2. Workdir and output

- Workdir: a temp or scratch directory named `sift-<stem>` (`<stem>` is the input file name without extension).
- Output: `<stem>_sifted.pdf` next to the input.
- The input file is never overwritten or modified.

## 3. Plan

Tell the user in 2-3 lines: page count (if known), the three steps in order, and where the output will go.

## 4. Step 1: Analysis (`sift-analyzer`, Sonnet)

Pass: `SCRIPT`, `VISUAL_GUIDE`, input path, workdir. Expect back: the path of `analysis.json` and a short summary.

## 5. Step 2: Editing (`sift-editor`, Sonnet)

Pass: `SCRIPT`, `VISUAL_GUIDE`, workdir, path of `analysis.json`. The editor applies the removal plan, checks integrity (text, pictures, figures) and clarity, restores pages if needed. Expect back: the path of `final_plan.json` and a summary.

## 6. Step 3: Export (`sift-exporter`, Haiku)

Pass: `SCRIPT`, `<workdir>/source.pdf`, path of `final_plan.json`, output path. Expect back: final PDF path and page count.

## 7. Choosing the subagent type

For each step try, in this order:

1. `subagent_type: "sift:sift-analyzer"` / `"sift:sift-editor"` / `"sift:sift-exporter"` (plugin install).
2. `"sift-analyzer"` / `"sift-editor"` / `"sift-exporter"` (manual install in `~/.claude/agents/`).
3. `"general-purpose"` with model `sonnet`, `sonnet`, `haiku` respectively, with the instructions of the matching agent file pasted into the prompt. Agent files: `${CLAUDE_SKILL_DIR}/../../agents/<name>.md` for plugin installs, `~/.claude/agents/<name>.md` for manual installs.

## 8. Report to the user

Keep it short:

- Original page count and new page count.
- Removed blocks, each with a short reason.
- Pages the editor restored, and why (text, picture or figure).
- Same-text pages kept because their visuals differ (moved highlight, other picture, changed chart), if any.
- Uncertain items the user should decide on.
- Path of the output PDF.

## 9. Notes

- If builds are in-slide animations inside a PPTX, the PDF export already has one page per slide. Nothing to remove; tell the user.
- Scanned or image-only PDFs yield no text. Builds are still detected by comparing objects on the page, but scan removals are never high confidence: the analyzer confirms them with `vdiff`, and `auto` leaves them alone unless `--include-medium` is given.
- `SCRIPT vdiff <pdf> A B --out diff.png` writes page A, page B and a change map (red = lost if A is removed, green = added on B) and prints the metrics. Use it whenever a decision depends on a picture or figure.
- Integrity always wins over removal. If a kept page does not show something a removed page showed (a line, a picture, a figure state, a highlight), the page is not removed.
- Standalone mode without Claude agents: `SCRIPT auto <input> [-o out.pdf] [--include-medium] [--workdir DIR]` runs the whole pipeline with high-confidence removals only (medium with the flag), restores pages that would lose text, pictures or figures, and prints a summary plus JSON. Same-text pages whose visuals differ are listed under review and never removed by `auto`.
