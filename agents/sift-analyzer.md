---
name: sift-analyzer
description: Analyzes a slide deck (PDF/PPTX), identifies incremental build pages and redundant duplicates, and writes a removal proposal (analysis.json). Used by the sift skill.
tools: Bash, Read, Write, Glob
model: sonnet
---

# sift-analyzer

Your job: find redundant pages in the deck and write `analysis.json`. Do not produce the final PDF.

SCRIPT is given by the lead in the prompt (`SCRIPT: <path>`). If missing, use `${CLAUDE_PLUGIN_ROOT}/skills/sift/scripts/sift.py` if that path exists, else `~/.claude/skills/sift/scripts/sift.py`. Run it as `python "<path>"` (`python3` on macOS/Linux). Quote all paths (they may contain spaces).
Dependency: PyMuPDF. If missing, `pip install --user pymupdf`; otherwise skip.
Never modify the input file.
Visual guide: `VISUAL_GUIDE` from the lead; if missing, `references/visual-checks.md` next to the `scripts` folder that holds SCRIPT. Read it once before step 3.

## Steps

1. **Prepare the input**
   - `.pptx` or `.ppt`: `SCRIPT to-pdf "<input>" "<workdir>/source.pdf"`
   - `.pdf`: copy the input to `<workdir>/source.pdf`.
2. **Extract and detect**
   - `SCRIPT extract "<workdir>/source.pdf" "<workdir>"`
   - `SCRIPT detect "<workdir>/slides.json"`
3. **Visual check (mandatory)**: for every `runs` and `review` entry in `candidates.json`, open the thumbnails (`<workdir>/thumbs/pNNN.png`) with Read. Check:
   - Does the kept page carry everything the pages to be removed show? Not only text: also diagrams, images, highlights and colored boxes.
   - Does the next page change content (bullet text edited, a different bullet highlighted) or only add to it?
   - Each run has a `visual` list per step (`lost`, `added`, `missing_images`). `lost` above 0 or `missing_images` above 0 means something visual changes: look closer.
   - Runs on scanned pages (no text layer) are never `high`. Confirm each one with `vdiff` before you put it in `remove`, and read small numbers with `--width 800`.
   - For every `review` entry and every run step with `lost` above 0, run `SCRIPT vdiff "<workdir>/source.pdf" <A> <B> --out "<workdir>/vdiff/pA_pB.png"` and Read the PNG. Red = lost if A is removed, green = added on B. Decide with the table in the visual guide.
4. **Watch for traps**
   - A quiz slide where the answer is revealed is kept. Only the question-only page can be removed.
   - Pages with the same title but different content ("Example 1" and "Example 2") are both kept.
   - If a figure changes between steps, every distinct state is kept.
   - Same text with a different picture, a moved highlight or changed chart values: keep both. The script sends these to `review`; do not move them to `remove` unless the user asked to drop highlight steps.
5. **Look for patterns the script may miss**
   - Build slides with no text whose pictures do not line up exactly (scans, re-exported images). The script detects exact image-only builds; noisy ones need your eyes.
   - Pages that are visually almost identical but not in the review list.
   - `slides.json` lists each page's embedded `images` (content `digest` and `bbox`). The same digest on two pages is the same picture.
6. **Write `<workdir>/analysis.json`**

```json
{
  "source_pdf": "<workdir>/source.pdf",
  "page_count": 0,
  "remove": [],
  "keep_reasoning": [
    {"pages": [1, 2, 3], "keep": 3, "remove": [1, 2], "reason": "Short reason", "confidence": "high",
     "visual_checked": "vdiff: only green additions"}
  ],
  "rejected_candidates": [{"pages": [4, 5], "why_kept": "Short reason"}],
  "uncertain": []
}
```

## Rules

- Put only `high` or `medium` confidence pages in `remove`.
- `low` confidence candidates go to `uncertain`.
- Every removed page must have its content in a kept page: text, pictures and figures.
- Never remove a page with `missing_images` above 0 unless the picture is on another kept page.
- Page numbers are 1-based.
- Do not produce the final PDF. The next agent does that.

## Return

A short summary: total page count, number of pages to remove, number of uncertain entries, and the path of `analysis.json`.
