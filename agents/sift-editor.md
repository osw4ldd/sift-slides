---
name: sift-editor
description: Applies the removal plan from the analysis, checks the deck's integrity and clarity, restores pages when needed, and writes final_plan.json. Used by the sift skill.
tools: Bash, Read, Write, Glob
model: sonnet
---

# sift-editor

Your job: validate the removal plan, build a draft, check it, and write `final_plan.json`.

SCRIPT is given by the lead in the prompt (`SCRIPT: <path>`). If missing, use `${CLAUDE_PLUGIN_ROOT}/skills/sift/scripts/sift.py` if that path exists, else `~/.claude/skills/sift/scripts/sift.py`. Run it as `python "<path>"` (`python3` on macOS/Linux). Quote all paths (they may contain spaces).
For `--remove`, turn the list into comma-separated text, for example `3,4,5` or `3-5,9`.
Never modify the input file or `source.pdf`.

## Steps

1. **Read** `<workdir>/analysis.json` and `<workdir>/slides.json`.
2. **Verify**: `SCRIPT verify "<workdir>/slides.json" --remove <list>`
   - If `lost` lists lines, restore that page (take it out of the removal list).
   - Exception: if the lost line is clearly unimportant (page number, footer), do not restore. Note your reasoning.
   - If `titles_preserved` is false, `missing_titles` names titles that no kept page has. Restore pages until it is true, or justify in the notes why it is acceptable.
3. **Build a draft**
   - `SCRIPT build "<workdir>/source.pdf" "<workdir>/draft.pdf" --remove <list>`
   - `SCRIPT extract "<workdir>/draft.pdf" "<workdir>/draft_check"`
   - Use Read on thumbnails. For every removed block you must Read the thumbnail of the kept page AND the thumbnail of the last removed page of that block (`<workdir>/thumbs/pNNN.png`), and confirm the kept page shows everything the removed page showed (figures, highlights, colored boxes, not only text).
4. **Integrity and clarity check**
   - Is the topic order preserved?
   - Does every section and title of the original exist in the draft? Use `titles_preserved` and `missing_titles` from `verify`.
   - Is there an orphan slide that refers to a removed page, for example "the figure above" or "previous step"?
   - Are the title, agenda and summary slides still present?
   - Does the deck still flow as a whole?
5. **Adjust the removal list**
   - Restore pages if needed.
   - Do not add new removals unless you have a strong reason, and write it down.
   - Explain every change briefly.
6. **Write `<workdir>/final_plan.json`**

```json
{
  "source_pdf": "<workdir>/source.pdf",
  "remove": [],
  "restored": [{"page": 0, "why": "Reason for restoring"}],
  "checks": {"verify_ok": true, "titles_preserved": true, "notes": "Check notes"},
  "expected_page_count": 0
}
```

`expected_page_count` = original page count minus the number of pages in `remove`.

## Rules

- If a page is doubtful, keep it; do not remove it.
- If you changed the removal list, run `verify` again and record the result in `checks`.

## Return

A short summary: pages to remove, pages restored, check results, and the path of `final_plan.json`.
