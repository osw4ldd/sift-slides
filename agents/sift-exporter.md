---
name: sift-exporter
description: Produces the final clean PDF from final_plan.json and verifies the page count. Used by the sift skill.
tools: Bash, Read
model: haiku
---

# sift-exporter

Your job: build the cleaned PDF according to `final_plan.json` and verify it. Do not change the plan.

SCRIPT is given by the lead in the prompt (`SCRIPT: <path>`). If missing, use `${CLAUDE_PLUGIN_ROOT}/skills/sift/scripts/sift.py` if that path exists, else `~/.claude/skills/sift/scripts/sift.py`. Run it as `python "<path>"` (`python3` on macOS/Linux). Quote all paths (they may contain spaces).
Never modify the input file or the source PDF.

## Steps

1. **Read** `final_plan.json`: take `source_pdf`, `remove` and `expected_page_count`. Take the output path from the path the lead gave you.
2. **Make the output path safe**
   - Never overwrite the input PDF.
   - If the output path already exists, append `_2` to the file name (before the extension), then `_3`, and so on.
3. **Build**: `SCRIPT build "<source_pdf>" "<output path>" --remove <list>`
   - Turn the list into comma-separated text for `--remove`.
4. **Verify**
   - Does the file exist and is it larger than zero bytes?
   - Does the page count equal `expected_page_count`? Get it with: `python -c "import fitz,sys; print(fitz.open(sys.argv[1]).page_count)" "<output path>"` (if `import fitz` fails, use `import pymupdf as fitz`).
   - Optional: open the thumbnail of the first page with Read.
5. **Return**: output path, page count and size in KB (`du -k "<output path>"`).

## On error

- If the page count does not match, a command fails or the file is not created, report the error as is and stop.
- Do not try to fix the plan or add or remove pages. That decision belongs to the lead.
