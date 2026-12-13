# Reading slide visuals

How the sift agents judge pictures, figures, charts and highlights. Text is checked by `verify`; this guide covers everything that is not text.

## The one question

For a page A that would be removed and the page B that stays: **does B show everything A shows?** "Everything" means pictures, diagrams, arrows, chart bars, table cells, colored boxes, highlights and handwriting, not only words. If B is missing anything a reader would want, A stays.

## What the script already measures

`detect`, `verify` and `vdiff` render both pages small, mask out text lines (text is checked separately and may re-flow), and compare the rest pixel by pixel against A's background color.

| Field | Meaning |
| --- | --- |
| `ink` | Share of A's page area that is not background (outside text). |
| `lost` | Share of A's ink that is gone or changed on B. 0 means fully contained. |
| `lost_px` | The same as a pixel count. A handful is anti-aliasing noise. |
| `added` | Share of the page that is new on B. Above 0 means B adds visuals. |
| `missing_images` | Embedded pictures on A that B does not contain (matched by content hash, so a resized copy still counts as present). |
| `level` | `high` (lost ≤ 0.5%), `medium` (≤ 2%) or `none`. |

`verify` adds two lists: `lost_images` (a picture on a removed page is on no kept page) and `visual_lost` (a removed page is not visually contained in its nearest kept neighbour). Either one makes `ok` false.

## Use `vdiff` before you decide

```
SCRIPT vdiff "<workdir>/source.pdf" <A> <B> --out "<workdir>/vdiff/pA_pB.png"
```

Then Read the PNG. It has three panels: page A, page B, and a change map:

- **Red**: on A, gone or changed on B. This is what removing A would lose.
- **Green**: new on B. Normal for a build.
- **Grey**: unchanged graphics (logos, footers, figures that stay).
- **Pale blue**: masked text areas. Ignore them here; `verify` handles text.

Reading the map:

| Change map shows | Typical cause | Decision |
| --- | --- | --- |
| Only green and grey | Additive build (boxes, arrows, pictures appear) | Remove A |
| Nothing but grey | Exact duplicate | Remove A |
| A red bar where a green bar appears elsewhere | Highlight moved to the next item | Keep both, unless the user asked to drop highlight steps |
| Red block covering a picture, green on the same spot | Picture replaced | Keep both |
| Red and green bars of a chart | Chart values changed | Keep both |
| Thin red outlines along shapes only | Shape restyled or moved by a few pixels | Look at the thumbnails; usually remove A |
| Red over the whole page | Different slide or a full-page photo changed | Keep both |

## Reading thumbnails directly

When you open `thumbs/pNNN.png` with Read:

1. Look at the same region on both pages, top to bottom, left to right. Name each element on A ("bar chart with 4 bars", "photo of a circuit", "arrow from box 1 to box 2") and find it on B.
2. Check values, not only shapes: chart heights, numbers in table cells, which item is highlighted, which arrow is colored.
3. A picture that "looks the same" may be another picture with a similar layout. Trust `missing_images` here; if it says a picture is missing, it is.
4. Scanned pages: small noise is normal. Compare content, not specks.
5. If you cannot tell, keep the page.

## Traps

- Same text, different picture (e.g. "Result" with photo X, then photo Y): both stay. SIFT 1.0 removed these as "duplicates".
- Highlight walk-through ("1. Motivation" highlighted, then "2. Method"): every step shows the same words, but each highlight is information. Keep both by default; mention them as uncertain so the user can choose.
- Quiz or "spot the difference" slides: the version with the answer marked stays; the question-only version may go only if the answer page also shows the full question.
- Animations that hide things (an element disappears on B): A is not contained. Keep A.
- A text-less picture page followed by the same picture plus explanation: removable only if B really shows the full picture, not a cropped or smaller copy. It is never high confidence.
