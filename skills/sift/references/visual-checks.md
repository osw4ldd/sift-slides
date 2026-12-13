# Reading slide visuals

How the sift agents judge pictures, figures, charts and highlights. Text is checked by `verify`; this guide covers everything that is not text.

## The one question

For a page A that would be removed and the page B that stays: **does B show everything A shows?** "Everything" means pictures, diagrams, arrows, chart bars, table cells, colored boxes, highlights and handwriting, not only words. If B is missing anything a reader would want, A stays.

## How the script decides (v1.2)

Both pages are rendered small (256 px wide; 640 px for scans, which have no text layer). Text lines are masked out. Then, object by object:

1. **Objects.** On A, every pixel that differs from the background is ink. On pages with a text layer even pale fills count (a light grey panel, a faint highlight, a watermark); on scans only clear ink counts, because pale tones drown in scanner noise. Ink is split into connected objects: a box, an arrow, a photo, a dot. Pale regions form objects of their own, so a shape drawn on a watermark can still move with the layout. Small neighbouring objects (the letters of a word, a row of dots) are grouped so they move together.
2. **Where did it go?** Each object is looked up on B. It may have moved as a block, because Beamer and PowerPoint re-centre a figure when it grows. A shift is accepted only if:
   - it is the shift the other objects took (± 4 px), or
   - the object fits there perfectly, **and** its neighbours (other objects, or text lines on or right next to it) moved the same way.

   A highlight that jumps to the next row while the rows stay put has *moved*: that is a change, not a re-flow. One object on B can stand in for only one object on A, so three circles do not fit into two.
3. **What is missing?** Pixels of the object that are not on B are lost. The following are not counted as lost:
   - anti-aliased edges that land a fraction of a pixel away;
   - seams between two colours, if both colours are still there;
   - parts hidden under a **thin** new stroke (an arrow over a photo);
   - an object's own thin line running under new ink (an axis under a new bar);
   - parts seen through a **translucent** new layer (a second Venn circle);
   - parts of a pale backdrop under a new solid shape (a circle drawn on a watermark).

   Inside a shape the colour must match closely, relative to how strong it is: a light grey box that turns darker grey is a change.
4. **Verdict per object.** An object is lost if any of these is true:
   - more than 10% of it is missing (14% for small things on scans);
   - a solid lump of it is missing (an arrow joined to boxes);
   - it changed shape: the band just outside it filled with its own colour (circle → square, a bar that grew).

   A page is contained only if no object is lost, no picture is missing (by content hash), and less than 0.5% (high) or 2% (medium) of all ink is missing.
5. **Scans are never high confidence.** At scan resolution a changed digit ("12.5" → "15.0") is only just above the noise, and a pale fill that changes shade is invisible. Scan removals are medium, so a person or the analyzer confirms them with `vdiff`.

| Field | Meaning |
| --- | --- |
| `lost` / `lost_px` | Share / count of A's ink not found on B. |
| `lost_components` | Objects of A that are lost, reshaped or moved. Any value above 0 means "keep A". |
| `covered_px` | Pixels hidden under a thin new stroke (not counted as lost). |
| `added` | Share of the page that is new ink on B. |
| `missing_images` | Embedded pictures on A that B does not contain. Matched by content hash, so a resized copy counts as present; full-page backgrounds and scans are compared by pixels instead. |
| `scan` | Both pages lack a text layer; the result is never high. |
| `identical` | The two renders are byte-identical. |
| `level` | `high`, `medium` or `none`. |

`verify` adds `lost_images` and `visual_lost`. A removed page is only checked against a neighbouring kept page with the same title, because another slide's picture does not stand in for this one's.

## Use `vdiff` before you decide

```
SCRIPT vdiff "<workdir>/source.pdf" <A> <B> --out "<workdir>/vdiff/pA_pB.png"
```

Then Read the PNG. It has three panels: page A, page B, and a change map drawn in A's layout:

- **Red**: on A, not found on B. This is what removing A would lose. Lost objects get a red frame, so a tiny lost dot is still easy to see.
- **Orange**: hidden on B under a thin new stroke (not a loss).
- **Green**: new ink on B. Normal for a build.
- **Grey**: found on B (it may have moved with the layout).
- **Pale blue**: text areas. Ignore them here; `verify` handles text.

Reading the map:

| Change map shows | Typical cause | Decision |
| --- | --- | --- |
| Only grey, green, orange | Additive build, or the figure re-centred | Remove A |
| A red frame around a small object | A dot, an arrow, a tick moved or vanished | Keep A |
| A red frame around a bar or shape with no red inside | Reshaped: the bar grew, circle became square | Keep A |
| A red bar where a green bar appears elsewhere | Highlight moved to the next item | Keep both, unless the user asked to drop highlight steps |
| Red over a picture | Picture replaced or changed | Keep both |
| Red over the whole page | Different slide | Keep both |

## Reading thumbnails directly

When you open `thumbs/pNNN.png` with Read:

1. Look at the same region on both pages, top to bottom, left to right. Name each element on A ("bar chart with 4 bars", "photo of a circuit", "arrow from box 1 to box 2") and find it on B.
2. Check values, not only shapes: chart heights, numbers in table cells, which item is highlighted, which arrow is colored.
3. A picture that "looks the same" may be another picture with a similar layout. Trust `missing_images` here; if it says a picture is missing, it is.
4. Scanned pages: small noise is normal. Compare content, not specks. For small text and numbers in scans, run `vdiff` with `--width 800` and read the digits.
5. If you cannot tell, keep the page.

## Traps

- Same text, different picture (e.g. "Result" with photo X, then photo Y): both stay. SIFT 1.0 removed these as "duplicates".
- Highlight walk-through ("1. Motivation" highlighted, then "2. Method"): every step shows the same words, but each highlight is information. Keep both by default; mention them as uncertain so the user can choose.
- Quiz or "spot the difference" slides: the version with the answer marked stays; the question-only version may go only if the answer page also shows the full question.
- Animations that hide things (an element disappears on B): A is not contained. Keep A.
- A thick box laid over part of a figure (a callout over bars) hides content: keep A. A thin arrow or circle drawn over a figure hides almost nothing: A may go.
- A text-less picture page followed by the same picture plus explanation: removable only if B really shows the full picture, not a cropped copy. It is never high confidence.
- Scans with pale colours: a light panel or shade that changes (appears, disappears, darkens) is below the scan ink threshold. If two scanned pages differ only in a pale area, look at the thumbnails yourself.
- Something disappears and nothing else changes (a box removed): the later page is a visual subset of the earlier one, so `verify` reports nothing lost if it goes. Whether "it is gone now" is worth a page is the user's call; keep it by default.

## Measured accuracy

`tests/visual_bench/` holds labelled Beamer/TikZ decks and simulated scans of them. `score.py` reports, per deck:

- **danger**: must-keep pages that would be removed. This must be 0.
- **recall**: share of redundant pages found.
- **verify misses**: must-keep pages that `verify` would let go.

See the README for the latest numbers. Re-run it after changing any threshold:

```
python tests/visual_bench/make_scans.py                          # once: rebuild the scans (numpy)
python tests/visual_bench/score.py                               # tuning set
python tests/visual_bench/score.py --labels holdout_labels.json  # held-out sets
```
