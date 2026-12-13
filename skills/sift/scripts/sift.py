#!/usr/bin/env python3
"""SIFT - Slide Incremental-Frame Trimmer.

Finds and removes redundant incremental-build pages (bullet-by-bullet reveals,
figure-by-figure reveals, exact duplicates) from slide decks, keeps the
complete final page of each build, checks that no text, image or figure is
lost, and exports a clean PDF.

Usage:
  sift.py to-pdf  <input.pptx|ppt> <output.pdf>
  sift.py extract <input.pdf> <workdir> [--thumb-width 480]
  sift.py detect  <workdir>/slides.json [--out candidates.json]
  sift.py verify  <workdir>/slides.json --remove "3-5,9"
  sift.py vdiff   <input.pdf> <pageA> <pageB> [--out diff.png]
  sift.py build   <input.pdf> <output.pdf> --remove "3-5,9"
  sift.py auto    <input.pdf|pptx> [-o out.pdf] [--include-medium] [--workdir DIR]

Pages are 1-based. --remove accepts comma-separated pages and ranges.
Requires Python 3.8+ and PyMuPDF (pip install pymupdf). PowerPoint (Windows)
or LibreOffice is needed only to convert PPTX/PPT to PDF.
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from collections import Counter

__version__ = "1.1.0"

for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8")
    except Exception:
        pass

try:
    import pymupdf as fitz
except ImportError:
    try:
        import fitz
    except ImportError:
        print("PyMuPDF missing: pip install pymupdf")
        sys.exit(2)


def die(msg, code=1):
    print("ERROR: " + msg, file=sys.stderr)
    sys.exit(code)


# ---------------------------------------------------------------- normalize
BULLETS = "•▪◦‣-–—*·●■□○▫►➢➤✓✔"
_lead_num = re.compile(r"^(\d{1,3}|[a-zA-Z])[.)]\s+")
_page_only = re.compile(r"^((slide|slayt|sayfa|page)\s*)?\d{1,4}(\s*(/|of)\s*\d{1,4})?$")


def uni_lower(s):
    """Unicode-safe lowercasing.

    Python's str.lower() maps 'I' to 'i' and 'İ' to 'i̇' (two code points),
    which breaks matching for Turkish text. Mapping them explicitly first
    makes comparison stable for such text and is harmless for other languages.
    """
    return s.replace("I", "ı").replace("İ", "i").lower()


def norm_line(s):
    s = uni_lower(s)
    s = re.sub(r"\s+", " ", s).strip()
    prev = None
    while prev != s:
        prev = s
        s = s.lstrip(BULLETS + " ")
        s = _lead_num.sub("", s)
    return re.sub(r"\s+", " ", s).strip()


# ---------------------------------------------------------------- to-pdf
def _convert_powerpoint(src, out):
    q = lambda p: p.replace("'", "''")
    ps = (
        "$ErrorActionPreference='Stop'; $app=$null; "
        "try { $app = New-Object -ComObject PowerPoint.Application; "
        "$pres = $app.Presentations.Open('%s', -1, 0, 0); "
        "$pres.SaveAs('%s', 32); $pres.Close() } "
        "finally { if ($app) { $app.Quit() } }" % (q(src), q(out))
    )
    r = subprocess.run(["powershell", "-NoProfile", "-Command", ps],
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    if r.returncode != 0:
        return "PowerPoint conversion failed: " + (r.stderr or r.stdout).strip()
    if not os.path.isfile(out) or os.path.getsize(out) == 0:
        return "PowerPoint produced no PDF: " + out
    return None


def _find_soffice():
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    mac = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
    return mac if os.path.isfile(mac) else None


def _convert_libreoffice(src, out):
    exe = _find_soffice()
    if not exe:
        return "LibreOffice not found (looked for soffice/libreoffice on PATH)"
    tmp = tempfile.mkdtemp(prefix="sift-lo-")
    try:
        r = subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", tmp, src],
                           capture_output=True, text=True, encoding="utf-8", errors="replace")
        produced = os.path.join(tmp, os.path.splitext(os.path.basename(src))[0] + ".pdf")
        if r.returncode != 0 or not os.path.isfile(produced) or os.path.getsize(produced) == 0:
            return "LibreOffice conversion failed: " + (r.stderr or r.stdout).strip()
        shutil.move(produced, out)
        return None
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def do_to_pdf(src, out):
    src = os.path.abspath(src)
    out = os.path.abspath(out)
    if not os.path.isfile(src):
        die("Input not found: " + src)
    if os.path.splitext(src)[1].lower() not in (".pptx", ".ppt"):
        die("Input must be .pptx or .ppt")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    if os.path.exists(out):
        os.remove(out)
    errors = []
    if sys.platform.startswith("win"):
        err = _convert_powerpoint(src, out)
        if not err:
            return out
        errors.append(err)
    err = _convert_libreoffice(src, out)
    if not err:
        return out
    errors.append(err)
    die("Could not convert to PDF. " + " | ".join(errors) +
        ". Install PowerPoint (Windows) or LibreOffice, or export the deck to PDF yourself.")


def cmd_to_pdf(a):
    out = do_to_pdf(a.input, a.output)
    print(json.dumps({"out": out}, ensure_ascii=False))


# ---------------------------------------------------------------- extract
def page_lines(page):
    """[(text, size, y0)] in reading order."""
    d = page.get_text("dict")
    res = []
    for b in d.get("blocks", []):
        if b.get("type") != 0:
            continue
        for ln in b.get("lines", []):
            spans = [s for s in ln.get("spans", []) if s.get("text", "")]
            txt = "".join(s["text"] for s in spans)
            txt = re.sub(r"\s+", " ", txt).strip()
            if not txt:
                continue
            size = max(s.get("size", 0) for s in spans)
            res.append((txt, size, ln["bbox"][1]))
    return res


def text_boxes(page):
    """Bounding boxes of all non-empty text lines."""
    res = []
    for b in page.get_text("dict").get("blocks", []):
        if b.get("type") != 0:
            continue
        for ln in b.get("lines", []):
            if any(s.get("text", "").strip() for s in ln.get("spans", [])):
                res.append(ln["bbox"])
    return res


def page_images(page):
    """Embedded raster images placed on the page: [{digest, bbox}].

    The digest is an MD5 of the decoded image, so the same picture placed again
    (even under another xref or at another size) has the same digest.
    Images smaller than 0.1% of the page (bullets, rules, specks) are ignored.
    """
    r = page.rect
    min_area = 0.001 * r.width * r.height
    res = []
    try:
        info = page.get_image_info(hashes=True)
    except Exception:
        return res
    for im in info:
        bb = fitz.Rect(im.get("bbox", (0, 0, 0, 0))) & r
        if bb.is_empty or bb.width * bb.height < min_area:
            continue
        d = im.get("digest")
        if not d:
            continue
        res.append({"digest": d.hex() if isinstance(d, (bytes, bytearray)) else str(d),
                    "bbox": [round(x, 1) for x in bb]})
    return res


def do_extract(src, work, thumb_width=480):
    src = os.path.abspath(src)
    if not os.path.isfile(src):
        die("PDF not found: " + src)
    try:
        doc = fitz.open(src)
    except Exception as e:
        die("Cannot open PDF: %s" % e)
    work = os.path.abspath(work)
    os.makedirs(os.path.join(work, "thumbs"), exist_ok=True)
    n = doc.page_count
    pages = []
    for i in range(n):
        page = doc[i]
        L = page_lines(page)
        lines = [t for t, _, _ in L]
        h = page.rect.height
        title = ""
        top = [x for x in L if x[2] <= h * 0.30]
        if top:
            title = max(top, key=lambda x: x[1])[0]
        elif lines:
            title = lines[0]
        norm = [x for x in (norm_line(t) for t in lines) if x]
        zoom = thumb_width / page.rect.width
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
        rel = "thumbs/p%03d.png" % (i + 1)
        pix.save(os.path.join(work, rel))
        pages.append({
            "page": i + 1, "title": title, "lines": lines, "norm_lines": norm,
            "word_count": sum(len(t.split()) for t in lines),
            "image_count": len(page.get_images(full=True)),
            "images": page_images(page), "thumb": rel,
        })
    # boilerplate: page numbers, footers repeated on most pages
    for p in pages:
        only = len(p["norm_lines"]) == 1
        p["norm_lines"] = [l for l in p["norm_lines"] if not _page_only.match(l)] or \
            (p["norm_lines"] if only and not _page_only.match(p["norm_lines"][0]) else [])
    if n >= 5:
        cnt = Counter()
        for p in pages:
            cnt.update(set(p["norm_lines"]))
        common = {l for l, c in cnt.items() if c > 0.6 * n}
        for p in pages:
            if len(p["norm_lines"]) == 1:
                continue
            p["norm_lines"] = [l for l in p["norm_lines"] if l not in common]
    out = {"source": src, "page_count": n, "pages": pages}
    sj = os.path.join(work, "slides.json")
    with open(sj, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=1)
    return sj, n


def cmd_extract(a):
    sj, n = do_extract(a.input, a.workdir, a.thumb_width)
    print(json.dumps({"slides_json": sj, "page_count": n}, ensure_ascii=False))


# ---------------------------------------------------------------- detect
def containment(a, b):
    """Fraction of lines of a found in b; None if a is empty."""
    if not a:
        return None
    pool = Counter(b)
    found = 0
    for l in a:
        if pool[l] > 0:
            pool[l] -= 1
            found += 1
            continue
        if len(l) >= 10:
            for k in pool:
                if pool[k] > 0 and k.startswith(l):
                    pool[k] -= 1
                    found += 1
                    break
    return found / len(a)


def thumb_vec(page, w=64):
    z = w / page.rect.width
    pix = page.get_pixmap(matrix=fitz.Matrix(z, z), colorspace=fitz.csGRAY, alpha=False)
    return pix.width, pix.height, pix.samples


def img_diff(doc, i, j):
    w1, h1, s1 = thumb_vec(doc[i])
    w2, h2, s2 = thumb_vec(doc[j])
    if (w1, h1) != (w2, h2) or not s1:
        return 1.0
    return sum(abs(x - y) for x, y in zip(s1, s2)) / (255.0 * len(s1))


def load_slides(path):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except Exception as e:
        die("Cannot read slides.json: %s" % e)


# ---------------------------------------------------------------- visuals
# Visual containment: does page B still show every figure, image, shape and
# highlight that page A shows? Both pages are rendered small in RGB. Text line
# boxes of either page are masked out (text is checked separately, and text
# that re-flows when bullets are added must not count as a visual change).
# A pixel is "ink" on A when it differs from A's background colour. Ink pixels
# of A that change on B are "lost"; background pixels of A that change on B are
# "added". An additive visual build loses (almost) nothing.
VIS_WIDTH = 200
INK_T = 48            # max channel difference that counts as ink / as a change
VIS_HIGH = 0.005      # lost/ink at or below this: visually contained (high)
VIS_MED = 0.02        # lost/ink at or below this: visually contained (medium)
VIS_MIN_PX = 4        # this many lost pixels are always tolerated (anti-aliasing)


class Visuals:
    """Lazy per-page renders, text masks and image digests of one PDF."""

    def __init__(self, path, width=VIS_WIDTH):
        try:
            self.doc = fitz.open(path)
        except Exception as e:
            die("Cannot open source PDF for visual checks: %s" % e)
        self.width = width
        self._r = {}
        self._img = {}

    def render(self, i):
        if i not in self._r:
            page = self.doc[i]
            z = self.width / page.rect.width
            pix = page.get_pixmap(matrix=fitz.Matrix(z, z), colorspace=fitz.csRGB, alpha=False)
            w, h, s = pix.width, pix.height, bytes(pix.samples)
            mask = bytearray(w * h)
            for x0, y0, x1, y1 in text_boxes(page):
                a0 = max(0, int(x0 * z) - 1)
                a1 = min(w, int(x1 * z) + 2)
                for y in range(max(0, int(y0 * z) - 1), min(h, int(y1 * z) + 2)):
                    mask[y * w + a0:y * w + a1] = b"\x01" * max(0, a1 - a0)
            cnt = Counter(zip(s[0::3], s[1::3], s[2::3]))
            q = Counter()
            for (r, g, b), c in cnt.items():
                q[(r >> 4, g >> 4, b >> 4)] += c
            bq = q.most_common(1)[0][0]
            # background = mean of the exact colours in the dominant bucket
            tot = [0, 0, 0]
            m = 0
            for (r, g, b), c in cnt.items():
                if (r >> 4, g >> 4, b >> 4) == bq:
                    tot[0] += r * c; tot[1] += g * c; tot[2] += b * c; m += c
            bg = tuple(int(t / m) for t in tot)
            self._r[i] = (w, h, s, mask, bg)
        return self._r[i]

    def images(self, i):
        if i not in self._img:
            self._img[i] = {im["digest"] for im in page_images(self.doc[i])}
        return self._img[i]

    def compare(self, i, j):
        """Visual containment of page i in page j (0-based). None if sizes differ."""
        wa, ha, a, ma, bg = self.render(i)
        wb, hb, b, mb, _ = self.render(j)
        if (wa, ha) != (wb, hb):
            return None
        ink = lost = added = 0
        br, bgc, bb = bg
        for k in range(wa * ha):
            if ma[k] or mb[k]:
                continue
            o = 3 * k
            ar, ag, ab = a[o], a[o + 1], a[o + 2]
            d = max(abs(ar - b[o]), abs(ag - b[o + 1]), abs(ab - b[o + 2]))
            if max(abs(ar - br), abs(ag - bgc), abs(ab - bb)) > INK_T:
                ink += 1
                if d > INK_T:
                    lost += 1
            elif d > INK_T:
                added += 1
        n = float(wa * ha)
        frac = lost / ink if ink else 0.0
        missing = sorted(self.images(i) - self.images(j))
        return {
            "ink": round(ink / n, 4), "lost": round(frac, 4), "lost_px": lost,
            "added": round(added / n, 4), "missing_images": len(missing),
            "level": ("high" if lost <= max(VIS_HIGH * ink, VIS_MIN_PX) else
                      "medium" if lost <= max(VIS_MED * ink, VIS_MIN_PX) else "none")
            if not missing else "none",
        }

    def diff_png(self, i, j, out, width=480):
        """Side-by-side render of page i, page j and a change map.

        Change map: red = shown on A but gone or changed on B (would be lost
        if A were removed), green = new on B, grey = unchanged ink, blue tint =
        masked text area (text is checked separately).
        """
        old_w = self.width
        self.width, self._r = width, {}
        try:
            wa, ha, a, ma, bg = self.render(i)
            wb, hb, b, mb, _ = self.render(j)
        finally:
            self.width = old_w
        self._r = {}
        if (wa, ha) != (wb, hb):
            die("Pages have different sizes; cannot diff")
        dm = bytearray(wa * ha * 3)
        for k in range(wa * ha):
            o = 3 * k
            d = max(abs(a[o] - b[o]), abs(a[o + 1] - b[o + 1]), abs(a[o + 2] - b[o + 2]))
            ink = max(abs(a[o] - bg[0]), abs(a[o + 1] - bg[1]), abs(a[o + 2] - bg[2])) > INK_T
            if ma[k] or mb[k]:
                px = (205, 215, 245) if d > INK_T else (235, 240, 252)
            elif ink and d > INK_T:
                px = (220, 30, 30)
            elif d > INK_T:
                px = (30, 170, 60)
            elif ink:
                px = (150, 150, 150)
            else:
                px = (255, 255, 255)
            dm[o:o + 3] = bytes(px)
        gap = 8
        W = wa * 3 + gap * 2
        canvas = bytearray(b"\x40" * (W * ha * 3))
        for y in range(ha):
            row = y * W * 3
            src = y * wa * 3
            for col, buf in enumerate((a, b, dm)):
                x = col * (wa + gap) * 3
                canvas[row + x:row + x + wa * 3] = buf[src:src + wa * 3]
        pix = fitz.Pixmap(fitz.csRGB, W, ha, bytes(canvas), 0)
        pix.save(out)
        return out


def do_detect(data):
    P = data["pages"]
    n = len(P)
    nl = [p["norm_lines"] for p in P]
    tt = [norm_line(p.get("title", "")) for p in P]
    vis = Visuals(data["source"])
    if vis.doc.page_count != n:
        die("slides.json and source PDF disagree on page count")

    def titles_ok(i, j):
        return tt[i] == tt[j] or not tt[i] or not tt[j]

    steps = {}  # i -> {"text": containment or None, "vis": compare(i, i+1)}
    review = []
    for i in range(n - 1):
        c = containment(nl[i], nl[i + 1])
        both_empty = not nl[i] and not nl[i + 1]
        text_step = both_empty or (not nl[i]) or (
            c is not None and c >= 0.95 and len(nl[i + 1]) >= len(nl[i]) and titles_ok(i, i + 1))
        if text_step:
            v = vis.compare(i, i + 1)
            if v is None:
                if c is not None:  # different page sizes: text-only judgement, never high
                    steps[i] = {"text": c, "vis": None}
                continue
            if v["level"] != "none":
                # a text-less page followed by a page with text: only when the
                # text-less page actually shows something that carries over
                if not nl[i] and nl[i + 1] and v["ink"] < 0.002:
                    continue
                steps[i] = {"text": c, "vis": v}
            elif c is not None or both_empty:
                why = []
                if v["missing_images"]:
                    why.append("%d image(s) not on the next page" % v["missing_images"])
                if v["lost"] > VIS_MED:
                    why.append("%.1f%% of the figure/graphic area changes" % (100 * v["lost"]))
                review.append({"pages": [i + 1, i + 2], "score": v["lost"],
                               "reason": ("text is contained in the next page but the visuals "
                                          "differ (%s); keep both unless the figure is only "
                                          "restyled" % ", ".join(why)) if c is not None else
                                         ("pages without text, visuals differ (%s)" % ", ".join(why))})
        elif c is not None and 0.7 <= c < 0.95 and tt[i] and tt[i] == tt[i + 1]:
            review.append({"pages": [i + 1, i + 2], "score": round(c, 3),
                           "reason": "same title, partial containment (%.2f); check manually" % c})
    runs = []
    i = 0
    while i < n - 1:
        if i in steps:
            k = i
            while k in steps:
                k += 1
            idx = list(range(i, k + 1))
            st = [steps[x] for x in range(i, k)]
            text_dup = all(nl[x] == nl[k] for x in idx)
            vis_dup = all(s["vis"] and s["vis"]["added"] == 0 and s["vis"]["lost_px"] == 0
                          for s in st)
            text_grows = len(nl[k]) > len(nl[i])
            vis_grows = any(s["vis"] and s["vis"]["added"] > 0 for s in st)
            all_textless = all(not nl[x] for x in idx)
            high = all(s["vis"] is not None and s["vis"]["level"] == "high" and
                       (s["text"] == 1.0 or (s["text"] is None and all_textless))
                       for s in st) and (text_grows or vis_grows or text_dup)
            if text_dup and vis_dup:
                reason = "exact duplicate pages"
            elif text_grows and vis_grows:
                reason = "incremental build: each page adds text and figure elements"
            elif text_grows or not text_dup:
                reason = "incremental build: each page adds lines to the previous"
            else:
                reason = "visual build: same text, each page adds figure/image elements"
            if not all_textless and any(not nl[x] for x in idx):
                reason += " (starts with a page without text)"
            pages = [x + 1 for x in idx]
            runs.append({
                "pages": pages, "keep": pages[-1], "remove": pages[:-1],
                "confidence": "high" if high else "medium",
                "reason": reason,
                "visual": [{"pages": [x + 1, x + 2],
                            **({k2: s["vis"][k2] for k2 in ("lost", "added", "missing_images")}
                               if s["vis"] else {"lost": None})}
                           for x, s in zip(range(i, k), st)],
            })
            i = k
        else:
            i += 1
    # text-less neighbours that were not a build but look alike: let a human look
    in_run = {p for r in runs for p in r["pages"]}
    for i in range(n - 1):
        if not nl[i] and not nl[i + 1] and not (i + 1 in in_run and i + 2 in in_run):
            if any(r["pages"] == [i + 1, i + 2] for r in review):
                continue
            d = img_diff(vis.doc, i, i + 1)
            if d < 0.03:
                review.append({"pages": [i + 1, i + 2], "score": round(d, 4),
                               "reason": "consecutive pages without text, image difference %.4f" % d})
    rem = sorted({p for r in runs for p in r["remove"]})
    return {"runs": runs, "review": review, "remove_suggested": rem, "page_count": n}


def cmd_detect(a):
    data = load_slides(a.slides)
    out = do_detect(data)
    outp = a.out or os.path.join(os.path.dirname(os.path.abspath(a.slides)), "candidates.json")
    with open(outp, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=1)
    print(json.dumps(out, ensure_ascii=False, indent=1))


# ---------------------------------------------------------------- verify
def parse_remove(s, n):
    res = set()
    if not s or not s.strip():
        return []
    for part in s.split(","):
        part = part.strip()
        if not part:
            continue
        try:
            if "-" in part:
                x, y = part.split("-", 1)
                x, y = int(x), int(y)
                if x > y:
                    raise ValueError
                rng = range(x, y + 1)
            else:
                rng = [int(part)]
        except ValueError:
            die("Invalid --remove expression: '%s'" % part)
        for p in rng:
            if p < 1 or p > n:
                die("Page out of range: %d (1-%d)" % (p, n))
            res.add(p)
    return sorted(res)


def line_in(l, kept_lines):
    if l in kept_lines:
        return True
    return len(l) >= 10 and any(k.startswith(l) for k in kept_lines)


def do_verify(data, rem, visual=True):
    P = data["pages"]
    n = len(P)
    if len(rem) >= n:
        die("Cannot remove all pages")
    kept = [p for p in P if p["page"] not in rem]
    kept_lines = set()
    kept_titles = set()
    for p in kept:
        kept_lines.update(p["norm_lines"])
        kept_titles.add(norm_line(p.get("title", "")))
    lost = []
    for p in P:
        if p["page"] in rem:
            miss = [l for l in p["norm_lines"] if not line_in(l, kept_lines)]
            if miss:
                lost.append({"page": p["page"], "lines": miss})
    missing_titles = []
    for p in P:
        t = norm_line(p.get("title", ""))
        if t and t not in kept_titles and t not in missing_titles:
            missing_titles.append(t)
    res = {"ok": not lost, "kept_count": len(kept), "removed_count": len(rem),
           "lost": lost, "titles_preserved": not missing_titles,
           "missing_titles": missing_titles}
    if not visual:
        return res
    # images: every picture on a removed page must appear on some kept page
    vis = Visuals(data["source"])
    remset = set(rem)
    kept_imgs = set()
    for q in range(1, n + 1):
        if q not in remset:
            kept_imgs |= vis.images(q - 1)
    lost_images = []
    for r in rem:
        miss = sorted(vis.images(r - 1) - kept_imgs)
        if miss:
            lost_images.append({"page": r, "images": len(miss)})
    # figures/shapes/highlights: a removed page must be visually contained in
    # the nearest kept page after it (a build) or before it (a duplicate)
    visual_lost = []
    for r in rem:
        nxt = next((q for q in range(r + 1, n + 1) if q not in remset), None)
        prv = next((q for q in range(r - 1, 0, -1) if q not in remset), None)
        best = None
        for q in (nxt, prv):
            if q is None:
                continue
            v = vis.compare(r - 1, q - 1)
            if v is None:
                continue
            if best is None or v["lost"] < best[1]["lost"]:
                best = (q, v)
            if v["level"] != "none" or (v["missing_images"] and v["lost"] <= VIS_MED):
                best = None
                break
        else:
            if best is None:
                visual_lost.append({"page": r, "against": None, "lost": None})
            else:
                visual_lost.append({"page": r, "against": best[0], "lost": best[1]["lost"]})
    res.update({"ok": not lost and not lost_images and not visual_lost,
                "lost_images": lost_images, "visual_lost": visual_lost})
    return res


def cmd_verify(a):
    data = load_slides(a.slides)
    rem = parse_remove(a.remove, len(data["pages"]))
    print(json.dumps(do_verify(data, rem, visual=not a.text_only), ensure_ascii=False, indent=1))


# ---------------------------------------------------------------- vdiff
def cmd_vdiff(a):
    vis = Visuals(a.input)
    n = vis.doc.page_count
    for p in (a.page_a, a.page_b):
        if p < 1 or p > n:
            die("Page out of range: %d (1-%d)" % (p, n))
    v = vis.compare(a.page_a - 1, a.page_b - 1)
    if v is None:
        die("Pages have different sizes; cannot compare")
    out = os.path.abspath(a.out or "vdiff_p%03d_p%03d.png" % (a.page_a, a.page_b))
    os.makedirs(os.path.dirname(out), exist_ok=True)
    vis.diff_png(a.page_a - 1, a.page_b - 1, out, a.width)
    v.update({"page_a": a.page_a, "page_b": a.page_b, "png": out,
              "a_contained_in_b": v["level"] != "none"})
    print(json.dumps(v, ensure_ascii=False, indent=1))


# ---------------------------------------------------------------- build
def do_build(src, out, rem_str=None, rem_list=None):
    src = os.path.abspath(src)
    out = os.path.abspath(out)
    if not os.path.isfile(src):
        die("PDF not found: " + src)
    if os.path.normcase(src) == os.path.normcase(out):
        die("Output must differ from input")
    doc = fitz.open(src)
    n = doc.page_count
    rem = rem_list if rem_list is not None else parse_remove(rem_str, n)
    if len(rem) >= n:
        die("Cannot remove all pages")
    keep = [i for i in range(n) if (i + 1) not in rem]
    os.makedirs(os.path.dirname(out), exist_ok=True)
    doc.select(keep)
    doc.save(out, garbage=3, deflate=True)
    return {"out": out, "page_count": len(keep), "removed": rem}


def cmd_build(a):
    print(json.dumps(do_build(a.input, a.output, rem_str=a.remove), ensure_ascii=False))


# ---------------------------------------------------------------- auto
def unique_path(path):
    if not os.path.exists(path):
        return path
    base, ext = os.path.splitext(path)
    k = 2
    while os.path.exists("%s_%d%s" % (base, k, ext)):
        k += 1
    return "%s_%d%s" % (base, k, ext)


def cmd_auto(a):
    src = os.path.abspath(a.input)
    if not os.path.isfile(src):
        die("Input not found: " + src)
    stem, ext = os.path.splitext(os.path.basename(src))
    ext = ext.lower()
    if ext not in (".pdf", ".pptx", ".ppt"):
        die("Input must be .pdf, .pptx or .ppt")
    if a.output:
        out = os.path.abspath(a.output)
        if os.path.normcase(out) == os.path.normcase(src):
            out = unique_path(os.path.join(os.path.dirname(src), stem + "_sifted.pdf"))
    else:
        out = unique_path(os.path.join(os.path.dirname(src), stem + "_sifted.pdf"))
    work = os.path.abspath(a.workdir) if a.workdir else \
        os.path.join(os.path.dirname(out), ".sift-work", stem)
    os.makedirs(work, exist_ok=True)

    source_pdf = os.path.join(work, "source.pdf")
    if ext == ".pdf":
        shutil.copyfile(src, source_pdf)
    else:
        do_to_pdf(src, source_pdf)

    sj, n = do_extract(source_pdf, work)
    data = load_slides(sj)
    cand = do_detect(data)
    with open(os.path.join(work, "candidates.json"), "w", encoding="utf-8") as f:
        json.dump(cand, f, ensure_ascii=False, indent=1)

    allowed = ("high", "medium") if a.include_medium else ("high",)
    rem = sorted({p for r in cand["runs"] if r["confidence"] in allowed for p in r["remove"]})
    restored = []
    while rem:
        v = do_verify(data, rem)
        if v["ok"]:
            break
        for item in v["lost"]:
            restored.append({"page": item["page"], "why": "text", "lines": item["lines"]})
        for item in v.get("lost_images", []):
            restored.append({"page": item["page"], "why": "image", "images": item["images"]})
        for item in v.get("visual_lost", []):
            restored.append({"page": item["page"], "why": "figure", "lost": item["lost"]})
        back = {r["page"] for r in restored}
        rem = [p for p in rem if p not in back]
    verify = do_verify(data, rem) if rem else {
        "ok": True, "kept_count": n, "removed_count": 0, "lost": [],
        "titles_preserved": True, "missing_titles": [], "lost_images": [], "visual_lost": []}
    res = do_build(source_pdf, out, rem_list=rem)
    report = {
        "input": src, "output": out, "workdir": work, "original_pages": n,
        "new_pages": res["page_count"], "removed": rem,
        "restored": restored, "verify": verify,
        "skipped_review": cand["review"],
        "skipped_medium": [r for r in cand["runs"] if r["confidence"] == "medium"
                           and not a.include_medium],
    }
    with open(os.path.join(work, "auto_report.json"), "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=1)
    print("SIFT: %d -> %d pages" % (n, res["page_count"]))
    print("Removed pages: %s" % (",".join(map(str, rem)) or "none"))
    if restored:
        print("Restored to protect content: %s" % ", ".join(
            "%d (%s)" % (r["page"], r["why"]) for r in restored))
    if report["skipped_medium"]:
        print("Medium-confidence runs skipped (use --include-medium): %s" %
              "; ".join("%s" % r["pages"] for r in report["skipped_medium"]))
    if cand["review"]:
        print("Needs manual review: %s" % "; ".join(str(r["pages"]) for r in cand["review"]))
    print("Output: " + out)
    print(json.dumps(report, ensure_ascii=False, indent=1))


# ---------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(
        prog="sift.py",
        description="SIFT: remove redundant incremental-build pages from slide decks.")
    ap.add_argument("--version", action="version", version="sift " + __version__)
    sp = ap.add_subparsers(dest="cmd", required=True)
    p = sp.add_parser("to-pdf", help="convert PPTX/PPT to PDF (PowerPoint on Windows, else LibreOffice)")
    p.add_argument("input"); p.add_argument("output"); p.set_defaults(f=cmd_to_pdf)
    p = sp.add_parser("extract", help="extract per-page text and thumbnails into WORKDIR/slides.json")
    p.add_argument("input"); p.add_argument("workdir")
    p.add_argument("--thumb-width", type=int, default=480); p.set_defaults(f=cmd_extract)
    p = sp.add_parser("detect", help="find redundant build runs from slides.json")
    p.add_argument("slides"); p.add_argument("--out"); p.set_defaults(f=cmd_detect)
    p = sp.add_parser("verify", help="check that removing pages loses no text, image or figure")
    p.add_argument("slides"); p.add_argument("--remove", default="", help='e.g. "3-5,9"')
    p.add_argument("--text-only", action="store_true", help="skip image and figure checks")
    p.set_defaults(f=cmd_verify)
    p = sp.add_parser("vdiff", help="visual diff of two pages: metrics + side-by-side PNG")
    p.add_argument("input"); p.add_argument("page_a", type=int); p.add_argument("page_b", type=int)
    p.add_argument("--out"); p.add_argument("--width", type=int, default=480)
    p.set_defaults(f=cmd_vdiff)
    p = sp.add_parser("build", help="write a PDF without the removed pages")
    p.add_argument("input"); p.add_argument("output")
    p.add_argument("--remove", default="", help='e.g. "3-5,9"'); p.set_defaults(f=cmd_build)
    p = sp.add_parser("auto", help="run the whole pipeline without Claude")
    p.add_argument("input"); p.add_argument("-o", "--output")
    p.add_argument("--include-medium", action="store_true",
                   help="also remove medium-confidence runs")
    p.add_argument("--workdir"); p.set_defaults(f=cmd_auto)
    a = ap.parse_args()
    a.f(a)


if __name__ == "__main__":
    main()
