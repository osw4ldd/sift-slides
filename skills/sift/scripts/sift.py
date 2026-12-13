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

__version__ = "1.2.0"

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
def _span_visible(span, pix, z):
    """False for text drawn in (almost) the colour behind it, such as Beamer's
    'transparent' covered items (pale grey on white): readers cannot see it."""
    if pix is None:
        return True
    c = span.get("color", 0)
    col = ((c >> 16) & 255, (c >> 8) & 255, c & 255)
    x0, y0, x1, y1 = span["bbox"]
    w, h, s = pix.width, pix.height, pix.samples
    idx = [3 * (y * w + x)
           for y in range(max(0, int(y0 * z)), min(h, int(y1 * z) + 1))
           for x in range(max(0, int(x0 * z)), min(w, int(x1 * z) + 1))]
    if not idx:
        return True
    bg = _dominant(s, idx)
    return max(abs(v - u) for v, u in zip(bg, col)) > INK_T


def page_lines(page, pix=None, z=1.0):
    """[(text, size, y0)] in reading order. With a render (pix at zoom z),
    spans that are invisible against their background are left out."""
    d = page.get_text("dict")
    res = []
    for b in d.get("blocks", []):
        if b.get("type") != 0:
            continue
        for ln in b.get("lines", []):
            spans = [s for s in ln.get("spans", []) if s.get("text", "").strip()
                     and _span_visible(s, pix, z)]
            txt = "".join(s["text"] for s in spans)
            txt = re.sub(r"\s+", " ", txt).strip()
            if not txt:
                continue
            size = max(s.get("size", 0) for s in spans)
            res.append((txt, size, ln["bbox"][1]))
    return res


def text_boxes(page, td=None):
    """Bounding boxes of all non-empty text lines (td: a cached get_text dict)."""
    res = []
    for b in (td or page.get_text("dict")).get("blocks", []):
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
    "full" marks pictures covering half the page or more (backgrounds, scanned
    pages); those are compared by pixels, not by digest.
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
                    "bbox": [round(x, 1) for x in bb],
                    "full": bb.width * bb.height >= FULL_IMAGE * r.width * r.height})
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
        zoom = thumb_width / page.rect.width
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
        L = page_lines(page, pix, zoom)
        lines = [t for t, _, _ in L]
        h = page.rect.height
        title = ""
        top = [x for x in L if x[2] <= h * 0.30]
        if top:
            title = max(top, key=lambda x: x[1])[0]
        elif lines:
            title = lines[0]
        norm = [x for x in (norm_line(t) for t in lines) if x]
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
# Visual containment: does page B still show every figure, picture, shape and
# highlight that page A shows?
#
# Both pages are rendered small in RGB (larger for scans). Text lines are
# masked out (text is checked separately and may re-flow). On A, ink (pixels
# unlike A's background) is split into connected objects; small neighbours
# (letters of a word) are grouped. Each object is looked up on B on its own:
# it may move as a block with the layout, but not on its own while its
# neighbours stay put (that is a moved highlight, not a re-flow), and one B
# object stands in for one A object only. Pixels not found on B are lost,
# except anti-aliased edges and seams a fraction of a pixel off, parts under a
# thin new stroke or a translucent new layer, and thin lines running under new
# ink. An object that loses more than 10%, loses a solid lump, or changes shape
# (its surroundings fill with its colour) is lost, however small it is.
# Embedded pictures are also matched by content hash. Thresholds were tuned on
# tests/visual_bench (labelled Beamer decks and simulated scans) and checked on
# held-out sets; run tests/visual_bench/score.py after changing any of them.
VIS_WIDTH = 256
VIS_WIDTH_SCAN = 640  # pages without a text layer: glyphs are pixels and need detail
INK_T = 48            # channel difference from the background that counts as ink
SPECK_MARGIN = 16     # scans: a component must have a pixel this far past INK_T
INK_FAINT = 16        # ... on pages with a text layer (no scan noise): pale fills count
MATCH_T = 32          # max channel difference for "the same colour" inside a shape
COMP_MIN = 3          # components smaller than this are noise
COMP_LOST = 0.10      # share of a component that may vanish before it counts as lost
COMP_LOST_PX = 3      # ... and it must lose at least this many pixels
COMP_LOST_SCAN = 0.14 # the same for small components on scans (noise flips up to ~11%)
THIN = 4              # an overdrawn stroke is at most this many pixels wide
SHIFT_NEAR = 4        # a unit may deviate this far (scaled) from the shift the others took
BIG = 80              # only components this large may find their own shift; smaller
                      # ones (glyphs, dots) may only follow a shift a big one took
VIS_HIGH = 0.005      # lost/ink at or below this: visually contained (high)
VIS_MED = 0.02        # lost/ink at or below this: visually contained (medium)
VIS_MIN_PX = 4        # this many lost pixels are always tolerated
FULL_IMAGE = 0.5      # pictures covering this share of the page are backgrounds/scans
CLUSTER_PX = 10       # a connected lump of this many lost pixels is lost content (scaled)
RESHAPE_PX = 6        # ... or this many band pixels filled at least 2 px deep (scaled)
RESHAPE = 0.15        # share of the band around a component that may fill with its
                      # colour on B before it counts as reshaped (circle -> square,
                      # a bar that grows: the old shape is lost)


def _dist(s, o, c):
    return max(abs(s[o] - c[0]), abs(s[o + 1] - c[1]), abs(s[o + 2] - c[2]))


def _dominant(s, idx):
    """Dominant colour among pixel offsets idx (quantized mode, then mean)."""
    q = Counter()
    for o in idx:
        q[(s[o] >> 4, s[o + 1] >> 4, s[o + 2] >> 4)] += 1
    if not q:
        return (255, 255, 255)
    bq = q.most_common(1)[0][0]
    tot = [0, 0, 0]
    m = 0
    for o in idx:
        if (s[o] >> 4, s[o + 1] >> 4, s[o + 2] >> 4) == bq:
            tot[0] += s[o]; tot[1] += s[o + 1]; tot[2] += s[o + 2]; m += 1
    return tuple(int(t / m) for t in tot)


class Visuals:
    """Lazy per-page renders, ink components and picture digests of one PDF."""

    def __init__(self, path, width=VIS_WIDTH):
        try:
            self.doc = fitz.open(path)
        except Exception as e:
            die("Cannot open source PDF for visual checks: %s" % e)
        self.width = width
        self._w = width           # width used for the current comparison
        self._scan = False        # both pages without text layer (scans)
        self._r = {}
        self._c = {}
        self._u = {}
        self._img = {}
        self._textless = {}
        self._td = {}

    def text_dict(self, i):
        if i not in self._td:
            self._td[i] = self.doc[i].get_text("dict")
        return self._td[i]

    def text_lines(self, i):
        """[(normalized text, (x0, y0, x1, y1) in render pixels)] of page i."""
        key = ("tl", i, self._w)
        if key not in self._u:
            page = self.doc[i]
            z = self._w / page.rect.width
            out = []
            for b in self.text_dict(i).get("blocks", []):
                if b.get("type") != 0:
                    continue
                for ln in b.get("lines", []):
                    t = norm_line("".join(sp.get("text", "") for sp in ln.get("spans", [])))
                    if t:
                        x0, y0, x1, y1 = ln["bbox"]
                        out.append((t, (x0 * z, y0 * z, x1 * z, y1 * z)))
            self._u[key] = out
        return self._u[key]

    def textless(self, i):
        if i not in self._textless:
            self._textless[i] = not text_boxes(self.doc[i], self.text_dict(i))
        return self._textless[i]

    def use_pair(self, i, j):
        """Pick the render width for comparing pages i and j."""
        self._scan = self.textless(i) and self.textless(j)
        self._w = max(self.width, VIS_WIDTH_SCAN) if self._scan else self.width

    def render(self, i):
        """(w, h, samples, text mask, background colour, ink mask)."""
        key = (i, self._w, self._scan)
        if key not in self._r:
            page = self.doc[i]
            z = self._w / page.rect.width
            pix = page.get_pixmap(matrix=fitz.Matrix(z, z), colorspace=fitz.csRGB, alpha=False)
            w, h, s = pix.width, pix.height, bytes(pix.samples)
            mask = bytearray(w * h)
            for x0, y0, x1, y1 in text_boxes(page, self.text_dict(i)):
                a0 = max(0, int(x0 * z) - 1)
                a1 = min(w, int(x1 * z) + 2)
                if a1 <= a0:
                    continue
                for y in range(max(0, int(y0 * z) - 1), min(h, int(y1 * z) + 2)):
                    mask[y * w + a0:y * w + a1] = b"\x01" * (a1 - a0)
            bg = _dominant(s, range(0, len(s), 3 * 5))     # every 5th pixel is plenty
            r0, g0, b0 = bg
            t = INK_T if self._scan else INK_FAINT
            ink = bytearray(w * h)
            for k in range(w * h):
                if not mask[k]:
                    o = 3 * k
                    d = max(abs(s[o] - r0), abs(s[o + 1] - g0), abs(s[o + 2] - b0))
                    if d > t:
                        ink[k] = 2 if d > INK_T else 1     # 1: pale ink only
            self._r[key] = (w, h, s, mask, bg, ink)
        return self._r[key]

    def components(self, i):
        """Connected ink components of page i: [(pixel indices, (x0, y0, x1, y1))]."""
        key = (i, self._w, self._scan)
        if key not in self._c:
            w, h, s, mask, bg, ink = self.render(i)
            # two layers: strong ink with its anti-aliased fringe, and pale
            # regions on their own (a watermark, a light panel), so a shape
            # that moves over a pale backdrop is still a shape of its own
            lay = bytearray(ink)
            for k in range(w * h):
                if ink[k] == 1:
                    y, x = divmod(k, w)
                    for n in (k - 1, k + 1, k - w, k + w):
                        if 0 <= n < w * h and ink[n] == 2 and abs(n % w - x) <= 1:
                            lay[k] = 2
                            break
            seen = bytearray(w * h)
            comps = []
            for start in range(w * h):
                if not ink[start] or seen[start]:
                    continue
                seen[start] = 1
                stack = [start]
                px = []
                x0, y0, x1, y1 = w, h, -1, -1
                while stack:
                    k = stack.pop()
                    px.append(k)
                    y, x = divmod(k, w)
                    if x < x0: x0 = x
                    if x > x1: x1 = x
                    if y < y0: y0 = y
                    if y > y1: y1 = y
                    for dy in (-1, 0, 1):
                        yy = y + dy
                        if yy < 0 or yy >= h:
                            continue
                        for dx in (-1, 0, 1):
                            xx = x + dx
                            if 0 <= xx < w:
                                n = yy * w + xx
                                if lay[n] == lay[start] and not seen[n]:
                                    seen[n] = 1
                                    stack.append(n)
                edge = x1 <= 1 or y1 <= 1 or x0 >= w - 2 or y0 >= h - 2
                if self._scan and not edge and len(px) >= COMP_MIN:
                    # scan noise on a shade that sits right at the ink threshold
                    # breaks it into specks; real content has a core well above it
                    r0, g0, b0 = bg
                    edge = all(max(abs(s[3 * k] - r0), abs(s[3 * k + 1] - g0),
                                   abs(s[3 * k + 2] - b0)) <= INK_T + SPECK_MARGIN
                               for k in px)
                if len(px) >= COMP_MIN and not edge:     # scanner borders are not content
                    comps.append((px, (x0, y0, x1, y1)))
            self._c[key] = comps
        return self._c[key]

    def units(self, i):
        """Matching units of page i: each big component on its own, and small
        components (glyphs, dots, tick marks) grouped with their neighbours,
        so a word or a row of dots moves as one block. [(pixels, bbox, comps)]"""
        key = (i, self._w, self._scan)
        if key in self._u:
            return self._u[key]
        comps = self.components(i)
        big = self._big()
        g = max(3, int(round(3 * self._w / float(VIS_WIDTH))))
        small = [c for c in comps if len(c[0]) < big]
        parent = list(range(len(small)))

        def find(x):
            while parent[x] != x:
                parent[x] = parent[parent[x]]
                x = parent[x]
            return x
        order = sorted(range(len(small)), key=lambda k: small[k][1][0])
        for oi, a in enumerate(order):
            ax0, ay0, ax1, ay1 = small[a][1]
            for b in order[oi + 1:]:
                bx0, by0, bx1, by1 = small[b][1]
                if bx0 > ax1 + g:
                    break
                if by0 <= ay1 + g and by1 >= ay0 - g:
                    parent[find(a)] = find(b)
        groups = {}
        for k in range(len(small)):
            groups.setdefault(find(k), []).append(small[k])
        units = [(c[0], c[1], [c]) for c in comps if len(c[0]) >= big]
        for members in groups.values():
            px = [k for c in members for k in c[0]]
            bb = (min(c[1][0] for c in members), min(c[1][1] for c in members),
                  max(c[1][2] for c in members), max(c[1][3] for c in members))
            units.append((px, bb, members))
        units.sort(key=lambda u: -len(u[0]))
        self._u[key] = units
        return units

    def _big(self):
        return BIG * (self._w / float(VIS_WIDTH)) ** 2

    def _px(self, n):
        """A length of n pixels at VIS_WIDTH, scaled to the current width."""
        return max(n, int(round(n * self._w / float(VIS_WIDTH))))

    def images(self, i):
        """Digests of the pictures on page i, without full-page backgrounds/scans."""
        if i not in self._img:
            self._img[i] = {im["digest"] for im in page_images(self.doc[i])
                            if not im.get("full")}
        return self._img[i]

    # -- matching
    def _found(self, a, b, w, h, k, dx, dy, bga, bgb, exact=False):
        """Is A's pixel k present on B at offset (dx, dy)?

        Allows 1 px of jitter (unless exact), and anti-aliasing: a thin stroke
        that lands half a pixel away is spread over two lighter pixels, so a
        pixel that is a blend of A's colour with the background (at least 35%
        of A's contrast, 50% with jitter; a faint edge on A may be solid on B)
        also counts on A's edges.
        """
        y, x = divmod(k, w)
        ao = 3 * k
        ar, ag, ab = a[ao], a[ao + 1], a[ao + 2]
        sa = max(abs(ar - bga[0]), abs(ag - bga[1]), abs(ab - bga[2]))
        # inside a shape colours must match; a pale fill must match closely
        # (a light grey box turning darker grey is a change, not a re-render)
        flat = MATCH_T if self._scan else min(MATCH_T, max(10, sa // 4))
        # the rim of a pale shape is a soft edge too
        edge_t = INK_T if self._scan else min(INK_T, max(INK_FAINT, 2 * flat))
        seen_p = seen_q = None
        # anti-aliasing slack only on A's edges; inside a shape colours must match
        edge = False
        nb4 = []
        for nx, ny in ((x - 1, y), (x + 1, y), (x, y - 1), (x, y + 1)):
            if 0 <= nx < w and 0 <= ny < h:
                no = 3 * (ny * w + nx)
                nb4.append((a[no], a[no + 1], a[no + 2]))
                if max(abs(ar - a[no]), abs(ag - a[no + 1]), abs(ab - a[no + 2])) > edge_t:
                    edge = True
            else:
                nb4.append(None)
        inner = None
        if edge and not exact:
            # the ink side of this edge pixel: its strongest neighbour
            st = -1
            for c in nb4:
                if c:
                    sc = max(abs(c[0] - bga[0]), abs(c[1] - bga[1]), abs(c[2] - bga[2]))
                    if sc > st and sc > INK_T:
                        st, inner = sc, c
        seams = []
        if edge:
            for p1, p2 in ((nb4[0], nb4[1]), (nb4[2], nb4[3])):
                if p1 and p2 and max(abs(p1[c] - p2[c]) for c in range(3)) > INK_T:
                    # only if A's pixel is itself a blend of the two sides (a seam),
                    # not a thin line of its own colour drawn across a picture
                    u = (p2[0] - p1[0], p2[1] - p1[1], p2[2] - p1[2])
                    v = (ar - p1[0], ag - p1[1], ab - p1[2])
                    t = (u[0] * v[0] + u[1] * v[1] + u[2] * v[2]) / float(
                        u[0] * u[0] + u[1] * u[1] + u[2] * u[2])
                    if -0.15 <= t <= 1.15 and max(abs(v[c] - t * u[c]) for c in range(3)) <= MATCH_T:
                        seams.append((p1, p2))
        x += dx
        y += dy
        for yy in (y, y - 1, y + 1):
            if yy < 0 or yy >= h:
                continue
            for xx in (x, x - 1, x + 1):
                if 0 <= xx < w:
                    centre = xx == x and yy == y
                    bo = 3 * (yy * w + xx)
                    br, bg_, bb = b[bo], b[bo + 1], b[bo + 2]
                    d = max(abs(ar - br), abs(ag - bg_), abs(ab - bb))
                    if inner and max(abs(br - inner[0]), abs(bg_ - inner[1]),
                                     abs(bb - inner[2])) <= MATCH_T:
                        return True           # the edge is here, a fraction of a pixel off
                    if exact and not centre:
                        if d <= MATCH_T:      # small things: a neighbour only if it is
                            return True       # exactly the same colour (scan jitter)
                        continue
                    if d <= (INK_T if edge else flat):
                        return True
                    if edge and d <= (3 if exact else 2) * INK_T and sa > INK_T:
                        # a lighter or darker blend of A's colour with the background
                        da = (ar - bga[0], ag - bga[1], ab - bga[2])
                        db = (br - bgb[0], bg_ - bgb[1], bb - bgb[2])
                        t = (da[0] * db[0] + da[1] * db[1] + da[2] * db[2]) / float(
                            da[0] * da[0] + da[1] * da[1] + da[2] * da[2])
                        nb = (db[0] * db[0] + db[1] * db[1] + db[2] * db[2]) ** 0.5
                        cos = t * (da[0] * da[0] + da[1] * da[1] + da[2] * da[2]) ** 0.5 / nb \
                            if nb else 0.0
                        if t >= (0.35 if exact else 0.5) and \
                                cos >= (0.9 if self._scan else 0.98) and \
                                max(abs(q - t * p) for p, q in zip(da, db)) <= \
                                (INK_T if self._scan else MATCH_T):  # JPEG smears colour
                            return True
                    if seams:
                        # the seam may fall exactly between two pixels on B: then
                        # both of its sides show up pure in the neighbourhood
                        for n_, (p1, p2) in enumerate(seams):
                            if max(abs(br - p1[0]), abs(bg_ - p1[1]), abs(bb - p1[2])) <= MATCH_T:
                                seen_p = (seen_p or set()) | {n_}
                            if max(abs(br - p2[0]), abs(bg_ - p2[1]), abs(bb - p2[2])) <= MATCH_T:
                                seen_q = (seen_q or set()) | {n_}
                        if seen_p and seen_q and seen_p & seen_q:
                            return True
                    if edge and d <= 3 * INK_T:
                        # a seam between two inks lands a fraction of a pixel away:
                        # any blend of the colours on either side of it is the seam
                        for (p1, p2) in seams:
                            P, Q = p1, p2
                            u = (Q[0] - P[0], Q[1] - P[1], Q[2] - P[2])
                            uu = float(u[0] * u[0] + u[1] * u[1] + u[2] * u[2])
                            v = (br - P[0], bg_ - P[1], bb - P[2])
                            t = (v[0] * u[0] + v[1] * u[1] + v[2] * u[2]) / uu
                            # a real mix of both sides: one side alone means the
                            # other side (a ring, a line) is gone
                            if 0.1 <= t <= 0.9 and max(abs(v[c] - t * u[c]) for c in range(3)) \
                                    <= (INK_T if self._scan else MATCH_T):
                                return True
        return False

    def _thin_stroke(self, b, w, h, bg, q):
        """Is B's pixel q part of a thin stroke (arrow, curve, outline) drawn as ink?"""
        bo = 3 * q
        col = (b[bo], b[bo + 1], b[bo + 2])
        if _dist(b, bo, bg) <= INK_T:
            return False
        y, x = divmod(q, w)
        for sx, sy in ((1, 0), (0, 1), (1, 1), (1, -1)):
            run = 1
            for sgn in (1, -1):
                for t in range(1, THIN + 1):
                    xx, yy = x + sgn * sx * t, y + sgn * sy * t
                    if not (0 <= xx < w and 0 <= yy < h):
                        break
                    if _dist(b, 3 * (yy * w + xx), col) > INK_T:
                        break
                    run += 1
            if run <= THIN:
                return True
        return False

    @staticmethod
    def _largest_cluster(pixels, w):
        """Size of the largest 8-connected cluster among pixel indices."""
        left = set(pixels)
        best = 0
        while left:
            stack = [left.pop()]
            n = 0
            while stack:
                k = stack.pop()
                n += 1
                y, x = divmod(k, w)
                for dy in (-1, 0, 1):
                    for dx in (-1, 0, 1):
                        q = (y + dy) * w + x + dx
                        if q in left:
                            left.discard(q)
                            stack.append(q)
            best = max(best, n)
        return best

    def _overlay_palette(self, i, j):
        """Colours of ink that is new on B (background on A): candidate
        translucent layers, e.g. a second Venn circle."""
        key = ("pal", i, j, self._w)
        if key not in self._u:
            w, h, a, ma, bga, inka = self.render(i)
            _, _, b, mb, _, inkb = self.render(j)
            q = Counter()
            for k in range(0, w * h, 2):
                if inkb[k] and not inka[k] and not ma[k] and not mb[k] and \
                        _dist(a, 3 * k, bga) <= INK_T // 2:
                    q[(b[3 * k] >> 3, b[3 * k + 1] >> 3, b[3 * k + 2] >> 3)] += 1
            self._u[key] = [tuple((c << 3) + 4 for c in col)
                            for col, n in q.most_common(8) if n >= 6]
        return self._u[key]

    def _tinted(self, i, j, k, q):
        """Is A's pixel still visible on B under a translucent new layer?
        Alpha compositing: over the background the layer shows as X; over A it
        shows as X + s * (A - background), with s = 1 - opacity."""
        _, _, a, _, bga, _ = self.render(i)
        _, _, b, _, _, _ = self.render(j)
        u = (a[3 * k] - bga[0], a[3 * k + 1] - bga[1], a[3 * k + 2] - bga[2])
        uu = float(u[0] * u[0] + u[1] * u[1] + u[2] * u[2])
        if uu < INK_T * INK_T:
            return False
        for X in self._overlay_palette(i, j):
            v = (b[3 * q] - X[0], b[3 * q + 1] - X[1], b[3 * q + 2] - X[2])
            t = (v[0] * u[0] + v[1] * u[1] + v[2] * u[2]) / uu
            if 0.15 <= t <= 0.95 and max(abs(v[c] - t * u[c]) for c in range(3)) <= MATCH_T:
                return True
        return False

    def _covered(self, i, j, k, q):
        """A's pixel k is hidden at B's pixel q by an overlay: a thin new stroke
        drawn over it (arrow over a photo), A's own thin line running under
        new ink (an axis under a new bar), or a pale backdrop under a new
        solid shape (a circle drawn on a watermark)."""
        w, h, a, _, bga, inka = self.render(i)
        _, _, b, _, bgb, inkb = self.render(j)
        if not inkb[q]:
            return False        # erased, not covered
        if inka[k] == 1 and inkb[q] == 2 and \
                _dist(a, 3 * k, (b[3 * q], b[3 * q + 1], b[3 * q + 2])) > INK_T:
            return True         # a pale backdrop (watermark, panel) under a new solid shape
        # the covering ink must be new: not just what already surrounded the
        # pixel on A (a red ring removed from a photo leaves the photo, not cover)
        y, x = divmod(k, w)
        d = self._px(2)
        for nx, ny in ((x - d, y), (x + d, y), (x, y - d), (x, y + d)):
            if 0 <= nx < w and 0 <= ny < h and _dist(a, 3 * (ny * w + nx),
                                                     (b[3 * q], b[3 * q + 1], b[3 * q + 2])) <= INK_T:
                return False
        return self._thin_stroke(b, w, h, bgb, q) or self._thin_stroke(a, w, h, bga, k)

    def _match(self, i, j, comp, off, sample=None, exact=False, cover=False):
        """(found, skipped, lost pixel list) for one component at offset off.
        With cover, pixels hidden under an overlay count as found."""
        w, h, a, _, bga, _ = self.render(i)
        _, _, b, mb, bgb, _ = self.render(j)
        px = comp[0] if sample is None else comp[0][::sample]
        dx, dy = off
        found = skipped = 0
        lost = []
        cov = []
        for k in px:
            y, x = divmod(k, w)
            xx, yy = x + dx, y + dy
            if not (0 <= xx < w and 0 <= yy < h):
                lost.append(k)
                continue
            q = yy * w + xx
            if mb[q]:
                skipped += 1          # covered by text on B: text is checked separately
                continue
            ao, bo = 3 * k, 3 * q
            if a[ao] == b[bo] and a[ao + 1] == b[bo + 1] and a[ao + 2] == b[bo + 2]:
                found += 1            # unchanged pixel: the common case
                continue
            if self._found(a, b, w, h, k, dx, dy, bga, bgb, exact) or \
                    self._tinted(i, j, k, yy * w + xx):
                found += 1
            elif cover and self._covered(i, j, k, yy * w + xx):
                cov.append(k)
            else:
                lost.append(k)
        if len(cov) > 0.4 * len(px):
            lost.extend(cov)        # mostly "under" other ink: that is not where it is
        else:
            found += len(cov)
        return found, skipped, lost

    def _reshaped(self, i, j, comp, off):
        """Band pixels a few px outside the component (background on A, with a
        real edge) that B fills with the component's own colour.
        Returns (absorbed, band size, absorbed also 2 px further out)."""
        w, h, a, ma, _, inka = self.render(i)
        _, _, b, mb, bgb, inkb = self.render(j)
        dx, dy = off
        d = self._px(3)      # clear of edge blur and resampling (pictures placed at
        # fractional positions grow by 1-2 px)
        band = {}
        for k in comp[0]:
            y, x = divmod(k, w)
            for sx, sy in ((1, 0), (-1, 0), (0, 1), (0, -1)):
                xx, yy = x + sx * d, y + sy * d
                if 0 <= xx < w and 0 <= yy < h:
                    n = yy * w + xx
                    if not inka[n] and not ma[n] and n not in band and \
                            _dist(a, 3 * n, (a[3 * k], a[3 * k + 1], a[3 * k + 2])) > INK_T:
                        band[n] = (k, sx, sy)   # a real edge on A (not a soft gradient)

        def filled(k, xx, yy):
            if not (0 <= xx < w and 0 <= yy < h):
                return False
            q = yy * w + xx
            return inkb[q] and max(abs(a[3 * k] - b[3 * q]), abs(a[3 * k + 1] - b[3 * q + 1]),
                                   abs(a[3 * k + 2] - b[3 * q + 2])) <= INK_T \
                and not self._thin_stroke(b, w, h, bgb, q)
        absorbed = total = deep = 0
        for n, (k, sx, sy) in band.items():
            y, x = divmod(n, w)
            xx, yy = x + dx, y + dy
            if not (0 <= xx < w and 0 <= yy < h) or mb[yy * w + xx]:
                continue
            total += 1
            if filled(k, xx, yy):
                absorbed += 1
                if filled(k, xx + 2 * sx, yy + 2 * sy):
                    deep += 1
        return absorbed, total, deep

    def _refine(self, i, j, unit, off, sample):
        """Fine-tune a shift by +-1 px to the exact best colour match, never at
        the cost of matched pixels. Smooth pictures match loosely a pixel off;
        edges must line up."""
        w, h, a, _, _, _ = self.render(i)
        _, _, b, mb, _, _ = self.render(j)
        px = unit[0][::sample]

        def cost(o):
            dx, dy = o
            c = n = 0
            for k in px:
                y, x = divmod(k, w)
                xx, yy = x + dx, y + dy
                if not (0 <= xx < w and 0 <= yy < h):
                    c += 255
                    n += 1
                    continue
                q = yy * w + xx
                if mb[q]:
                    continue
                c += max(abs(a[3 * k] - b[3 * q]), abs(a[3 * k + 1] - b[3 * q + 1]),
                         abs(a[3 * k + 2] - b[3 * q + 2]))
                n += 1
            return c / float(n) if n else 0.0
        base = self._match(i, j, unit, off, sample)[0]
        best = (cost(off), off)
        for ddx in (-1, 0, 1):
            for ddy in (-1, 0, 1):
                if ddx or ddy:
                    o = (off[0] + ddx, off[1] + ddy)
                    c = cost(o)
                    if c < best[0] - 0.5 and self._match(i, j, unit, o, sample)[0] >= base:
                        best = (c, o)
        return best[1]

    def _grid_search(self, i, j, unit, centre):
        """Coarse search (+-25% of the width) with a small sample and early
        rejection, then a fine look around the best few. [(score, offset)]"""
        w, h, a, _, bga, _ = self.render(i)
        _, _, b, mb, bgb, _ = self.render(j)
        lim = max(8, w // 4)
        step = self._px(3)
        px = unit[0][::max(1, len(unit[0]) // 24)]
        allowed = max(1, len(px) // 5)          # more misses than this: < 0.8, skip
        coarse = []
        for dy in range(-lim, lim + 1, step):
            for dx in range(-lim, lim + 1, step):
                ox, oy = centre[0] + dx, centre[1] + dy
                miss = 0
                for k in px:
                    y, x = divmod(k, w)
                    xx, yy = x + ox, y + oy
                    if not (0 <= xx < w and 0 <= yy < h):
                        miss += 1
                    else:
                        ao, bo = 3 * k, 3 * (yy * w + xx)
                        if max(abs(a[ao] - b[bo]), abs(a[ao + 1] - b[bo + 1]),
                               abs(a[ao + 2] - b[bo + 2])) > INK_T and \
                                not self._found(a, b, w, h, k, ox, oy, bga, bgb):
                            miss += 1
                    if miss > allowed:
                        break
                if miss <= allowed:
                    coarse.append((1.0 - miss / float(len(px)), (ox, oy)))
        coarse.sort(reverse=True)
        out = []
        sample = max(1, len(unit[0]) // 200)
        for _, off in coarse[:3]:
            fine = []
            for ddy in range(-step + 1, step):
                for ddx in range(-step + 1, step):
                    o = (off[0] + ddx, off[1] + ddy)
                    f, sk, ls = self._match(i, j, unit, o, sample, cover=True)
                    if f + len(ls):
                        fine.append((f / float(f + len(ls)), o))
            if fine:
                out.append(max(fine))
        return out

    def _offsets(self, i, j, comp, learned):
        """Candidate block shifts for a component: none, shifts other components
        took, and shifts that line up a corner with a component of B."""
        w = self.render(i)[0]
        x0, y0, x1, y1 = comp[1]
        cw, ch = x1 - x0, y1 - y0
        lim = max(8, w // 4)
        cand = [(0, 0)] + [o for o in learned if o != (0, 0)]
        if len(comp[0]) < self._big():
            return cand
        for _, (u0, v0, u1, v1), _ in self.units(j):
            if u1 - u0 + 2 < cw * 0.9 or v1 - v0 + 2 < ch * 0.9:
                continue
            for o in ((u0 - x0, v0 - y0), (u1 - x1, v0 - y0), (u0 - x0, v1 - y1),
                      (u1 - x1, v1 - y1)):
                if abs(o[0]) <= lim and abs(o[1]) <= lim and o not in cand:
                    cand.append(o)
        return cand[:40]

    def compare(self, i, j, detail=False):
        """Visual containment of page i in page j (0-based). None if sizes differ."""
        if not detail:
            self.use_pair(i, j)
        wa, ha, a, ma, bga, inka = self.render(i)
        wb, hb, b, mb, bgb, inkb = self.render(j)
        if (wa, ha) != (wb, hb):
            return None
        ink = lost_px = covered_px = 0
        lost_comps = []
        learned = []
        lost_map, cover_map = [], []
        near = self._px(SHIFT_NEAR)
        units = self.units(i)
        # units that are still exactly where they were claim their place on B
        # first, so a unit that moved cannot take the place of an unmoved copy
        stay = []
        for unit in units:
            f, sk, ls = self._match(i, j, unit, (0, 0), max(1, len(unit[0]) // 200), cover=True)
            stay.append(f + len(ls) > 0 and f >= 0.98 * (f + len(ls)))
        units = [u for u, st in zip(units, stay) if st] + [u for u, st in zip(units, stay) if not st]
        # 1. where did each unit go? (its own block shift)
        plan = []           # [unit, shift, score, moved on its own]
        claimed = []        # where on B units already landed: one A thing per B thing

        def strong(unit):
            return any(inka[k] == 2 for k in unit[0])

        def taken(unit, o):
            x0, y0, x1, y1 = unit[1]
            box = (x0 + o[0], y0 + o[1], x1 + o[0], y1 + o[1])
            area = float((x1 - x0 + 1) * (y1 - y0 + 1))
            lay = strong(unit)      # a shape over a pale backdrop competes with shapes only
            for c in claimed:
                if c[4] != lay:
                    continue
                ix = min(box[2], c[2]) - max(box[0], c[0]) + 1
                iy = min(box[3], c[3]) - max(box[1], c[1]) + 1
                if ix > 0 and iy > 0 and ix * iy > 0.5 * area:
                    return True
            return False
        for unit in units:
            usize = len(unit[0])
            sample = max(1, usize // 200)
            best = None
            anchors = [(0, 0)] + learned
            novel = []
            for off in self._offsets(i, j, unit, learned):
                f, sk, ls = self._match(i, j, unit, off, sample, cover=True)
                if off != (0, 0) and sk > f + len(ls):
                    continue        # mostly hidden under B's text: not evidence
                score = f / float(f + len(ls)) if f + len(ls) else 0.0
                if taken(unit, off):
                    continue
                if any(abs(off[0] - o[0]) <= near and abs(off[1] - o[1]) <= near
                       for o in anchors):
                    if best is None or score > best[0]:
                        best = (score, off)
                else:
                    novel.append((score, off))
                if best and best[0] >= 0.995:
                    break
            if (best is None or best[0] < 0.98) and usize >= 2 * self._big() and \
                    not any(sc >= 0.98 for sc, _ in novel):
                # it merged with something on B (a shape over a watermark) so no
                # outline lines up: look for it on a coarse grid
                novel.extend(g for g in self._grid_search(i, j, unit, best[1] if best else (0, 0))
                             if not taken(unit, g[1]))
            own = False
            # a unit may move on its own only to a place where it fits perfectly
            if (best is None or best[0] < 0.98) and novel:
                novel.sort(reverse=True)
                top = novel[0]
                if top[0] >= 0.98:
                    # identical copies on B (two equal circles): any one will do,
                    # take the nearest; the neighbour and reshape checks below
                    # still catch a bar that only "fits" inside a taller bar
                    perfect = [(abs(o[0]) + abs(o[1]), o, sc) for sc, o in novel if sc >= 0.98]
                    _, o, sc = min(perfect)
                    best, own = (sc, o), True
            if best is None:
                best = (0.0, (0, 0))
            if not own and best[0] < 0.98:
                # it does not fit near the shared shift: judge it exactly there, do
                # not let it drift onto a neighbour's edge (an underline is not the
                # bottom of the box above it)
                exact_anchor = []
                for o in anchors:
                    if taken(unit, o):
                        continue
                    f, sk, ls = self._match(i, j, unit, o, sample, cover=True)
                    exact_anchor.append((f / float(f + len(ls)) if f + len(ls) else 0.0, o))
                best = max(exact_anchor) if exact_anchor else (0.0, (0, 0))
                off = best[1]
            else:
                off = self._refine(i, j, unit, best[1], sample)
            plan.append([unit, off, best[0], own])
            if best[0] >= 0.9:
                x0, y0, x1, y1 = unit[1]
                claimed.append((x0 + off[0], y0 + off[1], x1 + off[0], y1 + off[1], strong(unit)))
            if off != (0, 0) and usize >= self._big() and best[0] >= 0.98 and off not in learned:
                learned.append(off)
        # 2. a unit that moved while a neighbour stayed (or moved elsewhere) changed
        # place on the slide: a highlight that moved to the next row, two colours
        # that swapped. Layout re-flow moves neighbours together.
        reach = self._px(24)
        lines_b = {}
        for t, bb in self.text_lines(j):
            lines_b.setdefault(t, []).append(bb)
        for e in plan:
            if not e[3]:
                continue
            x0, y0, x1, y1 = e[0][1]
            # text on or right next to it that stayed where it was (a highlight
            # behind a bullet); titles further away are page layout, not neighbours
            tr = self._px(8)
            for t, (u0, v0, u1, v1) in self.text_lines(i):
                if u0 > x1 + tr or u1 < x0 - tr or v0 > y1 + tr or v1 < y0 - tr:
                    continue
                moves = [(bb[0] - u0, bb[1] - v0) for bb in lines_b.get(t, [])]
                if moves and not any(abs(mx - e[1][0]) <= near and abs(my - e[1][1]) <= near
                                     for mx, my in moves):
                    e[1] = (0, 0)
                    e[3] = "moved"
                    break
            if e[3] == "moved":
                continue
            for o in plan:
                if o is e or o[2] < 0.9:
                    continue
                if not strong(o[0]):
                    continue         # a pale backdrop does not pin what is drawn on it
                u0, v0, u1, v1 = o[0][1]
                if u0 > x1 + reach or u1 < x0 - reach or v0 > y1 + reach or v1 < y0 - reach:
                    continue
                if abs(o[1][0] - e[1][0]) > near or abs(o[1][1] - e[1][1]) > near:
                    e[1] = (0, 0)    # judge it where it was: it is not there any more
                    e[3] = "moved"
                    break
        # 3. what of each component is not on B at its unit's shift?
        for unit, off, _, own in plan:
            for comp in unit[2]:
                size = len(comp[0])
                # small things (glyphs, dots) must match exactly once their group is
                # aligned: with 1 px of slack a "2" passes for a "5"
                exact = size < self._big()
                f, sk, ls = self._match(i, j, comp, off, exact=exact)
                if exact and ls and own != "moved":
                    # glyphs of one word rasterise up to a pixel apart: let a small
                    # component settle within +-1 px of its group, as a whole
                    for ddx in (0, -1, 1):
                        for ddy in (0, -1, 1):
                            if ddx or ddy:
                                r = self._match(i, j, comp, (off[0] + ddx, off[1] + ddy),
                                                exact=True)
                                if len(r[2]) < len(ls):
                                    f, sk, ls = r
                ink += size - sk
                # overlays (thin strokes over it, or its thin lines under new ink) are not loss
                res, cov = [], []
                for k in ls:
                    y, x = divmod(k, wa)
                    xx, yy = x + off[0], y + off[1]
                    if 0 <= xx < wa and 0 <= yy < ha and self._covered(i, j, k, yy * wb + xx):
                        cov.append(k)
                    else:
                        res.append(k)
                if len(cov) > 0.4 * size:          # not an overlay: the thing was replaced
                    res, cov = ls, []
                covered_px += len(cov)
                lost_px += len(res)
                if self._scan and size < self._big():
                    gone = len(res) >= self._px(2) and len(res) > COMP_LOST_SCAN * size
                else:
                    gone = len(res) >= self._px(COMP_LOST_PX) and len(res) > COMP_LOST * size
                    # a solid piece missing from a big component (an arrow joined to
                    # boxes) is lost even when it is a small share of the whole
                    lump = max(self._px(CLUSTER_PX), 0.01 * size)
                    if not gone and len(res) >= lump:
                        gone = self._largest_cluster(res, wa) >= lump
                reshaped = False
                if not gone and size >= 2 * COMP_MIN:
                    # sub-pixel shifts blur one side by a pixel: take the best of +-1 px
                    reshaped = True
                    for ddx in (0, -1, 1):
                        for ddy in (0, -1, 1):
                            ab, tot, deep = self._reshaped(i, j, comp, (off[0] + ddx, off[1] + ddy))
                            if not ((ab >= COMP_LOST_PX and ab > RESHAPE * tot) or
                                    deep >= self._px(RESHAPE_PX)):
                                reshaped = False
                                break
                        if not reshaped:
                            break
                if gone or reshaped:
                    x0, y0, x1, y1 = comp[1]
                    lost_comps.append({"bbox": [x0, y0, x1, y1], "size": size, "lost": len(res),
                                       "reshaped": reshaped, "moved": own == "moved"})
                if detail:
                    lost_map.extend(res)
                    cover_map.extend(cov)
        n = float(wa * ha)
        frac = lost_px / ink if ink else 0.0
        missing = sorted(self.images(i) - self.images(j))
        added = sum(1 for k in range(wa * ha) if inkb[k] and not inka[k] and not ma[k])
        if missing or lost_comps:
            level = "none"
        elif lost_px <= max(VIS_HIGH * ink, VIS_MIN_PX):
            level = "high"
        elif lost_px <= max(VIS_MED * ink, VIS_MIN_PX):
            level = "medium"
        else:
            level = "none"
        res = {
            "ink": round(ink / n, 4), "lost": round(frac, 4), "lost_px": lost_px,
            "lost_components": len(lost_comps), "covered_px": covered_px,
            "added": round(added / n, 4), "missing_images": len(missing), "level": level,
            "scan": self._scan, "identical": a == b,
        }
        if detail:
            res["_maps"] = (lost_map, cover_map)
            res["_lost_comps"] = lost_comps
        return res

    def diff_png(self, i, j, out, width=480):
        """Side-by-side render of page i, page j and a change map (in A's layout).

        Change map: red = shown on A and not found on B (lost if A is removed),
        orange = hidden on B under a thin new stroke, grey = found on B,
        green = new ink on B, pale blue = text area (text is checked separately).
        """
        saved = (self._w, self._r, self._c, self._u)
        self._w, self._r, self._c, self._u = width, {}, {}, {}
        try:
            v = self.compare(i, j, detail=True)
            if v is None:
                die("Pages have different sizes; cannot diff")
            wa, ha, a, ma, bg, inka = self.render(i)
            _, _, b, mb, bgb, inkb = self.render(j)
        finally:
            self._w, self._r, self._c, self._u = saved
        lost_map, cover_map = v["_maps"]
        dm = bytearray(b"\xff" * (wa * ha * 3))
        for k in range(wa * ha):
            o = 3 * k
            if ma[k] or mb[k]:
                dm[o:o + 3] = b"\xeb\xf0\xfc"
            elif inkb[k] and not inka[k]:
                dm[o:o + 3] = bytes((30, 170, 60))
            elif inka[k]:
                dm[o:o + 3] = bytes((160, 160, 160))
        for k in cover_map:
            dm[3 * k:3 * k + 3] = bytes((245, 150, 30))
        for k in lost_map:
            dm[3 * k:3 * k + 3] = bytes((220, 30, 30))
        # frame each lost component so small losses are easy to spot
        for c in v["_lost_comps"]:
            x0, y0, x1, y1 = c["bbox"]
            x0, y0, x1, y1 = max(0, x0 - 3), max(0, y0 - 3), min(wa - 1, x1 + 3), min(ha - 1, y1 + 3)
            for x in range(x0, x1 + 1):
                for y in (y0, y1):
                    dm[3 * (y * wa + x):3 * (y * wa + x) + 3] = bytes((220, 30, 30))
            for y in range(y0, y1 + 1):
                for x in (x0, x1):
                    dm[3 * (y * wa + x):3 * (y * wa + x) + 3] = bytes((220, 30, 30))
        gap = 8
        W = wa * 3 + gap * 2
        canvas = bytearray(b"\x40" * (W * ha * 3))
        for y in range(ha):
            row = y * W * 3
            src = y * wa * 3
            for col, buf in enumerate((a, b, dm)):
                x = col * (wa + gap) * 3
                canvas[row + x:row + x + wa * 3] = buf[src:src + wa * 3]
        fitz.Pixmap(fitz.csRGB, W, ha, bytes(canvas), 0).save(out)
        v.pop("_maps", None)
        v.pop("_lost_comps", None)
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
                if v["lost_components"]:
                    why.append("%d figure element(s) missing, moved or reshaped on the next page"
                               % v["lost_components"])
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
            vis_dup = all(s["vis"] and s["vis"].get("identical") for s in st)
            text_grows = len(nl[k]) > len(nl[i])
            vis_grows = any(s["vis"] and s["vis"]["added"] > 0 for s in st)
            all_textless = all(not nl[x] for x in idx)
            # scans (no text layer): glyph-level changes are close to the noise
            # floor, so a person or the analyzer confirms them: never high
            high = all(s["vis"] is not None and s["vis"]["level"] == "high" and
                       not s["vis"].get("scan") and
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
        tr = norm_line(P[r - 1].get("title", ""))
        for q in (nxt, prv):
            if q is None:
                continue
            tq = norm_line(P[q - 1].get("title", ""))
            if tr and tq and tr != tq:
                continue        # another slide's picture does not stand in for this one
            v = vis.compare(r - 1, q - 1)
            if v is None:
                continue
            if best is None or v["lost"] < best[1]["lost"]:
                best = (q, v)
            if v["level"] != "none":
                best = None
                break
        else:
            if best is None:
                visual_lost.append({"page": r, "against": None, "lost": None,
                                    "lost_components": None})
            else:
                visual_lost.append({"page": r, "against": best[0], "lost": best[1]["lost"],
                                    "lost_components": best[1].get("lost_components")})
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
