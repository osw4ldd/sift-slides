#!/usr/bin/env python3
"""SIFT - Slide Incremental-Frame Trimmer.

Finds and removes redundant incremental-build pages (bullet-by-bullet reveals,
exact duplicates) from slide decks, keeps the complete final page of each
build, checks that nothing is lost, and exports a clean PDF.

Usage:
  sift.py to-pdf  <input.pptx|ppt> <output.pdf>
  sift.py extract <input.pdf> <workdir> [--thumb-width 480]
  sift.py detect  <workdir>/slides.json [--out candidates.json]
  sift.py verify  <workdir>/slides.json --remove "3-5,9"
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

__version__ = "1.0.0"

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
            "image_count": len(page.get_images(full=True)), "thumb": rel,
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


def do_detect(data):
    P = data["pages"]
    n = len(P)
    nl = [p["norm_lines"] for p in P]
    tt = [norm_line(p.get("title", "")) for p in P]

    def titles_ok(i, j):
        return tt[i] == tt[j] or not tt[i] or not tt[j]

    steps = {}  # i -> containment for step i -> i+1
    review = []
    for i in range(n - 1):
        c = containment(nl[i], nl[i + 1])
        if c is not None and c >= 0.95 and len(nl[i + 1]) >= len(nl[i]) and titles_ok(i, i + 1):
            steps[i] = c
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
            high = all(steps[x] == 1.0 for x in range(i, k)) and (
                len(nl[k]) > len(nl[i]) or all(nl[x] == nl[k] for x in idx))
            dup = all(nl[x] == nl[k] for x in idx)
            pages = [x + 1 for x in idx]
            runs.append({
                "pages": pages, "keep": pages[-1], "remove": pages[:-1],
                "confidence": "high" if high else "medium",
                "reason": "exact duplicate pages" if dup else
                          "incremental build: each page adds lines to the previous",
            })
            i = k
        else:
            i += 1
    # pages without text: compare rendered thumbnails
    if any(not nl[i] for i in range(n)):
        try:
            doc = fitz.open(data["source"])
        except Exception as e:
            die("Cannot open source PDF: %s" % e)
        for i in range(n - 1):
            if not nl[i] and not nl[i + 1]:
                d = img_diff(doc, i, i + 1)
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


def do_verify(data, rem):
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
    return {"ok": not lost, "kept_count": len(kept), "removed_count": len(rem),
            "lost": lost, "titles_preserved": not missing_titles,
            "missing_titles": missing_titles}


def cmd_verify(a):
    data = load_slides(a.slides)
    rem = parse_remove(a.remove, len(data["pages"]))
    print(json.dumps(do_verify(data, rem), ensure_ascii=False, indent=1))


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
            restored.append({"page": item["page"], "lines": item["lines"]})
            if item["page"] in rem:
                rem.remove(item["page"])
    verify = do_verify(data, rem) if rem else {
        "ok": True, "kept_count": n, "removed_count": 0, "lost": [],
        "titles_preserved": True, "missing_titles": []}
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
        print("Restored to protect content: %s" % ",".join(str(r["page"]) for r in restored))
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
    p = sp.add_parser("verify", help="check that removing pages loses no content")
    p.add_argument("slides"); p.add_argument("--remove", default="", help='e.g. "3-5,9"')
    p.set_defaults(f=cmd_verify)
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
