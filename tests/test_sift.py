import json
import os
import subprocess
import sys
import tempfile
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
SIFT = os.path.join(ROOT, "skills", "sift", "scripts", "sift.py")
DEMO_PDF = os.path.join(ROOT, "examples", "demo.pdf")
VISUAL_PDF = os.path.join(ROOT, "examples", "visual_demo.pdf")

sys.path.insert(0, os.path.join(ROOT, "skills", "sift", "scripts"))
import sift  # noqa: E402

EXPECTED_REMOVE = [3, 4, 5, 6, 10, 12, 13]


def run(*args):
    return subprocess.run([sys.executable, SIFT] + list(args),
                          capture_output=True, text=True, encoding="utf-8")


def page_count(path):
    return sift.fitz.open(path).page_count


class SiftTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        if not os.path.isfile(DEMO_PDF):
            r = subprocess.run([sys.executable, os.path.join(HERE, "make_demo_deck.py")],
                               capture_output=True, text=True)
            assert r.returncode == 0, r.stderr
        cls.tmp = tempfile.TemporaryDirectory()
        cls.work = os.path.join(cls.tmp.name, "work")
        r = run("extract", DEMO_PDF, cls.work)
        assert r.returncode == 0, r.stderr
        cls.slides = os.path.join(cls.work, "slides.json")

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def test_version(self):
        r = run("--version")
        self.assertEqual(r.returncode, 0)
        self.assertIn(sift.__version__, r.stdout + r.stderr)

    def test_detect(self):
        r = run("detect", self.slides)
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(json.loads(r.stdout)["remove_suggested"], EXPECTED_REMOVE)

    def test_verify(self):
        r = run("verify", self.slides, "--remove", "3-6,10,12,13")
        self.assertEqual(r.returncode, 0, r.stderr)
        v = json.loads(r.stdout)
        self.assertTrue(v["ok"])
        self.assertTrue(v["titles_preserved"])
        self.assertEqual(v["missing_titles"], [])

    def test_verify_detects_loss(self):
        r = run("verify", self.slides, "--remove", "7,9")
        v = json.loads(r.stdout)
        self.assertFalse(v["ok"])

    def test_build(self):
        out = os.path.join(self.tmp.name, "built.pdf")
        r = run("build", DEMO_PDF, out, "--remove", "3-6,10,12,13")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(page_count(out), 9)

    def test_auto(self):
        out = os.path.join(self.tmp.name, "auto.pdf")
        wd = os.path.join(self.tmp.name, "autowork")
        r = run("auto", DEMO_PDF, "-o", out, "--workdir", wd)
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(page_count(out), 9)

    def test_parse_ranges(self):
        self.assertEqual(sift.parse_remove("3-5,9", 16), [3, 4, 5, 9])

    def test_out_of_range(self):
        r = run("build", DEMO_PDF, os.path.join(self.tmp.name, "x.pdf"), "--remove", "99")
        self.assertEqual(r.returncode, 1)
        self.assertIn("ERROR: ", r.stderr)


VISUAL_REMOVE = [2, 3, 7, 8, 14]


class VisualTests(unittest.TestCase):
    """Builds and duplicates that differ only in pictures, figures or highlights."""

    @classmethod
    def setUpClass(cls):
        if not os.path.isfile(VISUAL_PDF):
            r = subprocess.run([sys.executable, os.path.join(HERE, "make_visual_deck.py")],
                               capture_output=True, text=True)
            assert r.returncode == 0, r.stderr
        cls.tmp = tempfile.TemporaryDirectory()
        cls.work = os.path.join(cls.tmp.name, "work")
        r = run("extract", VISUAL_PDF, cls.work)
        assert r.returncode == 0, r.stderr
        cls.slides = os.path.join(cls.work, "slides.json")
        r = run("detect", cls.slides)
        assert r.returncode == 0, r.stderr
        cls.cand = json.loads(r.stdout)

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def run_for(self, first):
        return next(r for r in self.cand["runs"] if r["pages"][0] == first)

    def test_detect_visual(self):
        self.assertEqual(self.cand["remove_suggested"], VISUAL_REMOVE)

    def test_vector_figure_build_is_high(self):
        r = self.run_for(2)
        self.assertEqual((r["pages"], r["confidence"]), ([2, 3, 4], "high"))
        self.assertIn("figure", r["reason"])

    def test_image_only_build_is_high(self):
        r = self.run_for(7)
        self.assertEqual((r["pages"], r["confidence"]), ([7, 8, 9], "high"))

    def test_exact_duplicate(self):
        r = self.run_for(14)
        self.assertEqual(r["reason"], "exact duplicate pages")

    def test_same_text_different_visuals_go_to_review(self):
        review = [r["pages"] for r in self.cand["review"]]
        for pair in ([5, 6], [10, 11], [12, 13]):
            self.assertIn(pair, review)
            self.assertFalse(set(pair) & set(self.cand["remove_suggested"]))

    def test_slides_json_lists_images(self):
        with open(self.slides, encoding="utf-8") as f:
            pages = json.load(f)["pages"]
        self.assertEqual(len(pages[4]["images"]), 1)
        self.assertEqual(len(pages[8]["images"]), 3)
        self.assertNotEqual(pages[4]["images"][0]["digest"], pages[5]["images"][0]["digest"])

    def verify(self, remove, *extra):
        r = run("verify", self.slides, "--remove", remove, *extra)
        self.assertEqual(r.returncode, 0, r.stderr)
        return json.loads(r.stdout)

    def test_verify_lost_image(self):
        v = self.verify("5")
        self.assertFalse(v["ok"])
        self.assertEqual(v["lost"], [])
        self.assertEqual([x["page"] for x in v["lost_images"]], [5])

    def test_verify_lost_highlight_and_chart(self):
        for page in ("10", "12"):
            v = self.verify(page)
            self.assertFalse(v["ok"], page)
            self.assertEqual(v["lost_images"], [])
            self.assertEqual([x["page"] for x in v["visual_lost"]], [int(page)])

    def test_verify_text_only_flag(self):
        self.assertTrue(self.verify("10", "--text-only")["ok"])

    def test_verify_suggested_ok(self):
        self.assertTrue(self.verify("2,3,7,8,14")["ok"])

    def test_auto_keeps_visuals(self):
        out = os.path.join(self.tmp.name, "auto.pdf")
        r = run("auto", VISUAL_PDF, "-o", out, "--workdir", os.path.join(self.tmp.name, "aw"))
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(page_count(out), 17 - len(VISUAL_REMOVE))

    def test_vdiff(self):
        png = os.path.join(self.tmp.name, "d.png")
        r = run("vdiff", VISUAL_PDF, "10", "11", "--out", png)
        self.assertEqual(r.returncode, 0, r.stderr)
        v = json.loads(r.stdout)
        self.assertFalse(v["a_contained_in_b"])
        self.assertTrue(os.path.getsize(png) > 0)
        v = json.loads(run("vdiff", VISUAL_PDF, "3", "4", "--out", png).stdout)
        self.assertTrue(v["a_contained_in_b"])
        self.assertEqual(v["lost_px"], 0)


if __name__ == "__main__":
    unittest.main()
