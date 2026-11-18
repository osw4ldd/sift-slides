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
        self.assertIn("1.0.0", r.stdout + r.stderr)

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


if __name__ == "__main__":
    unittest.main()
