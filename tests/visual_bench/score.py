#!/usr/bin/env python3
"""Score SIFT's detect and verify against the labelled visual benchmark.

  python tests/visual_bench/score.py [--deck NAME|all] [--labels labels.json] [-v]
  python tests/visual_bench/score.py --labels holdout_labels.json   # held-out set

Metrics per deck:
  detect  danger   pages labelled "keep" that detect suggests removing (must be 0)
          danger@high  the same, counting only high-confidence runs (what `auto` removes)
          recall   share of "remove" pages that detect suggests (any confidence)
          recall@high  share of "remove" pages in high-confidence runs
  verify  miss     "keep" pages whose removal verify reports as ok (must be 0)
          false alarm  "remove" pages whose removal verify rejects
Exit code 1 if any danger or verify miss is found.
"""
import argparse
import json
import os
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, "skills", "sift", "scripts"))
import sift  # noqa: E402


def score(deck, labels, verbose=False):
    pdf = os.path.join(HERE, deck)
    with tempfile.TemporaryDirectory() as tmp:
        sj, n = sift.do_extract(pdf, tmp, thumb_width=120)
        data = sift.load_slides(sj)
        cand = sift.do_detect(data)
        assert n == len(labels), (deck, n, len(labels))
        lab = {i + 1: x["label"] for i, x in enumerate(labels)}
        frame = {i + 1: x["frame"] for i, x in enumerate(labels)}
        sug = set(cand["remove_suggested"])
        high = {p for r in cand["runs"] if r["confidence"] == "high" for p in r["remove"]}
        keep = [p for p in lab if lab[p] == "keep"]
        rem = [p for p in lab if lab[p] == "remove"]
        res = {
            "deck": deck, "pages": n,
            "danger": sorted(p for p in keep if p in sug),
            "danger_high": sorted(p for p in keep if p in high),
            "missed": sorted(p for p in rem if p not in sug),
            "missed_high": sorted(p for p in rem if p not in high),
        }
        res["recall"] = round(1 - len(res["missed"]) / max(1, len(rem)), 3)
        res["recall_high"] = round(1 - len(res["missed_high"]) / max(1, len(rem)), 3)
        vmiss, valarm = [], []
        for p in keep:
            if p == n and lab.get(p - 1) != "keep":
                continue
            if sift.do_verify(data, [p])["ok"]:
                vmiss.append(p)
        for p in rem:
            if not sift.do_verify(data, [p])["ok"]:
                valarm.append(p)
        res["verify_miss"] = vmiss
        res["verify_false_alarm"] = valarm
        if verbose:
            for r in cand["runs"]:
                print("  run %-12s %-6s %s | %s" % (r["pages"], r["confidence"], r["reason"][:60],
                                                   frame[r["pages"][0]]))
            for r in cand["review"]:
                print("  rev %-12s %s | %s" % (r["pages"], r["reason"][:70], frame[r["pages"][0]]))
        res["frames"] = {k: frame[k] for k in sorted(set(res["danger"] + res["missed"] +
                                                         vmiss + valarm))}
    return res


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--deck", default="all")
    ap.add_argument("-v", "--verbose", action="store_true")
    ap.add_argument("--labels", default="labels.json", help="labels file next to this script")
    a = ap.parse_args()
    with open(os.path.join(HERE, a.labels), encoding="utf-8") as f:
        labels = json.load(f)
    decks = list(labels) if a.deck == "all" else [a.deck]
    bad = False
    for d in decks:
        if not os.path.exists(os.path.join(HERE, d)):
            print("%-15s not found: run make_scans.py to rebuild the scanned decks" % d)
            continue
        r = score(d, labels[d], a.verbose)
        print("%-15s danger=%s danger@high=%s recall=%.2f recall@high=%.2f "
              "verify_miss=%s verify_false_alarm=%s" % (
                  d, r["danger"], r["danger_high"], r["recall"], r["recall_high"],
                  r["verify_miss"], r["verify_false_alarm"]))
        print("   missed=%s missed@high=%s" % (r["missed"], r["missed_high"]))
        for p, fr in r["frames"].items():
            print("   p%-3d %s" % (p, fr))
        bad |= bool(r["danger"] or r["danger_high"] or r["verify_miss"])
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
