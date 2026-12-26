#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
verify_deck.py — structural verification of a built deck.

Usage:
  python3 verify_deck.py <deck.pptx> [--max-slides N] [--export-report EXPORT.json]
      [--rules layout_rules.json] [--out verify_report.json]

Checks (each item lands in the report with per-slide detail):
  1. zip integrity + required parts;
  2. every slide -> layout -> master inheritance chain (real template inheritance);
  3. placeholders used exist in the layout, no duplicates;
  4. estimated text fit inside layout placeholder geometry (same heuristic as build);
  5. picture aspect ratio preserved (stored geometry vs actual image pixels);
  6. speaker notes part present per slide;
  7. slide count against the constraint;
  8. exported PDF cross-check when an export report is given.

Exit code 0 = no failures; 1 = failures found.
"""
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from pptx_kit import verify_deck, json_load  # noqa: E402

DEFAULT_RULES = {
    "margin": 0.5,
    "line_height": 1.25,
    "text_ladder": {
        "title": {"base": 30.0, "min": 16.0},
        "body": {"base": 18.0, "min": 12.0},
        "caption": {"base": 12.0, "min": 10.0},
    },
}


def main():
    args = sys.argv[1:]
    deck = args[0]
    out = "verify_report.json"
    max_slides = None
    export_report = None
    rules = DEFAULT_RULES
    if "--max-slides" in args:
        max_slides = int(args[args.index("--max-slides") + 1])
    if "--export-report" in args:
        export_report = args[args.index("--export-report") + 1]
    if "--rules" in args:
        p = args[args.index("--rules") + 1]
        if os.path.isfile(p):
            rules = json_load(p)
    if "--out" in args:
        out = args[args.index("--out") + 1]
    report = verify_deck(deck, expected_max_slides=max_slides,
                         export_report_path=export_report, rules=rules)
    with open(out, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    print(json.dumps(report["summary"], ensure_ascii=False))
    print("report written: %s" % out)
    sys.exit(0 if report["summary"]["pass"] else 1)


if __name__ == "__main__":
    main()
