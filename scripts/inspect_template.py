#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
inspect_template.py — inventory a .pptx template: masters, layouts, placeholders,
theme fonts/colors, slide size. The report drives layout selection and the
inheritance verification.

Usage:
  python3 inspect_template.py <template.pptx> [--out template_report.json]
"""
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from pptx_kit import Template, load_zip, REL_LAYOUT, read_rels, norm_target  # noqa: E402


def main():
    args = sys.argv[1:]
    tpl = args[0]
    out = "template_report.json"
    if "--out" in args:
        out = args[args.index("--out") + 1]
    fs = load_zip(tpl)
    template = Template(fs)
    report = {
        "template": os.path.basename(tpl),
        "slide_size_emu": list(template.slide_size),
        "slide_size_in": [round(x / 914400.0, 3) for x in template.slide_size],
        "theme_fonts": {"major": template.theme_fonts()[0],
                        "minor": template.theme_fonts()[1]},
        "theme_colors": template.theme_colors(),
        "masters": [],
        "layouts": [],
        "notes_master": None,
    }
    # notes master presence
    pr = read_rels(fs, "ppt/presentation.xml")
    for r in pr:
        if r.rtype.endswith("/notesMaster"):
            report["notes_master"] = norm_target("ppt/presentation.xml", r.target)
    for m in template.masters:
        mroot_report = {
            "part": m,
            "layouts": [],
        }
        for r in read_rels(fs, m):
            if r.rtype == REL_LAYOUT:
                mroot_report["layouts"].append(norm_target(m, r.target))
        report["masters"].append(mroot_report)
    for lo in template.layouts:
        entry = {
            "name": lo["name"],
            "part": lo["path"],
            "master": lo["master"],
            "placeholders": [
                {"type": p["type"], "idx": p["idx"], "name": p["name"],
                 "box_emu": [p["x"], p["y"], p["cx"], p["cy"]],
                 "box_in": [round(p["x"] / 914400.0, 3) if p["x"] is not None else None,
                            round(p["y"] / 914400.0, 3) if p["y"] is not None else None,
                            round(p["cx"] / 914400.0, 3) if p["cx"] is not None else None,
                            round(p["cy"] / 914400.0, 3) if p["cy"] is not None else None]}
                for p in lo["phs"] if p["type"] is not None
            ],
        }
        report["layouts"].append(entry)
    with open(out, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    print(json.dumps({"layouts": len(report["layouts"]),
                      "masters": len(report["masters"]),
                      "notes_master": bool(report["notes_master"]),
                      "theme_fonts": report["theme_fonts"],
                      "report": out}, ensure_ascii=False))


if __name__ == "__main__":
    main()
