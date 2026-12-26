#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
env_probe.py — report the runtime capabilities relevant to the PPT pipeline.

Usage:
  python3 env_probe.py [--out ENV_REPORT.json]

Writes a JSON report (default ./env_report.json) and prints a short summary.
Never fails hard: a missing tool is recorded as unavailable.
"""
import json
import os
import shutil
import subprocess
import sys

REPORT = "env_report.json"


def which(name):
    return shutil.which(name)


def try_run(cmd, timeout=20):
    try:
        r = subprocess.run(cmd, capture_output=True, timeout=timeout)
        return {"ok": r.returncode == 0, "stdout": r.stdout.decode("utf-8", "replace")[:2000],
                "stderr": r.stderr.decode("utf-8", "replace")[:2000]}
    except Exception as e:
        return {"ok": False, "error": str(e)[:2000]}


def main():
    out = sys.argv[sys.argv.index("--out") + 1] if "--out" in sys.argv else REPORT
    report = {
        "python": sys.version.split()[0],
        "platform": sys.platform,
        "tools": {},
        "fonts": {},
        "python_packages": {},
        "summary": {},
    }
    for name in ("pdftotext", "pdftoppm", "pdfinfo", "soffice", "libreoffice", "fc-list"):
        p = which(name)
        report["tools"][name] = p
    if not report["tools"]["soffice"]:
        for cand in ("/usr/bin/soffice", "/usr/lib/libreoffice/program/soffice",
                     "/opt/libreoffice/program/soffice", "/opt/libreoffice7.4/program/soffice"):
            if os.path.isfile(cand):
                report["tools"]["soffice"] = cand
                break
    try:
        import pptx  # noqa: F401
        report["python_packages"]["python-pptx"] = "available"
    except ImportError:
        report["python_packages"]["python-pptx"] = "unavailable (expected; scripts use stdlib only)"
    fc = report["tools"].get("fc-list")
    if fc:
        r = try_run([fc, ":lang=zh"])
        if r["ok"]:
            report["fonts"]["cjk_from_fc_list"] = [l for l in r["stdout"].splitlines() if l.strip()][:20]
        else:
            report["fonts"]["cjk_from_fc_list"] = "fc-list failed: " + str(r.get("error", ""))
    else:
        for d in ("/usr/share/fonts", "/usr/local/share/fonts"):
            found = []
            if os.path.isdir(d):
                for root, dirs, files in os.walk(d):
                    for f in files:
                        if f.lower().endswith((".ttf", ".otf", ".ttc")):
                            found.append(os.path.join(root, f))
            if found:
                report["fonts"]["font_files_%s" % d] = found[:20]
    report["summary"] = {
        "pdf_text_tool": bool(report["tools"]["pdftotext"]),
        "pdf_render_tool": bool(report["tools"]["pdftoppm"]),
        "office_renderer": bool(report["tools"]["soffice"]),
        "font_discovery": bool(fc),
    }
    with open(out, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    print(json.dumps(report["summary"], ensure_ascii=False))
    print("report written: %s" % out)


if __name__ == "__main__":
    main()
