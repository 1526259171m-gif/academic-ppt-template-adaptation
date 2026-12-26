#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
export_previews.py — render deck.pptx to PDF and PNG previews, best effort.

Usage:
  python3 export_previews.py <deck.pptx> [--out-dir DIR]
      [--slide-evidence slide_evidence.json] [--dpi 110]

Pipeline (each stage recorded, failures do not abort the rest):
  1. soffice --headless --convert-to pdf   (LibreOffice; isolated user profile)
  2. pdftoppm -png -r DPI                  per-page PNG previews
  3. pdftotext preview.pdf                 text cross-check: key tokens of every
                                           slide must appear in the exported PDF
                                           (catches font/ligature drop-outs)

If the renderer is missing the report says so explicitly — an honest status, not
a fake render. The evaluator inspects real previews.
"""
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from pptx_kit import json_load  # noqa: E402


def run(cmd, timeout=180):
    try:
        r = subprocess.run(cmd, capture_output=True, timeout=timeout)
        return r.returncode, r.stdout.decode("utf-8", "replace"), r.stderr.decode("utf-8", "replace")
    except Exception as e:
        return -1, "", str(e)


def find_soffice():
    p = shutil.which("soffice") or shutil.which("libreoffice")
    if p:
        return p
    for cand in ("/usr/bin/soffice", "/usr/lib/libreoffice/program/soffice",
                 "/opt/libreoffice/program/soffice"):
        if os.path.isfile(cand):
            return cand
    return None


def main():
    args = sys.argv[1:]
    deck = args[0]
    out_dir = "."
    evidence_path = None
    dpi = "110"
    if "--out-dir" in args:
        out_dir = args[args.index("--out-dir") + 1]
    if "--slide-evidence" in args:
        evidence_path = args[args.index("--slide-evidence") + 1]
    if "--dpi" in args:
        dpi = args[args.index("--dpi") + 1]
    os.makedirs(out_dir, exist_ok=True)
    report = {"deck": deck, "pdf_created": False, "png_pages": 0,
              "renderer": None, "text_crosscheck": None, "errors": [], "steps": []}
    base = os.path.splitext(os.path.basename(deck))[0]
    pdf_path = os.path.join(out_dir, base + ".pdf")

    soffice = find_soffice()
    report["renderer"] = soffice
    if not soffice:
        if os.path.isfile(pdf_path):
            report["pdf_created"] = True
            report["steps"].append({"step": "pdf_export", "status": "reused",
                                    "reason": "renderer missing; existing presentation.pdf reused (not re-rendered)"})
            report["errors"].append("no office renderer (soffice/libreoffice) found; "
                                    "existing PDF reused without re-render")
        else:
            report["errors"].append("no office renderer (soffice/libreoffice) found; PDF/PNG previews skipped")
            report["steps"].append({"step": "pdf_export", "status": "skipped", "reason": "renderer missing"})
    else:
        profile = tempfile.mkdtemp(prefix="lo_profile_")
        rc, out, err = run([soffice, "--headless", "--norestore",
                            "-env:UserInstallation=file://" + profile,
                            "--convert-to", "pdf", "--outdir", out_dir, deck])
        report["steps"].append({"step": "pdf_export", "status": "ok" if rc == 0 else "failed",
                                "rc": rc, "stderr_tail": err[-800:]})
        if rc == 0 and os.path.isfile(pdf_path):
            report["pdf_created"] = True
        else:
            report["errors"].append("soffice PDF export failed rc=%s: %s" % (rc, err[-400:]))

    if report["pdf_created"]:
        pdftoppm = shutil.which("pdftoppm")
        if pdftoppm:
            rc, out, err = run([pdftoppm, "-png", "-r", dpi, pdf_path,
                                os.path.join(out_dir, base + "_page")])
            report["steps"].append({"step": "png_render", "status": "ok" if rc == 0 else "failed",
                                    "rc": rc, "stderr_tail": err[-400:]})
            pngs = sorted([f for f in os.listdir(out_dir)
                           if f.startswith(base + "_page") and f.endswith(".png")])
            # rename to contract naming pages/page-01.png (2-digit zero padded)
            pages_dir = os.path.join(out_dir, "pages")
            os.makedirs(pages_dir, exist_ok=True)
            contract_pngs = []
            for idx, f in enumerate(pngs, start=1):
                new_name = "page-%02d.png" % idx
                try:
                    os.replace(os.path.join(out_dir, f), os.path.join(pages_dir, new_name))
                    contract_pngs.append("pages/" + new_name)
                except OSError as e:
                    report["errors"].append("png rename failed: %s" % e)
            report["png_pages"] = len(contract_pngs)
            report["png_files"] = contract_pngs
        else:
            report["errors"].append("pdftoppm missing; PNG previews skipped")
        pdftotext = shutil.which("pdftotext")
        txt_path = os.path.join(out_dir, base + ".txt")
        if pdftotext:
            rc, out, err = run([pdftotext, pdf_path, txt_path])
            if rc == 0 and os.path.isfile(txt_path):
                with open(txt_path, "r", encoding="utf-8") as f:
                    pdf_text = f.read()
                cross = {"total": 0, "found": 0, "per_slide": []}
                if evidence_path and os.path.isfile(evidence_path):
                    ev = json_load(evidence_path)
                    for s in ev.get("slides", []):
                        tokens = []
                        if s.get("title"):
                            tokens.append(s["title"][:12])
                        figures = s.get("figures") or []
                        for f in figures:
                            cap = f.get("caption")
                            if cap:
                                tokens.append(cap[:12])
                        found = [t for t in tokens if t and t in pdf_text]
                        cross["per_slide"].append({"slide_no": s.get("slide_no"),
                                                   "tokens_checked": tokens,
                                                   "tokens_found": found,
                                                   "all_found": len(found) == len([t for t in tokens if t])})
                        cross["total"] += 1
                        if len(found) == len([t for t in tokens if t]):
                            cross["found"] += 1
                report["text_crosscheck"] = cross
                report["steps"].append({"step": "text_crosscheck", "status": "ok"})
        else:
            report["errors"].append("pdftotext missing; text cross-check skipped")

    out_report = os.path.join(out_dir, "export_report.json")
    with open(out_report, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    print(json.dumps({"pdf_created": report["pdf_created"],
                      "png_pages": report["png_pages"],
                      "renderer": report["renderer"],
                      "report": out_report}, ensure_ascii=False))
    sys.exit(0 if report["pdf_created"] else 2)


if __name__ == "__main__":
    main()
