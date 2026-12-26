#!/usr/bin/env python3
"""Export a .pptx deck to PDF plus per-page PNG previews.

Uses LibreOffice headless for the PPTX->PDF conversion (the "office-renderer" tool)
and pdftoppm for PNG page previews (the "pdf-render-tool").

Usage:
  python export_deck.py --deck /app/output/presentation.pptx --outdir /app/output
"""
import argparse
import glob
import json
import os
import shutil
import subprocess
import sys


def find_program(*names, extra_paths=()):
    for n in names:
        p = shutil.which(n)
        if p:
            return p
    for p in extra_paths:
        if os.path.exists(p):
            return p
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--deck", required=True)
    ap.add_argument("--outdir", required=True)
    args = ap.parse_args()

    os.makedirs(args.outdir, exist_ok=True)
    soffice = find_program("soffice", "libreoffice",
                           extra_paths=("/usr/bin/soffice", "/usr/bin/libreoffice",
                                        "/opt/libreoffice/program/soffice"))
    result = {"pdf": None, "pages": 0, "error": None}

    if not soffice:
        result["error"] = "soffice/libreoffice not found; PDF export skipped"
        print(json.dumps(result))
        return 2

    proc = subprocess.run(
        [soffice, "--headless", "--norestore", "--convert-to", "pdf",
         "--outdir", args.outdir, args.deck],
        stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, timeout=300,
        check=False,
    )
    base = os.path.splitext(os.path.basename(args.deck))[0]
    pdf = os.path.join(args.outdir, base + ".pdf")
    if os.path.exists(pdf):
        result["pdf"] = os.path.relpath(pdf, args.outdir)
    else:
        result["error"] = "PDF conversion failed: " + (proc.stderr or "")[:500]

    if result["pdf"]:
        pages_dir = os.path.join(args.outdir, "pages")
        os.makedirs(pages_dir, exist_ok=True)
        pdftoppm = find_program("pdftoppm")
        if pdftoppm:
            subprocess.run(
                [pdftoppm, "-png", "-r", "100", pdf, os.path.join(pages_dir, "page")],
                stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
                timeout=300, check=False,
            )
        pngs = sorted(glob.glob(os.path.join(pages_dir, "page-*.png")))
        result["pages"] = len(pngs)
        if not pngs:
            result["error"] = (result["error"] or "") + "; pdftoppm produced no PNGs"

    print(json.dumps(result, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
