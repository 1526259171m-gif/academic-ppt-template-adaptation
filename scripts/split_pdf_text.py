#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
split_pdf_text.py — extract the paper text with pdftotext and split by page.

Usage:
  python3 split_pdf_text.py <paper.pdf> [--out-dir DIR] [--no-split]

Outputs (under DIR, default ./paper_text):
  paper.txt        full text (pdftotext -layout)
  pages/0001.txt   per-page text (one file per page)
  meta.json        page count, tool used, first 300 chars of each page

This keeps the agent's evidence mapping exact: every claim can be located to a
page. Without pdftotext the script reports unavailability instead of failing.
"""
import json
import os
import shutil
import subprocess
import sys


def run(cmd, timeout=120):
    r = subprocess.run(cmd, capture_output=True, timeout=timeout)
    return r.returncode, r.stdout.decode("utf-8", "replace"), r.stderr.decode("utf-8", "replace")


def main():
    args = [a for a in sys.argv[1:]]
    pdf = args[0]
    out_dir = "paper_text"
    split = True
    if "--out-dir" in args:
        out_dir = args[args.index("--out-dir") + 1]
    if "--no-split" in args:
        split = False
    os.makedirs(out_dir, exist_ok=True)
    meta = {"pdf": pdf, "tool": None, "pages": 0, "per_page_dir": None,
            "page_first_chars": {}}
    tool = shutil.which("pdftotext")
    if not tool:
        meta["status"] = "pdftotext unavailable; paper text NOT extracted"
        with open(os.path.join(out_dir, "meta.json"), "w", encoding="utf-8") as f:
            json.dump(meta, f, ensure_ascii=False, indent=2)
        print(json.dumps(meta, ensure_ascii=False))
        sys.exit(2)
    rc, full, err = run([tool, "-layout", pdf, os.path.join(out_dir, "paper.txt")])
    if rc != 0:
        meta["status"] = "pdftotext failed: " + err[:500]
        with open(os.path.join(out_dir, "meta.json"), "w", encoding="utf-8") as f:
            json.dump(meta, f, ensure_ascii=False, indent=2)
        print(json.dumps(meta, ensure_ascii=False))
        sys.exit(2)
    meta["tool"] = tool
    # count pages via pdfinfo when available
    pdfinfo = shutil.which("pdfinfo")
    page_count = None
    if pdfinfo:
        rc2, out2, _ = run([pdfinfo, pdf])
        if rc2 == 0:
            for line in out2.splitlines():
                if line.lower().startswith("pages:"):
                    try:
                        page_count = int(line.split(":")[1].strip())
                    except ValueError:
                        pass
    if split:
        pages_dir = os.path.join(out_dir, "pages")
        os.makedirs(pages_dir, exist_ok=True)
        i = 1
        while True:
            if page_count is not None and i > page_count:
                break
            rc3, page, err3 = run([tool, "-layout", "-f", str(i), "-l", str(i), pdf, "-"])
            if rc3 != 0 or not page.strip():
                break
            fname = os.path.join(pages_dir, "%04d.txt" % i)
            with open(fname, "w", encoding="utf-8") as f:
                f.write(page)
            meta["page_first_chars"][str(i)] = page.strip()[:300]
            i += 1
        meta["pages"] = i - 1
        meta["per_page_dir"] = pages_dir
    else:
        meta["pages"] = page_count
        meta["per_page_dir"] = None
    meta["status"] = "ok"
    meta["chars_full"] = os.path.getsize(os.path.join(out_dir, "paper.txt"))
    with open(os.path.join(out_dir, "meta.json"), "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False, indent=2)
    print(json.dumps({"status": meta["status"], "pages": meta["pages"],
                      "out_dir": out_dir}, ensure_ascii=False))


if __name__ == "__main__":
    main()
