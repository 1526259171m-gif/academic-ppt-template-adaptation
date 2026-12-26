#!/usr/bin/env python3
"""Recursively inspect input/material directories and emit a compact JSON summary.

Purpose: in a single tool call, tell the agent exactly which files exist and what
the JSON structures look like, so it can adapt without guessing. Never prints
secrets; long values are truncated.

Usage:
  python inspect_input.py /input /app/work [--out /app/output/inspection.json]
"""
import argparse
import json
import os
import sys

MAX_STR = 500


def summarize_value(v, depth=0):
    if depth > 4:
        return {"type": type(v).__name__, "truncated": True}
    if isinstance(v, dict):
        sample = {}
        for k, sub in list(v.items())[:40]:
            sample[k] = summarize_value(sub, depth + 1)
        if len(v) > 40:
            sample["..."] = {"truncated": True, "omitted": len(v) - 40}
        return {"type": "dict", "n_keys": len(v), "sample": sample}
    if isinstance(v, list):
        out = []
        for sub in v[:6]:
            out.append(summarize_value(sub, depth + 1))
        return {"type": "list", "len": len(v), "sample": out}
    if isinstance(v, str):
        return {"type": "str", "value": v[:MAX_STR] + ("..." if len(v) > MAX_STR else "")}
    if isinstance(v, (int, float, bool)) or v is None:
        return {"type": type(v).__name__, "value": v}
    return {"type": type(v).__name__}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("paths", nargs="+")
    ap.add_argument("--out")
    args = ap.parse_args()

    files = []
    for root in args.paths:
        if os.path.isfile(root):
            files.append((root, os.path.getsize(root)))
            continue
        if not os.path.isdir(root):
            continue
        for dirpath, dirnames, filenames in os.walk(root):
            dirnames[:] = [d for d in dirnames
                           if d not in (".git", "__pycache__", ".venv", "venv", "node_modules")]
            for fn in filenames:
                p = os.path.join(dirpath, fn)
                try:
                    sz = os.path.getsize(p)
                except OSError:
                    sz = -1
                files.append((p, sz))

    summary = {"roots": args.paths, "n_files": len(files), "files": []}
    binary_exts = {".pdf", ".pptx", ".docx", ".png", ".jpg", ".jpeg", ".svg",
                   ".tif", ".tiff", ".xlsx", ".gif", ".webp"}
    for p, sz in files:
        ext = os.path.splitext(p)[1].lower()
        entry = {"path": p, "size": sz, "ext": ext}
        if ext == ".json":
            try:
                with open(p, "r", encoding="utf-8", errors="replace") as f:
                    data = json.load(f)
                entry["json"] = summarize_value(data)
            except Exception as e:  # noqa: BLE001
                entry["json_error"] = str(e)[:200]
        elif ext in binary_exts:
            entry["kind"] = "binary_asset"
        else:
            try:
                with open(p, "r", encoding="utf-8", errors="replace") as f:
                    entry["head"] = f.read(600)
            except Exception:  # noqa: BLE001
                pass
        summary["files"].append(entry)

    text = json.dumps(summary, ensure_ascii=False, indent=1)
    print(text)
    if args.out:
        out_dir = os.path.dirname(args.out)
        if out_dir:
            os.makedirs(out_dir, exist_ok=True)
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(text)
    return 0


if __name__ == "__main__":
    sys.exit(main())
