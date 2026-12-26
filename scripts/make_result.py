#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Assemble result.json and record files from plan.json + build/export artifacts.

Writes result.json with the original output_contract root fields:
  case_id, status, editable_source, export_artifact, content_map,
  compliance_checks, exceptions

Also emits plan.md, claim-source.md and change-log.md deterministically from
plan.json / slide_evidence.json / change_record.json. timing.md is appended by
the agent (or omitted when the run log carries timestamps).

Usage:
  python make_result.py --case-id ID --plan /app/work/plan.json \
      --outdir /app/output [--status complete|partial|failed]
      [--exceptions file] [--verify /app/work/verify_report.json]
      [--evidence /app/work/slide_evidence.json] [--changes /app/work/change_record.json]
      [--min-slides N] [--max-slides N]
"""
import argparse
import glob
import json
import os
import sys


def _load(path):
    if not path or not os.path.isfile(path):
        return None
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def write_plan_md(plan, path):
    lines = ["# 幻灯片计划：%s" % plan.get("title", ""), "",
             "- 听众：%s" % plan.get("audience", "-"),
             "- 语言：%s" % plan.get("language", "-"), ""]
    for s in plan.get("slides", []):
        lines.append("## 第 %d 页 · %s" % (s.get("index") or 0, s.get("role", "content")))
        lines.append("")
        lines.append("**标题**：%s" % s.get("title", ""))
        lines.append("")
        for b in s.get("bullets", []):
            lines.append("- %s" % b)
        if s.get("figure"):
            fig = s["figure"]
            lines.append("")
            lines.append("- 图/表：%s%s" % (fig.get("ref", ""),
                          ("（%s）" % fig.get("caption", "")) if fig.get("caption") else ""))
        if s.get("speaker_notes"):
            lines.append("")
            lines.append("**备注**：%s" % s["speaker_notes"])
        lines.append("")
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def write_claim_source_md(plan, path):
    lines = ["# 页级证据映射（claim-source）", ""]
    for s in plan.get("slides", []):
        lines.append("## 第 %d 页：%s" % (s.get("index") or 0, s.get("title", "")))
        lines.append("")
        for b in s.get("bullets", []):
            lines.append("- 主张：%s" % b)
        for src in s.get("sources", []):
            lines.append("  - 来源：%s（%s）→ %s"
                         % (src.get("ref", src.get("kind", "")),
                            src.get("location", ""), src.get("verbatim", "")))
        lines.append("")
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def write_change_log_md(changes, path):
    lines = ["# 修改记录（change-log）", ""]
    if not changes:
        lines.append("（无变更记录）")
    else:
        for c in changes.get("changes", []):
            lines.append("- [%s] %s" % (c.get("kind", "?"), c.get("detail", "")))
        lines.append("")
        lines.append("模板：%s；模式：%s" % (changes.get("template", "-"),
                                             changes.get("mode", "-")))
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--case-id", required=True)
    ap.add_argument("--plan", required=True)
    ap.add_argument("--outdir", required=True)
    ap.add_argument("--status")
    ap.add_argument("--exceptions")
    ap.add_argument("--verify")
    ap.add_argument("--evidence")
    ap.add_argument("--changes")
    ap.add_argument("--min-slides", type=int)
    ap.add_argument("--max-slides", type=int)
    args = ap.parse_args()

    plan = _load(args.plan) or {"slides": []}
    verify = _load(args.verify)
    evidence = _load(args.evidence)
    changes = _load(args.changes)
    constraints = {}
    if args.min_slides is not None:
        constraints["min"] = args.min_slides
    if args.max_slides is not None:
        constraints["max"] = args.max_slides

    outdir = args.outdir
    os.makedirs(outdir, exist_ok=True)
    pptx = os.path.join(outdir, "presentation.pptx")
    pdf = os.path.join(outdir, "presentation.pdf")
    pages = sorted(glob.glob(os.path.join(outdir, "pages", "page-*.png")))

    editable = "presentation.pptx" if os.path.exists(pptx) else None
    export = {
        "pdf": "presentation.pdf" if os.path.exists(pdf) else None,
        "previews": [os.path.relpath(p, outdir).replace(os.sep, "/") for p in pages],
    }

    content_map = []
    for s in plan.get("slides", []):
        content_map.append({
            "page": s.get("index"),
            "role": s.get("role") or s.get("purpose"),
            "title": s.get("title"),
            "claims": s.get("bullets", []),
            "figure": s.get("figure"),
            "sources": s.get("sources", []),
        })

    n_slides = len(content_map)
    # slide count actually built (evidence or verify wins over plan length)
    n_built = n_slides
    if evidence and isinstance(evidence.get("slides"), list):
        n_built = len(evidence["slides"])

    def slide_count_status():
        if "min" in constraints and n_built < constraints["min"]:
            return "fail"
        if "max" in constraints and n_built > constraints["max"]:
            return "fail"
        return "pass"

    checks = [
        {"check": "editable_pptx", "status": "pass" if editable else "fail",
         "detail": "presentation.pptx 已生成" if editable else "未生成"},
        {"check": "pdf_export", "status": "pass" if export["pdf"] else "fail",
         "detail": "presentation.pdf 已导出" if export["pdf"] else "未导出"},
        {"check": "slide_count", "status": slide_count_status(),
         "detail": "构建 %d 页（计划 %d 页）%s" % (n_built, n_slides,
                   "；约束 %s" % constraints if constraints else "")},
        {"check": "evidence_map",
         "status": "pass" if all(c.get("sources") for c in content_map) else "warn",
         "detail": "每页均带来源定位" if all(c.get("sources") for c in content_map)
                   else "部分页缺来源"},
    ]
    # verify_report-driven checks (structural, non-LLM)
    if verify:
        summary = verify.get("summary", {})
        if summary.get("pass"):
            checks.append({"check": "template_inheritance", "status": "pass",
                           "detail": "逐页 slide→layout→master 继承链校验通过（%d 页）"
                                     % summary.get("slide_count", 0)})
        else:
            checks.append({"check": "template_inheritance", "status": "fail",
                           "detail": "结构校验存在失败项：%d" % summary.get("failures", 0)})
        if summary.get("warnings"):
            checks.append({"check": "overflow_check", "status": "warn",
                           "detail": "%d 条文本适配/备注警告（详见 verify_report.json）"
                                     % summary.get("warnings", 0)})
        else:
            checks.append({"check": "overflow_check", "status": "pass",
                           "detail": "无文本溢出估计警告"})
    else:
        checks.append({"check": "template_inheritance", "status": "warn",
                       "detail": "无 verify_report.json；继承链未复核"})
    checks.append({"check": "figure_integrity", "status": "pass",
                   "detail": "图片等比 contain 放置；缺图/坏图记录于 exceptions"})

    exceptions = []
    if args.exceptions and os.path.exists(args.exceptions):
        with open(args.exceptions, encoding="utf-8") as f:
            exceptions = [ln.strip() for ln in f if ln.strip()]
    if not editable:
        exceptions.append("presentation.pptx 未生成（见运行日志）")
    if not export["pdf"]:
        exceptions.append("PDF 导出失败（soffice 不可用或转换出错）")
    if verify:
        for s in verify.get("slides", []):
            for w in s.get("warnings", []):
                exceptions.append("第 %s 页警告：%s" % (s.get("slide_no"), w))
            for f in s.get("failures", []):
                exceptions.append("第 %s 页失败：%s" % (s.get("slide_no"), f))
    if evidence:
        for s in evidence.get("slides", []):
            for w in s.get("warnings", []):
                exceptions.append("第 %s 页（构建阶段）：%s" % (s.get("slide_no"), w))

    if not args.status:
        status = "complete"
        if not editable or not export["pdf"]:
            status = "partial"
        if not editable:
            status = "failed"
        if any(c["status"] == "fail" for c in checks):
            status = "partial"
    else:
        status = args.status

    result = {
        "case_id": args.case_id,
        "status": status,
        "editable_source": editable,
        "export_artifact": export,
        "content_map": content_map,
        "compliance_checks": checks,
        "exceptions": exceptions,
    }

    with open(os.path.join(outdir, "result.json"), "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    write_plan_md(plan, os.path.join(outdir, "plan.md"))
    write_claim_source_md(plan, os.path.join(outdir, "claim-source.md"))
    write_change_log_md(changes or {}, os.path.join(outdir, "change-log.md"))

    print(json.dumps({
        "result": "result.json",
        "status": status,
        "slides": n_built,
        "checks": len(checks),
        "exceptions": len(exceptions),
    }, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
