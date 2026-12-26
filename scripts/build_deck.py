#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_deck.py — build an editable .pptx that genuinely inherits the template.

Usage:
  python3 build_deck.py <plan.json> <template.pptx> [--out deck.pptx]
      [--evidence slide_evidence.json] [--changes change_record.json]
      [--rules layout_rules.json] [--figures-dir DIR]

plan.json schema — two compatible dialects are accepted:

Dialect A (native):
{
  "mode": "create" | "rebuild" | "edit" | "adapt",   // create/rebuild: from layouts
  "deck": {"title": "...", "footer": "..."},
  "constraints": {"max_slides": 12},
  "slides": [
    {
      "purpose": "title|outline|methods|results|limitations|conclusion|references",
      "layout": "layout name" | "*",       // * = auto-match by needed placeholders
      "layout_index": null,                 // alternative selector
      "existing_slide": null,               // edit/adapt: 0-based index in starting deck
      "title": "页标题",
      "bullets": [{"text": "...", "level": 0, "emphasis": false}, ...],
      "body2": ["..."],
      "figures": [{"path": "/abs/or/relative.png", "ph_idx": 0,
                   "caption": "图 2 | 来源：论文 Fig. 2 (p.5)", "name": "Fig2"}],
      "footer": "...", "date": "...",
      "notes": ["讲稿..."],
      "evidence": {"claims": [...], "sources": [...], "quotes": [...],
                   "confidence": "high|medium|low", "uncertainty": [...]}
    }, ...
  ]
}

Dialect B (interface-example compatible):
{
  "title": "...", "audience": "...", "language": "...",
  "slides": [
    {"index": 1, "role": "title|problem|method|result|discussion|conclusion",
     "title": "...", "bullets": ["...", ...],
     "figure": {"ref": "Figure 3", "redraw": false, "image": "figures/fig3.png",
                "caption": "Figure 3: ..."},
     "speaker_notes": "...",
     "sources": [{"kind": "figure", "ref": "Figure 3",
                  "location": "Sec 4.2 / p.7",
                  "verbatim": "achieves 87.3% ..."}]}
  ]
}
Dialect B is normalized to A before building; figure.image resolves against
--figures-dir when it is a relative path.

Mechanics: slides are appended as NEW slide parts that reference template layouts;
placeholder shapes carry (type, idx) with EMPTY spPr, so geometry/typography
inherit from the layout and the theme. Explicit font-size overrides appear only
on the documented type-scale ladder (fit), and truncations are recorded.
"""
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from pptx_kit import DeckBuilder, json_load  # noqa: E402

DEFAULT_RULES = {
    "margin": 0.5,
    "line_height": 1.25,
    "text_ladder": {
        "title": {"base": 30.0, "min": 16.0},
        "body": {"base": 18.0, "min": 12.0},
        "caption": {"base": 12.0, "min": 10.0},
    },
    "min_figure_width_in": 1.2,
    "caption_pattern": "图 {n} | 来源：{source}",
}

ROLE_TO_PURPOSE = {
    "title": "title", "cover": "title",
    "outline": "outline", "agenda": "outline",
    "problem": "motivation", "motivation": "motivation", "background": "motivation",
    "method": "methods", "methods": "methods",
    "result": "results", "results": "results",
    "discussion": "limitations", "limitations": "limitations",
    "conclusion": "conclusion", "references": "references", "ack": "conclusion",
}


def normalize_plan(plan, figures_dir=None):
    """Convert dialect B to dialect A in place (mutates a copy)."""
    plan = json.loads(json.dumps(plan, ensure_ascii=False))
    mode = plan.get("mode", "create")
    if mode == "create":
        plan["mode"] = "rebuild"
    elif mode == "edit":
        plan["mode"] = "adapt"
    if "constraints" not in plan:
        constraints = {}
        s = plan.get("slides")
        if isinstance(s, dict) and ("min" in s or "max" in s):
            constraints["max_slides"] = s.get("max")
            constraints["min_slides"] = s.get("min")
        plan["constraints"] = constraints
    if "deck" not in plan:
        plan["deck"] = {"title": plan.get("title") or "",
                        "footer": plan.get("footer") or ""}
    if plan.get("slides") and isinstance(plan["slides"], dict):
        plan["slides"] = None
    slides = plan.get("slides") or []
    out_slides = []
    for s in slides:
        if not isinstance(s, dict):
            continue
        ns = {}
        # top-level slide fields shared by both dialects
        for k in ("title", "layout", "layout_index", "existing_slide", "footer",
                  "date", "bullets", "body2", "figures", "notes", "evidence",
                  "purpose", "role", "index"):
            if k in s:
                ns[k] = s[k]
        if "purpose" not in ns and "role" in ns:
            ns["purpose"] = ROLE_TO_PURPOSE.get(str(ns["role"]).lower(),
                                                str(ns["role"]).lower())
        # dialect B: figure -> figures[0]
        if not ns.get("figures") and s.get("figure"):
            fig = s["figure"]
            item = {}
            if isinstance(fig, dict):
                img = fig.get("image") or fig.get("path")
                if img and figures_dir and not os.path.isabs(img):
                    img = os.path.join(figures_dir, img)
                item = {"path": img,
                        "caption": fig.get("caption") or (fig.get("ref") or ""),
                        "name": fig.get("ref") or "",
                        "ph_idx": fig.get("ph_idx")}
                if fig.get("redraw"):
                    item["redraw_requested"] = True
            elif isinstance(fig, str):
                item = {"path": fig}
            if item.get("path"):
                ns["figures"] = [item]
        # dialect B: speaker_notes -> notes
        if not ns.get("notes") and s.get("speaker_notes"):
            sn = s["speaker_notes"]
            ns["notes"] = sn if isinstance(sn, list) else [sn]
        # dialect B: sources -> evidence
        if not ns.get("evidence") and s.get("sources"):
            ns["evidence"] = {
                "claims": ns.get("bullets") or [],
                "sources": s["sources"],
                "quotes": [x.get("verbatim", "") for x in s["sources"]
                           if isinstance(x, dict) and x.get("verbatim")],
                "confidence": None,
                "uncertainty": [],
            }
        if ns.get("bullets") and all(isinstance(b, str) for b in ns["bullets"]):
            ns["bullets"] = [{"text": b, "level": 0, "emphasis": False}
                             for b in ns["bullets"]]
        if ns.get("body2") and all(isinstance(b, str) for b in ns["body2"]):
            ns["body2"] = [{"text": b} if False else b for b in ns["body2"]]
        out_slides.append(ns)
    plan["slides"] = out_slides
    return plan


def main():
    args = sys.argv[1:]
    plan_path = args[0]
    template_path = args[1]
    out = "presentation.pptx"
    evidence = "slide_evidence.json"
    changes = "change_record.json"
    rules_path = None
    figures_dir = None
    if "--out" in args:
        out = args[args.index("--out") + 1]
    if "--evidence" in args:
        evidence = args[args.index("--evidence") + 1]
    if "--changes" in args:
        changes = args[args.index("--changes") + 1]
    if "--rules" in args:
        rules_path = args[args.index("--rules") + 1]
    if "--figures-dir" in args:
        figures_dir = args[args.index("--figures-dir") + 1]
    rules = DEFAULT_RULES
    if rules_path and os.path.isfile(rules_path):
        loaded = json_load(rules_path)
        if isinstance(loaded, dict) and loaded:
            rules = loaded
    plan = normalize_plan(json_load(plan_path), figures_dir=figures_dir)
    if not isinstance(plan.get("slides"), list):
        raise ValueError("plan.json must contain a 'slides' list")
    builder = DeckBuilder(template_path, plan, rules=rules)
    result = builder.run(out, evidence_path=evidence, change_path=changes)
    print(json.dumps({"deck": out, "evidence": evidence, "changes": changes,
                      **result}, ensure_ascii=False))


if __name__ == "__main__":
    main()
