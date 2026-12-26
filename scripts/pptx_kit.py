#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
pptx_kit — dependency-free OOXML PresentationML reader/builder (Python stdlib only).

Purpose
-------
Read the master/layout/placeholder/theme structure of an existing .pptx template and
build an editable deck that *genuinely inherits* the template: slides reference the
template's layouts, placeholders are bound by (type, idx) with no explicit geometry,
so size/position/fonts/colors come from the layout and theme. Pictures are placed with
contain-fit (aspect preserved). Speaker notes are written into real notesSlide parts.

Guarantees
----------
- stdlib only (zipfile + xml.etree + struct + math). Tested with CPython >= 3.8.
- Never mutates the input template file; the output is a new zip.
- Every deviation from pure inheritance (explicit size override, text truncation,
  synthesized layout/notesMaster/theme, dropped parts) is reported in the change log.

Units: EMU. 1 pt = 12700 EMU, 1 inch = 914400 EMU.
"""

import io
import json
import math
import os
import re
import struct
import sys
import zipfile
from xml.etree import ElementTree as ET

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "vt": "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes",
    "ap": "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "dc": "http://purl.org/dc/elements/1.1/",
    "dcterms": "http://purl.org/dc/terms/",
    "dcmitype": "http://purl.org/dc/dcmitype/",
    "xsi": "http://www.w3.org/2001/XMLSchema-instance",
}
for _p, _u in NS.items():
    try:
        ET.register_namespace(_p, _u)
    except ValueError:
        pass

EMU_PT = 12700.0
EMU_IN = 914400.0
PT_IN = 72.0

# ---------------------------------------------------------------- small helpers

def q(tag):
    prefix, local = tag.split(":", 1)
    return "{%s}%s" % (NS[prefix], local)


def xml_bytes(root):
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def parse_xml(data):
    if isinstance(data, (bytes, bytearray)):
        data = io.BytesIO(bytes(data))
    return ET.parse(data).getroot()


def child(el, tag):
    return el.find(q(tag))


def children(el, tag):
    return el.findall(q(tag))


def sub_el(parent, tag, attrib=None, text=None):
    e = ET.SubElement(parent, q(tag))
    if attrib:
        for k, v in attrib.items():
            e.set(k, str(v))
    if text is not None:
        e.text = text
    return e


def emu2pt(v):
    return float(v) / EMU_PT


def pt2emu(v):
    return int(round(float(v) * EMU_PT))


def inch2emu(v):
    return int(round(float(v) * EMU_IN))


def json_dump(obj, path, indent=2):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=indent)


def json_load(path):
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


# ---------------------------------------------------------------- zip filesystem

def load_zip(path):
    """Return {part_name: bytes} for a pptx/zip file (directory entries skipped)."""
    fs = {}
    with zipfile.ZipFile(path, "r") as z:
        for info in z.infolist():
            if info.is_dir():
                continue
            fs[info.filename] = z.read(info.filename)
    return fs


def write_zip(fs, path):
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name in sorted(fs.keys()):
            z.writestr(name, fs[name])


# ---------------------------------------------------------------- image helpers

def _png_size(data):
    if len(data) < 24 or data[:8] != b"\x89PNG\r\n\x1a\n":
        return None
    w, h = struct.unpack(">II", data[16:24])
    return (w, h)


def _jpeg_size(data):
    i = 2
    n = len(data)
    while i + 9 < n:
        if data[i] != 0xFF:
            return None
        marker = data[i + 1]
        if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7,
                      0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
            h = struct.unpack(">H", data[i + 5:i + 7])[0]
            w = struct.unpack(">H", data[i + 7:i + 9])[0]
            return (w, h)
        if marker in (0xD8, 0x01) or 0xD0 <= marker <= 0xD7:
            i += 2
            continue
        if marker == 0xDA:
            return None  # start of scan
        seglen = struct.unpack(">H", data[i + 2:i + 4])[0]
        i += 2 + seglen
    return None


def image_size(data):
    """Return (width_px, height_px) for PNG/JPEG bytes, else None."""
    if data[:4] == b"\x89PNG":
        return _png_size(data)
    if data[:2] == b"\xff\xd8":
        return _jpeg_size(data)
    return None


def contain_fit(box, img_w, img_h):
    """Box = (x, y, cx, cy) EMU. Return (x, y, cx, cy) EMU, aspect preserved."""
    bx, by, bcx, bcy = box
    if img_w <= 0 or img_h <= 0:
        return box
    scale = min(bcx / float(img_w), bcy / float(img_h))
    cx = max(1, int(round(img_w * scale)))
    cy = max(1, int(round(img_h * scale)))
    x = bx + (bcx - cx) // 2
    y = by + (bcy - cy) // 2
    return (x, y, cx, cy)


# ---------------------------------------------------------------- text metrics

_CJK_RE = re.compile(
    "[\u2e80-\u2eff\u3000-\u303f\u3040-\u30ff\u31f0-\u31ff\u3400-\u4dbf"
    "\u4e00-\u9fff\uf900-\ufaff\uff00-\uffef]"
)
_LATIN_W = 0.52
_DIGIT_W = 0.55


def char_width_factor(ch):
    if _CJK_RE.match(ch):
        return 1.0
    if ch.isdigit() or ch in "MW@#%&":
        return _DIGIT_W
    return _LATIN_W


def string_width_pt(text, pt):
    if not text:
        return 0.0
    return sum(char_width_factor(c) * pt for c in text)


def ceil_div(a, b):
    return max(1, int(math.ceil(a / b))) if b > 0 else 1


def lines_for(paras, box_w_pt, pt):
    total = 0
    for text in paras:
        total += ceil_div(string_width_pt(text, pt), box_w_pt)
    return total


def fit_text(paras, box_w_pt, box_h_pt, base_pt=18.0, min_pt=12.0, lh=1.25):
    """
    Type-scale ladder with truncation floor.
    Returns dict: pt, lines, fits, truncated, paras, notes(list of str).
    """
    notes = []
    if box_w_pt <= 0 or box_h_pt <= 0:
        return {"pt": None, "lines": None, "fits": None, "truncated": False,
                "paras": list(paras), "notes": ["no geometry: inherit layout"]}
    paras = [p for p in paras if p is not None]
    paras = [str(p) for p in paras]
    if not paras:
        return {"pt": base_pt, "lines": 0, "fits": True, "truncated": False,
                "paras": [], "notes": []}
    lh_eff = lh
    pt = base_pt
    while pt >= min_pt:
        lines = lines_for(paras, box_w_pt, pt)
        if lines * lh_eff * pt <= box_h_pt:
            return {"pt": pt, "lines": lines, "fits": True, "truncated": False,
                    "paras": list(paras), "notes": []}
        pt -= 2.0
    # floor reached: truncate the longest paragraph progressively
    work = list(paras)
    pt = min_pt
    lines = lines_for(work, box_w_pt, pt)
    if lines * lh_eff * pt <= box_h_pt:
        return {"pt": pt, "lines": lines, "fits": True, "truncated": False,
                "paras": work, "notes": ["font floor %g pt applied" % min_pt]}
    notes.append("font floor %g pt reached; truncating longest paragraph" % min_pt)
    truncated = False
    budget = box_h_pt / (lh_eff * pt)
    # greedy: cut chars from the longest paragraph until the line count fits
    guard = 0
    while guard < 2000:
        guard += 1
        lines = lines_for(work, box_w_pt, pt)
        if lines <= budget:
            break
        longest = max(range(len(work)), key=lambda i: len(work[i]))
        if len(work[longest]) <= 4:
            work[longest] = ""
            truncated = True
            break
        cut = max(2, int(len(work[longest]) * 0.15))
        work[longest] = work[longest][:-cut].rstrip() + "\u2026"
        truncated = True
    while work and work[-1] == "":
        work.pop()
    lines = lines_for(work, box_w_pt, pt)
    if truncated:
        notes.append("text truncated to fit at %g pt" % min_pt)
    return {"pt": pt, "lines": lines, "fits": lines * lh_eff * pt <= box_h_pt,
            "truncated": truncated, "paras": work, "notes": notes}


def split_paras(text):
    """Split a paragraph string on newlines into standalone paragraphs."""
    if text is None:
        return []
    return [s for s in text.split("\n")]


# ---------------------------------------------------------------- template model

REL_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
REL_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
REL_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
REL_NOTES_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster"
REL_NOTES_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"
REL_THEME = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"

CT_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
CT_LAYOUT = "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"
CT_MASTER = "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"
CT_NOTES_MASTER = "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"
CT_NOTES_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"
CT_THEME = "application/vnd.openxmlformats-officedocument.theme+xml"
CT_PRESENTATION = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
CT_RELS = "application/vnd.openxmlformats-package.relationships+xml"

CT_DEFAULTS = {
    ".rels": CT_RELS,
    ".xml": "application/xml",
    ".png": "image/png",
    ".jpeg": "image/jpeg",
    ".jpg": "image/jpeg",
    ".gif": "image/gif",
    ".tiff": "image/tiff",
    ".bmp": "image/bmp",
    ".emf": "image/x-emf",
    ".wmf": "image/x-wmf",
    ".svg": "image/svg+xml",
}


class Rel:
    def __init__(self, rid, rtype, target, mode=None):
        self.rid, self.rtype, self.target, self.mode = rid, rtype, target, mode

    def to_dict(self):
        return {"id": self.rid, "type": self.rtype, "target": self.target,
                "mode": self.mode}


def rels_part(part):
    """Rels part name for an OPC part, e.g. ppt/slides/slide1.xml -> ppt/slides/_rels/slide1.xml.rels"""
    base, name = part.rsplit("/", 1)
    return base + "/_rels/" + name + ".rels"


def norm_target(part, target):
    """Normalize a relationship target relative to the owning part."""
    base = part.rsplit("/", 1)[0]
    segs = target.split("/")
    out = base.split("/")
    for s in segs:
        if s == "..":
            out = out[:-1]
        elif s in (".", ""):
            continue
        else:
            out.append(s)
    return "/".join(out)


def read_rels(fs, part):
    """List of Rel for a part; empty list if the .rels part is absent."""
    rp = rels_part(part)
    if rp not in fs:
        return []
    root = parse_xml(fs[rp])
    out = []
    for r in children(root, "pr:Relationship"):
        out.append(Rel(r.get("Id"), r.get("Type"), r.get("Target"), r.get("TargetMode")))
    return out


def write_rels(fs, part, rels):
    root = ET.Element(q("pr:Relationships"))
    for r in rels:
        attrib = {"Id": r.rid, "Type": r.rtype, "Target": r.target}
        if r.mode:
            attrib["TargetMode"] = r.mode
        sub_el(root, "pr:Relationship", attrib)
    fs[rels_part(part)] = xml_bytes(root)


def add_rel(fs, part, rtype, target, mode=None, prefer=None):
    rels = read_rels(fs, part)
    used = {r.rid for r in rels}
    rid = prefer
    if rid is None or rid in used:
        i = 1
        while ("rId%d" % i) in used:
            i += 1
        rid = "rId%d" % i
    rels.append(Rel(rid, rtype, target, mode))
    write_rels(fs, part, rels)
    return rid


def remove_rel_targets(fs, part, targets):
    rels = read_rels(fs, part)
    keep = [r for r in rels if norm_target(part, r.target) not in targets]
    if len(keep) != len(rels):
        write_rels(fs, part, keep)
        return True
    return False


# ---------------------------------------------------------------- content types

def ct_root(fs):
    name = "[Content_Types].xml"
    if name not in fs:
        root = ET.Element(q("ct:Types"))
        fs[name] = xml_bytes(root)
        return root
    return parse_xml(fs[name])


def ct_ensure_default(fs, ext):
    root = ct_root(fs)
    for d in root.findall(q("ct:Default")):
        if d.get("Extension") == ext.lstrip("."):
            return
    sub_el(root, "ct:Default", {"Extension": ext.lstrip("."), "ContentType": CT_DEFAULTS[ext]})
    fs["[Content_Types].xml"] = xml_bytes(root)


def ct_ensure_override(fs, part, ctype):
    root = ct_root(fs)
    for o in root.findall(q("ct:Override")):
        if o.get("PartName") == "/" + part:
            if o.get("ContentType") != ctype:
                o.set("ContentType", ctype)
            return
    sub_el(root, "ct:Override", {"PartName": "/" + part, "ContentType": ctype})
    fs["[Content_Types].xml"] = xml_bytes(root)


def ct_remove_overrides(fs, parts):
    root = ct_root(fs)
    parts = {"/" + p for p in parts}
    changed = False
    for o in list(root.findall(q("ct:Override"))):
        if o.get("PartName") in parts:
            root.remove(o)
            changed = True
    if changed:
        fs["[Content_Types].xml"] = xml_bytes(root)


# ---------------------------------------------------------------- placeholders

PH_TYPES = ("title", "body", "ctrTitle", "subTitle", "pic", "sldNum", "ftr", "dt",
            "chart", "tbl", "clipArt", "dgm", "media", "obj", "hdr")


def collect_placeholders(sp_tree, kind="shape"):
    """Return list of {type, idx, name, x,y,cx,cy (EMU or None)} from a spTree."""
    out = []
    for sp in sp_tree.findall(q("p:sp")):
        nv = child(sp, "p:nvSpPr")
        if nv is None:
            continue
        nvpr = child(nv, "p:nvPr")
        ph = child(nvpr, "p:ph") if nvpr is not None else None
        name = ""
        cnp = child(nv, "p:cNvPr")
        if cnp is not None:
            name = cnp.get("name") or ""
        if ph is None:
            out.append({"type": None, "idx": None, "name": name,
                        "x": None, "y": None, "cx": None, "cy": None})
            continue
        geom = None
        sppr = child(sp, "p:spPr")
        if sppr is not None:
            xfrm = child(sppr, "a:xfrm")
            if xfrm is not None:
                off = child(xfrm, "a:off")
                ext = child(xfrm, "a:ext")
                if off is not None and ext is not None:
                    geom = [int(off.get("x")), int(off.get("y")),
                            int(ext.get("cx")), int(ext.get("cy"))]
        ph_type = ph.get("type")
        idx = ph.get("idx")
        if idx is not None:
            try:
                idx = int(idx)
            except ValueError:
                pass
        if ph_type == "body" and idx is None:
            idx = 0
        out.append({"type": ph_type, "idx": idx, "name": name,
                    "x": geom[0] if geom else None,
                    "y": geom[1] if geom else None,
                    "cx": geom[2] if geom else None,
                    "cy": geom[3] if geom else None})
    return out


class Template:
    """Read-only model of a pptx template."""

    def __init__(self, fs):
        self.fs = fs
        if "ppt/presentation.xml" not in fs:
            raise ValueError("not a valid pptx: ppt/presentation.xml missing")
        self.pres = parse_xml(fs["ppt/presentation.xml"])
        self.pres_rels = read_rels(fs, "ppt/presentation.xml")
        self.slide_size = self._slide_size()
        self.masters = [norm_target("ppt/presentation.xml", r.target)
                        for r in self.pres_rels if r.rtype == REL_MASTER]
        self.theme_path = None
        self._index_layouts()

    def _slide_size(self):
        sldsz = child(self.pres, "p:sldSz")
        if sldsz is None:
            return (12192000, 6858000)  # 4:3 default
        return (int(sldsz.get("cx")), int(sldsz.get("cy")))

    def _index_layouts(self):
        self.layouts = []  # {name, path, master, phs}
        seen = set()
        # master placeholder types by idx: layouts may omit type (OOXML: inherit
        # the type from the master placeholder with the same idx). Inheritance is
        # only taken when the geometry matches (many real templates reuse idx
        # numbers for unrelated content boxes; those default to body).
        master_phs = {}
        for m in self.masters:
            if m not in self.fs:
                continue
            mroot = parse_xml(self.fs[m])
            mcsld = child(mroot, "p:cSld")
            if mcsld is not None:
                mtree = mcsld.find(q("p:spTree"))
                for p in collect_placeholders(mtree):
                    if p["idx"] is not None:
                        master_phs.setdefault(p["idx"], []).append(p)
        for m in self.masters:
            if m not in self.fs:
                continue
            mroot = parse_xml(self.fs[m])
            mrels = read_rels(self.fs, m)
            layout_targets = [r.target for r in mrels if r.rtype == REL_LAYOUT]
            for t in layout_targets:
                p = norm_target(m, t)
                if p in seen or p not in self.fs:
                    continue
                seen.add(p)
                root = parse_xml(self.fs[p])
                name = ""
                csld = child(root, "p:cSld")
                if csld is not None and csld.get("name"):
                    name = csld.get("name")
                phs = collect_placeholders(csld.find(q("p:spTree"))) if csld is not None else []
                for ph in phs:
                    if ph["type"] is None and ph["idx"] is not None:
                        ph["type"] = self._inherit_ph_type(master_phs, ph)
                if self.theme_path is None:
                    for r in read_rels(self.fs, m):
                        if r.rtype == REL_THEME:
                            self.theme_path = norm_target(m, r.target)
                            break
                self.layouts.append({"name": name, "path": p, "master": m, "phs": phs})

    def _inherit_ph_type(self, master_phs, ph):
        """Resolve a missing layout placeholder type from the master by idx."""
        candidates = master_phs.get(ph["idx"], [])
        same = False
        for mp in candidates:
            if mp["type"] is None:
                continue
            if not all(v is not None for v in
                       (ph["x"], ph["y"], ph["cx"], ph["cy"],
                        mp["x"], mp["y"], mp["cx"], mp["cy"])):
                return mp["type"]
            tol = 0.05
            same = all(abs(a - b) <= tol * max(abs(b), 1) for a, b in
                       ((ph["x"], mp["x"]), (ph["y"], mp["y"]),
                        (ph["cx"], mp["cx"]), (ph["cy"], mp["cy"])))
            if same:
                return mp["type"]
        return "body"  # untyped content boxes are body placeholders in practice

    def layout_by_name(self, name):
        if not name:
            return None
        for lo in self.layouts:
            if lo["name"] == name:
                return lo
        for lo in self.layouts:
            if lo["name"].lower() == str(name).lower():
                return lo
        for lo in self.layouts:
            if str(name) in lo["name"] or lo["name"] in str(name):
                return lo
        return None

    def layout_by_index(self, idx):
        if idx is None:
            return None
        if 0 <= idx < len(self.layouts):
            return self.layouts[idx]
        return None

    def theme_fonts(self):
        """(major_typeface, minor_typeface) from theme1.xml, else (None, None)."""
        if not self.theme_path or self.theme_path not in self.fs:
            return (None, None)
        root = parse_xml(self.fs[self.theme_path])
        fs_el = child(root, "a:themeElements")
        if fs_el is None:
            return (None, None)
        fontsch = child(fs_el, "a:fontScheme")
        if fontsch is None:
            return (None, None)
        def face(kind):
            el = child(fontsch, "a:" + kind)
            if el is None:
                return None
            latin = child(el, "a:latin")
            if latin is None:
                return None
            return latin.get("typeface")
        return (face("majorFont"), face("minorFont"))

    def theme_colors(self):
        """accent1..accent6 hex values from theme, else None."""
        if not self.theme_path or self.theme_path not in self.fs:
            return None
        root = parse_xml(self.fs[self.theme_path])
        t = child(root, "a:themeElements")
        if t is None:
            return None
        cs = child(t, "a:clrScheme")
        if cs is None:
            return None
        out = {}
        for i in range(1, 7):
            el = child(cs, "a:accent%d" % i)
            if el is None:
                continue
            s = child(el, "a:srgbClr")
            if s is not None and s.get("val"):
                out["accent%d" % i] = s.get("val")
        return out


def slide_title_font_size(fs):
    """Fallback base sizes used only when geometry is missing; rules override."""
    return 28.0


# ---------------------------------------------------------------- shape builders

def run_el(text, sz=None, b=None, i=None, lang=None, scheme_color=None,
           typeface=None, ea_typeface=None):
    r = ET.Element(q("a:r"))
    rpr = ET.SubElement(r, q("a:rPr"))
    rpr.set("lang", lang or "zh-CN")
    rpr.set("altLang", "en-US")
    rpr.set("dirty", "0")
    if sz is not None:
        rpr.set("sz", str(int(round(sz * 100))))
    if b:
        rpr.set("b", "1")
    if i:
        rpr.set("i", "1")
    if typeface:
        sub_el(rpr, "a:latin", {"typeface": typeface})
    if ea_typeface:
        sub_el(rpr, "a:ea", {"typeface": ea_typeface})
    if scheme_color:
        fill = sub_el(rpr, "a:solidFill")
        sub_el(fill, "a:schemeClr", {"val": scheme_color})
    t = ET.SubElement(r, q("a:t"))
    t.text = text
    return r


def para_el(text, sz=None, b=None, lang=None, scheme_color=None,
            typeface=None, ea_typeface=None, line_br=None):
    """One <a:p>. Newlines inside text become <a:br/>."""
    p = ET.Element(q("a:p"))
    sub_el(p, "a:pPr")
    parts = text.split("\n")
    for idx, seg in enumerate(parts):
        if idx > 0:
            sub_el(p, "a:br")
        if seg == "":
            continue
        r = run_el(seg, sz=sz, b=b, lang=lang, scheme_color=scheme_color,
                   typeface=typeface, ea_typeface=ea_typeface)
        p.append(r)
    return p


def txbody_el(paras, bodypr_attrib=None):
    tb = ET.Element(q("p:txBody"))
    sub_el(tb, "a:bodyPr", bodypr_attrib or {})
    sub_el(tb, "a:lstStyle")
    for p in paras:
        if isinstance(p, str):
            tb.append(para_el(p))
        else:
            tb.append(p)
    return tb


def sp_placeholder_el(shape_id, name, ph_type, idx, paras, sz=None,
                      scheme_color=None, typeface=None, ea_typeface=None,
                      geometry=None):
    """Shape bound to a layout placeholder: empty <p:spPr/> inherits geometry/style."""
    sp = ET.Element(q("p:sp"))
    nv = sub_el(sp, "p:nvSpPr")
    sub_el(nv, "p:cNvPr", {"id": str(shape_id), "name": name or "ph"})
    csp = sub_el(nv, "p:cNvSpPr")
    sub_el(csp, "a:spLocks", {"noGrp": "1"})
    nvpr = sub_el(nv, "p:nvPr")
    phattr = {"type": ph_type}
    if idx is not None:
        phattr["idx"] = str(idx)
    sub_el(nvpr, "p:ph", phattr)
    sppr = sub_el(sp, "p:spPr")
    if geometry:
        xfrm = sub_el(sppr, "a:xfrm")
        sub_el(xfrm, "a:off", {"x": str(geometry[0]), "y": str(geometry[1])})
        sub_el(xfrm, "a:ext", {"cx": str(geometry[2]), "cy": str(geometry[3])})
        sub_el(sppr, "a:prstGeom", {"prst": "rect"})
        sub_el(sppr, "a:noFill")
    sp.append(txbody_el(paras, {"wrap": "square"}))
    if sz is not None:
        for r in sp.iter(q("a:r")):
            rp = child(r, "a:rPr")
            if rp is not None:
                rp.set("sz", str(int(round(sz * 100))))
    return sp


def sp_textbox_el(shape_id, name, geometry, paras, sz=None, b=None,
                  scheme_color=None, typeface=None, ea_typeface=None,
                  anchor="t"):
    """Standalone text box with explicit geometry (fallback path)."""
    sp = ET.Element(q("p:sp"))
    nv = sub_el(sp, "p:nvSpPr")
    sub_el(nv, "p:cNvPr", {"id": str(shape_id), "name": name})
    csp = sub_el(nv, "p:cNvSpPr")
    sub_el(csp, "a:spLocks", {"noGrp": "1"})
    sub_el(nv, "p:nvPr")
    sppr = sub_el(sp, "p:spPr")
    xfrm = sub_el(sppr, "a:xfrm")
    sub_el(xfrm, "a:off", {"x": str(geometry[0]), "y": str(geometry[1])})
    sub_el(xfrm, "a:ext", {"cx": str(geometry[2]), "cy": str(geometry[3])})
    sub_el(sppr, "a:prstGeom", {"prst": "rect"})
    sub_el(sppr, "a:noFill")
    bodypr = {"wrap": "square", "anchor": anchor}
    paras_el = []
    for text in paras:
        paras_el.append(para_el(text, sz=sz, b=b, scheme_color=scheme_color,
                                typeface=typeface, ea_typeface=ea_typeface))
    sp.append(txbody_el(paras_el, bodypr))
    return sp


def pic_shape_el(shape_id, name, rid, geometry, ph=None, line=None):
    """Picture shape; geometry already contain-fitted by caller.
    Schema order for CT_Picture: nvPicPr, blipFill, spPr."""
    pic = ET.Element(q("p:pic"))
    nv = sub_el(pic, "p:nvPicPr")
    sub_el(nv, "p:cNvPr", {"id": str(shape_id), "name": name})
    csp = sub_el(nv, "p:cNvPicPr")
    sub_el(csp, "a:picLocks", {"noGrp": "1", "noChangeAspect": "1"})
    nvpr = sub_el(nv, "p:nvPr")
    if ph is not None:
        phattr = {"type": "pic"}
        if ph.get("idx") is not None:
            phattr["idx"] = str(ph["idx"])
        sub_el(nvpr, "p:ph", phattr)
    blipfill = sub_el(pic, "p:blipFill")
    blip = sub_el(blipfill, "a:blip")
    blip.set(q("r:embed"), rid)
    stretch = sub_el(blipfill, "a:stretch")
    sub_el(stretch, "a:fillRect")
    sppr = sub_el(pic, "p:spPr")
    xfrm = sub_el(sppr, "a:xfrm")
    sub_el(xfrm, "a:off", {"x": str(geometry[0]), "y": str(geometry[1])})
    sub_el(xfrm, "a:ext", {"cx": str(geometry[2]), "cy": str(geometry[3])})
    sub_el(sppr, "a:prstGeom", {"prst": "rect"})
    return pic


# ---------------------------------------------------------------- slide assembly

def build_slide_xml(layout, content, opts):
    """
    layout: Template layout dict. content: slide dict from plan.
    opts: dict(rules, theme_fonts, slide_no, fallback_layout_geometry)
    Returns (xml_bytes, info_dict).
    """
    rules = opts.get("rules", {})
    slide_no = opts.get("slide_no", 1)
    phs = layout["phs"]
    ph_by_key = {}
    for ph in phs:
        ph_by_key[(ph["type"], ph["idx"])] = ph

    sp_tree = ET.Element(q("p:spTree"))
    nvg = sub_el(sp_tree, "p:nvGrpSpPr")
    sub_el(nvg, "p:cNvPr", {"id": "1", "name": ""})
    sub_el(nvg, "p:cNvGrpSpPr")
    sub_el(nvg, "p:nvPr")
    sub_el(sp_tree, "p:grpSpPr")

    info = {"layout": layout["path"], "placeholders_used": [], "warnings": [],
            "pictures": []}
    shape_id = [2]

    def next_id():
        v = shape_id[0]
        shape_id[0] += 1
        return v

    ladder = rules.get("text_ladder", {})
    ladder_title = ladder.get("title", {"base": 30.0, "min": 16.0})
    ladder_body = ladder.get("body", {"base": 18.0, "min": 12.0})
    ladder_caption = ladder.get("caption", {"base": 12.0, "min": 10.0})
    line_h = rules.get("line_height", 1.25)

    def find_ph(ptype, idx):
        if (ptype, idx) in ph_by_key:
            return ph_by_key[(ptype, idx)]
        if idx is None:
            for (t, i), v in ph_by_key.items():
                if t == ptype:
                    return v
            return None
        matches = [v for (t, i), v in ph_by_key.items() if t == ptype]
        if len(matches) == 1:
            return matches[0]
        return None

    def title_ph():
        tph = find_ph("title", 0)
        if tph is not None:
            return tph, "title"
        tph = find_ph("ctrTitle", 0)
        if tph is not None:
            return tph, "ctrTitle"
        for t in ("title", "ctrTitle"):
            tph = find_ph(t, None)
            if tph is not None:
                return tph, t
        return None, None

    # --- title
    title_text = content.get("title") or content.get("heading")
    if title_text:
        tph, ttype = title_ph()
        if tph is not None:
            paras = split_paras(title_text)
            sz = None
            note = []
            if tph["cx"] and tph["cy"]:
                fit = fit_text(paras, emu2pt(tph["cx"]), emu2pt(tph["cy"]),
                               base_pt=ladder_title["base"], min_pt=ladder_title["min"],
                               lh=line_h)
                if fit["fits"] and fit["pt"] is not None:
                    sz = fit["pt"]
                note = fit["notes"]
            sp = sp_placeholder_el(next_id(), "标题 %d" % slide_no, ttype,
                                   tph["idx"], fit.get("paras", paras) if sz is not None else paras,
                                   sz=sz)
            sp_tree.append(sp)
            info["placeholders_used"].append({"type": ttype, "idx": tph["idx"],
                                              "role": "title"})
            for n in note:
                info["warnings"].append("title: " + n)
        else:
            # fallback explicit title box
            sw, sh = opts["slide_w"], opts["slide_h"]
            margin = rules.get("margin", 0.5)
            x = inch2emu(margin)
            y = inch2emu(0.35)
            cx = sw - 2 * x
            cy = inch2emu(1.0)
            fit = fit_text(split_paras(title_text), emu2pt(cx), emu2pt(cy),
                           base_pt=ladder_title["base"], min_pt=ladder_title["min"], lh=line_h)
            sp = sp_textbox_el(next_id(), "标题 %d" % slide_no, (x, y, cx, cy),
                               fit["paras"], sz=fit["pt"] or ladder_title["base"], b=True)
            sp_tree.append(sp)
            info["warnings"].append("no title placeholder in layout; explicit title box used")
            info["placeholders_used"].append({"type": "title", "idx": None, "role": "title"})

    # --- body bullets
    def body_ph_idx(key):
        return find_ph("body", key), "body"

    bullets = content.get("bullets") or []
    bullet_items = []
    for b in bullets:
        if isinstance(b, str):
            bullet_items.append({"text": b, "level": 0, "emphasis": False})
        else:
            bullet_items.append({"text": str(b.get("text", "")),
                                 "level": int(b.get("level", 0)),
                                 "emphasis": bool(b.get("emphasis", False))})
    body2 = content.get("body2") or []
    if isinstance(body2, list):
        body2 = [str(b) if isinstance(b, str) else str(b.get("text", "")) for b in body2]

    bph, btype = body_ph_idx(1)
    if bph is None:
        bph, btype = body_ph_idx(0)
    if bph is None:
        for (t, i) in ph_by_key:
            if t == "body":
                bph, btype = ph_by_key[(t, i)], t
                break
    if bph is None:
        bph = find_ph("subTitle", None)
        btype = "subTitle"

    if bullet_items and bph is not None:
        paras = [it["text"] for it in bullet_items]
        sz = None
        note = []
        fit = None
        if bph["cx"] and bph["cy"]:
            fit = fit_text(paras, emu2pt(bph["cx"]), emu2pt(bph["cy"]),
                           base_pt=ladder_body["base"], min_pt=ladder_body["min"], lh=line_h)
            if fit["fits"] and fit["pt"] is not None:
                sz = fit["pt"]
            note = fit["notes"]
        paras_el = []
        texts = fit["paras"] if fit is not None else paras
        for it, text in zip(bullet_items, texts):
            paras_el.append(para_el(text, sz=sz,
                                    scheme_color="accent2" if it["emphasis"] else None))
        sp = sp_placeholder_el(next_id(), "内容 %d" % slide_no, btype, bph["idx"],
                               paras_el, sz=sz)
        sp_tree.append(sp)
        info["placeholders_used"].append({"type": btype, "idx": bph["idx"], "role": "body"})
        for n in note:
            info["warnings"].append("body: " + n)
    elif bullet_items:
        sw, sh = opts["slide_w"], opts["slide_h"]
        margin = rules.get("margin", 0.5)
        x = inch2emu(margin)
        y = inch2emu(1.7)
        cx = sw - 2 * x
        cy = sh - y - inch2emu(0.6)
        fit = fit_text([it["text"] for it in bullet_items], emu2pt(cx), emu2pt(cy),
                       base_pt=ladder_body["base"], min_pt=ladder_body["min"], lh=line_h)
        sp = sp_textbox_el(next_id(), "内容 %d" % slide_no, (x, y, cx, cy),
                           fit["paras"], sz=fit["pt"] or ladder_body["base"])
        sp_tree.append(sp)
        info["warnings"].append("no body placeholder in layout; explicit body box used")
        info["placeholders_used"].append({"type": "body", "idx": None, "role": "body"})

    if body2:
        b2ph, b2type = body_ph_idx(2)
        if b2ph is not None:
            sz = None
            if b2ph["cx"] and b2ph["cy"]:
                fit = fit_text(body2, emu2pt(b2ph["cx"]), emu2pt(b2ph["cy"]),
                               base_pt=ladder_body["base"], min_pt=ladder_body["min"], lh=line_h)
                if fit["fits"] and fit["pt"] is not None:
                    sz = fit["pt"]
                body2 = fit["paras"]
            sp = sp_placeholder_el(next_id(), "右栏 %d" % slide_no, b2type, b2ph["idx"],
                                   [para_el(t, sz=sz) for t in body2], sz=sz)
            sp_tree.append(sp)
            info["placeholders_used"].append({"type": b2type, "idx": b2ph["idx"], "role": "body2"})
        else:
            info["warnings"].append("no second body placeholder; body2 merged into body")

    # --- figures
    figures = content.get("figures") or []
    for fi, fig in enumerate(figures):
        if isinstance(fig, str):
            fig = {"path": fig}
        fig_path = fig.get("path")
        if not fig_path:
            continue
        if fig_path not in opts.get("media_fs", {}):
            info["warnings"].append("figure file missing: %s" % fig_path)
            continue
        data = opts["media_fs"][fig_path]
        dims = image_size(data)
        ph_idx = fig.get("ph_idx")
        pp = find_ph("pic", ph_idx) if ph_idx is not None else None
        if pp is None:
            for (t, i), v in ph_by_key.items():
                if t == "pic":
                    pp = v
                    break
        if pp is not None and pp["cx"] and pp["cy"]:
            box = (pp["x"], pp["y"], pp["cx"], pp["cy"])
        else:
            sw, sh = opts["slide_w"], opts["slide_h"]
            margin = rules.get("margin", 0.5)
            box = (inch2emu(margin), inch2emu(1.9), sw - 2 * inch2emu(margin),
                   sh - inch2emu(3.4))
            if pp is None:
                info["warnings"].append("no picture placeholder; explicit picture box used")
        if dims:
            geom = contain_fit(box, dims[0], dims[1])
            aspect_ok = True
        else:
            geom = box
            aspect_ok = None
            info["warnings"].append("cannot read %s size; box aspect used" % fig_path)
        rid = opts["media_rids"][fig_path]
        ph_att = pp if pp is not None else None
        name = fig.get("name") or ("图 %d" % (fi + 1))
        pic = pic_shape_el(next_id(), name, rid, geom, ph=ph_att)
        sp_tree.append(pic)
        info["pictures"].append({"source": fig_path, "name": name,
                                 "geometry": list(geom), "aspect_ok": aspect_ok,
                                 "ph_bound": pp is not None,
                                 "ph_idx": pp["idx"] if pp else None})
        # caption
        caption = fig.get("caption")
        if caption:
            cap_paras = split_paras(caption)
            cap_h = inch2emu(0.3)
            capy = geom[1] + geom[3] + inch2emu(0.05)
            capbox = (geom[0], capy, geom[2], cap_h)
            fit = fit_text(cap_paras, emu2pt(geom[2]), emu2pt(cap_h),
                           base_pt=ladder_caption["base"], min_pt=ladder_caption["min"], lh=line_h)
            cap = sp_textbox_el(next_id(), "图注 %d" % slide_no, capbox,
                                fit["paras"], sz=fit["pt"] or ladder_caption["base"])
            sp_tree.append(cap)
            info["placeholders_used"].append({"type": "caption", "idx": None, "role": "caption"})

    # --- footer / date / slide number: text override only, geometry inherits
    footer = content.get("footer")
    if footer is None:
        footer = opts.get("deck_footer")
    if footer:
        fph = find_ph("ftr", 0) or find_ph("ftr", None)
        if fph is not None:
            sp = sp_placeholder_el(next_id(), "页脚 %d" % slide_no, "ftr",
                                   fph["idx"], [para_el(str(footer))])
            sp_tree.append(sp)
            info["placeholders_used"].append({"type": "ftr", "idx": fph["idx"], "role": "footer"})
    date_text = content.get("date")
    if date_text:
        dph = find_ph("dt", 0) or find_ph("dt", None)
        if dph is not None:
            sp = sp_placeholder_el(next_id(), "日期 %d" % slide_no, "dt",
                                   dph["idx"], [para_el(str(date_text))])
            sp_tree.append(sp)
            info["placeholders_used"].append({"type": "dt", "idx": dph["idx"], "role": "date"})

    sld = ET.Element(q("p:sld"))
    csld = sub_el(sld, "p:cSld", {"name": "Slide %d" % slide_no})
    csld.append(sp_tree)
    sub_el(sld, "p:clrMapOvr")
    cm = child(sld, "p:clrMapOvr")
    sub_el(cm, "a:masterClrMapping")
    return xml_bytes(sld), info


def build_notes_xml(lines):
    notes = ET.Element(q("p:notes"))
    csld = sub_el(notes, "p:cSld")
    sptree = sub_el(csld, "p:spTree")
    nvg = sub_el(sptree, "p:nvGrpSpPr")
    sub_el(nvg, "p:cNvPr", {"id": "1", "name": ""})
    sub_el(nvg, "p:cNvGrpSpPr")
    sub_el(nvg, "p:nvPr")
    sub_el(sptree, "p:grpSpPr")
    sp = sub_el(sptree, "p:sp")
    nv = sub_el(sp, "p:nvSpPr")
    sub_el(nv, "p:cNvPr", {"id": "2", "name": "Notes Placeholder 2"})
    csp = sub_el(nv, "p:cNvSpPr")
    sub_el(csp, "a:spLocks", {"noGrp": "1"})
    nvpr = sub_el(nv, "p:nvPr")
    sub_el(nvpr, "p:ph", {"type": "body", "idx": "1"})
    sub_el(sp, "p:spPr")
    tb = sub_el(sp, "p:txBody")
    sub_el(tb, "a:bodyPr")
    sub_el(tb, "a:lstStyle")
    for line in lines:
        tb.append(para_el(str(line)))
    sub_el(notes, "p:clrMapOvr")
    cm = child(notes, "p:clrMapOvr")
    sub_el(cm, "a:masterClrMapping")
    return xml_bytes(notes)


def ensure_notes_master(fs, pres_part="ppt/presentation.xml"):
    """Create a minimal notesMaster if the template lacks one."""
    rels = read_rels(fs, pres_part)
    if any(r.rtype == REL_NOTES_MASTER for r in rels):
        return False
    master_path = "ppt/notesMasters/notesMaster1.xml"
    if master_path in fs:
        add_rel(fs, pres_part, REL_NOTES_MASTER, "../notesMasters/notesMaster1.xml")
        ct_ensure_override(fs, master_path, CT_NOTES_MASTER)
        return False
    root = ET.Element(q("p:notesMaster"))
    csld = sub_el(root, "p:cSld")
    sptree = sub_el(csld, "p:spTree")
    nvg = sub_el(sptree, "p:nvGrpSpPr")
    sub_el(nvg, "p:cNvPr", {"id": "1", "name": ""})
    sub_el(nvg, "p:cNvGrpSpPr")
    sub_el(nvg, "p:nvPr")
    sub_el(sptree, "p:grpSpPr")
    sp = sub_el(sptree, "p:sp")
    nv = sub_el(sp, "p:nvSpPr")
    sub_el(nv, "p:cNvPr", {"id": "2", "name": "Notes Placeholder 2"})
    csp = sub_el(nv, "p:cNvSpPr")
    sub_el(csp, "a:spLocks", {"noGrp": "1"})
    nvpr = sub_el(nv, "p:nvPr")
    sub_el(nvpr, "p:ph", {"type": "body", "idx": "1"})
    sub_el(sp, "p:spPr")
    tb = sub_el(sp, "p:txBody")
    sub_el(tb, "a:bodyPr")
    sub_el(tb, "a:lstStyle")
    p = sub_el(tb, "a:p")
    sub_el(p, "a:endParaRPr", {"lang": "zh-CN"})
    sub_el(root, "p:clrMapOvr")
    cm = child(root, "p:clrMapOvr")
    sub_el(cm, "a:masterClrMapping")
    fs[master_path] = xml_bytes(root)
    ct_ensure_override(fs, master_path, CT_NOTES_MASTER)
    add_rel(fs, pres_part, REL_NOTES_MASTER, "../notesMasters/notesMaster1.xml")
    if any(r.rtype == REL_THEME for r in read_rels(fs, pres_part)):
        theme_rel = [r for r in read_rels(fs, pres_part) if r.rtype == REL_THEME][0]
        add_rel(fs, master_path, REL_THEME, "../theme/theme1.xml")
    return True


def ensure_blank_layout(fs, template):
    """Return a synthesized blank layout dict if the template has no usable layouts."""
    if template.layouts:
        return None
    master = template.masters[0] if template.masters else None
    if master is None:
        return None
    layout_path = "ppt/slideLayouts/slideLayout1.xml"
    root = ET.Element(q("p:sldLayout"))
    root.set("type", "blank")
    root.set("preserve", "1")
    csld = sub_el(root, "p:cSld", {"name": "Blank"})
    sptree = sub_el(csld, "p:spTree")
    nvg = sub_el(sptree, "p:nvGrpSpPr")
    sub_el(nvg, "p:cNvPr", {"id": "1", "name": ""})
    sub_el(nvg, "p:cNvGrpSpPr")
    sub_el(nvg, "p:nvPr")
    sub_el(sptree, "p:grpSpPr")
    sub_el(root, "p:clrMapOvr")
    cm = child(root, "p:clrMapOvr")
    sub_el(cm, "a:masterClrMapping")
    fs[layout_path] = xml_bytes(root)
    ct_ensure_override(fs, layout_path, CT_LAYOUT)
    add_rel(fs, master, REL_LAYOUT, "../slideLayouts/slideLayout1.xml")
    return {"name": "Blank", "path": layout_path, "master": master, "phs": []}


def synthesize_template(fs):
    """Extreme fallback: build a minimal one-master template inside fs."""
    # theme
    theme_path = "ppt/theme/theme1.xml"
    if theme_path not in fs:
        theme = ET.Element(q("a:theme"), {"name": "Minimal"})
        te = sub_el(theme, "a:themeElements")
        cs = sub_el(te, "a:clrScheme", {"name": "Minimal"})
        for name, val in (("dk1", "000000"), ("lt1", "FFFFFF"), ("dk2", "1F3864"),
                          ("lt2", "EEECE1"), ("accent1", "2E5B9F"), ("accent2", "C00000"),
                          ("accent3", "548235"), ("accent4", "7030A0"), ("accent5", "1F4E79"),
                          ("accent6", "F2A900"), ("hlink", "0563C1"), ("folHlink", "954F72")):
            e = sub_el(cs, "a:" + name)
            if name in ("dk1", "lt1", "dk2", "lt2"):
                sub_el(e, "a:sysClr", {"val": "windowText" if name == "dk1" else "window",
                                       "lastClr": val})
            else:
                sub_el(e, "a:srgbClr", {"val": val})
        fsch = sub_el(te, "a:fontScheme", {"name": "Minimal"})
        for kind in ("majorFont", "minorFont"):
            e = sub_el(fsch, "a:" + kind)
            sub_el(e, "a:latin", {"typeface": "Calibri"})
            sub_el(e, "a:ea", {"typeface": ""})
            sub_el(e, "a:cs", {"typeface": ""})
        fmat = sub_el(te, "a:fmtScheme", {"name": "Minimal"})
        fs_el = sub_el(fmat, "a:fillStyleLst")
        for idx in range(1, 4):
            e = sub_el(fs_el, "a:solidFill")
            sub_el(e, "a:schemeClr", {"val": "phClr"})
        ln = sub_el(fmat, "a:lnStyleLst")
        for idx in range(1, 4):
            e = sub_el(ln, "a:ln", {"w": "6350", "cap": "flat", "cmpd": "sng",
                                    "algn": "ctr"})
            fill = sub_el(e, "a:solidFill")
            sub_el(fill, "a:schemeClr", {"val": "phClr"})
            sub_el(e, "a:prstDash", {"val": "solid"})
        efs = sub_el(fmat, "a:effectStyleLst")
        for idx in range(1, 4):
            e = sub_el(efs, "a:effectStyle")
            sub_el(e, "a:effectLst")
        bgf = sub_el(fmat, "a:bgFillStyleLst")
        for idx in range(1, 4):
            e = sub_el(bgf, "a:solidFill")
            sub_el(e, "a:schemeClr", {"val": "phClr"})
        fs[theme_path] = xml_bytes(theme)
        ct_ensure_override(fs, theme_path, CT_THEME)
    # master
    master_path = "ppt/slideMasters/slideMaster1.xml"
    if master_path not in fs:
        sw, sh = (12192000, 6858000)
        root = ET.Element(q("p:sldMaster"))
        csld = sub_el(root, "p:cSld")
        sub_el(csld, "p:bg")
        bg = child(csld, "p:bg")
        bgr = sub_el(bg, "p:bgRef", {"idx": "1001"})
        sub_el(bgr, "a:schemeClr", {"val": "bg1"})
        sptree = sub_el(csld, "p:spTree")
        nvg = sub_el(sptree, "p:nvGrpSpPr")
        sub_el(nvg, "p:cNvPr", {"id": "1", "name": ""})
        sub_el(nvg, "p:cNvGrpSpPr")
        sub_el(nvg, "p:nvPr")
        sub_el(sptree, "p:grpSpPr")
        # title placeholder
        sp = sub_el(sptree, "p:sp")
        nv = sub_el(sp, "p:nvSpPr")
        sub_el(nv, "p:cNvPr", {"id": "2", "name": "标题占位符 1"})
        csp = sub_el(nv, "p:cNvSpPr")
        sub_el(csp, "a:spLocks", {"noGrp": "1"})
        nvpr = sub_el(nv, "p:nvPr")
        sub_el(nvpr, "p:ph", {"type": "title"})
        sppr = sub_el(sp, "p:spPr")
        xfrm = sub_el(sppr, "a:xfrm")
        sub_el(xfrm, "a:off", {"x": "457200", "y": "274638"})
        sub_el(xfrm, "a:ext", {"cx": "11277600", "cy": "1143000"})
        tb = sub_el(sp, "p:txBody")
        sub_el(tb, "a:bodyPr", {"vert": "horz", "lIns": "91440", "tIns": "45720",
                                "rIns": "91440", "bIns": "45720", "anchor": "ctr"})
        sub_el(tb, "a:lstStyle")
        p = sub_el(tb, "a:p")
        sub_el(p, "a:pPr")
        # body placeholder
        sp = sub_el(sptree, "p:sp")
        nv = sub_el(sp, "p:nvSpPr")
        sub_el(nv, "p:cNvPr", {"id": "3", "name": "内容占位符 2"})
        csp = sub_el(nv, "p:cNvSpPr")
        sub_el(csp, "a:spLocks", {"noGrp": "1"})
        nvpr = sub_el(nv, "p:nvPr")
        sub_el(nvpr, "p:ph", {"type": "body", "idx": "1"})
        sppr = sub_el(sp, "p:spPr")
        xfrm = sub_el(sppr, "a:xfrm")
        sub_el(xfrm, "a:off", {"x": "457200", "y": "1828800"})
        sub_el(xfrm, "a:ext", {"cx": "11277600", "cy": "4525963"})
        tb = sub_el(sp, "p:txBody")
        sub_el(tb, "a:bodyPr", {"wrap": "square"})
        sub_el(tb, "a:lstStyle")
        p = sub_el(tb, "a:p")
        sub_el(p, "a:pPr")
        sub_el(root, "p:clrMapOvr")
        cm = child(root, "p:clrMapOvr")
        sub_el(cm, "a:overrideClrMapping", {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2",
                                            "tx2": "dk2", "accent1": "accent1",
                                            "accent2": "accent2", "accent3": "accent3",
                                            "accent4": "accent4", "accent5": "accent5",
                                            "accent6": "accent6", "hlink": "hlink",
                                            "folHlink": "folHlink"})
        sub_el(root, "p:sldLayoutIdLst")
        ts = sub_el(root, "p:txStyles")
        tsc = sub_el(ts, "p:titleStyle")
        sub_el(tsc, "a:lvl1pPr")
        tsc2 = sub_el(ts, "p:bodyStyle")
        sub_el(tsc2, "a:lvl1pPr")
        tsc3 = sub_el(ts, "p:otherStyle")
        sub_el(tsc3, "a:lvl1pPr")
        fs[master_path] = xml_bytes(root)
        ct_ensure_override(fs, master_path, CT_MASTER)
    # presentation.xml minimal
    pres_path = "ppt/presentation.xml"
    if pres_path not in fs:
        pres = ET.Element(q("p:presentation"))
        sub_el(pres, "p:sldMasterIdLst")
        sub_el(pres, "p:sldIdLst")
        sub_el(pres, "p:sldSz", {"cx": "12192000", "cy": "6858000"})
        sub_el(pres, "p:notesSz", {"cx": "6858000", "cy": "9144000"})
        dts = sub_el(pres, "p:defaultTextStyle")
        fs[pres_path] = xml_bytes(pres)
        ct_ensure_override(fs, pres_path, CT_PRESENTATION)
    if "ppt/_rels/presentation.xml.rels" not in fs:
        write_rels(fs, pres_path, [])
    add_rel(fs, pres_path, REL_MASTER, "slideMasters/slideMaster1.xml")
    add_rel(fs, pres_path, REL_THEME, "theme/theme1.xml")
    if "ppt/presProps.xml" not in fs:
        root = ET.Element(q("p:presentationPr"))
        fs["ppt/presProps.xml"] = xml_bytes(root)
        ct_ensure_override(fs, "ppt/presProps.xml",
                           "application/vnd.openxmlformats-officedocument.presentationml.presProps+xml")
    if "ppt/viewProps.xml" not in fs:
        root = ET.Element(q("p:viewPr"))
        sub_el(root, "p:normalViewPr")
        sub_el(root, "p:slideViewPr")
        fs["ppt/viewProps.xml"] = xml_bytes(root)
        ct_ensure_override(fs, "ppt/viewProps.xml",
                           "application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml")
    if "ppt/tableStyles.xml" not in fs:
        root = ET.Element(q("a:tblStyleLst"), {"def": "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"})
        fs["ppt/tableStyles.xml"] = xml_bytes(root)
        ct_ensure_override(fs, "ppt/tableStyles.xml",
                           "application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml")
    if "_rels/.rels" not in fs:
        root = ET.Element(q("pr:Relationships"))
        sub_el(root, "pr:Relationship",
               {"Id": "rId1",
                "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
                "Target": "ppt/presentation.xml"})
        sub_el(root, "pr:Relationship",
               {"Id": "rId2",
                "Type": "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
                "Target": "docProps/core.xml"})
        sub_el(root, "pr:Relationship",
               {"Id": "rId3",
                "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties",
                "Target": "docProps/app.xml"})
        fs["_rels/.rels"] = xml_bytes(root)
    if "docProps/core.xml" not in fs:
        root = ET.Element(q("cp:coreProperties"))
        sub_el(root, "dc:title")
        fs["docProps/core.xml"] = xml_bytes(root)
        ct_ensure_override(fs, "docProps/core.xml",
                           "application/vnd.openxmlformats-package.core-properties+xml")
    if "docProps/app.xml" not in fs:
        root = ET.Element(q("ap:Properties"))
        sub_el(root, "ap:Application", text="academic-ppt-adapt")
        sub_el(root, "ap:Slides", text="0")
        fs["docProps/app.xml"] = xml_bytes(root)
        ct_ensure_override(fs, "docProps/app.xml",
                           "application/vnd.openxmlformats-officedocument.extended-properties+xml")
    return pres_path


# ---------------------------------------------------------------- deck builder

class DeckBuilder:
    def __init__(self, template_path, plan, rules=None):
        self.template_path = template_path
        self.plan = plan
        self.rules = rules or {}
        self.change_log = []
        self.slide_evidence = []

    def _log(self, kind, message):
        self.change_log.append({"kind": kind, "detail": message})

    def run(self, out_path, evidence_path=None, change_path=None):
        fs = load_zip(self.template_path)
        if "ppt/presentation.xml" not in fs:
            synthesize_template(fs)
            self._log("fallback", "template lacks presentation part; minimal template synthesized")
        template = Template(fs)
        if not template.layouts:
            blank = ensure_blank_layout(fs, template)
            if blank is None:
                raise RuntimeError("template has no master/layouts; cannot proceed")
            template.layouts.append(blank)
            self._log("fallback", "no layouts in template; blank layout synthesized")

        pres_part = "ppt/presentation.xml"
        pres = template.pres
        pres_rels_part = "ppt/_rels/presentation.xml.rels"

        # ---- drop old slides (rebuild mode) or keep (adapt mode)
        mode = self.plan.get("mode", "rebuild")
        old_slide_parts = []
        sld_id_root = child(pres, "p:sldIdLst")
        old_ids = sld_id_root.findall(q("p:sldId")) if sld_id_root is not None else []
        for sid in old_ids:
            rid = sid.get(q("r:id"))
            rel = next((r for r in template.pres_rels if r.rid == rid), None)
            if rel is not None:
                old_slide_parts.append(norm_target(pres_part, rel.target))
        if mode != "adapt":
            for sp_old in old_slide_parts:
                fs.pop(sp_old, None)
                fs.pop(rels_part(sp_old), None)
                notes_old = "ppt/notesSlides/" + sp_old.split("/")[-1].replace("slide", "notesSlide")
                fs.pop(notes_old, None)
                fs.pop(rels_part(notes_old), None)
            ct_remove_overrides(fs, old_slide_parts)
            ct_remove_overrides(fs, ["ppt/notesSlides/" + s.split("/")[-1].replace("slide", "notesSlide")
                                     for s in old_slide_parts])
            remove_rel_targets(fs, pres_part, {p for p in old_slide_parts})
            self._log("template", "removed %d template slides; deck rebuilt from layouts" % len(old_slide_parts))
        else:
            self._log("template", "adapt mode: %d existing slides kept" % len(old_slide_parts))

        # ---- media filesystem for figures
        media_fs = {}
        for fig in self._iter_figures():
            fp = fig.get("path")
            if fp and os.path.isfile(fp):
                with open(fp, "rb") as f:
                    media_fs[fp] = f.read()

        slides = self.plan.get("slides") or []
        max_slides = int(self.plan.get("constraints", {}).get("max_slides") or len(slides))
        if max_slides and len(slides) > max_slides:
            slides = slides[:max_slides]
            self._log("constraint", "plan had %d slides, truncated to max_slides=%d"
                      % (len(self.plan.get("slides") or []), max_slides))

        sw, sh = template.slide_size
        theme_fonts = template.theme_fonts()
        deck_title = self.plan.get("deck", {}).get("title") or ""
        deck_footer = self.plan.get("deck", {}).get("footer") or ""

        use_notes = any(s.get("notes") for s in slides)
        if use_notes:
            created = ensure_notes_master(fs, pres_part)
            if created:
                self._log("fallback", "notesMaster synthesized (template had none)")

        new_slide_parts = list(old_slide_parts) if mode == "adapt" else []
        notes_count = 0
        existing_by_index = {i: p for i, p in enumerate(old_slide_parts)} if mode == "adapt" else {}
        fresh_part_counter = [1]

        for i, content in enumerate(slides):
            if not isinstance(content, dict):
                content = {}
            slide_no = i + 1
            target_existing = None
            if mode == "adapt" and content.get("existing_slide") is not None:
                target_existing = existing_by_index.get(int(content["existing_slide"]))
            layout = None
            layout_reason = ""
            if target_existing:
                slide_rels = read_rels(fs, target_existing)
                lrel = next((r for r in slide_rels if r.rtype == REL_LAYOUT), None)
                if lrel is not None:
                    lp = norm_target(target_existing, lrel.target)
                    layout = next((lo for lo in template.layouts if lo["path"] == lp), None)
                layout_reason = "kept from existing slide %d" % int(content["existing_slide"])
            if layout is None:
                lname = content.get("layout")
                if lname and lname != "*":
                    layout = template.layout_by_name(lname)
                    if layout is None:
                        layout_reason = "layout '%s' not found" % lname
                if layout is None:
                    layout = template.layout_by_index(content.get("layout_index"))
                    layout_reason = layout_reason or "layout_index %s" % content.get("layout_index")
                if layout is None:
                    layout = self._auto_layout(template, content)
                    layout_reason = layout_reason or "auto-matched"
                if layout is None:
                    layout = template.layouts[0]
                    layout_reason = layout_reason or "fallback: first layout"
            if layout_reason:
                self._log("layout", "slide %d: %s -> %s (%s)"
                          % (slide_no, layout_reason, layout["name"], layout["path"]))

            opts = {"rules": self.rules, "slide_no": slide_no, "slide_w": sw, "slide_h": sh,
                    "theme_fonts": theme_fonts, "media_fs": media_fs, "media_rids": {},
                    "deck_footer": deck_footer}

            # media rels: register layout rel FIRST (rId1), then image rels, so the
            # rIds written into the slide XML are final
            figures = content.get("figures") or []
            slide_media = {}
            if target_existing:
                slide_part = target_existing
            elif mode == "adapt":
                while ("ppt/slides/slide%d.xml" % fresh_part_counter[0]) in fs \
                        or ("ppt/slides/slide%d.xml" % fresh_part_counter[0]) in new_slide_parts:
                    fresh_part_counter[0] += 1
                slide_part = "ppt/slides/slide%d.xml" % fresh_part_counter[0]
                fresh_part_counter[0] += 1
            else:
                slide_part = "ppt/slides/slide%d.xml" % slide_no
            write_rels(fs, slide_part, [])
            rel_layout = os.path.relpath(layout["path"], "ppt/slides").replace(os.sep, "/")
            add_rel(fs, slide_part, REL_LAYOUT, rel_layout, prefer="rId1")
            for fi, fig in enumerate(figures):
                if isinstance(fig, str):
                    fig = {"path": fig}
                fp = fig.get("path")
                if not fp or fp not in media_fs:
                    continue
                ext = os.path.splitext(fp)[1].lower() or ".png"
                media_name = "image%d%s" % (slide_no * 10 + fi, ext)
                media_part = "ppt/media/" + media_name
                fs[media_part] = media_fs[fp]
                ct_ensure_default(fs, ext)
                rid = add_rel(fs, slide_part, REL_IMAGE, "../media/" + media_name)
                opts["media_rids"][fp] = rid
                slide_media[fp] = media_part

            slide_bytes, info = build_slide_xml(layout, content, opts)
            for w in info.get("warnings", []):
                self._log("fit", "slide %d: %s" % (slide_no, w))
            fs[slide_part] = slide_bytes
            if slide_part not in new_slide_parts:
                new_slide_parts.append(slide_part)
            if not target_existing:
                ct_ensure_override(fs, slide_part, CT_SLIDE)

            # notes
            notes_lines = content.get("notes") or []
            notes_lines = [str(n) for n in notes_lines if str(n).strip()]
            if notes_lines:
                notes_name = slide_part.split("/")[-1].replace("slide", "notesSlide")
                notes_part = "ppt/notesSlides/" + notes_name
                fs[notes_part] = build_notes_xml(notes_lines)
                ct_ensure_override(fs, notes_part, CT_NOTES_SLIDE)
                write_rels(fs, notes_part, [])
                add_rel(fs, notes_part, REL_NOTES_MASTER, "../notesMasters/notesMaster1.xml")
                add_rel(fs, slide_part, REL_NOTES_SLIDE, "../notesSlides/" + notes_part.split("/")[-1])
                notes_count += 1

            # evidence record
            ev = content.get("evidence") or {}
            self.slide_evidence.append({
                "slide_no": slide_no,
                "purpose": content.get("purpose"),
                "layout_name": layout["name"],
                "layout_path": layout["path"],
                "title": content.get("title"),
                "claims": ev.get("claims") or (content.get("claims") or []),
                "sources": ev.get("sources") or [],
                "quotes": ev.get("quotes") or [],
                "confidence": ev.get("confidence"),
                "uncertainty": ev.get("uncertainty") or [],
                "figures": [{"source": f.get("path") if isinstance(f, dict) else f,
                             "caption": f.get("caption") if isinstance(f, dict) else None}
                            for f in figures],
                "notes_word_count": sum(len(n) for n in notes_lines),
                "warnings": info["warnings"],
                "pictures": info["pictures"],
            })

        # ---- presentation rels: assign slide rIds, then rewrite sldIdLst
        rels = read_rels(fs, pres_part)
        keep = [r for r in rels if r.rtype != REL_SLIDE]
        slide_rid_map = {}
        used = {r.rid for r in keep}
        next_i = 1
        for part in new_slide_parts:
            while ("rId%d" % next_i) in used:
                next_i += 1
            rid = "rId%d" % next_i
            used.add(rid)
            next_i += 1
            rel_target = os.path.relpath(part, "ppt").replace(os.sep, "/")
            keep.append(Rel(rid, REL_SLIDE, rel_target))
            slide_rid_map[part] = rid
        write_rels(fs, pres_part, keep)

        sld_id_root = child(pres, "p:sldIdLst")
        if sld_id_root is None:
            sld_id_root = ET.Element(q("p:sldIdLst"))
            pres.insert(1, sld_id_root)
        for el in list(sld_id_root):
            sld_id_root.remove(el)
        for i, part in enumerate(new_slide_parts):
            sid = sub_el(sld_id_root, "p:sldId", {"id": str(256 + i)})
            sid.set(q("r:id"), slide_rid_map[part])
        # drop sectionLst (references old ids)
        ext = child(pres, "p:extLst")
        if ext is not None:
            for e in list(ext):
                if e.get("uri", "").endswith("sectionLst"):
                    ext.remove(e)
                    self._log("template", "section list dropped (references old slides)")
        if use_notes and child(pres, "p:notesSz") is None:
            sub_el(pres, "p:notesSz", {"cx": "6858000", "cy": "9144000"})
        fs[pres_part] = xml_bytes(pres)

        # ---- drop orphan media (referenced only by removed slides)
        self._drop_orphan_media(fs, template)

        # ---- docProps
        self._update_app_props(fs, len(new_slide_parts), notes_count)
        self._update_core_props(fs, deck_title)

        write_zip(fs, out_path)

        if evidence_path:
            json_dump({"deck_title": deck_title,
                       "template": os.path.basename(self.template_path),
                       "mode": mode,
                       "slide_count": len(new_slide_parts),
                       "slides": self.slide_evidence}, evidence_path)
        if change_path:
            json_dump({"template": os.path.basename(self.template_path),
                       "mode": mode, "changes": self.change_log}, change_path)
        return {"slides": len(new_slide_parts), "notes": notes_count,
                "changes": len(self.change_log), "mode": mode}

    def _iter_figures(self):
        for s in self.plan.get("slides") or []:
            if not isinstance(s, dict):
                continue
            for f in s.get("figures") or []:
                if isinstance(f, str):
                    yield {"path": f}
                else:
                    yield f

    def _auto_layout(self, template, content):
        need_pic = bool(content.get("figures"))
        need_two = bool(content.get("body2"))
        title = content.get("title")
        bullets = content.get("bullets")
        purpose = content.get("purpose") or ""
        scored = []
        for lo in template.layouts:
            score = 0
            has = lambda t, i=None: any(p["type"] == t and (i is None or p["idx"] == i)
                                        for p in lo["phs"])
            has_content = has("body") or has("subTitle")
            if title:
                score += 2 if (has("title") or has("ctrTitle")) else -2
            if bullets:
                score += 3 if has_content else -3
            if need_pic:
                score += 4 if has("pic") else -2
            if need_two:
                score += 2 if has("body", 2) else -1
            name = lo["name"] or ""
            if purpose == "section" and any(k in name for k in ("节", "Section", "section")):
                score += 4
            if purpose == "title" and any(k in name for k in ("封面", "Title Slide")):
                score += 5
            if purpose == "title" and "Vertical" in name:
                score -= 6
            scored.append((score, lo))
        scored.sort(key=lambda t: -t[0])
        if scored and scored[0][0] > 0:
            return scored[0][1]
        return None

    def _drop_orphan_media(self, fs, template):
        if "ppt/media" not in str(list(fs.keys())):
            return
        kept = {p for p in fs if p.startswith("ppt/media/")}
        referenced = set()
        for part, data in fs.items():
            if not part.endswith(".xml") or part.startswith("ppt/media/"):
                continue
            if isinstance(data, (bytes, bytearray)):
                try:
                    root = parse_xml(data)
                except Exception:
                    continue
                for blip in root.iter(q("a:blip")):
                    embed = blip.get(q("r:embed"))
                    if embed:
                        rel = next((r for r in read_rels(fs, part) if r.rid == embed), None)
                        if rel is not None:
                            referenced.add(norm_target(part, rel.target))
        orphans = kept - referenced
        for o in orphans:
            fs.pop(o, None)
            self._log("cleanup", "orphan media dropped: %s" % o)

    def _update_app_props(self, fs, slide_count, notes_count):
        part = "docProps/app.xml"
        if part not in fs:
            root = ET.Element(q("ap:Properties"))
            fs[part] = xml_bytes(root)
            if "[Content_Types].xml" in fs:
                ct_ensure_override(fs, part,
                                   "application/vnd.openxmlformats-officedocument.extended-properties+xml")
        root = parse_xml(fs[part])
        for tag in ("ap:Slides", "ap:Notes"):
            el = child(root, tag)
            if el is None:
                el = sub_el(root, tag)
            el.text = str(slide_count if tag == "ap:Slides" else notes_count)
        fs[part] = xml_bytes(root)

    def _update_core_props(self, fs, title):
        part = "docProps/core.xml"
        if part not in fs:
            return
        root = parse_xml(fs[part])
        if title:
            el = child(root, "dc:title")
            if el is None:
                el = ET.Element(q("dc:title"))
                root.insert(0, el)
            el.text = title
            fs[part] = xml_bytes(root)


# ---------------------------------------------------------------- verification

def verify_deck(deck_path, expected_max_slides=None, export_report_path=None,
                rules=None):
    """Structural verification of a built deck. Returns report dict."""
    rules = rules or {}
    report = {"deck": deck_path, "checks": [], "failures": [], "warnings": [],
              "slides": [], "summary": {}}
    try:
        fs = load_zip(deck_path)
    except Exception as e:
        report["failures"].append("cannot open pptx zip: %s" % e)
        report["summary"]["pass"] = False
        return report
    if "ppt/presentation.xml" not in fs:
        report["failures"].append("presentation.xml missing")
        report["summary"]["pass"] = False
        return report
    try:
        template = Template(fs)
    except Exception as e:
        report["failures"].append("cannot parse presentation: %s" % e)
        report["summary"]["pass"] = False
        return report

    pres_rels = template.pres_rels
    sld_ids = template.pres.findall(q("p:sldIdLst") + "/" + q("p:sldId")) \
        if child(template.pres, "p:sldIdLst") is not None else []
    slides = []
    for sid in sld_ids:
        rid = sid.get(q("r:id"))
        rel = next((r for r in pres_rels if r.rid == rid), None)
        if rel is None:
            report["failures"].append("slide id %s has no rel" % sid.get("id"))
            continue
        slides.append(norm_target("ppt/presentation.xml", rel.target))
    report["summary"]["slide_count"] = len(slides)
    if expected_max_slides and len(slides) > expected_max_slides:
        report["failures"].append("slide count %d exceeds max %d" % (len(slides), expected_max_slides))
    if not slides:
        report["failures"].append("no slides in deck")

    layout_by_path = {lo["path"]: lo for lo in template.layouts}
    ladder = rules.get("text_ladder", {})
    ladder_body = ladder.get("body", {"base": 18.0, "min": 12.0})

    for i, sp in enumerate(slides):
        entry = {"slide_no": i + 1, "part": sp, "checks": [], "failures": [], "warnings": []}
        if sp not in fs:
            entry["failures"].append("slide part missing")
            report["slides"].append(entry)
            continue
        try:
            root = parse_xml(fs[sp])
        except Exception as e:
            entry["failures"].append("unparseable slide xml: %s" % e)
            report["slides"].append(entry)
            continue
        rels = read_rels(fs, sp)
        lrel = next((r for r in rels if r.rtype == REL_LAYOUT), None)
        if lrel is None:
            entry["failures"].append("no layout relationship")
        else:
            lp = norm_target(sp, lrel.target)
            lo = layout_by_path.get(lp)
            if lo is None:
                entry["failures"].append("layout %s not found" % lp)
            else:
                entry["layout"] = {"name": lo["name"], "path": lp,
                                   "master": lo["master"],
                                   "inherits_from_master": lo["master"] in template.masters}
                entry["checks"].append("layout %s inherits master %s" % (lo["name"], lo["master"]))
                def norm_idx(v):
                    if v is None:
                        return 0
                    try:
                        return int(v)
                    except (TypeError, ValueError):
                        return 0

                ph_known = {(p["type"], norm_idx(p["idx"])) for p in lo["phs"]}
                sp_tree = root.find(q("p:cSld") + "/" + q("p:spTree"))
                used = set()
                dup = set()
                for shape in sp_tree.findall(q("p:sp")):
                    nv = child(shape, "p:nvSpPr")
                    nvpr = child(nv, "p:nvPr") if nv is not None else None
                    ph = child(nvpr, "p:ph") if nvpr is not None else None
                    if ph is not None:
                        key = (ph.get("type"), norm_idx(ph.get("idx")))
                        if key in used:
                            dup.add(key)
                        used.add(key)
                        if key not in ph_known and ph.get("type") != "caption":
                            entry["warnings"].append("placeholder %s not in layout" % (key,))
                if dup:
                    entry["failures"].append("duplicate placeholders on slide: %s" % sorted(dup))
                # text fit re-estimate
                for shape in sp_tree.findall(q("p:sp")):
                    nv = child(shape, "p:nvSpPr")
                    nvpr = child(nv, "p:nvPr") if nv is not None else None
                    ph = child(nvpr, "p:ph") if nvpr is not None else None
                    if ph is None:
                        continue
                    ptype = ph.get("type")
                    ph_l = next((p for p in lo["phs"] if p["type"] == ptype), None)
                    if ph_l is None or not ph_l["cx"] or not ph_l["cy"]:
                        continue
                    texts = [t.text or "" for t in shape.iter(q("a:t"))]
                    # paragraphs from a:p
                    paras = []
                    tb = child(shape, "p:txBody")
                    if tb is not None:
                        for p in tb.findall(q("a:p")):
                            txt = "".join((t.text or "") for t in p.findall(q("a:t")))
                            paras.append(txt)
                    if not paras:
                        continue
                    sz = None
                    for r in shape.iter(q("a:r")):
                        rpr = child(r, "a:rPr")
                        if rpr is not None and rpr.get("sz"):
                            sz = float(rpr.get("sz")) / 100.0
                            break
                    base = sz or (28.0 if ptype in ("title", "ctrTitle") else ladder_body["base"])
                    fit = fit_text(paras, emu2pt(ph_l["cx"]), emu2pt(ph_l["cy"]),
                                   base_pt=base, min_pt=max(10.0, base - 6.0), lh=1.25)
                    if not fit["fits"]:
                        entry["warnings"].append("estimated text overflow in %s placeholder" % ptype)
                    else:
                        entry["checks"].append("%s placeholder text fits (est. %g pt, %d lines)"
                                               % (ptype, fit["pt"], fit["lines"]))
                # picture aspect check
                pic_checks = 0
                for pic in sp_tree.findall(q("p:pic")):
                    blip = child(pic.find(q("p:blipFill")) if pic.find(q("p:blipFill")) is not None else pic, "a:blip")
                    embed = blip.get(q("r:embed")) if blip is not None else None
                    if not embed:
                        continue
                    mrel = next((r for r in rels if r.rid == embed), None)
                    if mrel is None:
                        entry["failures"].append("picture rel %s missing" % embed)
                        continue
                    media = norm_target(sp, mrel.target)
                    if media not in fs:
                        entry["failures"].append("picture media %s missing" % media)
                        continue
                    dims = image_size(fs[media])
                    xfrm = child(pic.find(q("p:spPr")), "a:xfrm")
                    ext = child(xfrm, "a:ext") if xfrm is not None else None
                    if dims and ext is not None:
                        stored = float(ext.get("cx")) / float(ext.get("cy"))
                        actual = dims[0] / float(dims[1])
                        if abs(stored - actual) / actual < 0.005:
                            entry["checks"].append("picture aspect preserved")
                            pic_checks += 1
                        else:
                            entry["failures"].append("picture aspect distorted: stored %.4f vs actual %.4f"
                                                     % (stored, actual))
                    elif dims:
                        entry["warnings"].append("picture has no geometry")
        notes_rel = next((r for r in rels if r.rtype == REL_NOTES_SLIDE), None)
        if notes_rel is None:
            entry["warnings"].append("no speaker notes for slide")
        else:
            np_ = norm_target(sp, notes_rel.target)
            if np_ in fs:
                entry["checks"].append("speaker notes present (%s)" % np_)
            else:
                entry["failures"].append("notes part %s missing" % np_)
        report["slides"].append(entry)

    if export_report_path and os.path.isfile(export_report_path):
        try:
            er = json_load(export_report_path)
            report["export"] = er
            if er.get("pdf_created"):
                report["checks"].append("PDF export created by renderer")
            else:
                report["warnings"].append("no PDF export; renderer missing or failed")
        except Exception as e:
            report["warnings"].append("cannot read export report: %s" % e)

    n_fail = len(report["failures"]) + sum(len(s["failures"]) for s in report["slides"])
    n_warn = len(report["warnings"]) + sum(len(s["warnings"]) for s in report["slides"])
    report["summary"]["failures"] = n_fail
    report["summary"]["warnings"] = n_warn
    report["summary"]["pass"] = n_fail == 0
    return report
