#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Inspect a .pptx/.potx template: masters, layouts, placeholders, theme
fonts and theme colours, slide size, and any existing slides.

Stdlib only (zipfile + ElementTree). The output template_map.json is what
build_deck.py and the agent use to map paper content onto the template's
*real* layout/placeholder structure, so that master/layout inheritance
actually happens instead of pasting text into a blank default deck.

Usage:
    python inspect_template.py <template.pptx> --out /app/work/template_map.json
"""
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from common import eprint, write_json  # noqa: E402

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
EMU_PER_INCH = 914400
EMU_PER_PT = 12700


def _rid_key(rid):
    m = re.search(r"(\d+)$", rid or "")
    return int(m.group(1)) if m else 0


def _q(tag):
    pre, local = tag.split(":")
    return "{%s}%s" % (NS[pre], local)


def _rels_of(zf, part):
    """Return {rId: (type_suffix, target)} for a package part."""
    base = os.path.dirname(part)
    name = os.path.basename(part)
    relpath = (base + "/_rels/" + name + ".rels").lstrip("/")
    out = {}
    try:
        root = ET.fromstring(zf.read(relpath))
    except KeyError:
        return out
    for rel in root:
        rid = rel.get("Id")
        tgt = rel.get("Target")
        typ = rel.get("Type", "").rsplit("/", 1)[-1]
        if rel.get("TargetMode") == "External":
            out[rid] = (typ, tgt)
        else:
            norm = os.path.normpath(os.path.join(base, tgt)).replace("\\", "/")
            out[rid] = (typ, norm)
    return out


def _xfrm(sp):
    x = sp.find(".//" + _q("a:xfrm"))
    if x is None:
        return None
    off, ext = x.find(_q("a:off")), x.find(_q("a:ext"))
    if off is None or ext is None:
        return None
    return {"x": int(off.get("x", 0)), "y": int(off.get("y", 0)),
            "cx": int(ext.get("cx", 0)), "cy": int(ext.get("cy", 0))}


def _ph_info(sp):
    ph = sp.find(".//" + _q("p:nvPr") + "/" + _q("p:ph"))
    if ph is None:
        return None
    return {"type": ph.get("type", "body"), "idx": ph.get("idx"),
            "orient": ph.get("orient"), "sz": ph.get("sz")}


def _shape_text(sp):
    return "".join(t.text or "" for t in sp.iter(_q("a:t")))


def _part_shapes(zf, part):
    root = ET.fromstring(zf.read(part))
    shapes = []
    for sp in root.iter(_q("p:sp")):
        nv = sp.find(_q("p:nvSpPr") + "/" + _q("p:cNvPr"))
        shapes.append({
            "name": nv.get("name") if nv is not None else None,
            "placeholder": _ph_info(sp),
            "xfrm": _xfrm(sp),
            "text_sample": _shape_text(sp)[:60],
        })
    for pic in root.iter(_q("p:pic")):
        nv = pic.find(_q("p:nvPicPr") + "/" + _q("p:cNvPr"))
        shapes.append({"name": nv.get("name") if nv is not None else None,
                       "placeholder": _ph_info(pic), "xfrm": _xfrm(pic),
                       "kind": "picture"})
    return root, shapes


def _theme(zf, theme_part):
    root = ET.fromstring(zf.read(theme_part))
    scheme = root.find(".//" + _q("a:clrScheme"))
    colors = {}
    if scheme is not None:
        for child in scheme:
            tag = child.tag.rsplit("}", 1)[-1]
            srgb = child.find(_q("a:srgbClr"))
            sysc = child.find(_q("a:sysClr"))
            if srgb is not None:
                colors[tag] = srgb.get("val")
            elif sysc is not None:
                colors[tag] = sysc.get("lastClr")
    fonts = {}
    fsch = root.find(".//" + _q("a:fontScheme"))
    if fsch is not None:
        for grp in ("majorFont", "minorFont"):
            g = fsch.find(_q("a:" + grp))
            if g is None:
                continue
            latin = g.find(_q("a:latin"))
            ea = g.find(_q("a:ea"))
            cs = g.find(_q("a:cs"))
            fonts[grp] = {
                "latin": latin.get("typeface") if latin is not None else None,
                "ea": ea.get("typeface") if ea is not None else None,
                "cs": cs.get("typeface") if cs is not None else None,
            }
    return {"part": theme_part, "colors": colors, "fonts": fonts,
            "name": root.get("name")}


def _body_sizes(root):
    """Default text sizes (pt) per level from a master/layout's txStyles or
    placeholder lstStyle, used for overflow estimation."""
    sizes = {}
    for lvl in range(1, 10):
        el = root.find(".//" + _q("a:lvl%dpPr" % lvl))
        if el is not None:
            defr = el.find(_q("a:defRPr"))
            if defr is not None and defr.get("sz"):
                sizes["lvl%d" % lvl] = int(defr.get("sz")) / 100.0
    return sizes


def inspect(template_path):
    if not zipfile.is_zipfile(template_path):
        raise SystemExit("not a zip-based Office file: %s" % template_path)
    zf = zipfile.ZipFile(template_path)
    names = set(zf.namelist())

    pres_part = "ppt/presentation.xml"
    pres = ET.fromstring(zf.read(pres_part))
    sldsz = pres.find(_q("p:sldSz"))
    slide_size = {"cx": int(sldsz.get("cx")), "cy": int(sldsz.get("cy"))} \
        if sldsz is not None else {"cx": 12192000, "cy": 6858000}
    slide_size["width_in"] = round(slide_size["cx"] / EMU_PER_INCH, 2)
    slide_size["height_in"] = round(slide_size["cy"] / EMU_PER_INCH, 2)
    slide_size["aspect"] = round(slide_size["cx"] / slide_size["cy"], 4)

    pres_rels = _rels_of(zf, pres_part)
    masters, layouts_all, slides, notes_master = [], [], [], None
    for rid, (typ, tgt) in sorted(pres_rels.items(),
                                  key=lambda kv: _rid_key(kv[0])):
        if typ == "slideMaster":
            masters.append(tgt)
        elif typ == "slide":
            slides.append(tgt)
        elif typ == "notesMaster":
            notes_master = tgt

    # theme via first master
    theme = None
    layout_parts = []
    master_info = []
    for mp in masters:
        mrels = _rels_of(zf, mp)
        mroot, mshapes = _part_shapes(zf, mp)
        m_layouts = [t for _r, (ty, t) in
                     sorted(mrels.items(), key=lambda kv: _rid_key(kv[0]))
                     if ty == "slideLayout"]
        th = [t for _r, (ty, t) in mrels.items() if ty == "theme"]
        if theme is None and th:
            theme = _theme(zf, th[0])
        master_info.append({
            "part": mp,
            "layouts": m_layouts,
            "theme": th[0] if th else None,
            "placeholders": [s for s in mshapes if s.get("placeholder")],
            "body_sizes_pt": _body_sizes(mroot),
        })
        layout_parts += m_layouts

    layouts = []
    for lp in layout_parts:
        lroot, lshapes = _part_shapes(zf, lp)
        lrels = _rels_of(zf, lp)
        csld = lroot.find(_q("p:cSld"))
        phs = []
        for s in lshapes:
            if not s.get("placeholder"):
                continue
            geom = s["xfrm"]
            if geom is None:
                # inherit geometry from the master's same placeholder
                for mi in master_info:
                    for mp_ph in mi["placeholders"]:
                        if (mp_ph["placeholder"]["type"] ==
                                s["placeholder"]["type"] and
                                mp_ph["placeholder"].get("idx") ==
                                s["placeholder"].get("idx")):
                            geom = mp_ph["xfrm"]
            phs.append({"type": s["placeholder"]["type"],
                        "idx": s["placeholder"].get("idx"),
                        "orient": s["placeholder"].get("orient"),
                        "name": s.get("name"), "xfrm": geom,
                        "geometry_source": "layout" if s["xfrm"]
                        else ("master" if geom else None)})
        layouts.append({
            "part": lp,
            "name": csld.get("name") if csld is not None else None,
            "type": lroot.get("type"),
            "master": [t for _r, (ty, t) in sorted(lrels.items())
                       if ty == "slideMaster"],
            "placeholders": phs,
            "static_text": [s["text_sample"] for s in lshapes
                            if not s.get("placeholder")
                            and s.get("text_sample")],
        })

    existing = []
    for i, sp in enumerate(slides, 1):
        srels = _rels_of(zf, sp)
        lay = [t for _r, (ty, t) in sorted(srels.items())
               if ty == "slideLayout"]
        _r, shapes = _part_shapes(zf, sp)
        existing.append({"part": sp, "index": i, "layout": lay,
                         "texts": [s["text_sample"] for s in shapes
                                   if s.get("text_sample")][:6]})

    # python-pptx style ordering: layouts of first master in rel order
    out = {
        "template": os.path.abspath(template_path),
        "slide_size": slide_size,
        "theme": theme,
        "masters": master_info,
        "layouts": layouts,
        "existing_slides": existing,
        "has_notes_master": notes_master is not None,
        "notes_master_part": notes_master,
        "parts_count": len(names),
        "layout_palette": [
            {"i": i, "name": l["name"], "type": l["type"],
             "placeholders": [(p["type"], p["idx"]) for p in l["placeholders"]]}
            for i, l in enumerate(layouts)],
    }
    return out


def to_markdown(m):
    lines = ["# Template map: %s" % os.path.basename(m["template"]), ""]
    ss = m["slide_size"]
    lines.append("- Slide size: %.2f x %.2f in (aspect %.3f), %d x %d EMU"
                 % (ss["width_in"], ss["height_in"], ss["aspect"],
                    ss["cx"], ss["cy"]))
    th = m.get("theme") or {}
    if th:
        lines.append("- Theme colours: " + ", ".join(
            "%s=#%s" % kv for kv in sorted((th.get("colors") or {}).items())))
        f = th.get("fonts") or {}
        lines.append("- Theme fonts: major=%s minor=%s" % (
            (f.get("majorFont") or {}).get("latin"),
            (f.get("minorFont") or {}).get("latin")))
        lines.append("- East-Asian fonts: major=%s minor=%s" % (
            (f.get("majorFont") or {}).get("ea"),
            (f.get("minorFont") or {}).get("ea")))
    lines.append("- Notes master present: %s" % m["has_notes_master"])
    lines.append("")
    lines.append("## Layout palette (use these names/indices in the plan)")
    for i, l in enumerate(m["layouts"]):
        phs = ", ".join("%s(idx=%s%s)" % (
            p["type"], p["idx"],
            "" if p["xfrm"] else ",no-geom") for p in l["placeholders"])
        lines.append("- [%d] **%s** (type=%s): %s" % (i, l["name"],
                                                      l["type"], phs or "no placeholders"))
    if m["existing_slides"]:
        lines.append("")
        lines.append("## Existing slides in file: %d"
                     % len(m["existing_slides"]))
        for s in m["existing_slides"]:
            lines.append("- slide %d -> layout %s | %s"
                         % (s["index"],
                            os.path.basename(s["layout"][0]) if s["layout"]
                            else "?",
                            " / ".join(t for t in s["texts"] if t)[:80]))
    return "\n".join(lines) + "\n"


def deck_text_markdown(m):
    """Full text + notes of every existing slide, so a starting deck's
    content can be read (and re-planned) in one pass. Stdlib zip read."""
    import zipfile
    path = m["template"]
    if not m["existing_slides"]:
        return ""
    lines = ["# Starting deck content: %s" % os.path.basename(path), ""]
    zf = zipfile.ZipFile(path)
    for s in m["existing_slides"]:
        part = s["part"]
        root = ET.fromstring(zf.read(part))
        lines.append("## Slide %d (layout=%s)"
                     % (s["index"],
                        os.path.basename(s["layout"][0])
                        if s["layout"] else "?"))
        for sp in root.iter(_q("p:sp")):
            ph = sp.find(".//" + _q("p:ph"))
            txt = _shape_text(sp).strip()
            if txt:
                ph_type = (ph.get("type") if ph is not None else None) \
                    or "body"
                lines.append("- %s: %s" % (ph_type, txt))
        srels = _rels_of(zf, part)
        notes = [t for _r, (ty, t) in sorted(srels.items(),
                                             key=lambda kv: _rid_key(kv[0]))
                 if ty == "notesSlide"]
        if notes and notes[0] in zf.namelist():
            nroot = ET.fromstring(zf.read(notes[0]))
            ntxt = " ".join(_shape_text(sp)
                            for sp in nroot.iter(_q("p:sp"))).strip()
            if ntxt:
                lines.append("- notes: %s" % ntxt[:1500])
        lines.append("")
    zf.close()
    return "\n".join(lines) + "\n"


def main(argv):
    tpl, out = None, None
    i = 1
    while i < len(argv):
        a = argv[i]
        if a == "--out" and i + 1 < len(argv):
            out = argv[i + 1]; i += 1
        elif not a.startswith("-") and tpl is None:
            tpl = a
        i += 1
    if not tpl:
        eprint("usage: inspect_template.py <template.pptx> --out <json>")
        return 2
    m = inspect(tpl)
    out = out or "template_map.json"
    write_json(out, m)
    md = to_markdown(m)
    md_path = os.path.splitext(out)[0] + ".md"
    with open(md_path, "w", encoding="utf-8") as fh:
        fh.write(md)
    extra = deck_text_markdown(m)
    if extra:
        dpath = os.path.splitext(out)[0] + "_deck_text.md"
        with open(dpath, "w", encoding="utf-8") as fh:
            fh.write(extra)
        md_path += " + " + dpath
    print(json.dumps({"layouts": len(m["layouts"]),
                      "existing_slides": len(m["existing_slides"]),
                      "slide_size_in": [m["slide_size"]["width_in"],
                                        m["slide_size"]["height_in"]],
                      "theme_fonts": (m.get("theme") or {}).get("fonts"),
                      "map": out, "summary": md_path},
                     ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
