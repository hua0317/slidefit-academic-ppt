#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Compile slides.md into an editable .pptx on the REAL template.

Pipeline: slides.md -> parsed plan (+ citation resolution against
blocks.jsonl) -> engine-independent draw list -> one of two engines:

  - "pptx": python-pptx (preferred when installed);
  - "std":  pptx_std.py, a stdlib-only writer (no third-party packages).

Both engines create slides whose only formatting source is the
template's layout -> master -> theme chain (placeholder shapes carry no
own geometry; fonts and colours are never hard-coded), so master/layout
inheritance is genuine and auditable.

Deterministic layout policy (full spec: docs/layout_policy.md):
  - title goes to the title/ctrTitle placeholder; missing -> text box in
    the title band, substitution logged;
  - bullets go to the first body/object placeholder; the page claim
    leads the body as a bold first paragraph (action-title practice);
  - a figure goes to the pic placeholder if any, else the second content
    placeholder, else a bottom band of the content area; images FIT
    their box preserving aspect ratio (never stretched, never cropped);
  - body font size comes from the ladder 20/18/16/14/12 pt; when even
    12 pt overflows, trailing bullets move to the speaker notes and the
    move is logged — fonts are never shrunk below 12 pt;
  - titles use the ladder 32/28/24/20 pt, max two lines;
  - a slide-number field is added bottom-right when layouts provide no
    sldNum placeholder (skipped on covers).

Citation handling: every [bN] on a bullet/title/claim is resolved
against blocks.jsonl into evidence_map entries (page + verbatim quote).
Unknown ids are collected into "unresolved_refs" — verify_deck fails on
them, so a citation typo can never ship silently.

Usage:
    python compile_deck.py --template tpl.pptx --map template_map.json \
        --slides /app/work/slides.md --parsed /app/work/parsed \
        --figures /app/work/figures/figure_map.json \
        --out /app/output/deck.pptx --work /app/work [--engine auto]
"""
import hashlib
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from common import eprint, read_json, write_json, now_iso  # noqa: E402
import fit_util  # noqa: E402
import slides_md  # noqa: E402

EMU_PT = 12700
EMU_IN = 914400
MARGIN_IN = 0.6
CAPTION_PT = 10


# ---------------------------------------------------------------------
# template helpers
# ---------------------------------------------------------------------
def resolve_layout(tmap, ref):
    layouts = tmap["layouts"]
    if ref is None:
        return layouts[1] if len(layouts) > 1 else layouts[0], \
            1 if len(layouts) > 1 else 0
    if isinstance(ref, int) or str(ref).isdigit():
        idx = int(ref)
        if 0 <= idx < len(layouts):
            return layouts[idx], idx
        raise ValueError("layout index %d out of range (%d layouts)"
                         % (idx, len(layouts)))
    ref_l = str(ref).strip().lower()
    for i, l in enumerate(layouts):
        if (l.get("name") or "").strip().lower() == ref_l:
            return l, i
    for i, l in enumerate(layouts):
        if ref_l in (l.get("name") or "").strip().lower():
            return l, i
    raise ValueError("layout %r not found; available: %s"
                     % (ref, [l.get("name") for l in layouts]))


def _ph(layout, types, idx=None):
    for p in layout["placeholders"]:
        if p["type"] in types and (idx is None or str(p["idx"]) == str(idx)):
            return p
    return None


def _content_area(tmap, title_ph):
    ss = tmap["slide_size"]
    x = int(MARGIN_IN * EMU_IN)
    w = ss["cx"] - 2 * x
    if title_ph and title_ph.get("xfrm"):
        y = title_ph["xfrm"]["y"] + title_ph["xfrm"]["cy"] + int(0.15 * EMU_IN)
    else:
        y = int(1.5 * EMU_IN)
    h = ss["cy"] - y - int(0.5 * EMU_IN)
    return (x, y, w, h)


def fit_rect(img_w, img_h, box):
    bx, by, bw, bh = box
    scale = min(bw / img_w, bh / img_h)
    w, h = int(img_w * scale), int(img_h * scale)
    return (bx + (bw - w) // 2, by + (bh - h) // 2, w, h)


def sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


# ---------------------------------------------------------------------
# citation resolution
# ---------------------------------------------------------------------
def load_blocks(parsed_dirs):
    """parsed_dirs: one dir or a list; multi-paper ids are namespaced
    upstream (p2_b12) so a flat dict is enough."""
    blocks = {}
    for d in parsed_dirs:
        path = os.path.join(d, "blocks.jsonl")
        if not os.path.isfile(path):
            continue
        with open(path, encoding="utf-8") as fh:
            for line in fh:
                if line.strip():
                    b = json.loads(line)
                    blocks[b["block_id"]] = b
    return blocks


def _resolve(refs, blocks, where, unresolved, seen):
    ev = []
    for r in refs or []:
        b = blocks.get(r)
        if b is None:
            unresolved.append({"where": where, "ref": r})
            continue
        ev.append({"block_id": r, "page": b.get("page"),
                   "kind": b.get("kind"),
                   "quote": (b.get("text") or "")[:400]})
        seen.add(r)
    return ev


# ---------------------------------------------------------------------
# draw-list construction (engine independent)
# ---------------------------------------------------------------------
def build_draw_list(doc, tmap, fmap, blocks, log):
    slides_out = []
    ss = tmap["slide_size"]
    fig_index = {f["fig_id"]: f for f in (fmap or {}).get("figures", [])}
    body_sizes = []

    for spec in doc.get("slides", []):
        rep = {"n": spec.get("n"), "warnings": [], "substitutions": [],
               "moved_to_notes": []}
        try:
            layout, lidx = resolve_layout(tmap, spec.get("layout"))
        except ValueError as exc:
            rep["warnings"].append(str(exc) + "; fell back to layout 1")
            layout, lidx = resolve_layout(tmap, None)
        rep["layout"] = {"name": layout.get("name"), "index": lidx,
                         "part": layout["part"]}
        shapes = []
        title_ph = _ph(layout, ("title", "ctrTitle"))
        body_ph = _ph(layout, ("body", "obj", "object", "content"))
        pic_ph = _ph(layout, ("pic",))
        sub_ph = _ph(layout, ("subTitle",))

        # --- title (size stays inherited unless the ladder forces down)
        title = (spec.get("title") or "").strip()
        if title and title_ph:
            box_w_pt = ((title_ph.get("xfrm") or {}).get(
                "cx", ss["cx"] - 2 * int(MARGIN_IN * EMU_IN))
                - int(0.2 * EMU_IN)) / EMU_PT
            chosen = None
            for sz in fit_util.TITLE_LADDER_PT:
                ok, _lines = fit_util.title_fits(title, box_w_pt, sz)
                if ok:
                    chosen = sz
                    break
            if chosen is None:
                chosen = fit_util.TITLE_LADDER_PT[-1]
                rep["warnings"].append(
                    "title exceeds two lines even at %d pt; kept at %d pt"
                    % (chosen, chosen))
            rep["title_size_pt"] = chosen
            para = {"text": title, "level": 1, "size_pt": None}
            if chosen < fit_util.TITLE_LADDER_PT[0]:
                para["size_pt"] = chosen
            shapes.append({"kind": "ph",
                           "ph": {"type": title_ph["type"],
                                  "idx": title_ph.get("idx")},
                           "paras": [para]})
        elif title:
            area = _content_area(tmap, None)
            shapes.append({"kind": "box", "name": "Title (substitute)",
                           "rect": (area[0], int(0.45 * EMU_IN), area[2],
                                    int(0.9 * EMU_IN)),
                           "paras": [{"text": title, "level": 1,
                                      "size_pt": 28, "bold": True}]})
            rep["substitutions"].append(
                "layout %r has no title placeholder; title placed in a "
                "text box at the standard title band" % layout.get("name"))

        # --- subtitle (cover)
        subtitle = (spec.get("subtitle") or "").strip()
        if subtitle and sub_ph:
            shapes.append({"kind": "ph",
                           "ph": {"type": sub_ph["type"],
                                  "idx": sub_ph.get("idx")},
                           "paras": [{"text": subtitle, "level": 1,
                                      "size_pt": None}]})
        elif subtitle:
            shapes.append({"kind": "box", "name": "Subtitle (substitute)",
                           "rect": (int(MARGIN_IN * EMU_IN),
                                    int(2.2 * EMU_IN),
                                    ss["cx"] - 2 * int(MARGIN_IN * EMU_IN),
                                    int(1.2 * EMU_IN)),
                           "paras": [{"text": subtitle, "level": 1,
                                      "size_pt": 16}]})
            rep["substitutions"].append(
                "no subtitle placeholder; subtitle placed in a text box")

        # --- figure geometry first (it constrains the body width)
        fig_entry = None
        fig_rect = None
        fid = spec.get("figure")
        if fid:
            fig_entry = fig_index.get(fid)
            img = (fig_entry or {}).get("image")
            ok_ext = img and os.path.splitext(img)[1].lower() in \
                (".png", ".jpg", ".jpeg", ".gif", ".bmp")
            if img and os.path.isfile(img) and ok_ext:
                fig_entry["_image"] = img
            else:
                rep["warnings"].append(
                    "figure %r image missing or non-embeddable (%s); "
                    "slide keeps its text only" % (fid, img))
                fig_entry = None
        area = _content_area(tmap, title_ph)

        bullets = list(spec.get("bullets") or [])
        body_rect = None
        if body_ph and body_ph.get("xfrm"):
            g = body_ph["xfrm"]
            body_rect = (g["x"], g["y"], g["cx"], g["cy"])
        elif bullets:
            body_rect = area
            if not body_ph:
                rep["substitutions"].append(
                    "layout %r has no body placeholder; bullets placed in "
                    "a text box in the content area" % layout.get("name"))

        body2_ph = None
        if body_ph:
            for p in layout["placeholders"]:
                if p["type"] in ("body", "obj", "object", "content") and \
                        str(p["idx"]) != str(body_ph.get("idx")):
                    body2_ph = p
                    break

        if fig_entry:
            max_h = int(4.6 * EMU_IN)
            cap_band = int(0.5 * EMU_IN)
            if pic_ph and pic_ph.get("xfrm"):
                g = pic_ph["xfrm"]
                fig_rect = (g["x"], g["y"], g["cx"],
                            min(g["cy"], max_h) - cap_band)
            elif body2_ph and body2_ph.get("xfrm"):
                g = body2_ph["xfrm"]
                fig_rect = (g["x"], g["y"], g["cx"],
                            min(g["cy"], max_h) - cap_band)
                rep["substitutions"].append(
                    "figure placed in the second content placeholder area "
                    "of a Two-Content layout")
            elif body_rect:
                bh = int(body_rect[3] * 0.48)
                fig_rect = (body_rect[0],
                            body_rect[1] + body_rect[3] - bh,
                            body_rect[2], min(int(body_rect[3] * 0.46),
                                              max_h))
                body_rect = (body_rect[0], body_rect[1], body_rect[2], bh)
            else:
                h = min(area[3], max_h)
                fig_rect = (area[0], area[1], area[2], h - cap_band)

        # --- body text with the size ladder; claim leads as bold para
        claim = (spec.get("claim") or "").strip()
        show_claim = claim and spec.get("page_type") not in \
            ("cover", "outline")
        if show_claim:
            claim = (claim[:120] + "…") if len(claim) > 120 else claim
        if bullets and body_rect:
            paras = []
            if show_claim:
                paras.append({"text": claim, "level": 1, "bold": True})
                if bullets and bullets[0].get("text", "")[:40] \
                        == claim[:40]:
                    bullets = bullets[1:]
            paras += [{"text": b.get("text", ""),
                       "level": int(b.get("level", 1))} for b in bullets]
            box_w_pt = (body_rect[2] - int(0.25 * EMU_IN)) / EMU_PT
            box_h_pt = (body_rect[3] - int(0.15 * EMU_IN)) / EMU_PT
            size, r = fit_util.choose_size(
                [(p["text"], p["level"]) for p in paras],
                box_w_pt, box_h_pt)
            while size is None and len(paras) > 1:
                moved = paras.pop()
                rep["moved_to_notes"].append(moved["text"])
                size, r = fit_util.choose_size(
                    [(p["text"], p["level"]) for p in paras],
                    box_w_pt, box_h_pt)
            if size is None:
                size = fit_util.BODY_LADDER_PT[-1]
                rep["warnings"].append(
                    "body still overflows at %d pt after moving bullets to "
                    "notes; manual split required" % size)
            rep["body_size_pt"] = size
            rep["fit"] = r
            body_sizes.append(size)
            for p in paras:
                p["size_pt"] = None
            if size < fit_util.BODY_LADDER_PT[0]:
                for p in paras:
                    p["size_pt"] = size
            shp = {"kind": "ph" if body_ph else "box", "paras": paras}
            if body_ph:
                shp["ph"] = {"type": body_ph["type"],
                             "idx": body_ph.get("idx")}
            else:
                shp["name"] = "Body (substitute)"
                shp["rect"] = body_rect
            shapes.append(shp)
            if rep["moved_to_notes"]:
                rep["moved_to_notes_note"] = (
                    "%d bullet(s) moved to speaker notes to respect the "
                    "%d pt minimum" % (len(rep["moved_to_notes"]),
                                       fit_util.BODY_LADDER_PT[-1]))

        # --- figure + caption (caption height converges first)
        if fig_entry and fig_rect:
            from pptx_std import img_size
            cap = re.sub(r"^\s*(figure|fig\.?|图)\s*[0-9]+[a-zA-Z]?"
                         r"[::．、\s]\s*", "",
                         fig_entry.get("caption") or "", flags=re.I)
            label = fig_entry.get("label") or ""
            src = fig_entry.get("source") or (
                "%s p.%s" % (os.path.basename((fmap or {}).get("pdf", "?")),
                             fig_entry.get("page", "?")))
            cap_text = ("%s: %s" % (label, cap) if label else cap).strip()
            cap_text = (cap_text[:150] + "…") if len(cap_text) > 150 \
                else cap_text
            full_cap = ("%s（来源：%s）" % (cap_text, src)) if cap_text \
                else "（来源：%s）" % src
            try:
                iw, ih = img_size(fig_entry["_image"])
            except Exception as exc:
                rep["warnings"].append("cannot read image size: %s" % exc)
                iw, ih = (4, 3)
            gap = int(0.05 * EMU_IN)
            cap_h = int(0.3 * EMU_IN)
            fitted = None
            for _ in range(3):
                pic_band = fig_rect[3] - cap_h - gap
                if pic_band < int(1.0 * EMU_IN):
                    pic_band = int(1.0 * EMU_IN)
                    cap_h = max(int(0.3 * EMU_IN),
                                fig_rect[3] - pic_band - gap)
                    rep["substitutions"].append(
                        "caption band limited so the picture stays >=1in "
                        "high; a long caption may need manual shortening")
                new_fit = fit_rect(iw, ih, (fig_rect[0], fig_rect[1],
                                            fig_rect[2], pic_band))
                cap_w_pt = (new_fit[2] - int(0.25 * EMU_IN)) / EMU_PT
                new_cap_h = int(fit_util.block_height_pt(
                    [(full_cap, 1)], CAPTION_PT, cap_w_pt) * EMU_PT) \
                    + int(0.15 * EMU_IN)
                fitted = new_fit
                if abs(new_cap_h - cap_h) <= int(0.02 * EMU_IN):
                    break
                cap_h = new_cap_h
            raw_cap = re.sub(r"\s+", " ",
                             (fig_entry.get("caption") or "")).strip()
            alt_txt = raw_cap or ("Figure %s from the source paper" % fid)
            shapes.append({"kind": "pic", "image": fig_entry["_image"],
                           "rect": fitted, "alt": alt_txt[:900],
                           "ph": {"idx": pic_ph["idx"]} if pic_ph else None})
            cy = fitted[1] + fitted[3] + gap
            bottom = ss["cy"] - int(0.12 * EMU_IN)
            if cy + cap_h > bottom:
                cap_h = max(int(0.22 * EMU_IN), bottom - cy)
                rep["substitutions"].append(
                    "caption box clamped to the canvas bottom; consider a "
                    "shorter caption")
            shapes.append({"kind": "box", "name": "Figure caption",
                           "rect": (fitted[0], cy, fitted[2], cap_h),
                           "paras": [{"text": full_cap, "level": 1,
                                      "size_pt": CAPTION_PT}]})
            rep["figure"] = {"fig_id": fid,
                             "image": fig_entry["_image"],
                             "sha256": sha256_file(fig_entry["_image"]),
                             "rect_emu": list(fitted),
                             "image_px": [iw, ih],
                             "aspect_delta":
                                 abs((fitted[2] / max(fitted[3], 1)) /
                                     (iw / ih) - 1.0)}

        # --- slide number (skip on covers, as customary)
        has_sldnum = _ph(layout, ("sldNum",)) is not None
        if doc.get("add_page_numbers", True) and not has_sldnum and \
                spec.get("page_type") != "cover":
            shapes.append({"kind": "pagenum",
                           "rect": (ss["cx"] - int(1.1 * EMU_IN),
                                    ss["cy"] - int(0.45 * EMU_IN),
                                    int(0.9 * EMU_IN), int(0.3 * EMU_IN))})
            rep["page_number"] = "field added (layout has no sldNum ph)"

        # --- notes
        notes = spec.get("notes") or ""
        if rep["moved_to_notes"]:
            notes = (notes + "\n" if notes else "") + \
                "【因版面限制移至备注的要点】\n" + \
                "\n".join("· " + t for t in rep["moved_to_notes"])
        slides_out.append({"n": spec.get("n"),
                           "page_type": spec.get("page_type"),
                           "title": spec.get("title"),
                           "layout_index": lidx,
                           "layout_part": layout["part"],
                           "layout_name": layout.get("name"),
                           "shapes": shapes, "notes": notes,
                           "report": rep,
                           "claim": spec.get("claim"),
                           "_spec": spec})
    log["body_size_distribution"] = {
        str(s): body_sizes.count(s) for s in sorted(set(body_sizes),
                                                    reverse=True)}
    return slides_out


def collect_evidence(draw_list, blocks, log):
    """Resolve every citation into evidence_map entries; unknown ids are
    recorded as unresolved (verify_deck fails on them)."""
    unresolved, cited = [], set()
    ev_map = []
    for d in draw_list:
        spec = d["_spec"]
        ev = []
        where = "slide %d title" % d["n"]
        ev += _resolve(spec.get("title_refs"), blocks, where,
                       unresolved, cited)
        if spec.get("claim_refs"):
            ev += _resolve(spec["claim_refs"], blocks,
                           "slide %d claim" % d["n"], unresolved, cited)
        for b in spec.get("bullets", []):
            for e in _resolve(b.get("refs"), blocks,
                              "slide %d bullet" % d["n"], unresolved,
                              cited):
                ev.append({"bullet": b.get("text", "")[:80], **e})
        fig = spec.get("figure")
        if fig:
            ev.append({"figure": fig})
        ev_map.append({"slide": d["n"], "title": d.get("title"),
                       "page_type": d.get("page_type"), "evidence": ev})
    return ev_map, unresolved, cited


# ---------------------------------------------------------------------
# engine: python-pptx
# ---------------------------------------------------------------------
def render_with_pptx(tpl_path, draw_list, out_path, log):
    from pptx import Presentation  # noqa: PLC0415
    from pptx.util import Emu, Pt  # noqa: PLC0415
    from pptx.oxml.ns import qn  # noqa: PLC0415

    prs = Presentation(tpl_path)
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst):
        rId = sldId.get(qn("r:id"))
        prs.part.drop_rel(rId)
        sldIdLst.remove(sldId)
    log["existing_slides_removed"] = True

    layouts = [l for m in prs.slide_masters for l in m.slide_layouts]
    for d in draw_list:
        layout = layouts[d["layout_index"]]
        slide = prs.slides.add_slide(layout)
        used_ph = set()
        for sh in d["shapes"]:
            if sh["kind"] == "ph":
                target = None
                for phs in slide.placeholders:
                    ph_el = phs._element.find(
                        qn("p:nvSpPr") + "/" + qn("p:nvPr") + "/" +
                        qn("p:ph"))
                    if ph_el is None:
                        continue
                    pht = ph_el.get("type", "body")
                    phi = ph_el.get("idx")
                    if pht == sh["ph"].get("type", "body") and \
                            (sh["ph"].get("idx") in (None, "") or
                             str(phi) == str(sh["ph"].get("idx"))):
                        target = phs
                        break
                if target is None:
                    d["report"].setdefault("warnings", []).append(
                        "placeholder %s idx=%s not found on new slide; "
                        "text dropped to notes" % (sh["ph"].get("type"),
                                                   sh["ph"].get("idx")))
                    d["notes"] = (d["notes"] + "\n" if d["notes"] else "") \
                        + "\n".join(p["text"] for p in sh["paras"])
                    continue
                used_ph.add(target.placeholder_format.idx)
                tf = target.text_frame
                tf.word_wrap = True
                for i, para in enumerate(sh["paras"]):
                    p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                    p.level = max(para.get("level", 1) - 1, 0)
                    run = p.add_run()
                    run.text = para.get("text", "")
                    if para.get("size_pt"):
                        run.font.size = Pt(para["size_pt"])
                    if para.get("bold"):
                        run.font.bold = True
            elif sh["kind"] == "box":
                tb = slide.shapes.add_textbox(
                    Emu(sh["rect"][0]), Emu(sh["rect"][1]),
                    Emu(sh["rect"][2]), Emu(sh["rect"][3]))
                tb.name = sh.get("name", "TextBox")
                tf = tb.text_frame
                tf.word_wrap = True
                for i, para in enumerate(sh["paras"]):
                    p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                    p.level = max(para.get("level", 1) - 1, 0)
                    run = p.add_run()
                    run.text = para.get("text", "")
                    if para.get("size_pt"):
                        run.font.size = Pt(para["size_pt"])
                    if para.get("bold"):
                        run.font.bold = True
            elif sh["kind"] == "pic":
                pic = slide.shapes.add_picture(
                    sh["image"], Emu(sh["rect"][0]), Emu(sh["rect"][1]),
                    Emu(sh["rect"][2]), Emu(sh["rect"][3]))
                if sh.get("alt"):
                    pic._element.nvPicPr.cNvPr.set("descr", sh["alt"])
            elif sh["kind"] == "pagenum":
                tb = slide.shapes.add_textbox(
                    Emu(sh["rect"][0]), Emu(sh["rect"][1]),
                    Emu(sh["rect"][2]), Emu(sh["rect"][3]))
                tb.name = "PageNumber"
                p = tb.text_frame.paragraphs[0]
                fld = p._p.makeelement(qn("a:fld"), {
                    "id": "{B6F15528-21D3-4F3E-8A01-%012d}" % d["n"],
                    "type": "slidenum"})
                rPr = fld.makeelement(qn("a:rPr"),
                                      {"lang": "en-US", "sz": "1200",
                                       "dirty": "0"})
                t = fld.makeelement(qn("a:t"), {})
                t.text = str(d["n"])
                fld.append(rPr)
                fld.append(t)
                p._p.append(fld)
        for phs in list(slide.placeholders):
            if phs.placeholder_format.idx not in used_ph:
                phs._element.getparent().remove(phs._element)
        if d["notes"]:
            slide.notes_slide.notes_text_frame.text = d["notes"]
    prs.save(out_path)
    return out_path


def render_with_std(tpl_path, draw_list, out_path, log):
    import pptx_std  # noqa: PLC0415
    deck = pptx_std.StdDeck(tpl_path)
    deck.remove_all_slides()
    log["existing_slides_removed"] = True
    for d in draw_list:
        deck.add_slide(d["layout_part"], d["shapes"],
                       notes_text=d["notes"] or None)
    deck.save(out_path)
    return out_path


# ---------------------------------------------------------------------
def main(argv):
    tpl = slides_path = map_path = fig_path = out_path = None
    work = "/app/work"
    engine = "auto"
    parsed_dirs = []
    i = 1
    while i < len(argv):
        a = argv[i]
        if a == "--template" and i + 1 < len(argv):
            tpl = argv[i + 1]; i += 1
        elif a == "--slides" and i + 1 < len(argv):
            slides_path = argv[i + 1]; i += 1
        elif a == "--map" and i + 1 < len(argv):
            map_path = argv[i + 1]; i += 1
        elif a == "--figures" and i + 1 < len(argv):
            fig_path = argv[i + 1]; i += 1
        elif a == "--parsed" and i + 1 < len(argv):
            parsed_dirs.append(argv[i + 1]); i += 1
        elif a == "--out" and i + 1 < len(argv):
            out_path = argv[i + 1]; i += 1
        elif a == "--work" and i + 1 < len(argv):
            work = argv[i + 1]; i += 1
        elif a == "--engine" and i + 1 < len(argv):
            engine = argv[i + 1]; i += 1
        i += 1
    if not (tpl and slides_path and map_path and out_path):
        eprint("usage: compile_deck.py --template T --map M --slides S "
               "--out O [--figures F] [--parsed D ...] [--work W] "
               "[--engine auto|pptx|std]")
        return 2

    tmap = read_json(map_path)
    if not tmap:
        eprint("template map unreadable: %s" % map_path)
        return 1
    doc = slides_md.parse_slides_md(open(slides_path,
                                         encoding="utf-8").read())
    fmap = read_json(fig_path, default={"figures": []})
    blocks = load_blocks(parsed_dirs)

    log = {"built_at": now_iso(), "template": os.path.abspath(tpl),
           "slides_md": os.path.abspath(slides_path), "out": out_path,
           "engine": None, "slides": []}

    profile = read_json(os.path.join(work, "case_profile.json")) or {}
    hint = ((profile.get("constraints_hints") or {})
            .get("slide_count_hint") or {}).get("value")
    meta_n = (doc.get("meta") or {}).get("slides")
    want = int(meta_n) if meta_n and str(meta_n).isdigit() else hint
    if want and len(doc.get("slides", [])) != int(want):
        log.setdefault("warnings", []).append(
            "slides.md has %d slides but the case fixes %d; reconcile "
            "before delivery" % (len(doc.get("slides", [])), int(want)))

    draw_list = build_draw_list(doc, tmap, fmap, blocks, log)
    ev_map, unresolved, cited = collect_evidence(draw_list, blocks, log)
    log["unresolved_refs"] = unresolved
    log["cited_blocks"] = sorted(cited,
                                 key=lambda x: int(re.sub(r"\D", "", x)))
    if unresolved:
        log.setdefault("warnings", []).append(
            "%d citation(s) reference unknown block ids: %s"
            % (len(unresolved),
               sorted({u["ref"] for u in unresolved})[:10]))

    use = {"pptx_std": "std", "stdlib": "std", "python-pptx": "pptx",
           "pptx": "pptx", "std": "std", "auto": "auto"}.get(
               (engine or "").lower())
    if use is None:
        eprint("unknown --engine %r (use auto|pptx|std)" % engine)
        return 2
    if use == "auto":
        try:
            import pptx  # noqa: F401
            use = "pptx"
        except ImportError:
            use = "std"
    if use == "pptx":
        try:
            render_with_pptx(tpl, draw_list, out_path, log)
        except Exception as exc:  # noqa: BLE001
            log["pptx_engine_error"] = str(exc)[:300]
            eprint("python-pptx engine failed (%s); falling back to stdlib"
                   % exc)
            use = "std"
    if use == "std":
        render_with_std(tpl, draw_list, out_path, log)
    log["engine"] = use
    log["slides"] = [{"n": d["n"], "page_type": d["page_type"],
                      "title": d.get("title"),
                      "layout": d["layout_name"],
                      "layout_part": d["layout_part"],
                      "claim": d.get("claim"),
                      "report": d["report"]} for d in draw_list]
    os.makedirs(work, exist_ok=True)
    write_json(os.path.join(work, "build_log.json"), log)
    write_json(os.path.join(work, "evidence_map.json"),
               {"generated_at": now_iso(),
                "slides_md": os.path.abspath(slides_path),
                "slides": ev_map})
    n_warn = sum(len(s["report"].get("warnings", []))
                 for s in log["slides"])
    print(json.dumps({"engine": use, "slides": len(draw_list),
                      "out": out_path, "warnings": n_warn,
                      "unresolved_refs": len(unresolved),
                      "body_sizes": log.get("body_size_distribution"),
                      "build_log": os.path.join(work, "build_log.json"),
                      "evidence_map": os.path.join(work,
                                                   "evidence_map.json")},
                     ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
