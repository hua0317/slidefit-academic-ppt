#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Read-only verification of the finished deck — the 逐页核对 record.

Groups of checks (each yields pass/fail + machine-readable detail):

  STRUCTURAL (proof the template was really applied and the file is
  reproducible):
    package_integrity      zip opens, slide count matches slides.md
    slide_count_matches_task  deck/page count vs the task's fixed count
    inheritance_chain      slide -> slideLayout -> slideMaster -> theme
                           relationships all resolve
    theme_fidelity         template theme reaches the deck unchanged
                           (byte identity, else semantic colors+fonts)
    text_overflow          per-shape fit re-estimation, >6pt over flagged
    shapes_within_canvas   no explicit shape crosses the slide edge
    image_aspect_preserved display aspect == pixel aspect (2% tolerance)
    planned_figures_present every planned figure sha256 found in media
    figure_alt_text        every picture carries semantic descr
    render_consistency     PDF page count == slides, no blank pages
    report_freshness       build/render reports at least as new as deck
    batch_consistency      title geometry + body-size ladder distribution

  CONTENT (proof the deck says what the task asked, in its language,
  with traceable evidence):
    language_matches_task  delivered text matches the task's fixed
                           language (CJK ratio gates an untranslated draft)
    action_titles          content-page titles are conclusion sentences,
                           not topic labels — the 页级主张 gate
    citation_coverage      content bullets carry [bN] citations
    evidence_lock          THE anti-hallucination gate: for every cited
                           bullet, each multi-digit/decimal number in the
                           bullet must appear verbatim in one of ITS OWN
                           cited blocks (not merely anywhere in the paper)
    unresolved_refs        no [bN] citation points at a missing block

Exit code is always 0: the report, not the exit code, carries the
verdict (the agent must read it).

Usage:
    python verify_deck.py --deck /app/output/deck.pptx \
        --template template.pptx --slides /app/work/slides.md \
        --build /app/work/build_log.json --parsed /app/work/parsed \
        --render /app/work/render/render_report.json \
        --profile /app/work/case_profile.json --out /app/work/verify_report.json
"""
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from common import read_json, write_json, write_text  # noqa: E402
import fit_util  # noqa: E402
import slides_md  # noqa: E402

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
EMU_PT = 12700

FIGREF_RE = re.compile(r"(?:图|fig(?:ure)?\.?)\s*([0-9]+[a-zA-Z]?)", re.I)
NUM_RE = re.compile(r"(?<![\w.])(\d+\.\d+%?|\d{2,}%|19\d{2}|20\d{2}|"
                    r"\d{3,})(?![\w.])")
CJK_RE = re.compile(r"[一-鿿]")
LABEL_TITLE_RE = re.compile(
    r"^(abstract|introduction|background|related\s+work|methods?|"
    r"methodology|approach|experiments?|experimental\s+setup|results?|"
    r"evaluation|discussion|conclusions?|limitations?|future\s+work|"
    r"references|applications?|datasets?|implementation|analysis|"
    r"摘要|引言|背景|相关工作|方法|实验|结果|评估|讨论|结论|局限|"
    r"未来工作|参考文献|应用|数据集|实现|分析)(（[^）]*）|\s*\(.*\))?$",
    re.I)


def _is_label_title(title):
    t = (title or "").strip()
    if not t:
        return True
    # strip leading section numbering first: "1. Introduction" is still
    # a label even though it contains a digit
    core = re.sub(r"^\d+[\.\s]*", "", t)
    if LABEL_TITLE_RE.match(core) or LABEL_TITLE_RE.match(t):
        return True
    if re.search(r"\d", core):
        return False  # carries a number: almost always a real claim
    cjk = len(CJK_RE.findall(core))
    if cjk == 0 and len(core.split()) <= 4:
        return True
    if 0 < cjk <= 8 and len(core.split()) <= 2:
        return True
    return False


def _rels(zf, part):
    base = os.path.dirname(part)
    relpath = (base + "/_rels/" + os.path.basename(part) + ".rels")
    out = {}
    try:
        root = ET.fromstring(zf.read(relpath))
    except KeyError:
        return out
    for rel in root:
        tgt = rel.get("Target", "")
        if rel.get("TargetMode") != "External":
            tgt = os.path.normpath(os.path.join(base, tgt)).replace(
                "\\", "/")
        out[rel.get("Id")] = (rel.get("Type", "").rsplit("/", 1)[-1], tgt)
    return out


def _slide_parts(zf):
    pres = ET.fromstring(zf.read("ppt/presentation.xml"))
    rels = _rels(zf, "ppt/presentation.xml")
    parts = []
    sldIdLst = pres.find("{%s}sldIdLst" % P)
    if sldIdLst is not None:
        for sldId in sldIdLst:
            rid = sldId.get(
                "{http://schemas.openxmlformats.org/officeDocument/2006/"
                "relationships}id")
            if rid in rels:
                parts.append(rels[rid][1])
    return parts


def _shape_iter(root):
    for tag in ("sp", "pic"):
        for el in root.iter("{%s}%s" % (P, tag)):
            yield tag, el


def _xfrm(el):
    x = el.find(".//{%s}xfrm" % A)
    if x is None:
        return None
    off, ext = x.find("{%s}off" % A), x.find("{%s}ext" % A)
    if off is None or ext is None:
        return None
    return tuple(int(off.get(k, 0)) for k in ("x", "y")) + \
        tuple(int(ext.get(k, 0)) for k in ("cx", "cy"))


def _paras(el):
    out = []
    for p in el.iter("{%s}p" % A):
        texts = [t.text or "" for t in p.iter("{%s}t" % A)]
        if not texts:
            continue
        sz = None
        for rpr in p.iter("{%s}rPr" % A):
            if rpr.get("sz"):
                sz = int(rpr.get("sz")) / 100.0
                break
        out.append(("".join(texts), sz))
    return out


def _load_blocks(parsed_dirs):
    blocks = {}
    for d in parsed_dirs or []:
        path = os.path.join(d, "blocks.jsonl")
        if not os.path.isfile(path):
            continue
        with open(path, encoding="utf-8") as fh:
            for line in fh:
                if line.strip():
                    b = json.loads(line)
                    blocks[b["block_id"]] = b
    return blocks


def verify(deck, template, doc, build_log, parsed_dirs, render_report,
           profile=None):
    rep = {"deck": os.path.abspath(deck), "checks": {}, "pages": []}
    ok = lambda name, passed, detail: rep["checks"].__setitem__(
        name, {"pass": bool(passed), "detail": detail})

    # 1. package integrity
    try:
        zf = zipfile.ZipFile(deck)
        bad = zf.testzip()
        parts = set(zf.namelist())
        slide_parts = _slide_parts(zf)
        ok("package_integrity", bad is None and slide_parts,
           {"bad_member": bad, "slides": len(slide_parts),
            "parts": len(parts)})
    except Exception as exc:
        ok("package_integrity", False, {"error": str(exc)})
        rep["overall"] = "issues_found"
        return rep

    planned_n = len((doc or {}).get("slides", []) or
                    (build_log or {}).get("slides", []))
    ok("slide_count_matches_plan",
       not planned_n or len(slide_parts) == planned_n,
       {"planned": planned_n, "actual": len(slide_parts)})

    hint = (((profile or {}).get("constraints_hints") or {})
            .get("slide_count_hint") or {})
    if hint.get("value"):
        want = int(hint["value"])
        plan_vs = not planned_n or planned_n == want
        ok("slide_count_matches_task",
           len(slide_parts) == want and plan_vs,
           {"required": want, "deck": len(slide_parts),
            "planned": planned_n, "hint_source": hint.get("source")})
    else:
        ok("slide_count_matches_task", True,
           {"required": None, "note": "no slide-count hint in task"})

    # 2. inheritance chain
    chains, chain_ok = [], True
    for sp in slide_parts:
        r1 = _rels(zf, sp)
        lay = [t for ty, t in r1.values() if ty == "slideLayout"]
        chain = {"slide": sp, "layout": lay[0] if lay else None,
                 "master": None, "theme": None}
        if lay and lay[0] in parts:
            r2 = _rels(zf, lay[0])
            mas = [t for ty, t in r2.values() if ty == "slideMaster"]
            chain["master"] = mas[0] if mas else None
            if mas and mas[0] in parts:
                r3 = _rels(zf, mas[0])
                th = [t for ty, t in r3.values() if ty == "theme"]
                chain["theme"] = th[0] if th else None
        if not (chain["layout"] and chain["master"] and chain["theme"]):
            chain_ok = False
        chains.append(chain)
    ok("inheritance_chain", chain_ok,
       {"chains_ok": sum(1 for c in chains
                         if c["layout"] and c["master"] and c["theme"]),
        "slides": len(slide_parts), "detail": chains[:30]})

    # 3. theme fidelity
    def _theme_sig(data):
        root = ET.fromstring(data)
        colors = {}
        for scheme in root.iter("{%s}clrScheme" % A):
            for child in scheme:
                tag = child.tag.rsplit("}", 1)[-1]
                srgb = child.find("{%s}srgbClr" % A)
                sysc = child.find("{%s}sysClr" % A)
                if srgb is not None:
                    colors[tag] = srgb.get("val")
                elif sysc is not None:
                    colors[tag] = sysc.get("lastClr")
        fonts = {}
        for grp in ("majorFont", "minorFont"):
            g = root.find(".//{%s}%s" % (A, grp))
            if g is None:
                continue
            latin = g.find("{%s}latin" % A)
            ea = g.find("{%s}ea" % A)
            fonts[grp] = ((latin.get("typeface") if latin is not None
                           else None),
                          (ea.get("typeface") if ea is not None else None))
        return {"colors": colors, "fonts": fonts}

    theme_same, theme_method = False, "unreadable"
    try:
        tz = zipfile.ZipFile(template)
        t_theme = [n for n in tz.namelist() if n.startswith("ppt/theme/")
                   and n.endswith(".xml")]
        o_theme = [n for n in parts if n.startswith("ppt/theme/")
                   and n.endswith(".xml")]
        if all(t in o_theme for t in t_theme):
            if all(tz.read(t) == zf.read(t) for t in t_theme):
                theme_same, theme_method = True, "byte-identical"
            else:
                sem_ok = all(_theme_sig(tz.read(t)) == _theme_sig(zf.read(t))
                             for t in t_theme)
                theme_same = sem_ok
                theme_method = "semantic(colors+fonts)" if sem_ok \
                    else "theme-content-differs"
        else:
            theme_method = "template theme part missing in output"
        tz.close()
    except Exception as exc:
        theme_same, theme_method = False, "error: %s" % exc
    ok("theme_fidelity", theme_same,
       {"comparison": theme_method,
        "meaning": "theme colours and fonts of the template reach the "
                   "output deck unchanged"})

    # placeholder geometry inherited from layout/master
    ph_geom = {}
    try:
        import inspect_template
        tmap = inspect_template.inspect(template)
        for lay in tmap["layouts"]:
            for ph in lay["placeholders"]:
                if ph.get("xfrm"):
                    ph_geom[(lay["part"], ph["type"],
                             str(ph.get("idx")))] = (
                        ph["xfrm"]["x"], ph["xfrm"]["y"],
                        ph["xfrm"]["cx"], ph["xfrm"]["cy"])
    except Exception:
        ph_geom = {}

    # per-page checks
    import hashlib
    media_hash = {}
    for n in parts:
        if n.startswith("ppt/media/"):
            media_hash[hashlib.sha256(zf.read(n)).hexdigest()] = n
    planned_figs = []
    if build_log:
        for s in build_log.get("slides", []):
            fig = (s.get("report") or {}).get("figure")
            if fig:
                planned_figs.append((s.get("n"), fig))
    fig_found, fig_missing = [], []
    for n_slide, fig in planned_figs:
        (fig_found if fig.get("sha256") in media_hash
         else fig_missing).append({"slide": n_slide,
                                   "fig_id": fig.get("fig_id")})
    ok("planned_figures_present", not fig_missing,
       {"found": len(fig_found), "missing": fig_missing})

    src_text = ""
    for d in parsed_dirs or []:
        ft = os.path.join(d, "fulltext.md")
        if os.path.isfile(ft):
            src_text += open(ft, encoding="utf-8").read()

    ss = None
    try:
        pres = ET.fromstring(zf.read("ppt/presentation.xml"))
        el = pres.find("{%s}sldSz" % P)
        ss = (int(el.get("cx")), int(el.get("cy")))
    except Exception:
        ss = (12192000, 6858000)

    title_geoms, body_sizes = {}, {}
    all_refs, overflow_pages, no_notes = set(), [], []
    aspect_bad, unmatched_numbers = [], {}
    offcanvas = []
    alt_missing, alt_weak = [], []
    visible_text = []
    # page_type per slide number (for scoping the numeric spotcheck):
    # cover/outline/qa pages legitimately carry non-paper numbers such
    # as the presentation date; the fact check covers content pages
    type_by_n = {s.get("n"): s.get("page_type")
                 for s in (doc or {}).get("slides", [])}
    FACT_PAGES = (None, "content", "section", "figure", "conclusion")
    for idx, sp in enumerate(slide_parts, 1):
        root = ET.fromstring(zf.read(sp))
        page = {"slide": idx, "part": sp}
        layout_part = chains[idx - 1].get("layout") \
            if idx - 1 < len(chains) else None
        texts, max_over = [], 0.0
        for tag, el in _shape_iter(root):
            box = _xfrm(el)
            paras = _paras(el)
            texts += [t for t, _s in paras]
            if tag == "sp" and box is None and layout_part:
                ph = el.find("{%s}nvSpPr/{%s}nvPr/{%s}ph" % (P, P, P))
                if ph is not None:
                    box = ph_geom.get((layout_part,
                                       ph.get("type", "body"),
                                       str(ph.get("idx"))))
            if tag == "sp" and box and paras:
                bw_pt = (box[2] - 0.25 * 914400) / EMU_PT
                bh_pt = (box[3] - 0.15 * 914400) / EMU_PT
                for text, sz in paras:
                    if not text.strip():
                        continue
                    size = sz or 18.0
                    h = fit_util.block_height_pt([(text, 1)], size, bw_pt)
                    over = h - bh_pt
                    if over > 6:
                        max_over = max(max_over, over)
            if box:
                x, y, cx, cy = box
                if x < -1000 or y < -1000 or x + cx > ss[0] + 1000 \
                        or y + cy > ss[1] + 1000:
                    nv = el.find("{%s}nvSpPr/{%s}cNvPr" % (P, P))
                    if nv is None:
                        nv = el.find("{%s}nvPicPr/{%s}cNvPr" % (P, P))
                    offcanvas.append({"slide": idx,
                                      "shape": nv.get("name")
                                      if nv is not None else tag,
                                      "right_in": round((x + cx) / 914400, 2),
                                      "bottom_in":
                                          round((y + cy) / 914400, 2)})
            if tag == "pic" and box:
                blip = el.find(".//{%s}blip" % A)
                if blip is not None:
                    cnp = el.find("{%s}nvPicPr/{%s}cNvPr" % (P, P))
                    descr = ((cnp.get("descr") or "").strip()
                             if cnp is not None else "")
                    if not descr:
                        alt_missing.append({"slide": idx,
                                            "shape": (cnp.get("name")
                                                      if cnp is not None
                                                      else "pic")})
                    elif src_text and len(descr) > 24 and \
                            descr.split(":")[-1].strip()[:40] not in src_text:
                        alt_weak.append({"slide": idx,
                                         "alt": descr[:60]})
                    rid = blip.get(
                        "{http://schemas.openxmlformats.org/officeDocument"
                        "/2006/relationships}embed")
                    tgt = _rels(zf, sp).get(rid, (None, None))[1]
                    if tgt and tgt in parts:
                        try:
                            import pptx_std
                            iw, ih = pptx_std.img_size_bytes(zf.read(tgt))
                            delta = abs((box[2] / max(box[3], 1)) /
                                        (iw / ih) - 1.0)
                            if delta > 0.02:
                                aspect_bad.append(
                                    {"slide": idx, "delta": round(delta, 3)})
                        except Exception:
                            pass
            if tag == "sp":
                ph = el.find("{%s}nvSpPr/{%s}nvPr/{%s}ph" % (P, P, P))
                if ph is not None and ph.get("type") in ("title",
                                                         "ctrTitle"):
                    title_geoms.setdefault(str(box), []).append(idx)
        joined = "\n".join(texts)
        visible_text.append(joined)
        for m in FIGREF_RE.finditer(joined):
            all_refs.add(m.group(1).lstrip("0") or m.group(1))
        if src_text and type_by_n.get(idx) in FACT_PAGES:
            factual = re.sub(r"（来源：[^）]*）", "", joined)
            miss = sorted({t for t in NUM_RE.findall(factual)
                           if t.rstrip("%") not in src_text})
            if miss:
                unmatched_numbers[str(idx)] = miss[:12]
        if max_over > 6:
            overflow_pages.append({"slide": idx,
                                   "overflow_pt": round(max_over, 1)})
        r1 = _rels(zf, sp)
        notes = [t for ty, t in r1.values() if ty == "notesSlide"]
        has_notes = False
        if notes and notes[0] in parts:
            nroot = ET.fromstring(zf.read(notes[0]))
            has_notes = bool("".join(
                t.text or "" for t in nroot.iter("{%s}t" % A)).strip())
        if not has_notes:
            no_notes.append(idx)
        for text, sz in _paras(root):
            if sz:
                body_sizes[sz] = body_sizes.get(sz, 0) + 1
        rep["pages"].append(page)

    ok("text_overflow", not overflow_pages,
       {"pages_over_6pt": overflow_pages})
    ok("shapes_within_canvas", not offcanvas, {"off_canvas": offcanvas})
    ok("image_aspect_preserved", not aspect_bad, {"violations": aspect_bad})
    ok("speaker_notes", not no_notes,
       {"slides_without_notes": no_notes})
    ok("numeric_fact_spotcheck", not unmatched_numbers,
       {"numbers_not_found_in_source_by_slide": unmatched_numbers,
        "note": "heuristic: every multi-digit/decimal/year token on "
                "slides should appear verbatim in the parsed source"})
    ok("figure_alt_text", not alt_missing,
       {"pictures_without_alt": alt_missing,
        "alt_not_matching_source": alt_weak[:10],
        "note": "alt_weak is advisory"})

    # ---- content gates -------------------------------------------------
    lang_hint = (((profile or {}).get("constraints_hints") or {})
                 .get("language_hint"))
    all_vis = "\n".join(visible_text)
    cjk_n = len(CJK_RE.findall(all_vis))
    cjk_ratio = round(cjk_n / max(1, len(all_vis)), 3)
    if lang_hint == "zh":
        ok("language_matches_task", cjk_ratio >= 0.25,
           {"hint": "zh", "cjk_ratio": cjk_ratio, "threshold": 0.25,
            "fix": "translate titles/claims/bullets/notes in slides.md "
                   "into Chinese ([bN] citations stay), then recompile"})
    elif lang_hint == "en":
        ok("language_matches_task", cjk_ratio <= 0.20,
           {"hint": "en", "cjk_ratio": cjk_ratio, "threshold": 0.20,
            "fix": "deck text should be English; translate and recompile"})
    else:
        ok("language_matches_task", True,
           {"hint": None, "cjk_ratio": cjk_ratio,
            "note": "no language hint in task.md"})

    label_pages, content_n = [], 0
    if doc:
        for s in doc.get("slides", []):
            if s.get("page_type") in ("content", "section", "figure"):
                content_n += 1
                if _is_label_title(s.get("title")):
                    label_pages.append({"slide": s.get("n"),
                                        "title": (s.get("title")
                                                  or "")[:60]})
        ok("action_titles",
           not content_n or len(label_pages) * 2 < content_n,
           {"label_titled_pages": label_pages,
            "content_pages": content_n,
            "fix": "rewrite each listed title as a one-sentence "
                   "conclusion carrying the page's key number"})
    else:
        ok("action_titles", True, {"note": "no slides.md supplied"})

    # citation coverage: every content bullet must cite its evidence
    if doc:
        uncited, total_b = [], 0
        for s in doc.get("slides", []):
            if s.get("page_type") in ("content", "section", "figure"):
                for b in s.get("bullets", []):
                    total_b += 1
                    if not b.get("refs"):
                        uncited.append({"slide": s.get("n"),
                                        "bullet": b.get("text", "")[:60]})
        ok("citation_coverage", not uncited,
           {"bullets_without_citation": uncited[:15],
            "content_bullets": total_b,
            "fix": "add [bN] citations to each listed bullet in "
                   "slides.md (the number/claim must live in that block)"})
    else:
        ok("citation_coverage", True, {"note": "no slides.md supplied"})

    # evidence lock: each number in a cited bullet must appear verbatim
    # in one of that bullet's OWN cited blocks (not merely anywhere in
    # the paper — a citation must actually support its sentence)
    blocks = _load_blocks(parsed_dirs)
    if doc and blocks:
        lock_fail = []
        for s in doc.get("slides", []):
            items = [("title", s.get("title"), s.get("title_refs")),
                     ("claim", s.get("claim"), s.get("claim_refs"))]
            items += [("bullet", b.get("text"), b.get("refs"))
                      for b in s.get("bullets", [])]
            for kind, text, refs in items:
                if not refs or not text:
                    continue
                cited_text = " ".join(
                    (blocks.get(r) or {}).get("text", "") for r in refs)
                miss = [t for t in NUM_RE.findall(text)
                        if t.rstrip("%") not in cited_text]
                if miss:
                    lock_fail.append({"slide": s.get("n"), "kind": kind,
                                      "text": text[:80],
                                      "refs": refs,
                                      "numbers_not_in_cited_blocks":
                                          miss[:6]})
        ok("evidence_lock", not lock_fail,
           {"violations": lock_fail[:15],
            "rule": "every number in a cited title/claim/bullet must "
                    "appear verbatim in its own [bN] blocks",
            "fix": "either correct the number to the cited block's value "
                   "or re-cite the block that actually contains it"})
    else:
        ok("evidence_lock", True,
           {"note": "no slides.md or no parsed blocks supplied"})

    unresolved = (build_log or {}).get("unresolved_refs") or []
    ok("unresolved_refs", not unresolved,
       {"unresolved": unresolved[:15],
        "fix": "these [bN] ids do not exist in blocks.jsonl; fix the "
               "citation in slides.md"})

    planned_fig_ids = {re.sub(r"\D", "", f.get("fig_id") or "")
                       for _n, f in planned_figs}
    dangling = sorted(r for r in all_refs if r not in planned_fig_ids)
    ok("figure_references", not dangling,
       {"referenced_but_not_inserted": dangling,
        "inserted_figures": sorted(planned_fig_ids)})

    # render consistency
    if render_report:
        rr_ok = True
        detail = {}
        if render_report.get("pdf_pages") is not None:
            detail["pdf_pages"] = render_report.get("pdf_pages")
            detail["slides"] = len(slide_parts)
            rr_ok &= render_report["pdf_pages"] == len(slide_parts)
        if render_report.get("font_substitutions"):
            detail["font_substitutions"] = \
                render_report["font_substitutions"]
        if render_report.get("blank_pages"):
            detail["blank_pages"] = render_report["blank_pages"]
            rr_ok &= not render_report["blank_pages"]
        if render_report.get("error"):
            rr_ok = False
            detail["error"] = render_report["error"]
        ok("render_consistency", rr_ok, detail)
    else:
        ok("render_consistency", False,
           {"error": "no render report supplied; export check pending"})

    # report freshness
    try:
        deck_m = os.path.getmtime(deck)
        stale = []
        if build_log:
            bp = build_log.get("_path")
            if bp and os.path.isfile(bp) \
                    and os.path.getmtime(bp) < deck_m - 2:
                stale.append("build_log older than deck")
        if render_report:
            rp = render_report.get("_path")
            if rp and os.path.isfile(rp) \
                    and os.path.getmtime(rp) < deck_m - 2:
                stale.append("render_report older than deck")
        ok("report_freshness", not stale,
           {"stale": stale or ["all reports at least as new as the deck"],
            "note": "recompile/re-export after any slides.md edit before "
                    "trusting a previous PASS"})
    except OSError as exc:
        ok("report_freshness", True, {"note": "mtime unavailable: %s" % exc})

    ok("batch_consistency", len(title_geoms) <= 2,
       {"distinct_title_geometries": len(title_geoms),
        "explicit_size_distribution_pt":
            {str(k): v for k, v in sorted(body_sizes.items(),
                                          reverse=True)},
        "note": "titles inherit layout geometry when count is 0"})

    rep["overall"] = "pass" if all(
        c["pass"] for c in rep["checks"].values()) else "issues_found"
    return rep


def to_markdown(rep):
    lines = ["# Deck verification report", "",
             "Overall: **%s**" % rep["overall"], ""]
    for name, c in rep["checks"].items():
        lines.append("- [%s] **%s**" % ("PASS" if c["pass"] else "FAIL",
                                        name))
        d = c.get("detail")
        if not c["pass"] and d:
            lines.append("  ```json")
            lines.append("  " + json.dumps(d, ensure_ascii=False)[:800])
            lines.append("  ```")
    return "\n".join(lines) + "\n"


def main(argv):
    deck = template = slides_p = build_p = render_p = out = prof_p = None
    parsed_dirs = []
    i = 1
    while i < len(argv):
        a = argv[i]
        if a == "--deck" and i + 1 < len(argv):
            deck = argv[i + 1]; i += 1
        elif a == "--template" and i + 1 < len(argv):
            template = argv[i + 1]; i += 1
        elif a == "--slides" and i + 1 < len(argv):
            slides_p = argv[i + 1]; i += 1
        elif a == "--build" and i + 1 < len(argv):
            build_p = argv[i + 1]; i += 1
        elif a == "--parsed" and i + 1 < len(argv):
            parsed_dirs.append(argv[i + 1]); i += 1
        elif a == "--render" and i + 1 < len(argv):
            render_p = argv[i + 1]; i += 1
        elif a == "--profile" and i + 1 < len(argv):
            prof_p = argv[i + 1]; i += 1
        elif a == "--out" and i + 1 < len(argv):
            out = argv[i + 1]; i += 1
        i += 1
    if not deck:
        sys.stderr.write("usage: verify_deck.py --deck D [--template T] "
                         "[--slides S] [--build B] [--parsed dir ...] "
                         "[--render R] [--profile P] [--out O]\n")
        return 2
    doc = None
    if slides_p and os.path.isfile(slides_p):
        doc = slides_md.parse_slides_md(
            open(slides_p, encoding="utf-8").read())
    build = read_json(build_p) if build_p else None
    render = read_json(render_p) if render_p else None
    profile = read_json(prof_p) if prof_p else None
    if isinstance(build, dict) and build_p:
        build["_path"] = build_p
    if isinstance(render, dict) and render_p:
        render["_path"] = render_p
    rep = verify(deck, template or deck, doc, build, parsed_dirs, render,
                 profile=profile)
    out = out or "verify_report.json"
    write_json(out, rep)
    write_text(os.path.splitext(out)[0] + ".md", to_markdown(rep))
    fails = [n for n, c in rep["checks"].items() if not c["pass"]]
    print(json.dumps({"overall": rep["overall"], "failing": fails,
                      "report": out}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
