#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build the EVIDENCE PACK + a skeleton slides.md from the parsed paper.

The pack (written into --work) is everything the agent needs to AUTHOR
the deck without re-reading the PDF:

  fulltext.md        blocks with [bN] anchors (from parse_paper)
  headings.json      detected sections
  figure_map.json    extracted figures with captions (from extract_figures)
  template_map.json  real layouts/placeholders/theme (from inspect_template)
  case_profile.json  input inventory + task constraints (from probe_case)
  evidence_brief.md  ONE page the agent reads first: constraints, section
                     list with the top numeric sentences per section
                     (each already carrying its [bN] id), figure list.

And the skeleton:

  slides.md          a COMPILABLE draft: cover / outline / one content
                     page per section / conclusion / qa, bullets being
                     verbatim source sentences WITH [bN] citations. Its
                     titles are section labels on purpose — the
                     action_titles gate fails on it, so an unedited
                     skeleton can never pass as a finished deck. The
                     agent's job is to REWRITE it (see SKILL.md).

Deck-first mode (--from-deck deck_text.json): the starting deck's own
text becomes the content source (evidence refs [dN] = deck slide N) —
used when the task asks to adapt an existing deck.

Stdlib only; never raises.
"""
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from common import read_json, write_text  # noqa: E402
import slides_md  # noqa: E402

NUM_RE = re.compile(r"\d")
CONCL_RE = re.compile(r"conclusion|discussion|limitation|future|"
                      r"结论|讨论|局限|展望", re.I)
ZH_SECTION = {
    "introduction": "引言", "background": "背景",
    "related work": "相关工作", "method": "方法", "methods": "方法",
    "methodology": "方法", "approach": "方法",
    "experiments": "实验", "experiment": "实验",
    "experimental setup": "实验设置", "results": "结果",
    "evaluation": "评估", "discussion": "讨论",
    "conclusion": "结论", "conclusions": "结论",
    "limitations": "局限", "limitation": "局限",
    "future work": "未来工作", "applications": "应用",
    "application": "应用", "dataset": "数据集", "datasets": "数据集",
    "implementation": "实现", "analysis": "分析", "abstract": "摘要",
}


def zh_frame(title, hints):
    if ((hints or {}).get("language_hint")) != "zh":
        return title
    key = re.sub(r"^\d+[\.\s]*", "", (title or "").strip()).lower()
    zh = ZH_SECTION.get(key)
    # mirror without the numbering: "引言（Introduction）", so the
    # action-title gate still recognises it as a label to rewrite
    return "%s（%s）" % (zh, re.sub(r"^\d+[\.\s]*", "", title)) \
        if zh else title


def _sentences(text):
    parts = re.split(r"(?<=[.!?。！？])\s+", (text or "").strip())
    return [p.strip() for p in parts if len(p.strip()) > 15]


def section_body_blocks(blocks, headings):
    """Group para/caption blocks under the heading that precedes them."""
    head_idx = [i for i, b in enumerate(blocks) if b["kind"] == "heading"]
    sections = []
    for j, hi in enumerate(head_idx):
        end = head_idx[j + 1] if j + 1 < len(head_idx) else len(blocks)
        body = [b for b in blocks[hi + 1:end]
                if b["kind"] in ("para", "caption")]
        if body:
            sections.append({"title": blocks[hi]["text"],
                             "page": blocks[hi]["page"],
                             "heading_id": blocks[hi]["block_id"],
                             "blocks": body})
    return sections


def pick_sentences(blocks, cap):
    """Numeric-first sentence picks, each with its block id."""
    cands = []
    for b in blocks:
        for s in _sentences(b["text"]):
            cands.append({"text": s[:150], "id": b["block_id"],
                          "num": bool(NUM_RE.search(s))})
    cands.sort(key=lambda c: (not c["num"], len(c["text"]) > 140))
    return cands[:cap]


def make_skeleton(sections, concl_secs, figures, hints, deck_title,
                  slide_count, lang_zh):
    slides = []
    n = 0

    def add(page_type, **kw):
        nonlocal n
        n += 1
        base = dict(n=n, page_type=page_type, title="",
                    subtitle="", claim="", figure=None,
                    layout=None, bullets=[], notes="",
                    title_refs=[], claim_refs=[])
        base.update(kw)
        slides.append(base)

    add("cover", title=deck_title,
        subtitle="（请填：汇报人 · 场合 · 日期）"
        if lang_zh else "(speaker · venue · date)",
        notes="开场：一句话说明论文解决了什么问题。"
        if lang_zh else "Opening: one sentence on the problem.")
    ol = [{"text": s["title"], "level": 1, "refs": []}
          for s in sections[:6]]
    add("outline", title="汇报提纲 Outline" if lang_zh else "Outline",
        bullets=ol,
        notes="用 30 秒走过提纲。" if lang_zh else "Walk the outline.")

    budget = (slide_count or 8) - n - 2  # conclusion + qa reserved
    fig_iter = iter(figures)
    for s in sections[:max(budget, 0)]:
        picks = pick_sentences(s["blocks"], 4)
        bullets = [{"text": p["text"], "level": 1, "refs": [p["id"]]}
                   for p in picks]
        claim = bullets[0]["text"][:80] if bullets else ""
        claim_refs = list(bullets[0]["refs"]) if bullets else []
        fig = None
        page_nums = " ".join(b["text"] for b in s["blocks"])
        for f in figures:
            m = re.search(r"(?:figure|fig\.?|图)\s*0*%s\b"
                          % re.escape(re.sub(r"\D", "", f["fig_id"])),
                          page_nums, re.I)
            if m and f.get("image"):
                fig = f["fig_id"]
                break
        add("content", title=s["title"], claim=claim,
            claim_refs=claim_refs, bullets=bullets, figure=fig,
            notes="要点出自论文第 %s 页（%s）；请改写为口语讲稿。"
            % (s["page"], s["title"]) if lang_zh else
            "Points from p.%s (%s); rewrite as spoken notes."
            % (s["page"], s["title"]))

    concl_bullets = []
    for s in concl_secs:
        for p in pick_sentences(s["blocks"], 3):
            concl_bullets.append({"text": p["text"], "level": 1,
                                  "refs": [p["id"]]})
    add("conclusion",
        title="结论与局限 Conclusion" if lang_zh else "Conclusion",
        bullets=concl_bullets[:5],
        notes="总结贡献，主动说明局限。" if lang_zh else
        "Summarise contributions and limitations.")
    add("qa", title="问答准备 Q&A" if lang_zh else "Q&A",
        bullets=[{"text": "（请填：预期问题与答案要点）" if lang_zh else
                  "(anticipated questions)", "level": 1, "refs": []}],
        notes="准备 2-3 个预期问题。" if lang_zh else
        "Prepare 2-3 questions.")
    return {"deck_title": deck_title,
            "meta": {"slides": str(slide_count or len(slides)),
                     "lang": "zh" if lang_zh else "en"},
            "slides": slides}


def build_brief(profile, sections, figures, tmap, out_path):
    hints = (profile or {}).get("constraints_hints") or {}
    lines = ["# Evidence brief — read this FIRST", "",
             "## Task constraints (from task.md)"]
    for k, v in hints.items():
        lines.append("- %s: %s" % (k, json.dumps(v, ensure_ascii=False)
                                   if not isinstance(v, str) else v))
    oc = (profile or {}).get("output_contract")
    if isinstance(oc, dict):
        lines.append("- output_contract fields: " + ", ".join(oc.keys()))
    lines += ["", "## Sections (cite as [bN]; numbers must come from the "
              "cited block)"]
    for s in sections:
        lines.append("\n### %s — p.%s (%s)" % (s["title"], s["page"],
                                               s["heading_id"]))
        for p in pick_sentences(s["blocks"], 3):
            lines.append("- %s [%s]" % (p["text"], p["id"]))
    if figures:
        lines += ["", "## Figures available"]
        for f in figures:
            lines.append("- %s (p.%s): %s"
                         % (f["fig_id"], f.get("page"),
                            (f.get("caption") or "")[:120]))
    if tmap:
        lines += ["", "## Template layouts (use `layout:` to override)"]
        for i, l in enumerate(tmap.get("layouts", [])):
            phs = ", ".join("%s#%s" % (p["type"], p.get("idx"))
                            for p in l.get("placeholders", []))
            lines.append("- %d %s [%s]" % (i, l.get("name"), phs))
    write_text(out_path, "\n".join(lines) + "\n")


def deck_to_blocks(deck_path):
    """Extract a starting deck's text as citation blocks (deck-first
    mode): each slide becomes one 'heading' block (its title) plus one
    'para' block (its body + notes), so the agent cites the old deck
    with the same [bN] mechanism as a paper."""
    import zipfile
    import xml.etree.ElementTree as ET
    A = "http://schemas.openxmlformats.org/drawingml/2006/main"
    P = "http://schemas.openxmlformats.org/presentationml/2006/main"
    blocks = []
    try:
        zf = zipfile.ZipFile(deck_path)
        pres = ET.fromstring(zf.read("ppt/presentation.xml"))
        rels = {}
        base = "ppt"
        try:
            rroot = ET.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
            for rel in rroot:
                rels[rel.get("Id")] = rel.get("Target", "")
        except KeyError:
            pass
        lst = pres.find("{%s}sldIdLst" % P)
        n = 0
        if lst is not None:
            for sldId in lst:
                rid = sldId.get(
                    "{http://schemas.openxmlformats.org/officeDocument/"
                    "2006/relationships}id")
                tgt = rels.get(rid)
                if not tgt:
                    continue
                part = "ppt/" + tgt.lstrip("/") if not tgt.startswith(
                    "ppt/") else tgt
                try:
                    root = ET.fromstring(zf.read(part))
                except KeyError:
                    continue
                texts = [t.text or "" for t in root.iter("{%s}t" % A)]
                full = " ".join(t for t in texts if t.strip()).strip()
                if not full:
                    continue
                n += 1
                first = next((t.strip() for t in texts if t.strip()), "")
                blocks.append({"block_id": "b%d" % (len(blocks) + 1),
                               "page": n, "kind": "heading",
                               "text": first[:90], "bbox": None})
                if full != first:
                    blocks.append({"block_id": "b%d" % (len(blocks) + 1),
                                   "page": n, "kind": "para",
                                   "text": full, "bbox": None})
        zf.close()
    except Exception:
        return []
    return blocks


def main(argv):
    parsed_dirs, work = [], "/app/work"
    figures_p = tmap_p = profile_p = None
    deck_title = None
    from_deck = None
    i = 1
    while i < len(argv):
        a = argv[i]
        if a == "--parsed" and i + 1 < len(argv):
            parsed_dirs.append(argv[i + 1]); i += 1
        elif a == "--work" and i + 1 < len(argv):
            work = argv[i + 1]; i += 1
        elif a == "--figures" and i + 1 < len(argv):
            figures_p = argv[i + 1]; i += 1
        elif a == "--map" and i + 1 < len(argv):
            tmap_p = argv[i + 1]; i += 1
        elif a == "--profile" and i + 1 < len(argv):
            profile_p = argv[i + 1]; i += 1
        elif a == "--title" and i + 1 < len(argv):
            deck_title = argv[i + 1]; i += 1
        elif a == "--from-deck" and i + 1 < len(argv):
            from_deck = argv[i + 1]; i += 1
        i += 1

    profile = read_json(profile_p) if profile_p else \
        read_json(os.path.join(work, "case_profile.json")) or {}
    hints = profile.get("constraints_hints") or {}
    lang_zh = hints.get("language_hint") == "zh"
    slide_count = ((hints.get("slide_count_hint") or {}).get("value"))

    # deck-first: the starting deck's own text becomes the citation
    # corpus — blocks bN are written from the deck's slides (page =
    # slide number, text = slide's full text + notes)
    if from_deck and os.path.isfile(from_deck):
        blocks = deck_to_blocks(from_deck)
        if blocks:
            deck_dir = os.path.join(work, "parsed_deck")
            os.makedirs(deck_dir, exist_ok=True)
            with open(os.path.join(deck_dir, "blocks.jsonl"), "w",
                      encoding="utf-8") as fh:
                for b in blocks:
                    fh.write(json.dumps(b, ensure_ascii=False) + "\n")
            parsed_dirs = [deck_dir]
            heads = [b for b in blocks if b["kind"] == "heading"]
            from common import write_json as _wj
            _wj(os.path.join(deck_dir, "headings.json"),
                {"headings": heads})
            lines = ["# starting deck blocks", ""]
            for b in blocks:
                lines.append("[b%s] %s" % (b["block_id"][1:], b["text"]))
                lines.append("")
            write_text(os.path.join(deck_dir, "fulltext.md"),
                       "\n".join(lines))
            if not deck_title:
                deck_title = blocks[0]["text"][:120]
    else:
        blocks = []
        for d in parsed_dirs:
            path = os.path.join(d, "blocks.jsonl")
            if os.path.isfile(path):
                with open(path, encoding="utf-8") as fh:
                    for line in fh:
                        if line.strip():
                            blocks.append(json.loads(line))
    if not blocks:
        write_text(os.path.join(work, "evidence_brief.md"),
                   "# Evidence brief\n\nNO PARSED BLOCKS — parse the "
                   "paper first (parse_paper.py).\n")
        print(json.dumps({"status": "failed",
                          "error": "no parsed blocks"}, ensure_ascii=False))
        return 1

    if not deck_title:
        # the paper title is the first heading on page 1 that is not a
        # running header (boilerplate was dropped at parse time); fall
        # back to the first block
        first_head = next((b for b in blocks if b["kind"] == "heading"
                           and b["page"] == 1), None)
        deck_title = (first_head["text"] if first_head
                      else blocks[0]["text"])[:120]
    sections_all = section_body_blocks(blocks,
                                       [b for b in blocks
                                        if b["kind"] == "heading"])
    concl_secs = [s for s in sections_all if CONCL_RE.search(s["title"])]
    sections = [s for s in sections_all
                if not CONCL_RE.search(s["title"])]
    for s in sections:
        s["title"] = zh_frame(s["title"], hints)

    figures = ((read_json(figures_p) or {}).get("figures")
               if figures_p else []) or []
    figures = [f for f in figures if f.get("label")
               and f.get("confidence") != "low"]

    doc = make_skeleton(sections, concl_secs, figures, hints,
                        deck_title, slide_count, lang_zh)
    out_md = os.path.join(work, "slides.md")
    write_text(out_md, slides_md.dump_slides_md(doc))

    tmap = read_json(tmap_p) if tmap_p else None
    build_brief(profile, sections_all, figures, tmap,
                os.path.join(work, "evidence_brief.md"))
    print(json.dumps({"status": "ok", "slides_md": out_md,
                      "slides": len(doc["slides"]),
                      "sections": len(sections),
                      "figures": len(figures),
                      "brief": os.path.join(work, "evidence_brief.md"),
                      "note": "skeleton titles are section labels ON "
                              "PURPOSE — rewrite them (see SKILL.md)"},
                     ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
