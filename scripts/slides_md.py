#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""slides.md — the single artifact the agent authors.

Format (Markdown, deliberately trivial to write by hand):

    # 汇报标题
    <!-- meta: lang=zh slides=8 minutes=10 audience=组会 -->

    ## slide 1 | cover
    title: CovDec：覆盖引导解码提升低采样信号恢复
    subtitle: 组会汇报 · 2025
    notes: 各位好，今天汇报……

    ## slide 3 | content
    title: 现有方法在低采样率下精度不足
    claim: 本页主张一句话（可选）
    bullets:
    - 贪心基线在 0.25 采样率下仅 80.1% [b45]
    - CovDec 达到 91.4%，领先 11.3 个百分点 [b45,b46]
      - 二级要点（缩进两个空格或更多）
    figure: fig2
    notes: 这一页讲……

Rules:
  - `## slide N | <page_type>` opens a slide; page_type in
    cover|outline|content|figure|conclusion|qa (free text tolerated).
  - fields: title, subtitle, claim, figure, layout, notes.
  - `bullets:` starts the bullet list; lines beginning with `- ` are
    bullets; deeper indentation raises the level.
  - citations are inline `[bN]` or `[bN,bM]` tokens; they are STRIPPED
    from the displayed text and recorded as evidence instead.
  - notes continue until the next field or slide header.

parse_slides_md(text) -> {"deck_title":..., "meta":{...}, "slides":[...]}
Each slide: {"n","page_type","title","subtitle","claim","figure",
             "layout","bullets":[{"text","level","refs"}],"notes",
             "title_refs","claim_refs"}
Stdlib only.
"""
import re

SLIDE_RE = re.compile(r"^##\s+slide\s+(\d+)\s*(?:\|\s*(\S.*))?$", re.I)
META_RE = re.compile(r"<!--\s*meta\s*:(.*?)-->", re.I | re.S)
FIELD_RE = re.compile(r"^(title|subtitle|claim|figure|layout|notes|"
                      r"bullets)\s*[:：]\s*(.*)$", re.I)
CITE_RE = re.compile(
    r"\[((?:(?:p\d+_)?b\d+\s*,?\s*)+)\]", re.I)
REF_TOKEN = re.compile(r"(?:p\d+_)?b\d+", re.I)


def strip_refs(text):
    """Remove [bN]/[p2_bN] tokens, return (clean_text, [refs])."""
    refs = []

    def _grab(m):
        refs.extend(REF_TOKEN.findall(m.group(1)))
        return ""

    clean = CITE_RE.sub(_grab, text or "")
    clean = re.sub(r"\s{2,}", " ", clean).strip()
    return clean, [r.lower() for r in refs]


def parse_slides_md(text):
    doc = {"deck_title": None, "meta": {}, "slides": []}
    cur = None
    mode = None  # None | "bullets" | "notes"

    def _close():
        nonlocal cur
        if cur is not None:
            doc["slides"].append(cur)
            cur = None

    for raw in (text or "").splitlines():
        m = META_RE.match(raw)
        if m:
            for kv in re.split(r"[\s;]+", m.group(1).strip()):
                if "=" in kv:
                    k, v = kv.split("=", 1)
                    doc["meta"][k.strip()] = v.strip()
            continue
        if raw.startswith("# ") and not raw.startswith("## "):
            doc["deck_title"] = raw[2:].strip()
            continue
        m = SLIDE_RE.match(raw)
        if m:
            _close()
            cur = {"n": int(m.group(1)),
                   "page_type": (m.group(2) or "content").strip().lower(),
                   "title": "", "subtitle": "", "claim": "",
                   "figure": None, "layout": None, "bullets": [],
                   "notes": "", "title_refs": [], "claim_refs": []}
            mode = None
            continue
        if cur is None:
            continue
        fm = FIELD_RE.match(raw)
        if fm and not raw.startswith((" ", "\t", "-")):
            key, val = fm.group(1).lower(), fm.group(2).strip()
            mode = key if key in ("bullets", "notes") else None
            if key == "bullets":
                continue
            if key == "notes":
                cur["notes"] = val
                continue
            if key in ("title", "claim"):
                clean, refs = strip_refs(val)
                cur[key] = clean
                cur[key + "_refs"] = refs
            elif key in ("figure", "layout"):
                cur[key] = val or None
            else:
                cur[key] = val
            continue
        if mode == "bullets" and re.match(r"^\s*-\s+", raw):
            indent = len(raw) - len(raw.lstrip())
            level = 1 + (1 if indent >= 2 else 0)
            clean, refs = strip_refs(re.sub(r"^\s*-\s+", "", raw))
            if clean:
                cur["bullets"].append({"text": clean, "level": level,
                                       "refs": refs})
            continue
        if mode == "notes":
            cur["notes"] = (cur["notes"] + "\n" + raw.rstrip()).strip()
            continue
        if mode == "bullets" and not raw.strip():
            continue
    _close()
    doc["slides"].sort(key=lambda s: s["n"])
    return doc


def dump_slides_md(doc):
    """Serialise back to slides.md (used by make_evidence skeletons and
    by the selfcheck round-trip)."""
    out = []
    if doc.get("deck_title"):
        out.append("# " + doc["deck_title"])
    if doc.get("meta"):
        kv = " ".join("%s=%s" % (k, v) for k, v in doc["meta"].items())
        out.append("<!-- meta: %s -->" % kv)
    out.append("")
    for s in doc["slides"]:
        out.append("## slide %d | %s" % (s["n"], s["page_type"]))
        if s.get("title"):
            refs = (" [" + ",".join(s["title_refs"]) + "]"
                    if s.get("title_refs") else "")
            out.append("title: %s%s" % (s["title"], refs))
        if s.get("subtitle"):
            out.append("subtitle: " + s["subtitle"])
        if s.get("claim"):
            refs = (" [" + ",".join(s["claim_refs"]) + "]"
                    if s.get("claim_refs") else "")
            out.append("claim: %s%s" % (s["claim"], refs))
        if s.get("layout"):
            out.append("layout: " + str(s["layout"]))
        if s.get("figure"):
            out.append("figure: " + s["figure"])
        if s.get("bullets"):
            out.append("bullets:")
            for b in s["bullets"]:
                refs = (" [" + ",".join(b["refs"]) + "]"
                        if b.get("refs") else "")
                out.append("%s- %s%s" % ("  " * (b["level"] - 1),
                                         b["text"], refs))
        if s.get("notes"):
            out.append("notes: " + s["notes"].replace("\n", "\n  "))
        out.append("")
    return "\n".join(out)


if __name__ == "__main__":
    import sys
    import json
    sys.stdout.reconfigure(encoding="utf-8")
    doc = parse_slides_md(open(sys.argv[1], encoding="utf-8").read())
    print(json.dumps(doc, ensure_ascii=False, indent=2))
