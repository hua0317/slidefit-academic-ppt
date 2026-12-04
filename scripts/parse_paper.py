#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Parse a paper PDF into evidence blocks the agent can cite.

Output (written to --outdir):
  blocks.jsonl  one JSON object per line:
                {"block_id": "b12", "page": 3, "kind": "heading|para|
                 caption|reference", "text": "...", "bbox": [x0,y0,x1,y1]}
  fulltext.md   the same blocks as a readable document with [bN] anchors
  headings.json detected section headings with their block ids

The block id is the citation unit of the whole skill: slides.md bullets
carry [bN] references and verify_deck locks every number on a slide to
the referenced blocks. Blocks are therefore kept small (one paragraph /
one caption each) so a citation actually localises a claim.

Engines: PyMuPDF (fitz) when installed — gives font sizes for heading
detection and exact bboxes; otherwise pdftotext -layout with a plain
line-block fallback (headings detected by numbering pattern only, and
bbox left null — recorded in summary.json as a limitation).

Never raises on a readable PDF; stage problems land in summary.json.
Usage:
    python parse_paper.py <paper.pdf> --outdir /app/work/parsed
"""
import json
import os
import re
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from common import eprint, write_json, write_text  # noqa: E402

CAP_RE = re.compile(r"^\s*(figure|fig\.?|图|table|表)\s*\d+", re.I)
HEADNUM_RE = re.compile(r"^\s*(\d+(?:\.\d+)*)\.?\s+(\S.{2,80})$")
REF_START_RE = re.compile(r"^\s*(references|bibliography|参考文献)\s*$",
                          re.I)
REF_ENTRY_RE = re.compile(r"^\s*(\[\d+\]|[A-Z]\.(\s*[A-Z]\.)*\s+[A-Z])")


def _kind_for(text, in_refs):
    if CAP_RE.match(text):
        return "caption"
    if in_refs or REF_ENTRY_RE.match(text):
        return "reference"
    return "para"


def _is_heading(text, size, body_size):
    t = text.strip()
    if len(t) > 90 or len(t) < 3:
        return False
    if size and body_size and size >= body_size * 1.15:
        return True
    m = HEADNUM_RE.match(t)
    return bool(m and len(m.group(1)) <= 4)


def parse_with_fitz(pdf_path):
    import fitz  # noqa: PLC0415
    doc = fitz.open(pdf_path)
    # body font size = the modal span size across the document
    sizes = {}
    for page in doc:
        for b in page.get_text("dict").get("blocks", []):
            if b.get("type") != 0:
                continue
            for ln in b.get("lines", []):
                for sp in ln.get("spans", []):
                    key = round(sp.get("size", 0), 1)
                    sizes[key] = sizes.get(key, 0) + len(sp.get("text", ""))
    body_size = max(sizes, key=sizes.get) if sizes else None

    blocks, in_refs = [], False
    for pno, page in enumerate(doc, start=1):
        for b in page.get_text("dict").get("blocks", []):
            if b.get("type") != 0:
                continue
            parts, max_size = [], 0.0
            for ln in b.get("lines", []):
                line = "".join(sp.get("text", "")
                               for sp in ln.get("spans", [])).strip()
                if line:
                    parts.append(line)
                    for sp in ln.get("spans", []):
                        max_size = max(max_size, sp.get("size", 0))
            text = " ".join(parts).strip()
            if not text:
                continue
            if REF_START_RE.match(text):
                in_refs = True
            kind = _kind_for(text, in_refs)
            if not in_refs and _is_heading(text, max_size, body_size):
                kind = "heading"
            blocks.append({"page": pno, "kind": kind, "text": text,
                           "bbox": [round(v, 1) for v in b["bbox"]]})
    doc.close()
    return blocks, "pymupdf"


def parse_with_pdftotext(pdf_path, workdir):
    import shutil
    exe = shutil.which("pdftotext") or "/usr/bin/pdftotext"
    txt = os.path.join(workdir, "_pdftotext.txt")
    subprocess.run([exe, "-layout", pdf_path, txt],
                   check=False, capture_output=True, timeout=300)
    raw = open(txt, encoding="utf-8", errors="replace").read()
    blocks, in_refs = [], False
    for pno, page_text in enumerate(raw.split("\f"), start=1):
        buf = []
        for line in page_text.splitlines():
            if line.strip():
                buf.append(line.strip())
            elif buf:
                text = " ".join(buf).strip()
                buf = []
                if REF_START_RE.match(text):
                    in_refs = True
                kind = _kind_for(text, in_refs)
                if not in_refs and HEADNUM_RE.match(text) and len(text) < 90:
                    kind = "heading"
                blocks.append({"page": pno, "kind": kind, "text": text,
                               "bbox": None})
        if buf:
            text = " ".join(buf).strip()
            blocks.append({"page": pno,
                           "kind": _kind_for(text, in_refs),
                           "text": text, "bbox": None})
    return blocks, "pdftotext-layout"


def _drop_boilerplate(blocks):
    """Remove running headers/footers (same normalised line on >=3
    pages), footnote markers and author-affiliation noise."""
    import collections
    norm = {}
    for b in blocks:
        t = re.sub(r"\s+", " ", b["text"]).strip().lower()
        t = re.sub(r"\d+", "#", t)
        norm.setdefault(t, set()).add(b["page"])
    repeated = {t for t, pages in norm.items()
                if len(pages) >= 3 and len(t) > 10}
    out = []
    for b in blocks:
        t = re.sub(r"\s+", " ", b["text"]).strip().lower()
        t = re.sub(r"\d+", "#", t)
        if t in repeated:
            continue
        txt = b["text"].strip()
        if re.match(r"^[∗†‡§*]\s*\S{0,40}(denotes|equal|corresponding)",
                    txt, re.I):
            continue
        if re.match(r"^\d{1,2}(https?://|www\.)", txt):
            continue
        out.append(b)
    return out


def run(pdf_path, outdir):
    os.makedirs(outdir, exist_ok=True)
    summary = {"pdf": os.path.abspath(pdf_path), "engine": None,
               "n_blocks": 0, "limitations": []}
    try:
        blocks, engine = parse_with_fitz(pdf_path)
    except ImportError:
        try:
            blocks, engine = parse_with_pdftotext(pdf_path, outdir)
            summary["limitations"].append(
                "PyMuPDF unavailable: heading detection falls back to "
                "numbering patterns, no bboxes (figure cropping must use "
                "page-text search instead)")
        except Exception as exc:  # noqa: BLE001
            summary["status"] = "failed"
            summary["error"] = str(exc)[:300]
            write_json(os.path.join(outdir, "summary.json"), summary)
            return summary
    except Exception as exc:  # noqa: BLE001
        summary["status"] = "failed"
        summary["error"] = "fitz parse failed: %s" % str(exc)[:300]
        write_json(os.path.join(outdir, "summary.json"), summary)
        return summary

    blocks = _drop_boilerplate(blocks)
    for i, b in enumerate(blocks, start=1):
        b["block_id"] = "b%d" % i
    summary["engine"] = engine
    summary["n_blocks"] = len(blocks)
    summary["status"] = "ok"

    with open(os.path.join(outdir, "blocks.jsonl"), "w",
              encoding="utf-8") as fh:
        for b in blocks:
            fh.write(json.dumps(b, ensure_ascii=False) + "\n")

    headings = [{"block_id": b["block_id"], "page": b["page"],
                 "title": b["text"]} for b in blocks
                if b["kind"] == "heading"]
    write_json(os.path.join(outdir, "headings.json"),
               {"headings": headings})

    lines = ["# %s" % os.path.basename(pdf_path),
             "<!-- %d blocks; cite as [bN] -->" % len(blocks), ""]
    for b in blocks:
        prefix = {"heading": "\n## ", "caption": "> ",
                  "reference": "- "}.get(b["kind"], "")
        lines.append("%s[b%s] %s" % (prefix, b["block_id"][1:],
                                     b["text"]))
        lines.append("")
    write_text(os.path.join(outdir, "fulltext.md"), "\n".join(lines))
    write_json(os.path.join(outdir, "summary.json"), summary)
    return summary


def main(argv):
    pdf, outdir = None, None
    i = 1
    while i < len(argv):
        a = argv[i]
        if a == "--outdir" and i + 1 < len(argv):
            outdir = argv[i + 1]
            i += 1
        elif not a.startswith("-") and pdf is None:
            pdf = a
        i += 1
    if not pdf or not os.path.isfile(pdf):
        eprint("usage: python parse_paper.py <paper.pdf> --outdir <dir>")
        return 2
    s = run(pdf, outdir or "parsed")
    print(json.dumps(s, ensure_ascii=False, indent=2))
    return 0 if s.get("status") == "ok" else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv))
