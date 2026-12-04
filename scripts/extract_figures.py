#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Extract figure images from the source paper and pair them with their
captions, so slides can show the *actual* figure with a verifiable source
location (page + caption), never a redrawn or invented graphic.

Strategy (PyMuPDF path):
  1. read the parsed blocks (blocks.jsonl) when available to get caption
     block positions; otherwise search page text directly;
  2. for every caption "Figure N / Fig. N / 图 N", collect image blocks and
     vector-drawing ink above the caption on the same page; render the
     union region at ~200 dpi to figN.png;
  3. standalone images that sit far from any caption are exported as
     uncaptioned candidates and labelled as such;
  4. loose image files supplied next to the case (probe_case's
     loose_images) are registered as candidate figures with source
     "input-file".

Fallback without PyMuPDF: render whole pages with pdftoppm and record
that figures were NOT cropped (limitation recorded in figure_map.json).

Usage:
    python extract_figures.py <paper.pdf> --parsed /app/work/parsed \
        --outdir /app/work/figures [--loose <img1> <img2> ...]
"""
import json
import os
import re
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from common import eprint, read_json, write_json  # noqa: E402

CAP_RE = re.compile(r"^\s*(figure|fig\.?|图)\s*([0-9]+[a-zA-Z]?)", re.I)
DPI = 200


def _load_caption_blocks(parsed_dir):
    caps = []
    path = os.path.join(parsed_dir, "blocks.jsonl") if parsed_dir else None
    if not path or not os.path.isfile(path):
        return caps
    with open(path, encoding="utf-8") as fh:
        for line in fh:
            if not line.strip():
                continue
            b = json.loads(line)
            m = CAP_RE.match(b.get("text", ""))
            if m:
                caps.append({"page": b.get("page"), "bbox": b.get("bbox"),
                             "label": "Figure %s" % m.group(2),
                             "number": m.group(2),
                             "text": b.get("text", "")})
    return caps


def _norm_label(raw_prefix, number):
    return ("图" if raw_prefix.startswith("图") else "Figure") + " " + number


def extract_with_fitz(pdf_path, outdir, parsed_dir, loose):
    import fitz  # noqa: PLC0415
    doc = fitz.open(pdf_path)
    os.makedirs(outdir, exist_ok=True)
    figures = []
    caps = _load_caption_blocks(parsed_dir)
    seen = set()

    # caption blocks -> figure regions
    for cap in caps:
        pno = cap["page"]
        if not pno or pno < 1 or pno > len(doc):
            continue
        key = (pno, cap["number"])
        if key in seen:
            continue
        seen.add(key)
        page = doc[pno - 1]
        d = page.get_text("dict")
        cap_y0 = None
        if cap.get("bbox"):
            cap_y0 = cap["bbox"][1]
        img_boxes = []
        for b in d.get("blocks", []):
            if b.get("type") == 1:  # image block
                x0, y0, x1, y1 = b["bbox"]
                if cap_y0 is None or y1 <= cap_y0 + 5:
                    img_boxes.append(fitz.Rect(x0, y0, x1, y1))
        # vector ink (charts drawn as curves) above the caption
        try:
            for dr in page.get_drawings():
                r = dr["rect"]
                if r.is_empty or r.width < 8 or r.height < 8:
                    continue
                if cap_y0 is None or r.y1 <= cap_y0 + 5:
                    img_boxes.append(r)
        except Exception:
            pass
        if img_boxes:
            region = img_boxes[0]
            for r in img_boxes[1:]:
                region |= r
            region &= page.rect
        elif cap.get("bbox"):
            # no graphic found: take a band above the caption as a guess
            x0, y0, x1, y1 = cap["bbox"]
            region = fitz.Rect(page.rect.x0, max(page.rect.y0, y0 - 320),
                               page.rect.x1, y0) & page.rect
        else:
            continue
        if region.is_empty or region.height < 20 or region.width < 40:
            continue
        fid = "fig%s" % cap["number"]
        out = os.path.join(outdir, "%s.png" % fid)
        pix = page.get_pixmap(clip=region, dpi=DPI)
        pix.save(out)
        figures.append({
            "fig_id": fid, "label": cap["label"], "page": pno,
            "caption": cap["text"].strip(), "image": out,
            "source": "pdf-region", "bbox_pdf_pts":
                [round(v, 1) for v in region],
            "method": "caption+graphics" if img_boxes
            else "caption-band-guess",
            "confidence": "high" if img_boxes else "low",
        })

    # uncaptioned image blocks -> candidates
    n_uncap = 0
    for pno in range(1, len(doc) + 1):
        page = doc[pno - 1]
        for b in page.get_text("dict").get("blocks", []):
            if b.get("type") != 1:
                continue
            r = fitz.Rect(b["bbox"])
            if r.width < 60 or r.height < 60:
                continue
            covered = any(f["page"] == pno and
                          fitz.Rect(f["bbox_pdf_pts"]).intersects(r)
                          for f in figures)
            if covered:
                continue
            n_uncap += 1
            fid = "uncap_p%d_%d" % (pno, n_uncap)
            out = os.path.join(outdir, "%s.png" % fid)
            page.get_pixmap(clip=r, dpi=DPI).save(out)
            figures.append({"fig_id": fid, "label": None, "page": pno,
                            "caption": None, "image": out,
                            "source": "pdf-region",
                            "bbox_pdf_pts": [round(v, 1) for v in r],
                            "method": "uncaptioned-image",
                            "confidence": "low"})

    for img in loose or []:
        figures.append({"fig_id": "file_" + re.sub(r"\W+", "_",
                        os.path.splitext(os.path.basename(img))[0]),
                        "label": None, "page": None, "caption": None,
                        "image": img, "source": "input-file",
                        "method": "loose-file", "confidence": "medium"})
    doc.close()
    return figures


def extract_with_poppler(pdf_path, outdir):
    import shutil
    os.makedirs(outdir, exist_ok=True)
    exe = shutil.which("pdftoppm") or "/usr/bin/pdftoppm"
    prefix = os.path.join(outdir, "page")
    subprocess.run([exe, "-r", "150", "-png", pdf_path, prefix],
                   check=False, capture_output=True, timeout=300)
    pages = sorted(f for f in os.listdir(outdir) if f.startswith("page"))
    return [{"fig_id": "page_%d" % (i + 1), "label": None, "page": i + 1,
             "caption": None, "image": os.path.join(outdir, p),
             "source": "whole-page-render", "method": "poppler-page",
             "confidence": "low"} for i, p in enumerate(pages)]


def main(argv):
    pdf, parsed, outdir = None, None, None
    loose = []
    i = 1
    while i < len(argv):
        a = argv[i]
        if a == "--parsed" and i + 1 < len(argv):
            parsed = argv[i + 1]; i += 1
        elif a == "--outdir" and i + 1 < len(argv):
            outdir = argv[i + 1]; i += 1
        elif a == "--loose":
            j = i + 1
            while j < len(argv) and not argv[j].startswith("--"):
                loose.append(argv[j]); j += 1
            i = j - 1
        elif not a.startswith("-") and pdf is None:
            pdf = a
        i += 1
    if not pdf or not os.path.isfile(pdf):
        eprint("usage: extract_figures.py <paper.pdf> [--parsed dir] "
               "--outdir dir [--loose imgs...]")
        return 2
    outdir = outdir or "figures"
    try:
        import fitz  # noqa: F401
        figures = extract_with_fitz(pdf, outdir, parsed, loose)
        engine = "pymupdf"
    except ImportError:
        figures = extract_with_poppler(pdf, outdir)
        engine = "poppler-whole-page"
    fmap = {"pdf": os.path.abspath(pdf), "engine": engine, "dpi": DPI,
            "figures": figures,
            "notes": [] if engine == "pymupdf" else
            ["PyMuPDF unavailable: whole-page renders only, figures NOT "
             "cropped; cropping must be done manually before use"]}
    write_json(os.path.join(outdir, "figure_map.json"), fmap)
    print(json.dumps({"engine": engine, "n_figures": len(figures),
                      "captioned": sum(1 for f in figures if f["label"]),
                      "map": os.path.join(outdir, "figure_map.json")},
                     ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
