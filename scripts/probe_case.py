#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Probe the case environment for the academic-ppt-template-fit skill.

Reads /input/case.json and /input/task.md, inventories the input files
(paper PDFs, template .pptx/.potx, optional starting deck, loose figure
images), extracts the constraints the task fixes (audience, duration,
slide count, language, output_contract fields) and detects which tools
are actually available (python-pptx, PyMuPDF, LibreOffice, poppler,
tesseract, fontconfig). Everything is written to <work>/case_profile.json
and a short summary is printed.

Stdlib only. Never raises on missing pieces; records them instead.

Usage:
    python probe_case.py --input /input --work /app/work
"""
import json
import os
import re
import shutil
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from common import eprint, read_json, read_text, write_json, now_iso  # noqa: E402

IMG_EXT = (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff",
           ".svg", ".eps", ".webp")
DECK_EXT = (".pptx", ".potx", ".ppt", ".pot")


def _try_import(mod):
    try:
        m = __import__(mod)
        return getattr(m, "__version__", "present")
    except Exception:
        return None


def _run_version(cmd, args=("--version",), timeout=15):
    exe = shutil.which(cmd)
    if not exe:
        # common install locations (Linux container / Windows / macOS)
        cands = {
            "soffice": ["/usr/bin/soffice", "/usr/lib/libreoffice/program/soffice",
                        "/opt/libreoffice/program/soffice",
                        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
                        "C:/Program Files/LibreOffice/program/soffice.exe"],
            "pdftotext": ["/usr/bin/pdftotext"],
            "pdftoppm": ["/usr/bin/pdftoppm"],
            "tesseract": ["/usr/bin/tesseract"],
            "fc-list": ["/usr/bin/fc-list"],
        }.get(cmd, [])
        for c in cands:
            if os.path.isfile(c):
                exe = c
                break
    if not exe:
        return None
    try:
        p = subprocess.run([exe] + list(args), capture_output=True,
                           text=True, encoding="utf-8", errors="replace", timeout=timeout)
        line = (p.stdout or p.stderr or "").strip().splitlines()
        return {"path": exe, "version": (line[0] if line else "?")[:120]}
    except Exception as exc:
        return {"path": exe, "version": "unrunnable: %s" % exc}


def _fonts_sample():
    info = _run_version("fc-list")
    if not info:
        return {"fc_list": None, "families": []}
    try:
        p = subprocess.run([info["path"], ":", "family"], capture_output=True,
                           text=True, encoding="utf-8", errors="replace", timeout=30)
        fams = sorted({ln.split(",")[0].strip() for ln in p.stdout.splitlines()
                       if ln.strip()})
        return {"fc_list": info["path"], "families": fams}
    except Exception:
        return {"fc_list": info.get("path"), "families": []}


def _parse_constraints(task_md):
    """Pull audience / duration / slide-count / language hints out of the
    task text. Returned as evidence-bearing hints, never as facts: the
    agent must confirm against case.json fields."""
    hints = {}
    if not task_md:
        return hints
    m = re.search(r"(\d{1,3})\s*(?:张|页|slides?|pages?)", task_md)
    if m:
        hints["slide_count_hint"] = {"value": int(m.group(1)),
                                     "source": m.group(0)}
    m = re.search(r"(\d{1,3})\s*(?:分钟|min(?:ute)?s?)", task_md)
    if m:
        hints["duration_minutes_hint"] = {"value": int(m.group(1)),
                                          "source": m.group(0)}
    for kw, label in [(r"组会", "group-meeting"), (r"答辩", "defense"),
                      (r"评审|审稿", "review"), (r" seminar", "seminar"),
                      (r"audience[^。\n]*", None)]:
        m = re.search(kw, task_md, re.I)
        if m:
            hints.setdefault("audience_hints", []).append(
                label or m.group(0)[:80])
    if re.search(r"中文|汉语|Chinese", task_md):
        hints["language_hint"] = "zh"
    if re.search(r"英文|English", task_md):
        hints["language_hint"] = "en"
    # edit/adapt intent: when a starting deck is present AND the task asks
    # to adapt/revise it, the old deck is the content source even if a
    # paper is also supplied (paper-first would silently discard it)
    if re.search(r"改编|编辑|修改|修订|适配|更新|沿用|保留.{0,12}(原稿|旧稿|"
                 r"内容|页面)|基于.{0,12}(旧|现有|已有|起始)|"
                 r"\b(adapt|edit|revise|update|reuse|re-?use|retain|keep)\b"
                 r"[^\n]{0,60}\b(deck|slides?|presentation|pptx)\b",
                 task_md, re.I):
        hints["mode_hint"] = "edit-adapt"
    return hints


def probe(input_dir, work_dir):
    os.makedirs(work_dir, exist_ok=True)
    case_path = os.path.join(input_dir, "case.json")
    task_path = os.path.join(input_dir, "task.md")
    case = read_json(case_path, default=None)
    task_md = read_text(task_path, default="")
    # output_contract may sit one level deep (e.g. case["task"])
    oc = None
    case_id = None
    if isinstance(case, dict):
        oc = case.get("output_contract")
        case_id = case.get("case_id") or case.get("id")
        for v in case.values():
            if isinstance(v, dict):
                if oc is None and "output_contract" in v:
                    oc = v["output_contract"]
                if case_id is None:
                    case_id = v.get("case_id") or v.get("id")

    files = []
    for base, _d, names in os.walk(input_dir):
        for n in sorted(names):
            p = os.path.join(base, n)
            try:
                files.append({"path": p,
                              "rel": os.path.relpath(p, input_dir),
                              "bytes": os.path.getsize(p)})
            except OSError:
                pass

    pdfs = [f for f in files if f["rel"].lower().endswith(".pdf")]
    decks = [f for f in files if f["rel"].lower().endswith(DECK_EXT)]
    images = [f for f in files if f["rel"].lower().endswith(IMG_EXT)]
    others = [f for f in files if f not in pdfs + decks + images]

    # template vs starting deck: name hints first, then slide count
    template, starting = None, None
    for f in decks:
        nm = f["rel"].lower()
        if template is None and re.search(r"template|模板|母版|theme", nm):
            template = f
        elif starting is None and re.search(r"deck|draft|start|初稿|汇报|slides", nm):
            starting = f
    rest = [f for f in decks if f is not template and f is not starting]
    if template is None and rest:
        template = rest.pop(0)
    if starting is None and rest:
        starting = rest.pop(0)

    tools = {
        "python": sys.version.split()[0],
        "python_pptx": _try_import("pptx"),
        "pymupdf": _try_import("fitz"),
        "pdfplumber": _try_import("pdfplumber"),
        "PIL": _try_import("PIL"),
        "soffice": _run_version("soffice") or _run_version("libreoffice"),
        "pdftotext": _run_version("pdftotext"),
        "pdftoppm": _run_version("pdftoppm"),
        "tesseract": _run_version("tesseract"),
        "fonts": _fonts_sample(),
    }

    profile = {
        "generated_at": now_iso(),
        "input_dir": os.path.abspath(input_dir),
        "case_json_path": case_path if case is not None else None,
        "task_md_path": task_path if task_md else None,
        "case_id": case_id,
        "output_contract": oc,
        "case_keys": sorted((case or {}).keys()),
        "constraints_hints": _parse_constraints(task_md),
        "papers": pdfs,
        "template": template,
        "starting_deck": starting,
        "loose_images": images,
        "other_inputs": others,
        "tools": tools,
        "warnings": [],
    }
    if case is None:
        profile["warnings"].append("case.json not found or unreadable")
    if not pdfs:
        profile["warnings"].append(
            "no paper PDF under %s; check other_inputs" % input_dir)
    if template is None:
        profile["warnings"].append(
            "no .pptx/.potx template found; deck will have to fall back to "
            "python-pptx default template (recorded as a limitation)")
    elif template["rel"].lower().endswith((".ppt", ".pot")):
        profile["warnings"].append(
            "template %s is a legacy binary format; convert it to .pptx "
            "first (e.g. soffice --headless --convert-to pptx) — "
            "inspect_template cannot read binary Office files"
            % template["rel"])
    if not tools["soffice"]:
        profile["warnings"].append(
            "LibreOffice/soffice not found: pptx->PDF export unavailable; "
            "render previews must come from another tool or be marked missing")
    write_json(os.path.join(work_dir, "case_profile.json"), profile)
    return profile


def main(argv):
    input_dir, work_dir = "/input", "/app/work"
    i = 1
    while i < len(argv):
        a = argv[i]
        if a == "--input" and i + 1 < len(argv):
            input_dir = argv[i + 1]; i += 1
        elif a == "--work" and i + 1 < len(argv):
            work_dir = argv[i + 1]; i += 1
        i += 1
    p = probe(input_dir, work_dir)
    print(json.dumps({
        "case_id": p["case_id"],
        "papers": [f["rel"] for f in p["papers"]],
        "template": (p["template"] or {}).get("rel"),
        "starting_deck": (p["starting_deck"] or {}).get("rel"),
        "loose_images": len(p["loose_images"]),
        "output_contract_fields": list(
            (p["output_contract"] or {}).keys())
        if isinstance(p["output_contract"], dict) else p["output_contract"],
        "tools": {k: (bool(v) if k != "fonts" else
                      bool(v.get("families")))
                  for k, v in p["tools"].items()},
        "warnings": p["warnings"],
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
