#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Shared helpers for the sci-pdf-evidence-parse skill.

Stdlib only. Every other module degrades gracefully when optional
third-party libraries (PyMuPDF / pdfplumber / camelot / tesseract)
are missing, and records what happened instead of failing silently.
"""
import json
import os
import re
import sys

SKILL_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def eprint(*args):
    print(*args, file=sys.stderr)


def read_json(path, default=None):
    # utf-8-sig: tolerate a BOM in case.json / task-generated JSON
    # without changing behaviour for plain UTF-8 files
    try:
        with open(path, encoding="utf-8-sig") as fh:
            return json.load(fh)
    except Exception:
        return default


def write_json(path, obj):
    d = os.path.dirname(os.path.abspath(path))
    if d:
        os.makedirs(d, exist_ok=True)
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(obj, fh, ensure_ascii=False, indent=2)


def write_text(path, text):
    d = os.path.dirname(os.path.abspath(path))
    if d:
        os.makedirs(d, exist_ok=True)
    with open(path, "w", encoding="utf-8") as fh:
        fh.write(text)


def read_text(path, default=""):
    try:
        with open(path, encoding="utf-8-sig") as fh:
            return fh.read()
    except Exception:
        return default


def norm_line(text):
    """Normalize a text line for repetition (header/footer) detection."""
    t = re.sub(r"\s+", " ", (text or "")).strip().lower()
    # page numbers drift across pages; mask digits so '... 12 ...' ~ '... 13 ...'
    t = re.sub(r"\d+", "#", t)
    return t


def which(cmd):
    """Locate an executable on PATH (stdlib reimplementation of shutil.which
    kept for clarity on minimal runtimes)."""
    import shutil
    return shutil.which(cmd)


def now_iso():
    import datetime
    return datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def find_pdfs(root):
    """Return all PDF files under *root* (recursive), sorted, absolute paths."""
    out = []
    for base, _dirs, files in os.walk(root):
        for name in files:
            if name.lower().endswith(".pdf"):
                out.append(os.path.join(base, name))
    return sorted(out)
