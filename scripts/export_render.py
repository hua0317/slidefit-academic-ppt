#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Export the deck to PDF and per-slide PNGs, then record everything the
task calls "导出渲染" evidence: which exporter ran, whether page counts
match, which theme fonts are missing on this machine (font substitution
risk), and which rendered pages look blank or lost their images.

Never fabricates a render: if no exporter exists the report says so and
the skill treats the pptx itself + structural verification as the
deliverable, with the export gap listed under uncertainties.

Usage:
    python export_render.py --deck /app/output/deck.pptx \
        --map /app/work/template_map.json --outdir /app/work/render \
        [--png-dpi 110]
"""
import json
import os
import re
import shutil
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from common import read_json, write_json, now_iso  # noqa: E402

SOFFICE_CANDIDATES = [
    "soffice", "libreoffice",
    "/usr/bin/soffice", "/usr/lib/libreoffice/program/soffice",
    "/opt/libreoffice/program/soffice",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    "C:/Program Files/LibreOffice/program/soffice.exe",
]


def find_soffice():
    for c in SOFFICE_CANDIDATES:
        if os.path.sep in c or "/" in c or "\\" in c:
            if os.path.isfile(c):
                return c
        else:
            p = shutil.which(c)
            if p:
                return p
    return None


def _pdf_pages(pdf_path):
    try:
        import fitz  # noqa: PLC0415
        d = fitz.open(pdf_path)
        n = len(d)
        d.close()
        return n
    except Exception:
        pass
    try:
        data = open(pdf_path, "rb").read()
        return max(len(re.findall(rb"/Type\s*/Page[^s]", data)), 1)
    except Exception:
        return None


def _ink_coverage(png_path):
    """Fraction of non-near-white pixels; needs PIL, else None."""
    try:
        from PIL import Image  # noqa: PLC0415
        im = Image.open(png_path).convert("L")
        im.thumbnail((320, 320))
        px = list(im.getdata())
        dark = sum(1 for v in px if v < 245)
        return round(dark / max(len(px), 1), 4)
    except Exception:
        return None


def _fc_families():
    exe = shutil.which("fc-list") or "/usr/bin/fc-list"
    if not os.path.isfile(exe) and not shutil.which("fc-list"):
        return None
    try:
        p = subprocess.run([exe, ":", "family"], capture_output=True,
                           text=True, encoding="utf-8", errors="replace", timeout=30)
        return {ln.split(",")[0].strip().lower()
                for ln in p.stdout.splitlines() if ln.strip()}
    except Exception:
        return None


def main(argv):
    deck = map_path = outdir = None
    dpi = 110
    i = 1
    while i < len(argv):
        a = argv[i]
        if a == "--deck" and i + 1 < len(argv):
            deck = argv[i + 1]; i += 1
        elif a == "--map" and i + 1 < len(argv):
            map_path = argv[i + 1]; i += 1
        elif a == "--outdir" and i + 1 < len(argv):
            outdir = argv[i + 1]; i += 1
        elif a == "--png-dpi" and i + 1 < len(argv):
            dpi = int(argv[i + 1]); i += 1
        i += 1
    if not deck:
        sys.stderr.write("usage: export_render.py --deck D --outdir O "
                         "[--map template_map.json] [--png-dpi N]\n")
        return 2
    outdir = outdir or "render"
    os.makedirs(outdir, exist_ok=True)
    rep = {"deck": os.path.abspath(deck), "generated_at": now_iso(),
           "exporter": None, "pdf": None, "pdf_pages": None,
           "png_dir": None, "png_pages": 0, "blank_pages": [],
           "low_ink_pages": [], "font_substitutions": [],
           "fonts_checked": [], "error": None}

    # --- font availability vs theme fonts
    tmap = read_json(map_path) if map_path else None
    theme_fonts = []
    if tmap:
        tf = ((tmap.get("theme") or {}).get("fonts")) or {}
        for grp in ("majorFont", "minorFont"):
            for k in ("latin", "ea", "cs"):
                v = (tf.get(grp) or {}).get(k)
                if v and v not in theme_fonts and not v.startswith("+"):
                    theme_fonts.append(v)
    families = _fc_families()
    rep["fonts_checked"] = theme_fonts
    if families is not None:
        for f in theme_fonts:
            base = f.lower()
            if base and base not in families and \
                    not any(base in fam for fam in families):
                rep["font_substitutions"].append(
                    {"theme_font": f,
                     "status": "not installed on this machine; exporter "
                               "will substitute (metric-compatible fallback "
                               "unknown)"})
    else:
        rep["font_substitutions"].append(
            {"theme_font": None,
             "status": "fc-list unavailable; font substitution could not "
                       "be checked"})

    # --- export
    soffice = find_soffice()
    if not soffice:
        rep["error"] = ("no LibreOffice/soffice found; PDF export skipped "
                        "honestly")
        write_json(os.path.join(outdir, "render_report.json"), rep)
        print(json.dumps(rep, ensure_ascii=False, indent=2))
        return 0
    rep["exporter"] = soffice
    try:
        p = subprocess.run(
            [soffice, "--headless", "--norestore", "--convert-to", "pdf",
             "--outdir", outdir, deck],
            capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=600)
        rep["exporter_stdout"] = (p.stdout or "")[-400:]
        if p.returncode != 0:
            rep["error"] = "soffice exited %d: %s" % (
                p.returncode, (p.stderr or "")[-300:])
    except Exception as exc:
        rep["error"] = "soffice failed: %s" % exc
    pdf = os.path.join(outdir, os.path.splitext(
        os.path.basename(deck))[0] + ".pdf")
    if os.path.isfile(pdf):
        rep["pdf"] = pdf
        rep["pdf_pages"] = _pdf_pages(pdf)
        # PNG previews
        pdftoppm = shutil.which("pdftoppm") or "/usr/bin/pdftoppm"
        png_dir = os.path.join(outdir, "png")
        if os.path.isfile(pdftoppm):
            os.makedirs(png_dir, exist_ok=True)
            subprocess.run([pdftoppm, "-r", str(dpi), "-png", pdf,
                            os.path.join(png_dir, "slide")],
                           capture_output=True, timeout=600)
            pngs = sorted(f for f in os.listdir(png_dir)
                          if f.endswith(".png"))
            rep["png_dir"] = png_dir
            rep["png_pages"] = len(pngs)
            for f in pngs:
                cov = _ink_coverage(os.path.join(png_dir, f))
                if cov is not None and cov < 0.004:
                    rep["blank_pages"].append(f)
                elif cov is not None and cov < 0.02:
                    rep["low_ink_pages"].append(f)
        else:
            rep.setdefault("warnings", []).append(
                "pdftoppm missing; PNG previews not generated")
    elif not rep["error"]:
        rep["error"] = "soffice ran but produced no PDF"

    write_json(os.path.join(outdir, "render_report.json"), rep)
    print(json.dumps({k: rep[k] for k in
                      ("exporter", "pdf", "pdf_pages", "png_pages",
                       "blank_pages", "font_substitutions", "error")},
                     ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
