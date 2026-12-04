#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Generate SYNTHETIC fixtures for smoke-testing this skill:
  - template.pptx : a real master/layout-based template (python-pptx
    default package, 11 layouts, Office theme);
  - paper.pdf     : a 4-page synthetic paper with two plotted figures,
    captions, concrete numbers and a results table;
  - case.json     : a minimal case descriptor with an output_contract;
  - task.md       : a fixed assignment (audience/time/slide count).

All content is invented test material - NOT a competition case and NOT
a benchmark result. Requires: python-pptx and matplotlib.

Usage:
    python make_fixture.py [outdir]        # default: ./fixture
"""
import json
import os
import sys

import matplotlib
matplotlib.use("Agg")
from matplotlib.backends.backend_pdf import PdfPages  # noqa: E402
import matplotlib.pyplot as plt  # noqa: E402

W, H = 8.5, 11.0
FS = 9
LH = FS / 72.0 / H * 1.4

P1 = ("We study whether a coverage-guided decoder improves synthetic "
      "signal recovery under low sampling rates. Our method, CovDec, "
      "reaches 91.4 percent recovery accuracy at a sampling rate of "
      "0.25, outperforming the strongest baseline by 11.3 points.")
P2 = ("The decoder keeps a running coverage map of the sampled support "
      "and re-weights the residual after every iteration. Each sweep "
      "costs O(n log n) time and 128 MB of memory on the benchmark "
      "hardware.")
P3 = ("On the synthetic benchmark of 2400 signals, CovDec attains an "
      "F1 of 0.90 versus 0.79 for the greedy baseline. Figure 2 shows "
      "the accuracy across sampling rates; the gap widens below 0.30.")
P4 = ("The method assumes a stationary noise model and degrades when "
      "the support drifts over time; see the limitation analysis in "
      "Section 4. We conclude that coverage guidance is a practical "
      "improvement for static acquisition settings.")


def para_lines(text, width=88):
    words, lines, cur = text.split(), [], ""
    for w in words:
        if len(cur) + len(w) + 1 > width:
            lines.append(cur)
            cur = w
        else:
            cur = (cur + " " + w).strip()
    if cur:
        lines.append(cur)
    return lines


def put(fig, x, y, text, fs=FS, weight="normal", width=88):
    for ln in para_lines(text, width):
        fig.text(x, y, ln, fontsize=fs, family="monospace", weight=weight)
        y -= LH * (fs / FS)
    return y - 0.015


def new_page(pageno):
    fig = plt.figure(figsize=(W, H))
    fig.text(0.5, 0.955, "Journal of Synthetic Fixtures, Vol. 9",
             ha="center", fontsize=8, style="italic")
    fig.text(0.5, 0.035, str(pageno), ha="center", fontsize=8)
    return fig


def build_paper(path):
    with PdfPages(path) as pdf:
        fig = new_page(1)
        fig.text(0.5, 0.895, "Coverage-Guided Decoding for Synthetic "
                 "Signal Recovery", ha="center", fontsize=14,
                 weight="bold")
        fig.text(0.5, 0.862, "Alice Testauthor and Bob Samplewriter",
                 ha="center", fontsize=10)
        fig.text(0.075, 0.815, "Abstract", fontsize=9, weight="bold")
        y = put(fig, 0.075, 0.795, P1)
        y = put(fig, 0.075, y, "1. Introduction", weight="bold")
        put(fig, 0.075, y, P2)
        pdf.savefig(fig)
        plt.close(fig)

        fig = new_page(2)
        y = put(fig, 0.075, 0.90, "2. Method", weight="bold")
        y = put(fig, 0.075, y, P2)
        ax = fig.add_axes([0.15, 0.42, 0.7, 0.30])
        xs = range(1, 11)
        ax.plot(xs, [1.1 * x ** 0.8 for x in xs], marker="o")
        ax.set_xlabel("iteration")
        ax.set_ylabel("residual")
        fig.text(0.075, 0.36, "Figure 1: Residual decay of CovDec over "
                 "ten iterations on the synthetic benchmark.", fontsize=8)
        pdf.savefig(fig)
        plt.close(fig)

        fig = new_page(3)
        y = put(fig, 0.075, 0.90, "3. Results", weight="bold")
        y = put(fig, 0.075, y, P3)
        ax = fig.add_axes([0.15, 0.40, 0.7, 0.30])
        rates = [0.1, 0.2, 0.25, 0.3, 0.4, 0.5]
        ax.plot(rates, [55.2, 78.9, 91.4, 93.0, 94.1, 94.8],
                marker="s", label="CovDec")
        ax.plot(rates, [40.1, 62.3, 80.1, 83.5, 86.0, 87.2],
                marker="^", label="greedy")
        ax.set_xlabel("sampling rate")
        ax.set_ylabel("accuracy (%)")
        ax.legend()
        fig.text(0.075, 0.34, "Figure 2: Recovery accuracy across "
                 "sampling rates for CovDec and the greedy baseline.",
                 fontsize=8)
        y = put(fig, 0.075, 0.30, "Table 1: Headline numbers", width=60)
        for row in ["method     accuracy   F1",
                    "greedy     80.1       0.79",
                    "CovDec     91.4       0.90"]:
            fig.text(0.075, y, row, fontsize=8, family="monospace")
            y -= LH
        pdf.savefig(fig)
        plt.close(fig)

        fig = new_page(4)
        y = put(fig, 0.075, 0.90, "4. Limitations", weight="bold")
        y = put(fig, 0.075, y, P4)
        y = put(fig, 0.075, y, "5. Conclusion", weight="bold")
        y = put(fig, 0.075, y,
                "Coverage guidance yields an 11.3 point accuracy gain at "
                "low sampling rates with modest memory overhead.")
        put(fig, 0.075, y, "References", weight="bold")
        put(fig, 0.075, y - 0.03,
            "[1] A. Testauthor, CovDec, Imaginary Journal, 2025.")
        pdf.savefig(fig)
        plt.close(fig)


def build_template(path):
    from pptx import Presentation
    prs = Presentation()  # default Office template: real master/layouts
    prs.save(path)


def build_starting_deck(template_path, path):
    """A 3-slide 'previous attempt' deck: used to check that
    inspect_template dumps the full text + notes of an existing deck."""
    from pptx import Presentation
    prs = Presentation(template_path)
    lay = prs.slide_layouts[1]
    for t, b, note in [
            ("旧稿标题页", "旧稿要点一：STARTING-DECK-MARKER-9x7",
             "旧稿备注：OLD-NOTES-MARKER-4f2"),
            ("旧稿方法页", "旧稿方法描述", "旧备注二"),
            ("旧稿结果页", "旧稿结果描述", "旧备注三")]:
        s = prs.slides.add_slide(lay)
        s.shapes.title.text = t
        s.placeholders[1].text = b
        s.notes_slide.notes_text_frame.text = note
    prs.save(path)


def main():
    outdir = sys.argv[1] if len(sys.argv) > 1 else "fixture"
    os.makedirs(outdir, exist_ok=True)
    paper = os.path.join(outdir, "paper.pdf")
    tpl = os.path.join(outdir, "template.pptx")
    build_paper(paper)
    build_template(tpl)
    build_starting_deck(tpl, os.path.join(outdir, "deck.pptx"))
    with open(os.path.join(outdir, "case.json"), "w",
              encoding="utf-8") as fh:
        json.dump({
            "case_id": "fixture-001",
            "output_contract": {
                "deck": "editable pptx built on the given template",
                "evidence_map": "per-slide source locations",
                "render": "exported PDF/PNG previews",
                "status": "complete|partial|failed"},
        }, fh, ensure_ascii=False, indent=2)
    with open(os.path.join(outdir, "task.md"), "w",
              encoding="utf-8") as fh:
        fh.write("把论文组织成 8 页中文组会汇报，时长 10 分钟，"
                 "套用给定模板 template.pptx，保留图表证据映射与讲稿备注，"
                 "并导出 PDF 预览。\n")
    print("fixture written to", os.path.abspath(outdir))


if __name__ == "__main__":
    main()
