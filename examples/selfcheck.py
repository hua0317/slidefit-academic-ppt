#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""End-to-end selfcheck for the slidefit skill.

Builds the synthetic fixture (English paper + Chinese task + real
template), runs the whole pipeline, and asserts the gates behave as
designed — in BOTH directions:

  - the mechanical skeleton must FAIL the content gates loudly
    (language, action titles) while PASSING evidence_lock (its bullets
    are verbatim sentences from the blocks they cite);
  - a simulated Phase-B rewrite (Chinese action titles, numbers only
    from cited blocks) must flip every content gate to PASS;
  - sabotage tests: a wrong number, an unknown citation, an uncited
    bullet must each be caught by exactly its own gate.

Nothing here is a competition case; all content is invented.
Usage:  python examples/selfcheck.py
"""
import json
import os
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
SCRIPTS = os.path.join(ROOT, "scripts")
sys.path.insert(0, SCRIPTS)

CHECKS = []


def check(name, okv, detail=""):
    CHECKS.append((name, bool(okv)))
    print("[%s] %s%s" % ("PASS" if okv else "FAIL", name,
                         (" — " + str(detail)[:300]) if detail and not okv
                         else ""))


def run(script, *args, expect=0):
    path = os.path.join(HERE if script == "make_fixture.py" else SCRIPTS,
                        script)
    p = subprocess.run([sys.executable, path]
                       + list(args), capture_output=True, text=True,
                       timeout=900)
    if p.returncode != expect:
        print("  !! %s rc=%d\n%s\n%s" % (script, p.returncode,
                                         p.stdout[-500:], p.stderr[-300:]))
    return p


def rj(path):
    return json.load(open(path, encoding="utf-8")) \
        if os.path.isfile(path) else {}


def main():
    tmp = tempfile.mkdtemp(prefix="slidefit_selfcheck_")
    fix = os.path.join(tmp, "fixture")
    work = os.path.join(tmp, "work")
    out = os.path.join(tmp, "output")
    os.makedirs(work)
    os.makedirs(out)

    run("make_fixture.py", fix)
    paper = os.path.join(fix, "paper.pdf")
    tpl = os.path.join(fix, "template.pptx")
    check("fixture built", os.path.isfile(paper) and os.path.isfile(tpl))

    # ---- probe
    run("probe_case.py", "--input", fix, "--work", work)
    prof = rj(os.path.join(work, "case_profile.json"))
    hints = prof.get("constraints_hints") or {}
    check("probe finds paper+template",
          len(prof.get("papers", [])) == 1 and prof.get("template"))
    check("probe zh + 8 slides hints",
          hints.get("language_hint") == "zh"
          and (hints.get("slide_count_hint") or {}).get("value") == 8)

    # ---- parse
    parsed = os.path.join(work, "parsed")
    run("parse_paper.py", paper, "--outdir", parsed)
    blocks = [json.loads(l) for l in
              open(os.path.join(parsed, "blocks.jsonl"), encoding="utf-8")
              if l.strip()]
    check("blocks have stable ids",
          blocks and blocks[0]["block_id"] == "b1"
          and all("page" in b for b in blocks))
    heads = rj(os.path.join(parsed, "headings.json"))["headings"]
    check("headings detected (>=4)", len(heads) >= 4, heads[:3])
    check("fulltext has [bN] anchors",
          "[b1]" in open(os.path.join(parsed, "fulltext.md"),
                         encoding="utf-8").read())

    # ---- figures
    figmap_p = os.path.join(work, "figures", "figure_map.json")
    run("extract_figures.py", paper, "--parsed", parsed,
        "--outdir", os.path.join(work, "figures"))
    figs = rj(figmap_p).get("figures", [])
    check("figures extracted with captions",
          sum(1 for f in figs if f.get("label")) >= 2,
          [f.get("label") for f in figs])

    # ---- template
    tmap_p = os.path.join(work, "template_map.json")
    run("inspect_template.py", tpl, "--out", tmap_p)
    tmap = rj(tmap_p)
    check("template layouts+theme",
          len(tmap.get("layouts", [])) >= 2 and tmap.get("theme"))

    # ---- evidence pack + skeleton
    run("make_evidence.py", "--work", work, "--parsed", parsed,
        "--figures", figmap_p, "--map", tmap_p,
        "--profile", os.path.join(work, "case_profile.json"))
    slides_p = os.path.join(work, "slides.md")
    sk = open(slides_p, encoding="utf-8").read() \
        if os.path.isfile(slides_p) else ""
    check("skeleton slides.md written", "## slide 1 | cover" in sk)
    check("skeleton carries [bN] citations", "[b" in sk)
    check("evidence brief written",
          os.path.isfile(os.path.join(work, "evidence_brief.md")))

    # ---- slides.md round-trip
    import slides_md
    doc1 = slides_md.parse_slides_md(sk)
    doc2 = slides_md.parse_slides_md(slides_md.dump_slides_md(doc1))
    check("slides.md round-trip stable",
          [s["n"] for s in doc1["slides"]] == [s["n"] for s in
                                               doc2["slides"]]
          and len(doc1["slides"]) == len(doc2["slides"]))
    check("refs parsed per bullet",
          any(b["refs"] for s in doc1["slides"] for b in s["bullets"]))

    # ---- compile with BOTH engines
    deck_p = {}
    for eng in ("pptx", "std"):
        dp = os.path.join(out, "deck_%s.pptx" % eng)
        wk = os.path.join(work, "b_" + eng)
        os.makedirs(wk, exist_ok=True)
        import shutil
        shutil.copy(os.path.join(work, "case_profile.json"), wk)
        p = run("compile_deck.py", "--template", tpl, "--map", tmap_p,
                "--slides", slides_p, "--figures", figmap_p,
                "--parsed", parsed, "--out", dp, "--work", wk,
                "--engine", eng)
        blog = rj(os.path.join(wk, "build_log.json"))
        check("compile [%s] produces deck" % eng,
              os.path.isfile(dp) and p.returncode == 0)
        check("compile [%s] zero unresolved refs" % eng,
              not blog.get("unresolved_refs"),
              blog.get("unresolved_refs"))
        check("compile [%s] evidence_map written" % eng,
              os.path.isfile(os.path.join(wk, "evidence_map.json")))
        deck_p[eng] = (dp, wk)

    # ---- verify skeleton: content gates must FIRE, structural PASS
    def verify(deck, wk, slides, tag):
        vr = os.path.join(wk, "verify_report.json")
        run("verify_deck.py", "--deck", deck, "--template", tpl,
            "--slides", slides, "--build",
            os.path.join(wk, "build_log.json"),
            "--parsed", parsed, "--profile",
            os.path.join(work, "case_profile.json"), "--out", vr)
        return rj(vr).get("checks", {})

    cc = verify(deck_p["pptx"][0], deck_p["pptx"][1], slides_p, "skel")
    check("skeleton: language gate FIRES (en draft, zh task)",
          cc.get("language_matches_task", {}).get("pass") is False,
          json.dumps(cc.get("language_matches_task", {}),
                     ensure_ascii=False)[:160])
    check("skeleton: action_titles gate FIRES",
          cc.get("action_titles", {}).get("pass") is False)
    check("skeleton: citation_coverage PASSES (auto refs)",
          cc.get("citation_coverage", {}).get("pass") is True,
          json.dumps(cc.get("citation_coverage", {}),
                     ensure_ascii=False)[:200])
    check("skeleton: evidence_lock PASSES (verbatim+cited)",
          cc.get("evidence_lock", {}).get("pass") is True,
          json.dumps(cc.get("evidence_lock", {}), ensure_ascii=False)[:300])
    check("skeleton: inheritance chain PASS",
          cc.get("inheritance_chain", {}).get("pass") is True)
    check("skeleton: theme fidelity PASS",
          cc.get("theme_fidelity", {}).get("pass") is True)
    check("skeleton: speaker notes present",
          cc.get("speaker_notes", {}).get("pass") is True)
    check("skeleton: slide count == 8 (task)",
          cc.get("slide_count_matches_task", {}).get("pass") is True,
          json.dumps(cc.get("slide_count_matches_task", {}),
                     ensure_ascii=False)[:160])

    # ---- sabotage tests: each gate catches exactly its own failure
    doc = slides_md.parse_slides_md(sk)
    for s in doc["slides"]:
        if s["page_type"] in ("content", "section", "figure") \
                and s["bullets"]:
            s["bullets"][0]["text"] = "准确率达到 99.9%（编造）"
            s["bullets"].append({"text": "不存在的引用",
                                 "level": 1, "refs": ["b999"]})
            s["bullets"].append({"text": "无引文要点", "level": 1,
                                 "refs": []})
            break
    bad_p = os.path.join(work, "slides_bad.md")
    open(bad_p, "w", encoding="utf-8").write(slides_md.dump_slides_md(doc))
    bad_deck = os.path.join(out, "deck_bad.pptx")
    bad_wk = os.path.join(work, "b_bad")
    os.makedirs(bad_wk, exist_ok=True)
    import shutil
    shutil.copy(os.path.join(work, "case_profile.json"), bad_wk)
    run("compile_deck.py", "--template", tpl, "--map", tmap_p,
        "--slides", bad_p, "--figures", figmap_p, "--parsed", parsed,
        "--out", bad_deck, "--work", bad_wk, "--engine", "pptx")
    bc = verify(bad_deck, bad_wk, bad_p, "bad")
    check("sabotage: wrong number caught by evidence_lock",
          bc.get("evidence_lock", {}).get("pass") is False
          and "99.9%" in json.dumps(bc.get("evidence_lock", {})),
          json.dumps(bc.get("evidence_lock", {}), ensure_ascii=False)[:300])
    check("sabotage: unknown ref caught by unresolved_refs",
          bc.get("unresolved_refs", {}).get("pass") is False)
    check("sabotage: uncited bullet caught by citation_coverage",
          bc.get("citation_coverage", {}).get("pass") is False)

    # ---- simulated Phase B: proper Chinese rewrite flips the gates
    zb = slides_md.parse_slides_md(sk)
    ref_914 = next((x["block_id"] for x in blocks
                    if "91.4" in x.get("text", "")), None)
    ZH_T = {3: "低采样率下现有恢复方法精度不足，亟需新机制",
            4: "CovDec 以覆盖图引导解码，单轮仅 128 MB 内存",
            5: "CovDec 在 0.25 采样率达 91.4%，领先 11.3 个点",
            6: "2400 条信号上 CovDec 的 F1 达 0.90"}
    for s in zb["slides"]:
        pt = s["page_type"]
        if pt in ("content", "section", "figure"):
            s["title"] = ZH_T.get(s["n"],
                                  "结论：CovDec 在 0.25 采样率达 91.4%")
            s["claim"] = "CovDec 在采样率 0.25 达到 91.4%，领先基线 " \
                         "11.3 个百分点。"
            # a REAL Phase B re-cites the block that actually contains
            # the claim's numbers (the gate checks exactly this)
            s["claim_refs"] = [ref_914] if ref_914 else []
            kept = []
            for b in s["bullets"]:
                nums = []
                for r in b["refs"]:
                    blk = [x for x in blocks if x["block_id"] == r]
                    if blk:
                        import re as _re
                        nums += _re.findall(r"\d+\.\d+|\d{2,}",
                                            blk[0]["text"])
                if nums:
                    b["text"] = "关键数值证据：%s（译写要点）" % nums[0]
                    kept.append(b)
            s["bullets"] = kept[:4]
        elif pt in ("conclusion", "qa"):
            for b in s["bullets"]:
                if not b["refs"]:
                    b["text"] = "结论：覆盖引导在静态采集下切实可行"
                else:
                    b["text"] = "局限：假设噪声平稳，漂移时性能下降"
        elif pt == "cover":
            s["subtitle"] = "汇报人：测试作者 · 组会"
        s["notes"] = "这一页用中文口语讲解核心结论与数字。"
    zh_p = os.path.join(work, "slides_zh.md")
    open(zh_p, "w", encoding="utf-8").write(slides_md.dump_slides_md(zb))
    zh_deck = os.path.join(out, "deck_zh.pptx")
    zh_wk = os.path.join(work, "b_zh")
    os.makedirs(zh_wk, exist_ok=True)
    shutil.copy(os.path.join(work, "case_profile.json"), zh_wk)
    run("compile_deck.py", "--template", tpl, "--map", tmap_p,
        "--slides", zh_p, "--figures", figmap_p, "--parsed", parsed,
        "--out", zh_deck, "--work", zh_wk, "--engine", "pptx")
    zc = verify(zh_deck, zh_wk, zh_p, "zh")
    check("Phase B: language gate flips PASS",
          zc.get("language_matches_task", {}).get("pass") is True,
          json.dumps(zc.get("language_matches_task", {}),
                     ensure_ascii=False)[:160])
    check("Phase B: action_titles flips PASS",
          zc.get("action_titles", {}).get("pass") is True,
          json.dumps(zc.get("action_titles", {}), ensure_ascii=False)[:200])
    check("Phase B: evidence_lock still PASS",
          zc.get("evidence_lock", {}).get("pass") is True,
          json.dumps(zc.get("evidence_lock", {}), ensure_ascii=False)[:300])
    check("Phase B: citation_coverage PASS",
          zc.get("citation_coverage", {}).get("pass") is True)

    # ---- run_case end-to-end
    rc_work = os.path.join(tmp, "rc_work")
    rc_out = os.path.join(tmp, "rc_output")
    p = run("run_case.py", "--input", fix, "--work", rc_work,
            "--output", rc_out)
    st = rj(os.path.join(rc_work, "stage_status.json"))
    check("run_case never raises (rc=0)", p.returncode == 0)
    check("run_case stages all ran",
          len(st.get("stages", [])) >= 7,
          [s["name"] for s in st.get("stages", [])])
    res = rj(os.path.join(rc_out, "result.json"))
    check("run_case result.json honest status",
          res.get("status") in ("complete", "partial", "failed"),
          res.get("status"))
    check("run_case contract fields populated",
          res.get("deck") and res.get("evidence_map"),
          {k: res.get(k) for k in ("deck", "evidence_map", "render",
                                   "status")})
    check("run_case next_actions printed",
          "next_actions" in p.stdout)

    n_fail = sum(1 for _n, okv in CHECKS if not okv)
    print("\n%d checks, %d failed" % (len(CHECKS), n_fail))
    return 1 if n_fail else 0


if __name__ == "__main__":
    sys.exit(main())
