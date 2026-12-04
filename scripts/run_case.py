#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""One-command bootstrap for the slidefit skill.

    python run_case.py --input /input --work /app/work --output /app/output

Chains: probe -> parse EVERY paper -> extract figures -> inspect
template (+ starting deck) -> evidence pack + skeleton slides.md ->
compile -> export -> verify -> result.json, and writes
/app/work/stage_status.json (per-stage exit codes, seconds, tails).

It NEVER raises: a failed stage is recorded and later stages run on
what exists; result.json is written even when the deck failed, with
status "failed"/"partial" and named uncertainties.

Read stdout to the end: `next_actions` is the agent's Phase-B work
queue — each item says exactly what to change in slides.md and which
verify gate it flips. The deck produced here is the FALLBACK floor
(mechanical skeleton); the deliverable improves when the agent rewrites
slides.md and re-runs the four rebuild commands from SKILL.md.
"""
import json
import os
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from common import read_json, write_json  # noqa: E402


def run_stage(status, name, cmd, cwd=None):
    t0 = time.time()
    try:
        p = subprocess.run([sys.executable] + cmd,
                           capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=900,
                           cwd=cwd or HERE)
        entry = {"name": name, "exit_code": p.returncode,
                 "seconds": round(time.time() - t0, 2),
                 "cmd": " ".join(cmd),
                 "tail": (p.stdout or "")[-600:],
                 "err_tail": (p.stderr or "")[-300:]}
    except Exception as exc:  # noqa: BLE001
        entry = {"name": name, "exit_code": -1,
                 "seconds": round(time.time() - t0, 2),
                 "cmd": " ".join(cmd), "error": str(exc)[:300]}
    status["stages"].append(entry)
    return entry


def script(name):
    return os.path.join(HERE, name)


def _namespace_blocks(parsed_dir, prefix):
    """Rewrite block ids b12 -> p2_b12 in a parsed paper's artifacts so
    multi-paper citation ids never collide."""
    import json as _json
    import re as _re
    path = os.path.join(parsed_dir, "blocks.jsonl")
    if not os.path.isfile(path):
        return
    lines = []
    with open(path, encoding="utf-8") as fh:
        for ln in fh:
            if ln.strip():
                b = _json.loads(ln)
                b["block_id"] = prefix + b["block_id"]
                lines.append(_json.dumps(b, ensure_ascii=False))
    with open(path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")
    for name in ("headings.json",):
        p2 = os.path.join(parsed_dir, name)
        if os.path.isfile(p2):
            raw = open(p2, encoding="utf-8").read()
            raw = _re.sub(r'"block_id":\s*"b', '"block_id": "%sb' % prefix,
                          raw)
            open(p2, "w", encoding="utf-8").write(raw)
    ft = os.path.join(parsed_dir, "fulltext.md")
    if os.path.isfile(ft):
        raw = open(ft, encoding="utf-8").read()
        raw = _re.sub(r"\[b(\d+)\]", r"[%sb\1]" % prefix, raw)
        open(ft, "w", encoding="utf-8").write(raw)


def main(argv):
    input_dir, work, output = "/input", "/app/work", "/app/output"
    i = 1
    while i < len(argv):
        a = argv[i]
        if a == "--input" and i + 1 < len(argv):
            input_dir = argv[i + 1]; i += 1
        elif a == "--work" and i + 1 < len(argv):
            work = argv[i + 1]; i += 1
        elif a == "--output" and i + 1 < len(argv):
            output = argv[i + 1]; i += 1
        i += 1
    os.makedirs(work, exist_ok=True)
    os.makedirs(output, exist_ok=True)
    # absolutise: stages run with cwd=scripts/, so relative paths would
    # silently resolve to the wrong tree
    input_dir, work, output = (os.path.abspath(input_dir),
                               os.path.abspath(work),
                               os.path.abspath(output))
    status = {"started_at": time.strftime("%Y-%m-%dT%H:%M:%SZ",
                                          time.gmtime()),
              "stages": []}

    # 1. probe
    run_stage(status, "probe_case",
              [script("probe_case.py"), "--input", input_dir,
               "--work", work])
    profile = read_json(os.path.join(work, "case_profile.json")) or {}
    papers = [f["path"] for f in profile.get("papers", [])]
    template = (profile.get("template") or {}).get("path")
    starting = (profile.get("starting_deck") or {}).get("path")
    hints = profile.get("constraints_hints") or {}

    # 2. parse every paper; namespace block ids of papers 2..N so
    # citations from different sources can never collide (p2_b12)
    parsed_dirs = []
    for k, pdf in enumerate(papers, 1):
        outdir = os.path.join(work, "parsed" if k == 1
                              else "parsed_p%d" % k)
        run_stage(status, "parse_paper[%d]" % k,
                  [script("parse_paper.py"), pdf, "--outdir", outdir])
        if k > 1:
            _namespace_blocks(outdir, "p%d_" % k)
        parsed_dirs.append(outdir)

    # 3. figures per paper (namespaced ids for multi-paper)
    fig_map = os.path.join(work, "figures", "figure_map.json")
    all_figs = []
    for k, pdf in enumerate(papers, 1):
        outdir = os.path.join(work, "figures" if k == 1
                              else "figures_p%d" % k)
        run_stage(status, "extract_figures[%d]" % k,
                  [script("extract_figures.py"), pdf,
                   "--parsed", parsed_dirs[k - 1], "--outdir", outdir])
        fm = read_json(os.path.join(outdir, "figure_map.json")) or {}
        for f in fm.get("figures", []):
            if k > 1:
                f["fig_id"] = "p%d_%s" % (k, f["fig_id"])
            f["paper"] = os.path.basename(pdf)
            all_figs.append(f)
    if all_figs:
        write_json(fig_map, {"pdf": papers[0] if papers else None,
                             "papers": papers, "figures": all_figs})

    # 4. inspect template (+ starting deck text for edit/adapt mode)
    tmap = os.path.join(work, "template_map.json")
    if template:
        run_stage(status, "inspect_template",
                  [script("inspect_template.py"), template,
                   "--out", tmap])
    deck_txt = None
    if starting:
        deck_txt = os.path.join(work, "starting_deck_text.json")
        run_stage(status, "inspect_starting_deck",
                  [script("inspect_template.py"), starting,
                   "--out", deck_txt])

    # 5. evidence pack + skeleton slides.md (deck-first when the task
    # asks to adapt a starting deck)
    use_deck = starting and hints.get("mode_hint") == "edit-adapt"
    ev_cmd = [script("make_evidence.py"), "--work", work,
              "--figures", fig_map, "--map", tmap,
              "--profile", os.path.join(work, "case_profile.json")]
    if use_deck:
        ev_cmd += ["--from-deck", starting]
    else:
        for d in parsed_dirs:
            ev_cmd += ["--parsed", d]
    run_stage(status, "make_evidence", ev_cmd)

    # citation corpus for compile/verify: the deck's own blocks in
    # deck-first mode, else the papers' blocks
    cite_dirs = [os.path.join(work, "parsed_deck")] if use_deck \
        else parsed_dirs

    # 6. compile (fallback floor deck)
    deck_out = os.path.join(output, "deck.pptx")
    comp_cmd = [script("compile_deck.py"), "--template",
                template or "", "--map", tmap,
                "--slides", os.path.join(work, "slides.md"),
                "--figures", fig_map,
                "--out", deck_out, "--work", work]
    for d in cite_dirs:
        comp_cmd += ["--parsed", d]
    if template:
        run_stage(status, "compile_deck", comp_cmd)
    else:
        status["stages"].append(
            {"name": "compile_deck", "exit_code": -1,
             "seconds": 0,
             "error": "no template found; deck cannot be built"})

    # 7. export + 8. verify
    render_rep = os.path.join(work, "render", "render_report.json")
    if os.path.isfile(deck_out):
        run_stage(status, "export_render",
                  [script("export_render.py"), "--deck", deck_out,
                   "--map", tmap,
                   "--outdir", os.path.join(work, "render")])
        ver_cmd = [script("verify_deck.py"), "--deck", deck_out,
                   "--template", template or deck_out,
                   "--slides", os.path.join(work, "slides.md"),
                   "--build", os.path.join(work, "build_log.json"),
                   "--render", render_rep,
                   "--profile", os.path.join(work, "case_profile.json"),
                   "--out", os.path.join(work, "verify_report.json")]
        for d in cite_dirs:
            ver_cmd += ["--parsed", d]
        run_stage(status, "verify_deck", ver_cmd)

    # 9. result.json (honest, contract-honouring)
    run_stage(status, "build_result",
              [script("build_result.py"), "--work", work,
               "--output", output])
    write_json(os.path.join(work, "stage_status.json"), status)

    # next_actions for the agent's Phase B (read from verify report)
    verify = read_json(os.path.join(work, "verify_report.json")) or {}
    failing = [n for n, c in (verify.get("checks") or {}).items()
               if not c.get("pass")]
    checks = verify.get("checks") or {}
    next_actions = []
    if "language_matches_task" in failing:
        hint = checks["language_matches_task"]["detail"].get("hint") \
            or "the task language"
        next_actions.append(
            "TRANSLATE slides.md titles/claims/bullets/notes into %s "
            "(keep [bN] citations), then run the four rebuild commands "
            "in SKILL.md" % hint)
    if "action_titles" in failing:
        pages = checks["action_titles"]["detail"] \
            .get("label_titled_pages", [])
        next_actions.append(
            "REWRITE label titles on slides %s into one-sentence "
            "conclusions carrying the page's key number"
            % [p.get("slide") for p in pages])
    if "citation_coverage" in failing:
        next_actions.append(
            "ADD [bN] citations to the uncited bullets listed in "
            "verify_report.json (citation_coverage detail)")
    if "evidence_lock" in failing:
        next_actions.append(
            "FIX evidence_lock violations: correct the number or re-cite "
            "the block that actually contains it")
    if "unresolved_refs" in failing:
        next_actions.append(
            "FIX citations pointing at non-existent blocks (see "
            "unresolved_refs detail)")
    if "figure_references" in failing:
        next_actions.append(
            "FIX dangling figure references (insert the figure or drop "
            "the reference)")
    if "numeric_fact_spotcheck" in failing:
        next_actions.append(
            "RE-CHECK listed numbers against fulltext.md")
    if "render_consistency" in failing:
        next_actions.append(
            "render open (often no LibreOffice locally): if soffice "
            "exists re-run export_render.py; otherwise it is an honest "
            "recorded uncertainty")
    if not next_actions and os.path.isfile(deck_out):
        next_actions.append(
            "structure is clean; the remaining gain is CONTENT: rewrite "
            "skeleton slides.md into a real talk (spoken notes, tighter "
            "claims) and recompile")

    total_s = round(sum(s.get("seconds") or 0 for s in status["stages"]),
                    2)
    summary = {"mode": "deck-first" if use_deck else "paper-first",
               "stages_ok": sum(1 for s in status["stages"]
                                if s.get("exit_code") == 0),
               "stages_total": len(status["stages"]),
               "stage_seconds": total_s,
               "verify_failing": failing,
               "next_actions": next_actions,
               "deck": deck_out if os.path.isfile(deck_out) else None,
               "result_json": os.path.join(output, "result.json")
               if os.path.isfile(os.path.join(output, "result.json"))
               else None,
               "status_log": os.path.join(work, "stage_status.json")}
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
