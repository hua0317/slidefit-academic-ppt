#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Assemble /app/output/result.json honouring the case's output_contract.

Every field named in case.json's output_contract is populated from real
artifacts by keyword precedence; fields that match nothing become null
PLUS an explicit uncertainty note (never silently dropped, never
fabricated). case_id, status, sources, uncertainties and changes are
always present. status is honest: "complete" only when every hard
verify check passed and no stage failed, else "partial" with named
limits, else "failed".

Usage:
    python build_result.py --work /app/work --output /app/output
"""
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from common import read_json, write_json  # noqa: E402


def _contract_value(key, desc, art):
    k = (key + " " + str(desc)).lower()

    def has(*words):
        return any(w in k for w in words)

    if has("uncertain", "不确定"):
        return art["uncertainties"]
    if has("change", "修改记录", "变更"):
        return art["changes"]
    # evidence before sources: a contract line like "evidence_map:
    # per-slide source locations" must not be swallowed by the
    # sources rule
    if has("evidence", "证据"):
        return art["files"].get("evidence_map")
    if has("source", "来源"):
        return art["sources"]
    if has("slide_count", "页数"):
        return art["slide_count"]
    if has("pdf", "render", "渲染", "导出", "preview", "预览"):
        return art["files"].get("render_pdf") or \
            art["files"].get("render_png_dir")
    if has("pptx", "deck", "演示", "幻灯", "slide"):
        return art["files"].get("deck")
    if has("note", "讲稿", "备注"):
        return "speaker notes embedded in deck.pptx (every slide)"
    if has("status", "状态"):
        return art["status"]
    if has("verify", "核验", "check", "检查"):
        return art["files"].get("verify_report")
    if has("log", "record", "记录"):
        return art["files"].get("build_log")
    if has("plan", "slides"):
        return art["files"].get("slides_md")
    return None


def main(argv):
    work, output = "/app/work", "/app/output"
    i = 1
    while i < len(argv):
        a = argv[i]
        if a == "--work" and i + 1 < len(argv):
            work = argv[i + 1]; i += 1
        elif a == "--output" and i + 1 < len(argv):
            output = argv[i + 1]; i += 1
        i += 1
    os.makedirs(output, exist_ok=True)

    profile = read_json(os.path.join(work, "case_profile.json")) or {}
    build = read_json(os.path.join(work, "build_log.json")) or {}
    verify = read_json(os.path.join(work, "verify_report.json")) or {}
    render = read_json(os.path.join(work, "render", "render_report.json")) \
        or {}
    stage = read_json(os.path.join(work, "stage_status.json")) or {}

    deck = os.path.join(output, "deck.pptx")
    files = {
        "deck": deck if os.path.isfile(deck) else None,
        "slides_md": os.path.join(work, "slides.md")
        if os.path.isfile(os.path.join(work, "slides.md")) else None,
        "evidence_map": os.path.join(work, "evidence_map.json")
        if os.path.isfile(os.path.join(work, "evidence_map.json"))
        else None,
        "build_log": os.path.join(work, "build_log.json")
        if os.path.isfile(os.path.join(work, "build_log.json")) else None,
        "verify_report": os.path.join(work, "verify_report.json")
        if os.path.isfile(os.path.join(work, "verify_report.json"))
        else None,
        "render_pdf": render.get("pdf")
        if render.get("pdf") and os.path.isfile(render.get("pdf", ""))
        else None,
        "render_png_dir": render.get("png_dir")
        if render.get("png_pages") else None,
    }

    sources = [{"path": f.get("path") or f.get("rel"),
                "role": "paper"} for f in profile.get("papers", [])]
    if profile.get("template"):
        sources.append({"path": profile["template"].get("path")
                        or profile["template"].get("rel"),
                        "role": "template"})
    if profile.get("starting_deck"):
        sources.append({"path": profile["starting_deck"].get("path")
                        or profile["starting_deck"].get("rel"),
                        "role": "starting-deck"})

    uncertainties = []
    for w in (profile.get("warnings") or []):
        uncertainties.append(w)
    for w in (build.get("warnings") or []):
        uncertainties.append("build: " + w)
    if build.get("unresolved_refs"):
        uncertainties.append("%d citation(s) reference unknown block "
                             "ids (see build_log.unresolved_refs)"
                             % len(build["unresolved_refs"]))
    if render.get("error"):
        uncertainties.append("render: " + render["error"])
    for s in (render.get("font_substitutions") or []):
        uncertainties.append("font: %s" % s.get("status"))
    if not files["deck"]:
        uncertainties.append("deck.pptx was not produced")

    changes = []
    if build.get("engine"):
        changes.append({"stage": "compile",
                        "engine": build["engine"],
                        "existing_slides_removed":
                            build.get("existing_slides_removed")})
    for s in build.get("slides", []):
        rep = s.get("report") or {}
        for kind in ("substitutions", "warnings"):
            for msg in rep.get(kind) or []:
                changes.append({"slide": s.get("n"), "kind": kind,
                                "detail": msg})
        if rep.get("moved_to_notes"):
            changes.append({"slide": s.get("n"),
                            "kind": "moved_to_notes",
                            "count": len(rep["moved_to_notes"])})
    for st in (stage.get("stages") or []):
        changes.append({"stage": st.get("name"),
                        "exit_code": st.get("exit_code"),
                        "seconds": st.get("seconds")})

    failing = [n for n, c in (verify.get("checks") or {}).items()
               if not c.get("pass")]
    stage_bad = [s.get("name") for s in (stage.get("stages") or [])
                 if s.get("exit_code") not in (0, None)]
    if not files["deck"]:
        status = "failed"
    elif failing or stage_bad:
        status = "partial"
        if failing:
            uncertainties.append("open verify checks: " + ", ".join(
                failing[:8]) + " (see verify_report for fix hints)")
    else:
        status = "complete"

    art = {"files": files, "uncertainties": uncertainties,
           "changes": changes, "sources": sources,
           "slide_count": len(build.get("slides", [])) or None,
           "status": status}

    result = {"case_id": profile.get("case_id"), "status": status,
              "sources": sources, "uncertainties": uncertainties,
              "changes": changes}
    oc = profile.get("output_contract")
    if isinstance(oc, dict):
        for key, desc in oc.items():
            val = _contract_value(key, desc, art)
            if val is None:
                result["uncertainties"].append(
                    "output_contract field %r has no artifact mapping; "
                    "left null deliberately" % key)
            result[key] = val

    out = os.path.join(output, "result.json")
    write_json(out, result)
    print(json.dumps({"status": status, "contract_fields":
                      len(oc) if isinstance(oc, dict) else 0,
                      "uncertainties": len(result["uncertainties"]),
                      "result": out}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
