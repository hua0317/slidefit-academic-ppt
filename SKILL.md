---
name: slidefit
description: Organise a research paper into an editable academic deck on the GIVEN template, with per-bullet evidence citations and render verification. Use when the task supplies paper PDF(s) plus a .pptx/.potx template (and optionally a starting deck) and asks for a slide-count/time/language-fixed academic presentation whose master/layout inheritance and evidence mapping must be checkable.
---

# slidefit — paper + template → verifiable deck

You are the AUTHOR. The scripts are the TYPESETTER and the AUDITOR.
The deliverable is judged by a human reviewer against the base agent:
they will look at the rendered pages. A deck that merely "compiles" is
the floor, not the goal.

## The one command that must run first

```bash
python scripts/run_case.py --input /input --work /app/work --output /app/output
```

It probes the case, parses EVERY paper, extracts figures, inspects the
template, builds an evidence pack, writes a **skeleton slides.md**, and
compiles a fallback deck + honest result.json — so even if you do
nothing else, a real deliverable exists. Read its stdout to the end:
`next_actions` is your work queue.

Then read, in this order:

1. `/app/work/evidence_brief.md` — task constraints, per-section key
   sentences with [bN] ids, figure list, layout list. One page.
2. `/app/work/slides.md` — the skeleton you will REWRITE.

## Phase B — rewrite slides.md (the actual work, NOT optional)

`skeleton slides.md` compiles, but its titles are section labels and its
bullets are raw paper sentences: verify FAILS it on `action_titles`
(and on `language_matches_task` for a Chinese task). That is by design —
an unedited skeleton must not pass as a finished deck.

Rewrite the whole file, keeping its structure:

- **Language**: write in the language task.md fixes (zh task → every
  title/claim/bullet/note in Chinese). `[bN]` citations stay untouched.
- **Action titles**: every content-page title is a ONE-SENTENCE
  CONCLUSION carrying the page's key number
  （坏： "结果"；好： "CovDec 在 0.25 采样率下达 91.4%，领先 11.3 个点"）.
- **Bullets**: ≤5 per page, each ≤ 40 chars, each ending with its [bN]
  citation. Every number you write MUST appear verbatim in one of the
  blocks you cite on that same line — the `evidence_lock` gate checks
  exactly this, per line. Never invent a number.
- **claim**: one bold lead sentence per content page (the page's
  页级主张）; it shows on the slide, so make it a conclusion, not a topic.
- **Figures**: put `figure: figN` on the page whose text discusses it;
  if you write 图N/Figure N in any text, that figure must be inserted.
- **Notes （讲稿）**: SPOKEN language, not bullet copies; ≈150–200
  Chinese chars per minute of the fixed duration, distributed across
  pages; a 10-minute talk ≈ 150–200 chars/page.
- **Timing/audience**: respect the fixed slide count exactly; pitch
  depth to the audience hint （组会/答辩/评审）.

## Phase C — rebuild, verify, repeat

```bash
python scripts/compile_deck.py --template <tpl> --map /app/work/template_map.json \
    --slides /app/work/slides.md --figures /app/work/figures/figure_map.json \
    --parsed /app/work/parsed --out /app/output/deck.pptx --work /app/work
python scripts/export_render.py --deck /app/output/deck.pptx \
    --map /app/work/template_map.json --outdir /app/work/render
python scripts/verify_deck.py --deck /app/output/deck.pptx --template <tpl> \
    --slides /app/work/slides.md --build /app/work/build_log.json \
    --parsed /app/work/parsed --render /app/work/render/render_report.json \
    --profile /app/work/case_profile.json --out /app/work/verify_report.json
python scripts/build_result.py --work /app/work --output /app/output
```

Open `/app/work/verify_report.md`. **Done means**:
- no FAIL lines except possibly `render_consistency` with error
  "no LibreOffice" (an environment limit — recorded honestly);
- you can answer YES to: every number traceable? every page's title a
  conclusion? notes speakable aloud in the fixed duration?

Fix one class of failure per iteration (titles, then citations, then
figures). If the same page fails twice, split the page or drop the
offending bullet; never shrink fonts, never stretch a figure, never
"fix" a number to something the paper does not say.

## Hard rules

| Never | Instead |
|---|---|
| Paste whole paper paragraphs into slides | ≤40-char bullets with [bN] |
| Number from memory / "approximately" | Verbatim number from the cited block |
| English skeleton on a Chinese task | Translate everything except [bN] |
| Shrink font below 12 pt to fit | Move overflow to notes (compiler does this) |
| Stretch/crop a figure to fill | Compiler FITS aspect; trust it |
| Claim a check passed without the report | verify_report.md is the only evidence |

## Environment honesty

Missing tools are not failures to hide: no LibreOffice →
`render_consistency` FAILs with a named error and result.json records
the uncertainty; no PyMuPDF → figures are whole-page renders labelled
as such; no template → the stage is skipped and result.json says
"failed"/"partial" with the reason. Partial results name their limits;
fabricating a render, a number, or a PASS is worse than an honest gap.

## Output contract

`/app/output/result.json` carries `case_id`, `status`, `sources`,
`uncertainties`, `changes`, plus every field the case's output_contract
names (deck, evidence_map, render paths, …). Unmappable fields are null
WITH a stated uncertainty — never silently dropped.
