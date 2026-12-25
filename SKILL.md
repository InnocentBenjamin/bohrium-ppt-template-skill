---
name: ppt-template-adaptation
description: Adapt academic content to a given PowerPoint template/master, or restyle an existing deck to that template, with ONE deterministic command - auto-discovers template/deck/materials, extracts content from task.md, builds natively editable slides on the template's own masters/layouts/theme with a pure-stdlib OOXML engine (python-pptx NOT required), unified fonts/colors/footer/page numbers, shrink-to-fit long titles, native tables, audit+auto-fix self-check, and a contract-complete result.json even on bad/empty input. Use when asked to apply a template, fix formatting to match a master, 套模板, 格式适配, 统一版式/字体/页眉页脚/页码, or make slides match a given .pptx style.
---

# Academic PPT Template & Format Adaptation (v2, crash-proof)

## FIRST ACTION — run this one command, before reading anything else

```bash
mkdir -p /app/work /app/output
python3 /skills/weekly-skill/scripts/adapt_pptx.py run --input /input --output /app/output || python3 /app/submission/scripts/adapt_pptx.py run --input /input --output /app/output
python3 /app/output/validate_output.py --input /input --output /app/output; cat /app/output/result.json
```

That is the whole job. The pipeline auto-discovers `case.json`/`task.md`/
template/deck/materials anywhere under `/input`, writes a placeholder
contract-complete `result.json` FIRST (a crash/timeout still leaves a
valid delivery), inspects the template theme, extracts content from
task.md/materials (or rebuilds an existing deck's content onto the
template), builds editable slides on the template's own masters/layouts
with a **pure-stdlib OOXML engine — python-pptx is not required and its
absence never degrades to copying the template** — then audits
(residue/empty placeholders/overflow/fonts/editability) with auto-fix
rounds, and writes `deck.pptx` + `adaptation_report.md` + `audit.json` +
`inspect.json` + `spec_used.json` + contract-complete `result.json`
(`case_id` + every `output_contract` field). Exit 0 whenever
result.json exists. Reply using only result.json/adaptation_report.md;
never hand-copy numbers or fields.

**If both script paths are missing**, find it:
`find / -name adapt_pptx.py 2>/dev/null | head` and run that path with
the same flags. **If Python itself fails**, still deliver: write
`/app/output/result.json` yourself with `case_id` (from
`/input/case.json`), `status:"partial"`, `summary`/`method` describing
the exact error, every other contract field (`"not_reported"` or a
sensible empty), `files:["result.json"]`, `limits:["<exact error>"]`,
plus a short `adaptation_report.md`. Never finish without result.json.
Never fabricate content, numbers, or an adaptation that did not happen.

## Optional refinement (only if the task needs better content/layout)

Edit `/app/output/spec_used.json` (schema: `examples/spec_example.json`;
copy to `/app/work/spec.json`), then re-run with
`--spec /app/work/spec.json`. Content fidelity: numbers/terms/claims
come from task materials only; missing material goes in `limits`,
never invented to fill a layout. Do not edit audit/validate to pass.

## What the pipeline guarantees

- **Template is law**: deck built on the given template file itself
  (masters/layouts/theme/slide size preserved, sample slides dropped);
  style (title/body fonts incl. CJK east-asian font, colors, accent)
  derived from inspecting the theme + task constraints （页脚/字体/页码）.
- **Native editable only**: placeholder text, native `a:tbl` tables,
  native pictures; never a full-slide picture. No placeholder residue,
  no empty placeholders, footer + `n / total` page numbers on content
  slides (title slide exempt).
- **No overflow**: shrink-to-fit with floors (body 10pt, titles 18pt),
  >8 bullets split into continuation slides, tables/images boxed with
  margins; audit re-checks independently and auto-fix re-runs.
- **Honest degradation**: bad pptx / missing template → built-in
  minimal academic master + `partial` + exact limit; bad case.json →
  salvaged case_id; empty input → contract-complete partial. Status is
  mechanical: `ok` only with zero limits and zero audit errors.
- Modes auto-chosen: template+content → build; deck+template → deck
  content rebuilt onto template; single deck + restyle task → restyle
  fonts/colors/footer/page numbers in place, wording preserved.

Self-check: `python3 scripts/adapt_pptx.py --self-test` (positive,
deck+template, restyle, bad-pptx/missing-template/bad-case/empty-input
negatives, overflow — all must PASS, no python-pptx needed).
