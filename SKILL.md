---
name: ppt-template-adaptation
description: Adapt academic content to a given PowerPoint template/master, or restyle an existing deck to that template - unified layouts/placeholders/fonts/colors/header-footer/page numbers, native editable tables and text (never full-slide pictures), long titles/tables/images fitted without overflow, plus a programmatic self-check (placeholder residue, empty placeholders, overflow, font consistency, editability). Use when asked to apply a template, fix formatting to match a master, 套模板, 格式适配, 统一版式/字体/页眉页脚/页码, or make slides match a given .pptx style.
---

# Academic PPT Template & Format Adaptation Skill (v1)

> **Execution contract first**: input `/input/case.json` + `/input/task.md`;
> work in `/app/work`; deliver to `/app/output`. Minimum complete delivery
> per case = adapted editable `.pptx` + adaptation report (what was applied,
> per slide) + audit/self-check result + `result.json`. Exact sequence in
> "Harbor execution contract"; if anything conflicts, that contract wins.

Goal: content that truly lives in the given template — same master, layouts,
theme fonts/colors, header/footer and page numbers on every slide — with
machine-checked proof that nothing overflows, no placeholder residue
remains, and every slide stays natively editable.

## Hard rules (never break)

1. **Template is law.** Build on the given template file itself (its
   masters/layouts/theme), never on a blank deck that merely imitates it.
   Slide size/aspect come from the template; do not change them unless the
   task explicitly says so.
2. **Native editable only.** Text in placeholders/text frames, data in
   native tables, charts as native shapes where feasible. Never render a
   slide (or its text/table) as a full-slide picture.
3. **No placeholder residue.** Remove unused empty placeholders; no
   "Click to add…", lorem, TODO, 点击添加, or sample-slide text may survive.
   Delete the template's sample slides before building.
4. **No overflow.** Long titles/bullets shrink-to-fit with a floor
   (`min_size`, default 10pt; titles 18pt) — if still overflowing at the
   floor, split the slide or shorten with the change declared in the
   report; never let text spill or clip silently. Tables/images are sized
   inside the slide with margins.
5. **One style system.** Title/body fonts (incl. east-asian font for CJK),
   title/body/accent colors, footer text and page numbers come from one
   `style` block in the spec, derived from inspecting the template theme —
   not invented per slide. Header/footer/page numbers on every content
   slide (title slide exempt unless asked).
6. **Content fidelity.** Numbers, terms and claims come from the task
   materials only; adaptation changes format, not facts. Missing material
   is declared in `limits`, never fabricated to fill a layout.
7. **Audit before delivery.** Run `audit_pptx.py`; fix errors at the
   source, never edit the audit to pass. Then `validate_output.py`; its
   status recommendation is binding.
8. **Honest degradation.** If `python-pptx` is unavailable, the fallback is
   a verified copy + declared limit (exit 2) — report `partial`, never
   claim adaptation that did not happen. Check `environment/resources.yaml`
   first for preinstalled tools.

## Harbor execution contract

- Submission entry `/app/submission/SKILL.md`, mounted at
  `/skills/weekly-skill`; input `/input/case.json` + `/input/task.md`
  (template/deck/material paths inside), work `/app/work`, output
  `/app/output` with `result.json` containing `case_id` and **every**
  `output_contract` field. Budget: 64 model requests / 900 s / 16384
  tokens per response. Resources ≤50 text files, ≤500KB each, ≤2MB total.
- Sequence (one command per step, no hand transcription):
  1. `python3 scripts/inspect_template.py <template.pptx> --out /app/work/inspect.json`
     → slide size, layouts+placeholders, theme fonts/colors. Derive
     `style` from this, not from guessing.
  2. Write `/app/work/spec.json` (schema in `examples/spec_example.json`):
     one entry per slide, layout chosen from inspected layouts, content
     copied from task materials.
  3. `python3 scripts/adapt_pptx.py build --template <template.pptx> --spec /app/work/spec.json --out /app/output/deck.pptx`
     (existing deck to reformat instead:
     `adapt_pptx.py restyle --deck <deck.pptx> --spec ... --out ...`).
  4. `python3 scripts/audit_pptx.py /app/output/deck.pptx --spec /app/work/spec.json --out /app/output/audit.json`
     → fix every error (residue/empty/overflow/non-editable) and re-run
     step 3–4 until clean or declare the remainder in `limits`.
  5. Write `result.json` from `examples/result_template.json`: copy
     `case_id`, fill every contract field, embed audit summary + adapt log
     highlights (shrink events, removed placeholders), honest `limits`.
  6. `python3 scripts/validate_output.py --output-dir /app/output --case /input/case.json`
     → adopt its status (`ok|partial|failed`) verbatim.

## Method notes

- **Layout choice**: title→`title`, bullets→`title_content`, divider→
  `section`, comparison→`two_content`, table/image-led→`title_only` +
  native table/picture, closing→`title_content` or `section`. If inspected
  layouts differ, pass the numeric layout index in the spec.
- **Overflow model**: `adapt_pptx.py` estimates wrapped lines from box
  width/font size (CJK counted double-width) and shrinks in 2pt steps;
  `audit_pptx.py` re-checks independently (ratio >1.15 = error). Borderline
  warnings → shorten text or split slide; do not ignore.
- **Tables**: header row gets accent fill + white bold text; keep ≤8 cols,
  split wide tables across slides instead of shrinking below readability.
- **Images**: fitted inside placeholder/box with aspect preserved by
  python-pptx; always add a caption with source when the task gives one.
- **Restyle mode**: changes fonts/colors/footer/page numbers only; slide
  count, order and wording are preserved and reported per slide.

## Deliverables checklist (per case)

- [ ] `deck.pptx` — built on the given template, natively editable
- [ ] `audit.json` — residue/overflow/font/editability self-check, errors=0
- [ ] adaptation report in `result.json` (style applied, per-slide events)
- [ ] `result.json` — case_id + all contract fields + honest limits/status
