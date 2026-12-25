# Expected output (synthetic example)
`adapt_pptx.py run --input <dir> --output <dir>` produces deck.pptx
(editable, on the template master), result.json (case_id + all contract
fields + status/limits/audit), adaptation_report.md, audit.json,
inspect.json, spec_used.json, validate_output.py. Title slide has no
footer/page number; content slides carry footer + "n / total"; tables
are native with accent header; long titles shrink in 2pt steps (logged
in deck.pptx.adapt.json); unused placeholders never exist (slides are
generated clean), so audit errors=[]. Bad/missing template, bad
case.json or empty input still yield a contract-complete result.json
with status partial and exact limits. All example content is synthetic.
