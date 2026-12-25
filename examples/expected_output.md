# Expected output (synthetic example)
`adapt_pptx.py build` on any template + `spec_example.json` produces a
3-slide editable deck: title slide (no footer/page number), content slide
with footer + "2 / 3", native 3x3 table with accent header + caption +
"3 / 3". `audit_pptx.py` reports status ok, errors [], fonts_seen only the
spec fonts. Long titles shrink in 2pt steps (logged in deck.pptx.adapt.json)
instead of overflowing; unused placeholders are removed, so no empty
placeholder or residue errors. All example content is synthetic.
