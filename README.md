# Academic PPT Template & Format Adaptation Skill
套用给定模板/母版生成或改造可编辑 .pptx：版式/占位符/字体/配色/页眉页脚/页码统一，
长标题/表格/图片不溢出，程序自查占位符残留、溢出、字体一致性与可编辑性。
玻尔挑战赛北化分站第二期「学术 PPT 模板与格式适配」。
## Quick start
```bash
python3 scripts/inspect_template.py template.pptx --out inspect.json
python3 scripts/adapt_pptx.py build --template template.pptx --spec examples/spec_example.json --out deck.pptx
python3 scripts/audit_pptx.py deck.pptx --spec examples/spec_example.json
python3 scripts/validate_output.py --output-dir .
```
inspect/audit/validate are stdlib-only; build/restyle use python-pptx
(declared fallback if unavailable). See SKILL.md for the full contract.
