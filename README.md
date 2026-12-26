# Academic PPT Template & Format Adaptation Skill (v3)
套用给定模板/母版生成或改造可编辑 .pptx：一条命令完成
发现输入→inspect 主题→抽内容→stdlib OOXML 引擎在模板母版上建 deck→
audit 自动修复→契约完整 result.json。python-pptx 不是依赖。
玻尔挑战赛北化分站第二期「学术 PPT 模板与格式适配」。
## Quick start
```bash
python3 scripts/adapt_pptx.py run --input /input --output /app/output
python3 /app/output/validate_output.py --input /input --output /app/output
python3 scripts/adapt_pptx.py --self-test   # 正例+负例全过才算可用
```
先一条命令打底，再读任务核对 spec_used.json（查指令混入/表格图片丢失/页脚），必要时改 spec 加 `--spec` 重跑。
单步工具仍可用：inspect_template.py / audit_pptx.py / validate_output.py
（全部 stdlib，入口永不抛 traceback）。见 SKILL.md 全契约。
