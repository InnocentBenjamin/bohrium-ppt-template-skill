# SUBMISSION — 学术 PPT 模板与格式适配 (ppt-710fbc72)
## 好任务
把内容真正装进给定模板：同一母版/版式/主题字体配色/页眉页脚/页码，
且可程序验证无溢出、无占位符残留、全程原生可编辑。
## 好作品
SKILL.md 强流程 + 四脚本：inspect（stdlib 读母版/版式/主题）→
adapt build/restyle（python-pptx，占位符填充、原生表格、图片适配、
长标题 shrink-to-fit、删空占位符、页脚页码）→ audit（stdlib 独立自查
残留/空占位/溢出启发式/字体一致/可编辑性）→ validate（契约字段机械判定）。
## 好效果
合成模板全流程验证：3 页含长标题/表格/页脚页码，audit errors=0；
负例（残留+空占位）被 audit 拦截。未在平台真实三案例运行，如实标注；
python-pptx 缺失时降级为已验证副本+partial 声明，绝不冒充已适配。
