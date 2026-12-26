# SUBMISSION — 学术 PPT 模板与格式适配 (ppt-710fbc72) v3
## 好任务
把内容真正装进给定模板：同一母版/版式/主题字体配色/页眉页脚/页码，
且可程序验证无溢出、无占位符残留、全程原生可编辑。
## 好作品
v1 得分 65.67，诊断：多步手动编排+手写 spec/result 易错、python-pptx
缺失时只复制模板（负增益）。v2 一条命令流水线：占位 result.json 先写
防崩→自动发现 case/task/模板/原稿/素材→inspect 主题定样式→task.md/
素材/docx/csv 内容抽取（或原稿内容重建到模板）→纯 stdlib OOXML 引擎
在模板母版/版式上生成原生可编辑 deck（零第三方依赖）→audit+自动修复
闭环→契约字段代码装配。坏 pptx/缺模板降级内置学术母版+partial，
坏 case.json 抢救 case_id，空 input 仍产契约完整 result.json。
## 好效果
自检全过：正例 ok 且 audit errors=0、deck+模板重建、restyle、
4 类负例 partial 不崩、长标题 shrink-to-fit；生成 deck 经 LibreOffice
真实打开渲染验证（页脚/页码/表格/图片正常）。未在平台真实三案例
运行，如实标注；绝不冒充未发生的适配。
v3 定点修复（v2 得 62）：单一假设——SKILL 把 agent 锁死为不读任务盲跑流水线、且正文无项目符号/段距单位错 100 倍。改两处：SKILL 改为一条命令打底+强制读任务核对精修；_para 补 buChar/缩进并修正 spcPts 单位。不加新功能。
