# Product Period 5 — Slides track skills

Public skill submissions for the slides track of the Bohrium Playground product
challenge (edition 2026-12).

| Challenge | Skill | Directory |
|---|---|---|
| `ppt-c7b80f0d` 论文转学术 PPT (From Research Paper to Academic Presentation) | `research-paper-to-presentation` | [`challenge-ppt-c7b80f0d/skill`](challenge-ppt-c7b80f0d/skill) |
| `ppt-6ad93034` 学术 PPT 生成与编辑 (Academic Presentation Generation and Editing) | `academic-slides-evidence-template` | [`challenge-ppt-6ad93034/skill`](challenge-ppt-6ad93034/skill) |

## ppt-6ad93034 学术 PPT 生成与编辑

[使用说明](challenge-ppt-6ad93034/skill/SKILL.md) · [调用示例](challenge-ppt-6ad93034/skill/examples/minimal-call.md) · [作品说明](challenge-ppt-6ad93034/skill/SUBMISSION.md)

- 新建（create）：从真实 `target-template.pptx` 继承母版/布局/主题/sldSz，严格输出计划页数（多余模板页移除）；支持同页结果表 + 原图并排且不遮挡正文。
- 编辑/适配（edit/adapt）：从真实 `starting-deck.pptx` 出发，逐页保留未指定内容，跨 run 替换文本保持格式，只替换指定目标表并保持原几何，讲稿逐段更新保留未改页 XML。
- 交付：真实可编辑 `<a:tbl>` 与 `<p:pic>`、逐页讲稿与 `Citation map:`、PDF/PNG 导出（清旧预览、页数交叉校验）、claim-source-ledger / change-log / build-status / validation 与契约完整 `result.json`；缺模板/缺图/计划不符时如实报 failed/partial，旧产物不会被误报为 complete。
