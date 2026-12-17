# research-paper-to-presentation

把一篇科研论文 + 组织方模板/起始 deck，转成**主线成立、页序可讲、证据可追溯、可编辑可渲染**的学术 PPT。完整运行契约、8 步流程、保真规则与输出字段见 `SKILL.md`，冻结前检查见 `references/scientific-fidelity-checklist.md`。

## 依赖与软件版本

- 校验脚本（`scripts/audit_pptx.py`、`scripts/validate_delivery.py`）仅依赖 **Python 3 标准库**，无第三方包。
- PDF 文本一致性检查需要 `pdftotext`（poppler-utils）；缺失时该警告自动跳过，其余检查照常运行。
- PDF/PNG 预览渲染需要一个 Office 兼容渲染器（如 LibreOffice）；不可用时段标 `not_verified`，绝不伪造预览。
- 运行期以 `/input` 与 `environment/resources.yaml` 中实际声明的软件版本为准，不假设未提供的工具存在。

## 输入 / 输出

- 输入：`/input/case.json`、`/input/task.md`、论文 PDF、组织方模板/起始 deck，工作目录 `/app/work`，交付目录 `/app/output`。
- 输出：`presentation.pptx`（可编辑，含原生讲稿备注）、`presentation.pdf`、`previews/`、`source-ledger.json`、`slide-evidence.json`、`layout-audit.json`、`render-report.json`、`change-record.json`、`validation-report.json`、`result.json`（含 `case_id` 与 `output_contract` 全部字段，`status=complete|partial|blocked`）。

## 模板要求

必须使用组织方提供的 master/layout/占位符/主题/页脚/标识；不得替换成新的默认主题；标题、正文主张与关键数值保持原生可编辑文本，不把成品压成整页截图；遵守页数上限、可读字号与对比度要求。

## 适用场景与限制

- 适用：把一篇论文/研究材料组织成结构化、可讲、可核验的学术汇报 PPT。
- 不负责：科研图形设计与美化、文献综述、学术写作润色、精读结论生成（相邻课题产物可作输入）。
- 机器校验通过 ≠ 科学/视觉质量合格；仍需人工/视觉复核与论文原文对照。

## 文件清单

- `SKILL.md`：入口说明、运行时契约、8 步流程与科学保真护栏。
- `references/evidence-and-layout-workflow.md`：证据台账、页级计划与原生审计方法。
- `references/slide-evidence-schema.md`：台账与页级证据映射字段示例。
- `references/scientific-fidelity-checklist.md`：19 类保真/版式失误的冻结前逐项核对清单。
- `examples/minimal-invocation.md`：最小调用示例（示意，不是正式案例）。
- `scripts/audit_pptx.py`：原生版面/字号/自动缩放审计。
- `scripts/validate_delivery.py`：交付契约、模板可编辑性、备注绑定、预览/PDF 一致性与证据映射机械检查。

## 维护

当交付 schema 变化时，同步更新 `SKILL.md`、参考文档、脚本与本文档，保证说明与提交版本一致。回归证据：38 个真实论文样页派生对照臂回放，正确臂无误报；隐藏页、图片化正文与重复预览、过期 PDF 可被新增检查识别。
