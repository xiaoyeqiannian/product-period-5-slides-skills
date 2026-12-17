# 作品说明：学术 PPT 生成与编辑（证据映射 + 模板保真 Skill）

## 好任务

把同一份科研材料反复“翻译”成幻灯片（组会、开题、答辩、评审、基金）是科研人员的高频
痛点，且现有 Agent 常在这四类地方翻车：整段复制导致页面压满；关键数字按印象取整或抄错；
图表放占位图或凭空生成；改一页时改坏母版和后续所有页，导出后字体被替换、文字溢出、图片
被裁，且无法说清哪一版是交付版。本 Skill 正对这四个失败模式，做一个**证据可追溯、模板可
继承、编辑可局部化、渲染可复核**的最小可运行成果。

## 好作品

一个可被 Agent 直接调用的 Skill（`SKILL.md` + 纯文本脚本），把机械步骤全部落到可由命令
真实执行的确定性脚本，Agent 只负责读论文、做取舍和写证据台账：

- `scripts/inspect_inputs.py`：只读盘点 `/input` 并打开真实 PPTX，报出页面尺寸、主题字体、
  母版/布局/现有页与备注计数——模板保真的可证伪 oracle。
- `scripts/make_deck.py`：确定性生成/编辑。create 从 `target-template.pptx` 继承母版/布局/
  主题/sldSz，并严格输出 `len(slides)` 页（多页模板多余页移除、复用页残留样张文字清理）；
  edit/adapt 从 `starting-deck.pptx` 出发，**逐页保留原文标签为字面子串**，只改任务显式
  要求的值：跨 run 替换保持格式、只替换指定目标表（其余表 XML 字节不变）、替换表保持原表
  几何不遮挡正文、讲稿逐段更新（未改页备注 XML 字节不变、未改段保留加粗）、adapt 结果页
  清理过期冲突正文；并写 `change-log.json` 与 `build-status.json`（缺模板/计划页数不符则
  `ok:false`，旧产物不会被误报为 complete）。结果表是真实可编辑 `<a:tbl>`，每个数据单元格
  同含 `label value`（如 `Base 27.3`），任务给出精确 2×2 布局时用 `table.cells` 字面转录、单位
  `BLEU` 落在角格；原图按引用插入并保留图注与定位，同页表+图并排不遮挡正文，缺图如实记
  `status:"missing"`；每页备注以 `Citation map:` 收口。
- `scripts/render_export.py`：先清空旧 `previews/`/旧 PDF，再 soffice → PDF、pdftoppm → 逐页 PNG，
  交叉校验 PDF 页数/PNG 数/PPTX 页数，失败报真实错误不装成功。
- `scripts/finalize.py` + `scripts/validate_delivery.py`：先写/后验 `result.json`（真 `case_id` +
  全部 `output_contract` 字段 + 非空 `content_map` + 实际产物路径 + status 与实际一致，构建失败
  强制 failed、缺对象 partial），机械复核 OOXML/PDF/PNG/可编辑表/非占位 case_id，并核对页数、
  计划图表落地、编辑命中、讲稿引用、ledger/change-log、时间预算、图表遮挡与模板尺寸/母版保真。

运行方式、输入输出、异常处理、已知限制与自查方法见 `SKILL.md` / `README.md` /
`examples/minimal-call.md`。

## 好效果

- **模板保真**：生成/编辑后的 PPTX 直接继承给定模板的 sldSz、主题字体与母版/布局计数，
  可用 `inspect_inputs.py` 对照模板与产物逐项比对。
- **起始稿保真**：edit/adapt 模式不改非目标页，原文标签保留为子串，仅替换显式请求值，且
  每一处改动都有 before/after、slide 定位、理由与来源支撑写入 `change-log.json`。
- **正确性与可核验性**：每个数字先入 `claim-source-ledger.json`（原始精度/单位/符号/定位/
  出处摘录），页级编号、图注、表格与论文一致；`validation.json` 留可复跑证据。
- **对位（供组织方固定白板对照）**：同一份论文/模板/任务下，本 Skill 以确定性脚本压缩
  Agent 的返工页数与重排轮次，产出可打开、可播放、可编辑、可独立复核的整稿与导出件。