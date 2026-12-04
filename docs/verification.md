# 核验门禁目录

`verify_deck.py` 输出 19 项 pass/fail 检查（verify_report.json + 同名 .md）。
旧报告不算证据：`report_freshness` 要求 build/render 报告不旧于 deck。

## 结构组（证明模板被真实套用、结果可复跑）

| 检查 | 含义 |
|---|---|
| package_integrity | zip 可开、页数与 slides.md 一致 |
| slide_count_matches_task | 页数等于任务固定页数（含 hint 来源） |
| inheritance_chain | 每页 slide→layout→master→theme 关系链全部可解析 |
| theme_fidelity | 模板主题色/字体方案原样抵达产出（字节或语义一致） |
| text_overflow | 逐形状重估文本拟合，>6pt 溢出即 FAIL |
| shapes_within_canvas | 显式形状不越出画布 |
| image_aspect_preserved | 显示宽高比与像素宽高比差 ≤2% |
| planned_figures_present | 计划图件的 sha256 在包内媒体中找到 |
| figure_alt_text | 每张图有语义化 descr（题注原文） |
| render_consistency | 导出 PDF 页数==页数、无空白页、字体替换记录在案 |
| report_freshness | 报告不得旧于 deck |
| batch_consistency | 标题几何 ≤2 种、正文字号阶梯分布合理 |

## 内容组（证明按任务语言讲清主线、证据可追溯）

| 检查 | 含义 |
|---|---|
| language_matches_task | 任务固定语言时交付文本必须匹配（zh: CJK 占比 ≥0.25） |
| action_titles | 内容页标题是结论句而非主题标签（≥半数标签页即 FAIL） |
| citation_coverage | 内容要点必须携带 [bN] 引文 |
| evidence_lock | **防幻觉核心**：被引用要点中的每个多位数/小数必须逐字出现在其本行引用的块内 |
| unresolved_refs | 引文不得指向不存在的块 |
| numeric_fact_spotcheck | 页面数字的全局抽查（须在原文语料出现） |
| figure_references | 正文图号与已插图件一一对应，无悬空引用 |

任何 FAIL 的 detail 里都带 `fix` 字段说明怎么修；run_case 的
`next_actions` 会把它们汇成按优先级的修复队列。
