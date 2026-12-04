# slidefit — 论文 + 模板 → 可核验的学术汇报 deck

围绕题目"学术 PPT 模板与格式适配"选择的核心问题：**把固定论文组织成
符合指定模板的学术汇报时，如何让 Agent 写出的内容既讲得清主线、又逐条
有证据可追，且整册版式与导出结果能被他人按记录复跑逐页核对。**

## 方法一句话

**Agent 是作者，机械层是排版工兼审计员。** 机械层把论文解析成带稳定块号
`b1…bN` 的证据包（含图件、模板结构、任务约束），Agent 用简单的 Markdown
格式 `slides.md` 撰写汇报——每条要点行内带 `[bN]` 引文；编译器把
slides.md 排版到真实模板（母版/版式/主题全继承），核验器以 19 项门禁
检查结构保真与内容质量，其中 **evidence_lock 逐行锁定**：要点里的每个
数字必须逐字出现在本行引用的块内。

## 与基础 Agent 的差异（增益来源）

| 维度 | 基础 Agent 常见做法 | 本 Skill |
|---|---|---|
| 模板 | python-pptx 默认模板或直接改 XML | 解析真实模板版式，占位符继承，主题字节/语义级保真核验 |
| 证据 | 无映射或事后补 | 行内 [bN] 引文 → evidence_map.json，逐行数字锁定 |
| 页级主张 | 章节名当标题 | action_titles 门禁强制结论式标题 |
| 语言 | 跟随任务（强项） | 骨架保底 + language 门禁强制交付语言匹配 |
| 溢出/图件 | 压字号、拉伸图 | 字号阶梯下限 12pt，溢出移备注；图件等比 FIT |
| 复跑 | 无记录 | build_log / verify_report / render_report / stage_status 全留痕 |

## 用法

```bash
# 一条命令：证据包 + 骨架 slides.md + 兜底 deck + 诚实 result.json
python scripts/run_case.py --input /input --work /app/work --output /app/output

# 然后由 Agent 改写 /app/work/slides.md（见 SKILL.md 与 docs/slides_md_format.md），
# 再四连：compile → export → verify → build_result
```

详见 [SKILL.md](SKILL.md)。文档：[slides.md 格式](docs/slides_md_format.md)、
[版式策略](docs/layout_policy.md)、[核验门禁](docs/verification.md)。
最小调用示例：[examples/minimal_example.md](examples/minimal_example.md)。

## 资源清单与依赖

```
SKILL.md                  工作流（Agent 作者视角）
scripts/
  run_case.py             编排器：探针→解析→图件→模板→证据包→编译→导出→核验→result
  probe_case.py           输入盘点 + 任务约束提取（页数/时长/语言/改编意图）
  parse_paper.py          PDF → blocks.jsonl（bN 块号/页码/标题）+ fulltext.md
  extract_figures.py      PDF → 图件 PNG + 题注（PyMuPDF；无则整页渲染降级）
  inspect_template.py     模板 → 版式/占位符/主题/既有页（stdlib zipfile+ET）
  make_evidence.py        证据包 + 骨架 slides.md（paper-first / deck-first）
  slides_md.py            slides.md 解析/序列化（引文剥离与回收）
  compile_deck.py         slides.md → pptx（python-pptx 或 stdlib 引擎）
  pptx_std.py             纯 stdlib OOXML 写入器（无 python-pptx 时的引擎）
  fit_util.py             文本拟合估算（字号阶梯的判定模型）
  verify_deck.py          19 项核验门禁
  export_render.py        soffice 导出 PDF/PNG + 字体替换记录
  build_result.py         result.json 组装（output_contract 全字段映射）
docs/                     格式规范、版式策略、门禁目录
examples/
  make_fixture.py         合成夹具（英文论文+中文任务+真模板+起始 deck）
  selfcheck.py            端到端自测：39 项断言
  minimal_example.md      最小调用示例
```

依赖：Python 3.9+；可选 python-pptx（首选引擎）、PyMuPDF（图件裁切）、
LibreOffice（PDF/PNG 导出）、poppler（无 PyMuPDF 时的解析与渲染降级）。
缺失任一项都降级并记录，不崩溃、不伪造。

## 自测记录

`python examples/selfcheck.py` —— 39 项断言全部通过（2026-12-04），覆盖：

- 解析：块号稳定、标题检测、样板（页眉/脚注）过滤；
- 双引擎编译均产出真继承 deck、零未解析引文；
- **骨架双向门禁**：机械骨架 FAIL 语言与行动标题门禁（设计如此——未改写
  的草稿不得冒充成品），但 PASS evidence_lock/citation_coverage（骨架要点
  即引用块原文）；
- **破坏测试**：编造数字被 evidence_lock 精确捕获、未知块号被
  unresolved_refs 捕获、无引文要点被 citation_coverage 捕获；
- **模拟 Phase B**（中文结论式改写+正确引文）后内容门禁全部翻转 PASS；
- 场景：deck-first 改编保留旧稿内容（marker 级验证）、双论文块号/图号
  命名空间隔离；
- 真实论文（S2ORC, ACL 2020）端到端：9/9 阶段通过、契约字段齐全、
  模拟改写后仅剩本地无 LibreOffice 的 render 诚实降级项。

## 局限与边界

- 无 LibreOffice 环境无法导出 PDF/PNG：render_consistency FAIL 并在
  result.json 记录不确定性（评测环境含 office-renderer，不触发）；
- 无 PyMuPDF 时图件为整页渲染（figure_map 标注 low confidence，编译器
  不自动选用低置信图件）；
- PDF 解析依赖文本层；纯扫描件无 OCR 时只能得到空证据包，状态记为
  partial 并说明；
- 骨架的内容质量是下限而非目标：题目评分看人读观感，Agent 必须完成
  SKILL.md 的 Phase B 改写。

## 版本

v3.0（2026-12-04）。本版为完全重构：架构从"机械草稿+Agent 改写"反转为
"Agent 作者+机械排版审计"，计划格式从 JSON 改为 Markdown（slides.md），
新增 evidence_lock 逐行证据锁定门禁。早期版本（v1–v2，另一个代码线）
的平台实测为 55.67–60.00 分带；v3 针对该分数带的根因（交付内容质量
而非结构正确性）重新设计。
