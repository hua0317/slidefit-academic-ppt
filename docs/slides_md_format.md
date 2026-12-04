# slides.md 格式规范

slides.md 是 Agent 与机械层之间的唯一契约：Agent 撰写它，`compile_deck.py`
把它编译成 pptx，`verify_deck.py` 以它为基准核验内容。格式的完整实现见
`scripts/slides_md.py`（解析器即事实标准）。

## 结构

```markdown
# 汇报总标题
<!-- meta: slides=8 lang=zh minutes=10 audience=组会 -->

## slide 1 | cover
title: CovDec：覆盖引导解码提升低采样信号恢复
subtitle: 组会汇报 · 2025
notes: 各位好，今天汇报……

## slide 2 | outline
title: 汇报提纲
bullets:
- 研究问题与动机
- 方法：覆盖引导解码
notes: 30 秒走过提纲。

## slide 3 | content
title: 现有方法在低采样率下精度不足
claim: 采样率低于 0.30 时，基线恢复准确率显著下降 [b7]
layout: 1
bullets:
- 贪心基线在 0.25 采样率下仅 80.1% [b45]
- CovDec 达到 91.4%，领先 11.3 个百分点 [b45,b46]
  - 二级要点（缩进两个空格）
figure: fig2
notes: 这一页先指出现有方法的瓶颈……

## slide 7 | conclusion
...
## slide 8 | qa
...
```

## 字段

| 字段 | 含义 | 约束 |
|---|---|---|
| `## slide N \| type` | 页序号与页型 | type ∈ cover / outline / content / figure / conclusion / qa（自由文本可容错） |
| `title:` | 页标题 | 内容页必须是**含关键数字的结论句**（行动标题） |
| `subtitle:` | 封面副标题 | 仅封面 |
| `claim:` | 页级主张 | 以粗体首段显示在页面上 |
| `layout:` | 版式覆盖 | 版式名或序号；缺省自动选第一个含正文占位符的版式 |
| `figure:` | 图件 id | 来自 figure_map.json（fig1…；多论文为 p2_fig1…） |
| `bullets:` | 要点列表 | `- ` 开头；缩进两个空格升一级 |
| `notes:` | 讲稿 | 口语体；可跨行直到下一字段 |

## 引文规则（证据锁定）

- 行内 `[bN]` 或 `[bN,bM]` 引用论文块（blocks.jsonl）；多论文块 id 带前缀
  `[p2_b12]`。起稿 deck（edit/adapt 模式）的块为 `[dN]`（dN = 旧 deck 第 N 页）。
- 引文从显示文本中剥离，进入 evidence_map.json（页 → 块/页码/原文引用）。
- **每个含数字的要点必须有引文**；该数字必须逐字出现在本行引用的块中
  （`evidence_lock` 门禁逐行核验）。
- 引用不存在的块会在 `unresolved_refs` 门禁 FAIL。

## 写作要求（与评分点的对应）

- 语言跟随 task.md；中文任务全部中文化（[bN] 除外）。
- 要点 ≤5 条/页、每条 ≤40 字；讲稿按固定时长配量（中文约 150–200 字/分钟）。
- 正文中出现 图N/Figure N 字样时，该图必须已插入（`figure:`）。
