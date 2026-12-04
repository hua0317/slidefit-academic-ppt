# 最小调用示例（合成示例，非正式案例结果）

输入（`examples/make_fixture.py` 生成的合成夹具，内容全部为虚构测试材料）：

- `paper.pdf`：4 页合成英文论文（虚构的 "CovDec" 方法，含 2 幅图、
  具体数值如 91.4%、0.25）；
- `template.pptx`：python-pptx 默认模板（真实母版+11 个版式）；
- `task.md`：`把论文组织成 8 页中文组会汇报，时长 10 分钟，套用给定模板 …`；
- `case.json`：含 output_contract（deck / evidence_map / render / status）。

调用：

```bash
python examples/make_fixture.py /tmp/fixture
python scripts/run_case.py --input /tmp/fixture --work /tmp/work --output /tmp/output
```

预期输出（示意）：

- `/tmp/output/deck.pptx` —— 8 页可编辑 deck（机械骨架版：标题为章节名、
  要点为英文原句，verify 会 FAIL language_matches_task 与 action_titles，
  提示 Agent 执行 Phase B 改写）；
- `/tmp/work/slides.md` —— 骨架（要点带 [bN] 引文）；
- `/tmp/work/evidence_map.json` —— 页 → 块/页码/原文引用；
- `/tmp/work/verify_report.{json,md}` —— 19 项检查结果；
- `/tmp/output/result.json` —— `status: "partial"`（骨架未改写时），
  `uncertainties` 列出未过的内容门禁；改写后重编译可达 `complete`。

Agent 接着改写 `/tmp/work/slides.md`（中文化+结论式标题，保留 [bN]），
再按 SKILL.md Phase C 的四条命令重编译、导出、核验、重组 result.json。
