# Synthetic interface example

此目录只提供一个接口示例：`source.md` 顶部已明确它是**非实证合成 fixture，不是真实论文**。
`deck-model.json` 的六个段落与三个数值全部来自本目录的合成输入，不代表实验发现、
正式固定案例、对照白板、统计复制数或平台评分。
未经过 paper_to_slide 对照实验，不得由此推断相比基础 Agent 的效率/质量增益。

文件：

- `source.md`：合成输入，明示问题、方法、表格数据、结论边界；
- `deck-model.json`：六页、逐页主张与 evidence、原生表格、非重复讲稿；
- `layout-preview.svg`：文本类**布局示意**，不是 Office/PDF 渲染，也不是真实投影验收；
- `verification.json`：本示例在本地实际生成 native PPTX 后独立回读的报告，文件路径为本次测试
  工作目录，不是平台官方案例结果。

最小执行：

```bash
export SKILL=/skills/weekly-skill
python "$SKILL/scripts/check_deck.py" "$SKILL/examples/synthetic-interface/deck-model.json" \
  --out /app/work/example-check.json
python "$SKILL/scripts/make_deck.py" "$SKILL/examples/synthetic-interface/deck-model.json" \
  --out /app/work/example.pptx --report /app/work/example-build.json \
  --layout-preview /app/work/example-layout.svg
python "$SKILL/scripts/verify_deck.py" "$SKILL/examples/synthetic-interface/deck-model.json" \
  /app/work/example.pptx --out /app/work/example-verify.json
python "$SKILL/scripts/export_evidence.py" "$SKILL/examples/synthetic-interface/deck-model.json" \
  --outdir /app/work/example-evidence
```

为符合题目只允许文本资源的限制，生成的 PPTX 不提交到 Skill 包内。依赖 python-pptx 1.0.2 可用
时，本例生成真实六页 PPTX、模板字号与原生表格、每页来源 mapping 及 notes。模板继承到的正文/标题
具体字号以运行报告为准。实际 Office PDF/PNG 还需要 `render_office.py` 与可用后端，不能由本 SVG
代替；无后端时会明确报告 unavailable，而不声称渲染通过。
