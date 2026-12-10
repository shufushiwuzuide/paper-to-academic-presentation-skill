# 页级模型与证据约束

## 顶层与页序

`deck-model.json` 源自实际材料与任务约束。`title`、`audience`、`paper_citation` 必填；
`template_path` 指向真实模板；若有起始 deck，走编辑路径而非删除原页。
`constraints.max_slides` 记录任务上限；`time_limit_seconds`（正整数）与 `narrative`
（`arc`/`emphasis`/`cuts`）记录固定讲时与讲述主线。`duration_minutes` 若来自任务或用户指定
可保留，但时长校验以 `time_limit_seconds` 为准。

每页有稳定 `id`、`role`、`title`、`claim`、`notes`。除封面外，`evidence_id`、
`claim_evidence`、`time_seconds`（非负整数）与 `why_this_page`（该页为何在此刻服务主线）
也是必需的。`title` 是页主题，`claim` 是带范围的一个科学/通讯主张，不允许同义重复。
`role` 的主线至少包括 title、problem、method、results、conclusion；限制通过 role=limitations
或 notes.limits 保留。按固定听众、时长、任务页数取舍，而非凑页数。

封面由顶层 `paper_citation_evidence` 补全来源身份；内容统一进入备注、footer 和证据图。
`attribution` 区分 current study、prior work 以及用户补充情境。没有实际证据的作者贡献或
他人结果不得互称为本文发现。

## 证据强度（claim_evidence.strength）
每页主证据写 `strength` 四档，页脚/备注同步呈现，结论措辞与强度匹配：

| strength | 判定 | 允许的结论措辞 |
|---|---|---|
| `strong` | 材料给出统计量 + 样本量 n + 置信区间/显著性 | 「显著/证实」 |
| `moderate` | 有数值但无统计 | 「测得/显示」 |
| `weak` | 仅定性描述、无数值 | 「描述/提示」 |
| `undeclared` | 无任何来源支撑 | 主结论页不得出现，出现即降级并记 uncertainty |

## 时长估算

- 中文讲速按约 220 字/分钟（≈3.7 字/秒）估算**讲稿**时长；页面文字是摘要，讲者会展开解释、
  过渡与指图，故每页 `time_seconds` 通常取「页面标题+主张+要点字数 ÷ 3.7」的 1.5–2 倍，而不是
  只按页面字数硬算。
- 结果/数据页（含表格、图注）给更多时间；封面与过渡页给更少；总时长与 `time_limit_seconds`
  对齐（总和 ≤120%、≥60%，偏差过大先重选证据而非硬塞）。
- 无法确定时给一个明确估计并标为 planning estimate，不要把猜测时长写成实测时长。

## Supporting claim

```json
{
  "eid":"E5",
  "kind":"qualitative",
  "text":"Concise paraphrase retaining the original scope.",
  "asset_refs":["Fig3a"],
  "evidence":{
    "quote":"A verbatim source excerpt spanning the necessary qualifier and result.",
    "locator":"paper.pdf p.6, Results ¶2, Fig.3a",
    "source":"paper.pdf"
  }
}
```

- 每页最多四个 supporting point，均为简短、可讲、来源支持的表达；
- primary claim 之外，定量值不用普通 qualitative text 偷送；
- `asset_refs` 是**同页真实 asset.id**，不填图像 evidence id 或页码；跨页引用不会自动传递；
- 所有 eid（主主张、supporting、asset、表格行）在 deck 内唯一，便于逐页复核；
- quote 保留原文，不因页面精简改变科学含义。`source` 宜伴随输入材料 SHA-256；
  `locator` 至少给页/行/图表/章节中的精确定位；
- 预期源中定义了“约”“趋势”等限制时，不可在页面改成“精确”“显著提高”。来源缺失数值关系或
  因果关系时维持不确定性，不虚构补完模板。

## 定量与单位

```json
{
  "eid":"E7","kind":"quantitative",
  "label":"Explicit condition and observed readout",
  "value":2.0,"display":"2.0","unit":"a.u.",
  "evidence":{"quote":"Source row containing 2.0","locator":"Table 2, Carrier B row","source":"supplement.pdf"}
}
```

`value` 只能为有限实数，不使用 bool、null、NaN、Infinity 或缺失替代值。
`display` 保留源中的数字表达；若 `value` 与 `display` 数值不同或不 numeric，拒绝。
`display` 必须逐字出现在该 claim 的 `quote` 内；`unit` 必须为字符串，只有真正无量纲时才用空串。
`1.4`、`1.40`、`1.4±0.1` 不能在没有相同原始证据与精度表达的情况下互换。误差/显著性不能从阴阳色
或箭头推出；源未提供重复数、误差棒或 P 值就保持缺失，并在备注/限制说明。

## 可编辑表格

`table.columns` 为 1–4 列，通常在列名保留单位。`rows` 为 1–6 个 `{eid,cells,evidence}`：

```json
{"eid":"T4",
 "cells":["Carrier B","2.0"],
 "evidence":{"quote":"Carrier B | 2.0","locator":"Supplement Table 2 row 4","source":"supplement.pdf"}}
```

行数须与列数一致，每个带数字的 cell 必须能在该行 quote 中逐字找到。extra context、完整长表和
误差细节可以另列备份或 readers notes；有缺失值时保持缺失/明确 unknown，不把空格显示为 0。
页面保留真实 `<a:tbl>` 且独立回读每个单元格，而非渲染一整张无结构图片。

## 图像说明

assets 有稳定 slug id、`source_pdf + 1-based page + crop`，或 `source_image`；path 可以是实际
PNG/JPEG。文件不存在或格式不能使用时拒绝生成，不用“类似照片”的生成图补位。
辅助 `source_material_sha256`、pixel crop 和导出图片哈希记录复跑位置。

`kind` 为 `source_figure/source_table/schematic/equation/supplement_figure`。
`schematic` 会在图注与来源页脚标为非实验数据。`equation` 或图像只代表公式/图片对象可编辑
位置与来源，不自动转换出可编辑公式。图像哈希验证不保证图中的科学含义分配正确。

## 讲稿备注与非复述规则

`notes.transition/emphasis/backup/limits` 任意一项必须存在实质提醒（title 可以是切入演讲的引导）。
只有当 source quote 被附作引用时可以含有页面原句；speaker cue 自身不能把页内主标题、主张或
整句 bullet 重说一遍。引文跟随 eid、source、locator 进入真实 PPTX notes。

`export_evidence.py` 生成 Markdown/JSON 页级证据表和 speaker-notes.md，便于不打开源 PPTX 的情况下
逐页检查；它没有被当作正式测评白板、固定案例金标准或论文深度综述。脚本能查出证据缺项、
事实变形风险与实际 PPTX 不一致，不能代替 Agent 结合论文上下文判断“这句话是否该这样归纳”。
