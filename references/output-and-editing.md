# 输出、模板与修改记录

## 输入事实与结构化结果

以运行时 `/input/case.json` 的 `case_id` 和原始 `output_contract` 为准。原始字典或列表中的每个字段
都必须在 `result.json` 顶层留有对应键；尚未填写者为 null 并带 `null_reasons`，不能仅补一份自我命名
的文件路径就替换原契约。`status` 从 running/partial/任务要求的完成/失败状态中准确选择，不能把内部
`core_checks_pass` 当成整个案例任务已经完成。

推荐默认输出（命名遇任务要求时替换）：

- `/app/output/presentation.pptx`：真正可编辑 PowerPoint，不是图片拼贴；
- `/app/output/presentation_model.json`：页级主张、来源、数值和讲稿主源；
- `/app/output/evidence-map.json`、`evidence-map.md`、`speaker-notes.md`；
- `/app/output/verification.json`：独立打开 PPTX 的回读结果；
- `/app/output/rendered/presentation.pdf` 与 `slide-*.png`：实际 Office 后端输出；
- `/app/output/office-render.json`：后端版本、页数、文字检索、字体与失败/未测试；
- `/app/output/result.json`：输入标识、契约字段、sources、uncertainty、change_records、状态。

工作 copy 原 deck、模板 inventory 与素材 manifest 保存在 `/app/work`。按需把源兼容性校验所必需
的副本保留到 output；不得将公开资源包附带的 synthetic fixture 写进正式案例工作清单。

## 模板保留的严格边界

`inspect_template.py` 先输出真实 layout 名称、占位符和元数据。`make_deck.py` 使用选定模板的
title/body/subtitle，只改变新 slide 对象与允许的新增 footer，不去重设 master/theme。
保存时比较原 slideMaster、slideLayout、theme 及先前 notes master 的组件字节哈希。

若模板没有 notes master，PowerPoint 的真实 note 写入会新建 notes master 与其引用 theme。
这类新增基础部件在 `template_integrity.new_notes_infrastructure` 中列出，并不代表旧母版被改写。
检查器允许它们，仅当原部件仍逐项保持且没有无关新增部件。主体层级、页脚标注和既有 logo 不因
来源 footer 被清除。未识别的非常规模板形状需要人工检查实际位置，不能置信地声称避让了一切。

模板也是起始 deck 且已有页面时，`make_deck.py` 拒绝删除它们，转向 `edit_deck.py`。
原文件哈希在编辑前后保持不变；输出另存。只按操作者的明确请求更改既有目标。
以及源对“新增空白页/重新全部组织/删除旧页”的要求超出该最小编辑器范围时，应先报告未完成项，
按真实 Office 工具另行实施与验证，不能通过清空原 deck 冒充忠实编辑。

## 修改记录

每次编辑的 `edits.json` 均含非空 `ops` 数组。推荐字段：

```json
{
  "ops":[
    {"op":"set_style", "slide_number":2, "shape_name":"Title 1",
     "styles":{"font_color":"1F4E79"}, "reason":"user requested title-only color change"}
  ]
}
```

- style-only 操作保留主题，不改 master；
- title/text 备注/图源操作带证据和理由；
- 新标题或文字中的数值出现在所附 quote 内，不能以任意相关论文段落凭据替代数字依据；
- 输出报告写每项目标的 index、目标 slide、shape、applied/refused 和具体原因；
- 非目标形状的 XML 签名对比包括文本、图框、样式和关系引用；禁止未请求的改变；
- 操作内错误回退页面 XML，原始文件不被覆盖；新图片关系所指向的实际字节核对后才称替换完成；
- 源模型、旧版/新版 PPTX、截图/源图哈希和 evidence map 一致更新。

当前 MVP 明确支持标题、既有文本形状、notes、既有图片的等比替换、显式文本/填充样式和
来源 footer。任意结构重排、动画、OLE/video 或新增原页面不能伪装成已支持行为。

## 状态与不可混淆的验证

| 证据 | 内容 |
|---|---|
| `model-check` | 输入契约、来源存在性、页序、计数、数值/单位与 notes 规则 |
| native read-back | 实际 PPTX 的文字、数值、表格、notes、图像字节与几何 |
| template integrity | 原 master/layout/theme/notes master 保护；新增备注基础部件有独立记录 |
| office render | 真实 PDF/逐页 page PNG、页数、标题检索、字体以及后端版本 |
| source review | Agent 回原文确认主线选择、图表身份、结论限定、own/prior work |

前三种不能证明 PowerPoint/投影的视觉效果，也不能充分证明论文科学解释正确。第四项需要实际工具
而非 SVG 或“已成功调用渲染器”的宣示。第五项任何不确定必须回 sources/uncertainty 写明。
根据 `check_result.py` 的 exit code 及原始契约补全结构；缺关键结果或预览时按 partial 交付，
不得将本地 smoke 虚构为 100 分、对基础 Agent 的显著提升或平台正式对照分数。
