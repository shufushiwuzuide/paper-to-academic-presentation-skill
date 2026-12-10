---
name: source-bound-presentation
description: Turn actual papers or research materials into a template-compliant academic PowerPoint with page-level claims, explicit figure/table/text evidence, nonrepetitive speaker notes, editable PPTX, real PDF/PNG export checks and source-preserving edits. Use when asked for a research presentation, paper-to-slides conversion, editable academic slide deck, PPT evidence map or careful changes to an existing scientific PPTX. Requires source reading and native Office outputs, not scientific writing or decorative slide generation alone.
---

# 论文转可编辑、可核验学术 PPT

本 Skill 负责**研究论文／研究材料 → 页级叙事、证据引用、讲稿备注与模板化演示**。
不负责从数据推导新科学结论，也不负责重写论文或重新设计论文图。原图作为可移动、
可替换的图片对象保留，不代表其中每个科研图形元素都被重建为独立 Office 图层。

最邻近的非触发请求：只写一段论文正文、只做无演示文件的科研图、只做装饰性海报或
通用营销幻灯片。这些不应把本 Skill 的可溯源流程当作替代方案。

运行位置：`/input/case.json` 与 task.md 是实际输入；工作目录 `/app/work`；
最终源文件、预览和结构化结果在 `/app/output`。平台将本 Skill 安装到
`/skills/weekly-skill`。单案例预算为 64 requests / 900 s / 16384 tokens。尽早写可增量更新的
保底 `result.json`，不把预制的正式案例内容或结论放进资源。

```bash
export SKILL=/skills/weekly-skill
export PYTHONUTF8=1
mkdir -p /app/work /app/output
find /input -maxdepth 3 -type f -print
```

## 1. 读取真实任务与材料

读取实际 case、task.md、`environment/resources.yaml`、所有原始 PDF/文本/表格及
PPTX。必须区分：

- 原论文／研究材料（内容事实来源）；
- 模板 PPTX（母版、layout、主题、版式、字体与页脚规则）；
- 需要修改的起始演示（已有页、图形、备注、关系，不能当作空白模板删除内容）；
- task.md 的固定听众、讲述时间、页数上限、目标软件、输出契约及不确定性要求。

多个 PPTX 或图片存在时，按真实任务说明和文件内容辨别角色，不从文件名猜哪个是模板。
渲染/Office 后端要以 resources.yaml 与运行环境里**实际可执行**的工具为准。

保留最小结构化结果：

```bash
python "$SKILL/scripts/init_result.py" \
  --case /input/case.json --work /app/work --output /app/output
python "$SKILL/scripts/parse_sources.py" \
  --input /input --out /app/work/sources/inventory.json
```

`init_result.py` 镜像 case 原始 `output_contract`，不把后来的默认键替换原契约。
只认可实际 `case_id/caseId/id/caseID`（含 `case` 对象中的对应字段）；没有明确案例标识则
`case_id:null` 与理由，不以文件名或其他 material ID 冒充。模板/起始 deck 的原路径与哈希另行登记。

材料提取是定位帮助，不是自动科研判断。优先使用原始 PDF 提取的页级文本，需要时以
环境中的 PDF/OCR 工具处理扫描件；同时阅读题目、方法、图题、表注、正文的贡献声明、
结果与讨论限制。没有预提取答案层也不要求平台提供该层。

## 2. 检测依赖、模板与起始演示

```bash
python -c "import pptx; print(pptx.__version__)"
python "$SKILL/scripts/inspect_template.py" "$ACTUAL_DECK_OR_TEMPLATE" \
  --out /app/work/template-inventory.json
```

生成、回读、模板检查和保真编辑使用 `python-pptx==1.0.2`（含 Pillow 依赖），
该版本经过配套合成样例验证；运行时版本更高须按实际路径重新测试。若平台未预装且在
允许安装时，使用 `python -m pip install python-pptx==1.0.2`。不能用不可能复现的人工点击
或作者机器上的 Python 环境作隐性前提。

检查布局名称、占位符类型和矩形、主题字体声明、画布比例以及原页面形状名称。
未安装 Office/LibreOffice 不得假称能渲染；导出接口支持 `SOFFICE_PATH`、`PDFTOPPM_PATH`
显式路径配合 resources.yaml，若平台提供其他已验证 Office 渲染服务按其实际说明调用。

**缺失依赖、加密 PDF 无法读取、字体缺失、模板无可编辑正文布局、占位符不足、公式为图片、
页数超限、起始稿网页/视频/OLE 无法验证，均应明确记录，不能自动生成无依据完成结论。**

## 3. 先重组主线，再逐页声明主张

按问题—方法—核心结果—结论和限制建立讲起顺序。不要照着论文 Introduction、Methods、
Results、Discussion 顺序机械切块。每页一个来源支持的主要主张，选择听众听懂该结论所需的证据，
而不是把全文每节都搬上来。必要的支撑性细节放 backup 或备用页，受任务页数上限约束。

通常至少包含 title、problem、method、results、conclusion；limits 可以独立页，也可在适合的
内容页通过 `notes.limits` 明确列出。少于独立六页的限制场景仍须保留限制，不能为迎合固定
页数删除必要条件。任何页数和时长都以该案要求为准。

- 题目/节页名与科学主张分开，避免同一行重复两遍。
- 每页最多四个 supporting claims；每条通常是可讲短语，不是复制 paragraphs。
- 当前研究的贡献与他人结果分开；以 `attribution` 标记 attribution=current study/prior work 等。
- 方法顺序和因果方向来自论文，不从“名词先出现”或“图上从左到右”推出。
- 数字/单位必须与源保持一致；未知、null、缺失都不是 0，不从像素位置估计精确数值。
- 方法或机制图如果仅是 schematic，要以 `kind:"schematic"` 明确，图注和页脚标明非实验数据。
- 不把图像中可拖动/缩放误认为实验数据与图层全部可编辑；原始图重新绘制的部分另行说明。

Schema、页级 JSON 和数值要求见 [references/evidence-schema.md](references/evidence-schema.md)。
需要编辑数据表时用源支持的简短表和行证据，完整细表保留至备份，不以 6pt 字号硬塞主页面。

**主线与时长是硬约束**，写入 deck model 顶层：`time_limit_seconds`（正整数）、`narrative`
（`arc` 一句话讲述路径 + `emphasis` 要听众记住的点 + `cuts` 明确不上台的取舍）。每页写
`time_seconds`（非负整数，总和不超过限时 120%、不低于 60%）、`why_this_page`（该页为何在
此刻服务于主线）。每页主证据写 `claim_evidence.strength` 四档：strong（统计量+n+置信区间/
显著性）、moderate（有数值无统计）、weak（仅定性）、undeclared（无支撑，主结论页不得出现）；
结论措辞与强度匹配（strong 才说「显著/证实」，moderate 说「测得/显示」，weak 说「描述/提示」）。

## 4. 为每页写非复述式讲稿与证据

每页 `notes` 含至少一种补充内容：

- `transition`：为什么这一页承接前一页而进入下一页；
- `emphasis`：讲者需强调的范围、条件或容易误解之处；
- `backup`：若被问方法细节、样本、尺度或额外证据时如何回答；
- `limits`：结果和结论的明确限定，不能只在个人心里知道。

不要把 primary claim、标题或任何整句 supporting bullet 原样放进讲稿提示。引文是复核用的来源
记录，不是用来源引用充当讲解。实际写入 PPTX notes 时同时包含所有 `eid`、完整 source、
locator 和该 claim 的 quote；幻灯片页脚保留简洁来源标签和图号，详细映射在 notes 与
`evidence-map.md`。不要将整篇参考文献列表堆到每一页。

以真实材料生成 `/app/work/deck-model.json`。查前校验：

```bash
python "$SKILL/scripts/check_deck.py" /app/work/deck-model.json \
  --out /app/work/model-check.json
```

出现 `notes_repeat_slide`、`dangling_asset_reference`、`unstructured_number`、
`numeric_not_verbatim`、`table_number_not_verbatim`、`template_missing` 等错误，先修模型的
源判断和页结构。pass 仅是输入契约通过，不等于论文提取已经科学复核。

## 5. 抽取真实图表，不从图片造数

先在 paper PDF 的实际页面上找到目标图，核实图号、图题和相邻正文。模型中的 asset 可写：

```json
{"id":"F2a", "source_pdf":"/input/paper.pdf", "page":4,
 "crop":[0.13,0.18,0.57,0.49], "kind":"source_figure",
 "evidence":{"quote":"verbatim figure caption fragment",
             "locator":"Figure 2a, paper p.4", "source":"paper.pdf"}}
```

这表示**实际内容的裁剪示例**，不是从任何官方案例预置的数据。裁剪坐标为归一化
`[left, top, width, height]`，不假装是源数据数值。支持最多两个相关图，避免页面变成拼图。

```bash
python "$SKILL/scripts/extract_asset.py" /app/work/deck-model.json \
  --work /app/work/assets --out /app/work/deck-model-with-assets.json \
  --manifest /app/work/assets/manifest.json --dpi 240
```

工具调用真实 PDF render，保留页号、裁剪框、源 PDF 哈希、PNG 哈希及尺寸。无 PDF 工具、
无法辨认图表或公式为图像时，写明缺失与不确定状态。直接提供源 PNG/JPEG 时记录真实来源；
图像的来源哈希和抽取报告比“agent 认为它对应 Fig. 2”更可靠。

每条 supporting claim 通过 `asset_refs:["F2a"]` 显式链接同页图。跨页图不沿用链接；
错误图号/悬空引用在画前拒绝。图片的角色 `source_figure/source_table/schematic/equation`
必须与原文相符，不将示意机画或他人的示意图作为本文实验证据。

## 6. 在不改动母版的前提下生成 PPTX

将带图模型（无图时原模型）交给生成器：

```bash
python "$SKILL/scripts/make_deck.py" /app/work/deck-model-with-assets.json \
  --out /app/output/presentation.pptx \
  --report /app/work/build.json \
  --layout-preview /app/work/layout-preview.svg
```

`template_layout` 使用 inspect 返回的真实索引或名称。标题/正文优先采用实际 layout 的占位符；
保留模板色彩、图形、logo、页脚和主题。新增来源页脚位于既有页脚之上，不替换单位页脚。
不明或不适用的模板布局需要人工/Agent 选择；生成器不会默认覆盖整个 master。

正文与标题先以只读 XML 继承 layout/master 的字号（如实例模板正文 32pt、标题 44pt），
普通正文最低 18pt、标题最低 28pt，表格默认 14pt，来源/图注约 11pt。任务或机构模板有更具体
字号层级时以实际要求为准，不能为塞入文字擅自下调。字体族保留 theme 继承；新页面的占位符文字仍须配
模板风格。生成器禁用文本框自动缩小，依据模板框尺寸保守估算溢出并要求精简/拆页，不能通过
六个点填满整页后告诉用户“已适配”。实际 Office 渲染仍是最终视觉核验。

占位符几何若不是定义在 slide 上而是从 layout/master 继承，写单边尺寸会生成只有 `ext`、
没有 `off` 的形状，并把继承来的宽度写成 0——PowerPoint 里表现为每行一个字的竖排。
生成器在写入任何尺寸前先把解析到的四元组显式写回本页形状，只改本页、不碰母版；回读会把
`collapsed_shape_extent` / `incomplete_shape_xfrm` 判为失败。

图文混排时不写死图片占比：从最宽档（单图 0.64、双图 0.60）逐档下移到 0.40/0.36，取**第一个
正文放得下**的档位，并把实际 `image_share` 与估算点数写进构建报告；所有档位都放不下则要求
移图到 backup 或精简主张，而不是压字。图与图注作为整体在图片列内垂直居中，图注紧跟图下方，
不钉在列底，避免图注与图分离。

表格行高从宽松档逐档压到紧凑档（0.49/0.46 → 0.45/0.40 → 0.42/0.34 → 0.40/0.30 英寸），
先压行高再报错；四档都放不下时，错误里写明本页大约能放多少行，提示减行、拆表或整表移入 backup。
表格文字与页脚字号不随行高变化，仍保持 14pt / 11pt 下限。

保存 master、layout、notes master 和 theme 的原字节哈希。原模板缺 notes master 时，创建
PowerPoint notes 所需的 notes master 及其独立 theme 引用属于允许的必要新增部件，写入报告；
原有模板部件或其他额外变化均拒绝。`layout-preview.svg` 只是布局示意，**不是 Office PNG/PDF 导出**。
模板已有起始 slide 时不允许调用 make_deck 静默删掉；走下面的编辑路径。

## 7. 独立回读和实际导出

```bash
python "$SKILL/scripts/verify_deck.py" /app/work/deck-model-with-assets.json \
  /app/output/presentation.pptx --out /app/output/verification.json
python "$SKILL/scripts/render_office.py" /app/output/presentation.pptx \
  --model /app/work/deck-model-with-assets.json \
  --outdir /app/output/rendered --report /app/output/office-render.json
```

回读用真实 PPTX 包重新读取标题、main claim、定量 claim 的 display 与 unit、表格文字、source footer、
嵌入图片哈希、图片宽高比、图注、非数据示意标签、字体大小与实际 notes，不与原始模型字段
相互印证就宣称通过。对已有模板已存在部件检查原 master/layout/theme/notes master 保护。
几何也要回读：每个 `sb-` 形状必须有可解析的四元组、宽高为正、且 slide 上的 `xfrm` 同时含
`off` 与 `ext`；宽度为 0 的文本框会让整页退化成竖排单字，属于硬失败而非版式偏好。

实际 Office 导出按后端执行 LibreOffice headless 或其他实际允许的工具，记录后端/version、
PDF 文件、每页 PNG、页数、pdf 文本/标题可检索性与 `pdffonts`（可用时）的字体嵌入结果。
页面缺失、标题无法检索、字体尽难或异常替换必须进入导出不确定性；缺失后端会返回 2，
S​VG 预览不被冒名替代。若 Office 未提供而不得安装，保留 PPTX、证据和未验证状态为 partial。

打开生成的 PNG，至少逐页检查长标题、主要结果页、最密图注页与含中文/公式的页面。多个文字框
重合、原图比例改变、来源 footer 盖住单位页脚、符号被替代、页面文字不可读或 PDF 顺序错误，
修复后完整重跑。格式通过不证明页面主张或证据选择科学上正确。

## 8. 导出独立证据与结构化结果

```bash
python "$SKILL/scripts/export_evidence.py" /app/work/deck-model-with-assets.json \
  --outdir /app/output
python "$SKILL/scripts/check_result.py" \
  --case /input/case.json --result /app/output/result.json
```

最终按 task.md 交付真实源 `.pptx`、`rendered/` 下实际 PDF/逐页 PNG、`presentation_model.json`、
`evidence-map.{json,md}`、`speaker-notes.md`、`verification.json`、`office-render.json` 和
`result.json`。模板、依赖、后端、字体、源材料版本、变更与未执行检查分别记录。

`result.json` 必须有 `case_id`、真实状态和全套原输出契约字段，加 sources/uncertainty/change_records。
`completed` 要有相应产物与验证支持；材料缺失、流程故障和导出未完成分列为 partial/相应失败状态，
不用“保守声明”冒充已交付 PPT 或 PDF。字段路径和默认结构见
[references/output-and-editing.md](references/output-and-editing.md)。

## 修改给定 PPTX

先备份原 deck 并 inspect，保留 before hash、布局及形状清单。修改操作写 `ops[]`；操作的源证据、
理由与输出版本分别记录。**原 deck 从不覆盖。** 标题/文字中的数值须在该操作的源引文中出现；
文本备注不能重复页内主张。只有被明确指向的形状内容或版式才允许改变。

**起始 deck 的页模型也保存原页号和真实形状名**，不把原形状改名成 `sb-*` 来冒充新生成页：

```json
{"id":"s02", "source_slide_number":2,
 "title_shape_name":"Title 1", "body_shape_name":"Content Placeholder 2"}
```

名称来自 inspect 的实际形状清单。已有图片用 asset 的 `shape_name` 标识，必要时用
`caption_shape_name` 对应图注；已有表格写 `table.shape_name`。外部图的来源 id 必须在 source footer
或来源图注中保留；从模板新建页继续使用原来的 `sb-asset-*` 与 `sb-caption-*` 标识。

| op | 作用与适用条件 |
|---|---|
| `retitle` | 一页 title placeholder 的文本；源定位与数值检查必做 |
| `set_text` | 目标原始 `shape_name` 的文本，不接受把 editable table 隐式改成一片无结构文字 |
| `set_notes` | 写入 transition/emphasis/backup/limits 与逐条 sources，验证备注不重复页面 |
| `replace_image` | 替换既有图片，立即核对实际新图字节，旧图裁剪清空；新图等比置于原占区 |
| `set_style` | 仅显式 `font_size_pt/font_name/font_color/fill_color`，不覆盖 master；实际任务比标准字号有更具体规则时按其执行 |
| `add_evidence_footer` | 新增／更新专用 source footer，避让已识别单位页脚，不替换所有原页脚 |

其他结构重排、删除/新增原页面、动画、video/OLE 操作未由该 MVP 覆盖的，不伪造 applied。
这类需求保留原稿与可编辑模型，列明模板/工具限制，必要时按 task.md 的真实 Office 工具额外实现并验证。
不能只改同一个模板样式就声称全部复杂修改均保真。

```bash
python "$SKILL/scripts/edit_deck.py" /app/work/original-before.pptx /app/work/edits.json \
  --out /app/output/presentation-edited.pptx --report /app/output/edit-report.json
```

`ops` 缺失或为空、目标不存在、备注重复、数值与源不符均为非零退出。操作级 rollback
防止“拒绝操作却留下部分效果”；形状 XML 比较识别非目标变化，并记录 applied/refused。
样式与图片修改并不自动完成全部事实复核。更新对应模型、notes/evidence map 与 change_records 后，
按新版模型回读；若源 deck 有其他保留页，可通过 `--allow-extra-slides` 显式比较已指定的新页面，
**不得借该标志漏掉用户未请求修改的源页**。

## 最小调用示例与边界

`examples/synthetic-interface/` 是显式合成的六页接口 fixture，含 source、deck model、
layout-only SVG 预览和**实际运行生成的** PPTX 回读 JSON。所有数值与该 fixture 内部记录绑定，
不是科学发现、官方案例、基础 Agent 对照或平台测评结果。示例的“native PPTX”只在运行时生成，
不违反本题对提交包不含二进制的限制。

```bash
python "$SKILL/scripts/check_deck.py" "$SKILL/examples/synthetic-interface/deck-model.json" \
  --out /app/work/example-check.json
python "$SKILL/scripts/make_deck.py" "$SKILL/examples/synthetic-interface/deck-model.json" \
  --out /app/work/example.pptx --report /app/work/example-build.json \
  --layout-preview /app/work/example-layout.svg
python "$SKILL/scripts/verify_deck.py" "$SKILL/examples/synthetic-interface/deck-model.json" \
  /app/work/example.pptx --out /app/work/example-verify.json
python "$SKILL/scripts/smoke_test.py" --work /app/work/smoke
```

Smoke tests 使用自建合成模板、静态/源图示例、原生表格与图像编辑、重复构建、错误回滚。
依据本机实际后端执行 Office 导出或报告不可用；只完成核心测试不能写成跨机器视觉验收。
适用范围和资源限制详见 [references/limitations.md](references/limitations.md) 及上述两份 schema。
