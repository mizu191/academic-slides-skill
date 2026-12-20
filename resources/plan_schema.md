# plan.json 与 result.json 字段契约

本文件是 `run_pipeline.py` / `build_deck.py` / `verify_fidelity.py` 与模型之间约定的中间产物 schema。模型负责理解与取舍，脚本负责确定性生成、证据审计、结果组装和终检。

## 1. plan.json（模型产出，脚本消费）

顶层字段：

| 字段 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `output_dir` | string | 是 | 最终产物目录，通常 `/app/output` |
| `template_pptx` | string|null | 否 | 母版/布局模板 .pptx 绝对路径；无则 `null` 用内置风格 |
| `starting_deck_pptx` | string|null | 否 | 需改写的起始演示稿路径；有则进入"编辑模式" |
| `title` | string | 是 | 演示稿总标题 |
| `audience` | string | 是 | 听众（导师/评审/同行…） |
| `minutes` | number | 否 | 预计时长（分钟） |
| `slide_count` | number | 是 | 最终总页数（与案例约束一致）；编辑模式不是修改页数 |
| `language` | string | 是 | 成稿语言，如 `zh` / `en` |
| `deck` | list[page] | 是 | 每页定义，见下 |

page 对象字段：

| 字段 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `index` | int | 是 | 完整流水线生成/编辑均列出最终全部页，从 1 连续递增；`build_deck.py` 单独稀疏编辑时允许递增不重复的任意正整数 |
| `role` | string | 是 | `title/motivation/gap/research_question/methods/results/discussion/limitations/conclusion/references` 等叙事角色 |
| `title` | string | 是 | 页标题（短） |
| `claim` | string | 是 | 一句话页级主张（讲稿骨架） |
| `bullets` | list[string] | 否 | 要点，≤5 条，每条 ≤90 字符 |
| `subtitle` | string | 否 | 封面/章节页副题 |
| `figure` | object | 否 | `{"path","caption","label","kind","paper_page","width_in","position"}`；`kind` ∈ `original_crop/original_raster/replotted/table`；`position` ∈ `right/left/full`；编号、图注、来源页必填 |
| `table` | object | 否 | `{"headers":[..],"rows":[[..]],"caption":"..","source":"Table N"}`；生成原生可编辑表格，表格页不得同时有 bullets 或 figure，过多则拆页 |
| `speaker_notes` | string | 是 | 讲稿，含证据定位 |
| `evidence` | list[object] | 是 | 见下，至少一条（封面可空） |

evidence 对象字段：

| 字段 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `type` | string | 是 | `section / figure / table / data / equation / supplement` |
| `ref` | string | 是 | 定位，如 `Sec 3.2`、`Fig. 3`、`Table 1` |
| `quote` | string | 是 | 原文逐字短引，至少 4 字符，供逐字校验 |
| `paper_page` | int | 是 | 论文页码（渲染 PDF 的物理页） |

约束：生成模式 `len(deck) == slide_count`；编辑模式 `slide_count` 等于修改后的最终总页数。声明的模板/起始稿/图片必须真实存在；非封面等导航页必须有证据、讲稿与 claim。`quote` 必须能在 `paper.txt` 或额外提供的数据表文本中逐字匹配（见 verify_fidelity.py）。

## 2. result.json（最终交付，assemble_result.py 自动产出）

必须镜像 `case.json` 中 `output_contract` 的全部字段并补充标准字段，字段清单见 SKILL.md 第 4 节；字段含义：

- `deck`：可编辑演示文件的元信息（路径/页数/听众/时长/标题/语言）。
- `pages`：页级结构（角色/标题/主张/要点/图/讲稿）——对应题面"可编辑演示文件"的页级结构。
- `evidence_map`：页级证据映射——对应题面"页级证据映射"。
- `rendering` + `versions` + `change_log`：渲染与版本记录——对应题面"渲染与版本记录"。
- `diff`：编辑模式的逐页 diff（由 `build_deck.py` 的 `manifest.diff` 产出，old→new 逐字段）。
- `run_log`：运行日志路径（`/app/output/run.log`）。
- `sources`：事实来源文件清单；`uncertainty`/`limitations`：诚实声明不确定与局限。

`build_deck.py` 输出 `manifest.json`（页清单与编辑 diff）；`render_verify.py` 输出 `render_manifest.json`；`verify_fidelity.py` 输出逐页证据和数字报告。`assemble_result.py` 从这些真实产物自动派生 `pages`、`evidence_map`、`rendering`、`versions`、`diff`、`change_log`、`quality_metrics`、`page_audit` 与标准字段，并递归镜像 output_contract。案例专有字段通过真实 `--overrides` JSON 补充，未知字段不编造。`final_check.py` 再直接核验 PPTX XML 内容/备注、母版字节、PDF/PNG 和契约完整性。

## 3. 示例（示意，非正式案例结果）

见 `resources/examples/example_plan.json` 与 `resources/examples/example_result.json`。
