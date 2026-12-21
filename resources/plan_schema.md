# plan.json 与 result.json 字段契约

本文件是 `build_deck.py` / `render_verify.py` / `verify_fidelity.py` 与模型之间约定的中间产物 schema。模型负责"理解与取舍"，脚本负责"确定性地渲染与校验"。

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
| `index` | int | 是 | 生成模式从 1 连续递增；编辑模式只列目标页，允许递增且不重复的任意正整数 |
| `role` | string | 是 | 叙事角色，取值见 SKILL.md 第 5 节 |
| `title` | string | 是 | 页标题（短） |
| `claim` | string | 是 | 一句话页级主张（讲稿骨架） |
| `bullets` | list[string] | 否 | 要点，≤5 条，每条 ≤90 字符 |
| `subtitle` | string | 否 | 封面/章节页副题 |
| `figure` | object | 否 | `{"path","caption","label","kind","paper_page","width_in","position"}`；`kind` ∈ `original_crop/replotted/table`；`position` ∈ `right/left/full` |
| `table` | object | 否 | `{"headers":[..],"rows":[[..]],"caption":"..","source":"Table N"}`；生成原生可编辑表格，表格页不得同时有 bullets 或 figure，过多则拆页 |
| `speaker_notes` | string | 是 | 讲稿，含证据定位 |
| `evidence` | list[object] | 是 | 见下，至少一条（封面可空） |

evidence 对象字段：

| 字段 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `type` | string | 是 | `section / figure / table / data` |
| `ref` | string | 是 | 定位，如 `Sec 3.2`、`Fig. 3`、`Table 1` |
| `quote` | string | 是 | 原文逐字短引（数字/论断的出处），供逐字校验 |
| `paper_page` | int | 是 | 论文页码（渲染 PDF 的物理页） |

约束：生成模式 `len(deck) == slide_count`；编辑模式 `slide_count` 等于修改后的最终总页数。模板/起始稿不存在时构建失败（可用 `--case` 自动定位）。要点超限、缺 evidence、页数不符、图片缺失属于内容问题：仍生成 PPTX，并在 `manifest.json` 的 `warnings` 中逐条列出，必须修正后重跑。`quote` 必须能在 `paper.txt` 或额外提供的数据表文本中逐字匹配（见 verify_fidelity.py）。

## 2. result.json（最终交付，模型产出）

必须"镜像 `case.json` 中 `output_contract` 的全部字段" + 标准字段。标准字段见 SKILL.md 第 5 节；字段含义：

- `deck`：可编辑演示文件的元信息（路径/页数/听众/时长/标题/语言）。
- `pages`：页级结构（角色/标题/主张/要点/图/讲稿）——对应题面"可编辑演示文件"的页级结构。
- `evidence_map`：页级证据映射——对应题面"页级证据映射"。
- `rendering` + `versions` + `change_log`：渲染与版本记录——对应题面"渲染与版本记录"。
- `diff`：编辑模式的逐页 diff（由 `build_deck.py` 的 `manifest.diff` 产出，old→new 逐字段）。
- `run_log`：运行日志路径（`/app/output/run.log`）。
- `sources`：事实来源文件清单；`uncertainty`/`limitations`：诚实声明不确定与局限。

`build_deck.py` 会输出 `manifest.json`（页清单 + 编辑模式 `diff` + 内容问题 `warnings`）。`draft_result.py` 读取 `manifest.json`、`render/render_manifest.json`、`fidelity_report.json` 与 `deck_v*.pptx`，自动起草 `pages`/`evidence_map`/`rendering`/`versions`/`diff`/`sources` 并递归镜像 `output_contract`；映射不到的契约字段保持 null 并列入 `uncertainty`，由作者用真实产物补齐。`final_check.py` 校验 result.json 契约镜像与产物完整性。

## 3. 示例（示意，非正式案例结果）

见 `resources/examples/example_plan.json` 与 `resources/examples/example_result.json`。
