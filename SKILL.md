---
name: academic-slides
description: 将论文或科研材料制成可编辑、可讲、证据可追溯且符合给定母版的学术 PPT。支持整稿生成与局部改写、原图裁切、忠实表格、逐页讲稿、页级证据映射、PDF/PNG 渲染、版本 diff 和 output_contract 自动交付。任务涉及学术演示稿生成、编辑、图表插入、模板约束或导出检查时触发。
---

# Academic Slides：证据约束的学术演示流水线

本 Skill 把科研内容组织成可讲的幻灯片，同时保证**每个数字有出处、每张图可定位、每页有主张和讲稿、母版不被破坏、导出件真实存在**。模型负责论文理解与取舍；脚本负责材料定位、PPTX 生成、证据审计、渲染、版本记录和结构化交付。

## 1. 适用与完成条件

适用于组会、开题、中期、答辩、评审和基金汇报：从论文 PDF/研究材料生成整稿，或按指令压缩、扩写、换语言、换受众并编辑给定起始稿。

只有同时满足以下条件才可标记 `success`：

1. 最终 PPTX 可打开、可编辑，页数与案例约束一致；每页标题、claim、要点、图表和 speaker notes 与 plan 一致。
2. 所有可见关键数字、符号、图注、引用编号均能在给定论文或数据材料中逐字定位；未通过忠实校验的数字不得留在成功稿。
3. 每页有叙事角色与证据映射；图像为真实原图裁切或案例允许的数据重绘，不用占位图冒充结果。
4. 输入模板的 master/layout/theme 保持不变；有真实 `deck.pdf` 和与 PPTX 同页数的逐页 PNG。
5. `result.json` 含正确 `case_id`、原 `output_contract` 全部字段，以及证据、渲染、版本、diff、日志、不确定性和限制记录。

本 Skill 不代替论文综述、科研绘图算法或语言润色。材料不足时交付 `partial`，明确缺什么，不编造。

## 2. 标准运行流程

设 `S=/skills/weekly-skill/resources`。所有科学内容必须读取 `/input` 真实文件，不根据文件名或领域标签猜测。

### A. 初始化与材料定位

```bash
python3 $S/init_case.py /input/case.json /app/output
python3 $S/prepare_materials.py --case /input/case.json --work /app/work --log /app/output/run.log
```

读取并打印 `/input/case.json` 与 `/app/output/case_inventory.json`，确认：案例任务、`case_id`、听众、时长、最终页数、语言、模板/起始稿、`output_contract` 及 full-source/uncertainty 规则。

`prepare_materials.py` 生成：

- `/app/work/paper.txt`：全部真实 PDF 的合并文本；
- `/app/work/paper_pages/page_NNN.txt`：逐页文本；
- `/app/work/sources/`：单篇文本与逐页 PNG；
- `/app/work/materials_manifest.json`：PDF 哈希、页码映射、图/表候选行与错误。

扫描件无文本层时改用环境 OCR，并把低置信内容写入 uncertainty。不要凭 OCR 猜测模糊数字。

### B. 只写一个完整 plan.json

完整字段见 `resources/plan_schema.md`。每页基本结构：

```json
{
  "index": 2,
  "role": "results",
  "title": "短标签",
  "claim": "这一页有证据支撑的完整结论",
  "bullets": ["支撑结论的数字或对照", "第二条必要证据"],
  "figure": {"path": "/app/output/figs/fig3.png", "label": "Fig. 3", "caption": "忠实图注", "kind": "original_crop", "paper_page": 5, "position": "right"},
  "speaker_notes": "可念出的口播：先看什么，结论是什么，如何衔接下一页。",
  "evidence": [{"type": "figure", "ref": "Fig. 3", "quote": "原文逐字短引", "paper_page": 5}]
}
```

页级规则：

- 每页必须有 `title`、`claim`、`speaker_notes`；除封面、目录和参考文献外必须有至少一条 evidence。
- 一页只承担一个叙事功能；正文最多 5 条要点，每条最多 90 字符。`title` 是短标签，`claim` 是结论，二者不可互相替代。
- 讲稿是能直接念出的完整表达，不是要点复述；包含观察顺序、结论和衔接。
- 页序围绕“背景/缺口 → 问题 → 方法 → 结果 → 限制 → 结论”组织。重要结果优先单独成页，方法只保留理解结果所需步骤。
- 听众决定取舍：导师重视方法与限制，评审重视创新与证据强度，同行重视技术细节与可比性。语言可改，事实和数字不可改。
- 表格页使用 `table.headers` 与 `table.rows` 忠实转录，生成原生可编辑表格；表格页不再同时放 bullets 或图片，内容过多则拆页。

**整稿生成**：plan 包含全部最终页，页码从 1 连续递增，`slide_count` 等于最终页数。

**编辑/改写成稿**：完整流水线中的 plan 也必须描述最终稿的每一页。未修改页保留原事实与内容并补全页级审计；目标页按指令替换。`build_deck.py` 单独使用时支持只列目标页的稀疏编辑，但稀疏结果不能直接通过整稿终检。脚本只改指定内容并记录 old→new diff，不改母版和其他未指定内容。

### C. 原图裁切（仅在使用论文图时）

从 materials manifest 找到真实页面 PNG，查看后确定归一化裁切框：

```bash
python3 $S/crop_asset.py PAGE.png /app/output/figs/fig3.png \
  --box 0.08,0.12,0.84,0.62 --label 'Fig. 3' \
  --source-pdf /input/paper.pdf --paper-page 5 --caption '原文图注'
```

只裁切，不重绘、不涂改、不生成曲线。工具保存 `.provenance.json`，记录源页哈希、归一化与像素坐标、输出哈希和 `crop_only` 操作。位图无法取数不等于可以凭印象重绘。

### D. 一条命令完成交付

```bash
python3 $S/run_pipeline.py \
  --case /input/case.json --plan /app/work/plan.json \
  --paper-text /app/work/paper.txt --output /app/output \
  --source /app/work/data_table.txt
```

`--source` 可重复，用于论文之外的真实数据表文本；没有就省略。流水线依次执行：

1. `init_case`：保留 partial 超时保护、输入清单和日志。
2. `build_deck`：校验模板/图片/页数/页码/备注/证据，生成 PPTX 并保存 `deck_vN.pptx` 检查点。
3. `verify_fidelity`：检查标题、claim、要点、图注、表格和证据短引的逐字来源。
4. `render_verify`：生成同目录 `deck.pdf` 与连续排序的逐页 PNG，检查文本、字体和溢出。
5. `assemble_result`：自动派生 pages、evidence_map、rendering、versions、diff、quality_metrics、page_audit 和 result.json。
6. `final_check`：直接读取 PPTX XML 对照每页内容与备注，比较 master/layout/theme，并递归检查契约与真实 PDF/PNG。

任何硬质量门失败，流水线返回非零并将状态降为 `partial`；不得把返回非零的运行描述为成功。

### E. 案例专有契约字段

组装器自动映射常见字段（deck/pptx/pdf、pages/slides、evidence、rendering、versions、changes、logs、sources、status 等）。若输出 `contract_unresolved`，只在 `/app/work/contract_overrides.json` 中填入**由真实产物得到的案例专有语义**，然后追加：

```bash
python3 $S/run_pipeline.py ... --overrides /app/work/contract_overrides.json
```

不得为了让检查通过而给未知科学字段填占位值。无法确定的字段保留 null、partial 和 uncertainty。

## 3. 导出后必须做的科学/版式复核

1. 查看每张 `render/page-XX.png`，确认无文本溢出、遮挡、图片裁切、乱码和字号异常。启发式检查不能替代看图。
2. 对照 `page_audit.json`：每页 claim 是否就是页面结论，图注与编号是否匹配，证据是否真正支撑该页而非只与主题相关。
3. 对照 `fidelity_report.json`：quote/number failure 必须为 0。未命中时回原文修正页面或短引，不能删除检查报告。
4. 对照 `final_check.json`：成功交付前全部检查必须通过。若修改 plan，重跑整条流水线；版本与 diff 会自动保留。
5. 科学限制写入对应幻灯片；制作限制、缺失材料和渲染失败写入 result 的 `limitations`。不确定的 OCR、契约语义和渲染告警写入 `uncertainty`。

在 900 秒预算内，先完成可审计整稿再润色。计划阶段优先在 500 秒内跑第一次完整流水线，给渲染与修复保留时间；不要在尚无 PDF/PNG 时反复微调文字。

## 4. 输出清单

成功运行后 `/app/output` 至少包含：

- `deck.pptx`、`deck.pdf`、`render/page-01.png` 等逐页预览；
- `result.json`、`page_audit.json`、`case_inventory.json`；
- `manifest.json`、`fidelity_report.json`、`render_manifest.json`、`final_check.json`、`pipeline_report.json`；
- `deck_vN.pptx`、`change_log.json`、`run.log`；
- 使用原图时的 `figs/*.png` 与 `figs/*.provenance.json`。

`result.json` 的标准字段包括 `case_id`、`status`、`deck`、`pages`、`evidence_map`、`rendering`、`versions`、`diff`、`change_log`、`run_log`、`sources`、`uncertainty`、`limitations`、`quality_metrics` 和 `artifacts`。案例 `output_contract` 始终优先。

## 5. 异常处置

| 情况 | 处置 |
|---|---|
| PDF 无文本层/OCR 模糊 | 使用 OCR；模糊内容标不确定，不猜数字 |
| 模板、起始稿或声明图片缺失 | 流水线失败；报告真实路径，不换成自制模板或忽略图片 |
| 图为位图无法取数 | 引用原图并标 original_crop/original_raster；不凭印象重绘 |
| 页数/页码/要点数不符 | 修改 plan 后重跑；不靠缩小字号或漏页规避 |
| 模板槽位不足 | 当页文本框兜底并检查预览；不改母版 |
| 字体缺失/文本溢出/图片裁切 | 改内容、拆页或调整槽位后重渲染；记录仍存在的告警 |
| 证据或数字未命中 | 回原文核对；无法核实时删除该内容或标 partial |
| 契约字段无法映射 | 使用真实产物 overrides；仍无法确定则 partial |
| 导出失败 | 使用环境真实 office/pdf 渲染工具修复；旧文件和空文件不算导出件 |

## 6. 资源与最小示例

资源均为通用文本工具，不含正式案例答案：初始化、材料准备、原图裁切、PPTX 构建、忠实校验、渲染、结果组装、终检和主流水线。依赖 Python 3.9+、python-pptx、Pillow、LibreOffice 与 Poppler；路径、版本、参数和已知限制见 `README.md`。

`resources/examples/example_case.json`、`example_plan.json`、`example_result.json` 为**示意接口示例**，不是正式案例结果。最简实际调用即第 2 节 A→B→D；有论文原图时加入 C。
