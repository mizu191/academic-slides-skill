# academic-slides：端到端学术 PPT 生成与编辑 Skill

面向 Playground challenge `ppt-6ad93034`，也可用于支持本地 Skill 的 Agent。目标是把真实论文/科研材料转成**可编辑、证据可追溯、模板约束可验证、导出件完整**的学术演示稿。

## 这版解决的核心问题

不再要求 Agent 手工拼接 result.json 或凭记忆补齐日志。科学判断与确定性交付分离：

- **模型**：阅读全文、组织叙事、决定页级 claim、选择证据和图像、撰写口播。
- **工具**：PDF 定位、原图裁切、PPTX 生成、数字/短引校验、渲染、版本与 diff、契约镜像、整稿终检。
- **失败语义**：科学忠实、渲染、母版或契约任一硬门失败均返回非零，并保留诚实的 partial 结果。

## 标准用法

```bash
S=/skills/weekly-skill/resources

python3 $S/init_case.py /input/case.json /app/output
python3 $S/prepare_materials.py --case /input/case.json --work /app/work --log /app/output/run.log

# 模型根据真实材料编写 /app/work/plan.json；需要论文图时运行 crop_asset.py。
python3 $S/run_pipeline.py \
  --case /input/case.json --plan /app/work/plan.json \
  --paper-text /app/work/paper.txt --output /app/output
```

可选参数：

- `--source PATH`：把论文之外的真实数据表文本纳入数字/短引检索，可重复。
- `--overrides PATH`：为案例专有 output_contract 字段提供真实产物的语义映射。

## 资源

| 文件 | 作用 |
|---|---|
| `SKILL.md` | 触发条件、科学规则、完整工作流与完成标准 |
| `resources/prepare_materials.py` | 从真实 PDF 提取全文/逐页文本、渲染页面、建立图表候选索引与 SHA-256 |
| `resources/init_case.py` | 输入盘点、契约底稿、partial 超时保护与运行日志 |
| `resources/crop_asset.py` | 只裁切真实页面图像，记录源页、坐标、像素尺寸与哈希 |
| `resources/build_deck.py` | 校验 plan，生成/编辑 PPTX，保留母版，支持原生表格与逐页 diff |
| `resources/verify_fidelity.py` | 校验证据短引及页面、图注、表格、讲稿中的所有数字 |
| `resources/render_verify.py` | 真实 PPTX→PDF→PNG，页数/文本/字体/溢出检查与连续命名 |
| `resources/assemble_result.py` | 从实际产物自动组装 result.json、evidence_map、quality_metrics 和 page_audit |
| `resources/final_check.py` | PPTX XML 内容/备注核验、master/layout/theme 字节比较、递归契约与导出件终检 |
| `resources/run_pipeline.py` | 编排全部质量门、版本检查点、日志和 honest partial |
| `resources/plan_schema.md` | 输入 plan 与标准结果字段 |
| `resources/examples/` | 通用接口示例，不是正式案例答案 |

## plan 的关键约束

- 完整流水线要求 plan 描述**最终稿全部页面**，包括编辑任务中的未修改页。
- 每页有 title、claim、speaker_notes；非封面/目录/参考文献页有至少一条 evidence。
- 每页至多 5 条要点，每条至多 90 字符；title 是短标签，claim 是完整结论。
- evidence 包含 `type`、`ref`、至少 4 字符的原文 `quote` 和正整数 `paper_page`。
- 声明的模板、起始稿和图片必须真实存在；缺失即失败，不静默降级。
- 表格使用原生可编辑表格；图像保持纵横比完整放入，避免占位符裁切。
- 编辑模式保留起始稿并记录目标字段 old→new；单独运行 build_deck 支持稀疏单页编辑。

## 自动契约映射

组装器支持嵌套 JSON Schema、对象映射和常见字段别名，包括 deck/presentation/pptx、pages/slides、evidence、rendering/render_record、previews、versions、diff、changes、logs、sources、status 等。

未知字段不会被编造：

1. 初次组装保留 null，写入 `contract_unresolved`，状态为 partial。
2. 在 overrides JSON 中提供真实值或真实产物路径。
3. 重跑组装器/流水线；已解决路径会从 unresolved 中移除，其余仍保留。

示例：

```json
{"delivery": {"custom_audit_file": "page_audit.json"}}
```

## 输出

`/app/output` 至少包含：

```text
deck.pptx
deck.pdf
deck_v1.pptx
render/page-01.png ...
result.json
page_audit.json
case_inventory.json
manifest.json
fidelity_report.json
render/render_manifest.json
final_check.json
pipeline_report.json
change_log.json
run.log
figs/*.png
figs/*.provenance.json
```

result.json 同时保留案例原 output_contract 与标准字段。页级审计记录每页 claim、证据核验状态、图像来源和讲稿覆盖；quality metrics 提供页数、证据、数字失败、图表和渲染告警计数。

## 环境依赖

- Python 3.9+
- python-pptx
- Pillow
- Matplotlib（仅本地测试 fixtures 需要）
- LibreOffice `soffice`：真实 PPTX→PDF
- Poppler `pdftotext` / `pdftoppm`：论文解析、PDF 页数与 PNG 渲染

本地 Windows 测试通过 wheel 提取目录提供 python-pptx/Pillow 等依赖。Harbor 运行环境应预装或用其已有工具满足上述依赖。

## 验证边界

本地测试覆盖默认/模板/自定义占位符/起始稿编辑、稀疏单页编辑、Unicode、缺图/缺模板/缺备注/坏 JSON、证据造假、小样本量和科学计数法、真实 PDF 材料准备、裁切溯源、契约 overrides、端到端成功与失败、PDF→PNG 页序和递归终检。

本地没有 LibreOffice，正向 PPTX→PDF 测试使用**测试专用 soffice 替身**，只证明流水线、日志、页序和终检接线正确，不证明真实 LibreOffice 的字体与版式质量。正式运行仍必须查看真实 PNG。测试替身不进入提交资源包。

公开仓库：https://github.com/mizu191/academic-slides-skill
