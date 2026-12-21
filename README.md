# academic-slides：学术汇报 PPT 生成与编辑 Skill

把一篇论文或科研材料组织成**结构清楚、证据可追溯、可编辑、符合模板**的学术汇报演示稿。面向可加载 Skill 的 Agent（Harness），也可由人按流程手工执行。Playground challenge `ppt-6ad93034`。

## 1. 它解决什么

科研人员高频场景：把同一份材料"翻译"成组会/开题/答辩/评审/基金汇报。常见翻车点逐条反制：

| 常见失败 | 本 Skill 的规则 |
|---|---|
| 把摘要/段落整段塞进页面 | 一页一个主张，要点 ≤5、每条 ≤90 字符 |
| 关键数字抄错或按印象取整 | 数字逐字忠实 + `verify_fidelity.py` 逐字校验 |
| 图表放占位图或凭空生成 | 原图优先裁取（自动候选或手工裁切，均带 provenance），重绘仅限有数据表且明确允许 |
| 模板字体/配色/母版被覆盖 | 只填内容，不改母版/布局/主题 |
| 导出后溢出/缺字体/裁切 | `render_verify.py` 导出并逐项检查，再看图确认 |
| 一个字段不合规就没有稿 | 内容问题只告警不丢稿，`manifest.json` 列出 warnings 供修正 |
| result.json 漏填契约字段 | `draft_result.py` 自动起草并递归镜像 `output_contract`，`final_check.py` 终检 |
| 多轮后说不清交付版 | 版本化命名 + `change_log`，交付版固定 `deck.pptx` |

## 2. 标准流程

```bash
S=/skills/weekly-skill/resources
python3 $S/init_case.py /input/case.json /app/output            # 输入清单、日志、partial 底稿
pdftotext -layout /input/<paper>.pdf /app/work/paper.txt
pdftoppm -png -r 150 /input/<paper>.pdf /app/work/page          # page-01.png ...
python3 $S/find_figures.py --pages /app/work --out /app/work/figures   # 可选：图表候选
# 模型阅读论文，写 /app/work/plan.json（页级 title/claim/bullets/figure/evidence/speaker_notes）
python3 $S/build_deck.py /app/work/plan.json /app/output/deck.pptx --case /input/case.json
python3 $S/render_verify.py /app/output/deck.pptx /app/output/render
python3 $S/verify_fidelity.py /app/work/paper.txt /app/work/plan.json /app/output/fidelity_report.json
python3 $S/draft_result.py /input/case.json /app/work/plan.json /app/output --force
python3 $S/final_check.py /app/output/result.json /app/output /input/case.json
```

`find_figures.py` 的候选必须查看裁切图确认后再使用；精细裁切用 `crop_asset.py --box X,Y,W,H`。完整规则见 `SKILL.md`，字段定义见 `resources/plan_schema.md`。

## 3. 资源

| 文件 | 作用 | 依赖 |
|---|---|---|
| `SKILL.md` | 触发条件、硬性规则、六阶段流程、输出字段、异常处置 | — |
| `resources/init_case.py` | 输入盘点、partial 超时保护、运行日志 | 标准库 |
| `resources/find_figures.py` | 页面图上自动检测图表候选并裁切，输出索引与 provenance | Pillow、Poppler |
| `resources/crop_asset.py` | 手工裁切原图并记录来源页/坐标/哈希 | Pillow |
| `resources/build_deck.py` | 校验 plan，生成/编辑 PPTX，原生表格，模板保留，diff 与 warnings | python-pptx |
| `resources/render_verify.py` | PPTX→PDF→PNG，页数/文本/字体/溢出检查 | LibreOffice、Poppler |
| `resources/verify_fidelity.py` | 证据短引与可见数字逐字核验 | 标准库 |
| `resources/draft_result.py` | 自动起草 result.json（证据映射、版本、契约镜像） | 标准库 |
| `resources/final_check.py` | 递归契约、PPTX/PDF/PNG、页数、证据与备注终检 | 标准库 |
| `resources/plan_schema.md` | plan.json 与 result.json 字段说明 | — |
| `resources/examples/` | 通用接口示例（非正式案例答案） | — |

## 4. 输出

`/app/output` 下：`deck.pptx`、`deck_v*.pptx`、`deck.pdf`、`render/page-01.png`…、`figs/`（含 `.provenance.json`）、`result.json`、`manifest.json`、`render/render_manifest.json`、`fidelity_report.json`、`final_check.json`、`case_inventory.json`、`run.log`。

`result.json` = 案例 `output_contract` 全部字段 + 标准字段（`case_id`、`status`、`deck`、`pages`、`evidence_map`、`rendering`、`versions`、`diff`、`change_log`、`run_log`、`sources`、`uncertainty`、`limitations`）。

## 5. 验证边界

本地回归覆盖默认/模板/编辑/单页编辑/自定义占位符、原生表格、Unicode、坏 JSON、空 deck、缺模板、缺图、软性告警、`--case` 自动定位、忠实校验、result 起草、递归终检、图表候选检测与裁切溯源，结果见 `VALIDATION.md`。

本地 Windows 无 LibreOffice：正向 PDF→PNG 使用测试专用替身验证接线与页序，不代表真实字体与版式质量；正式运行必须查看真实 PNG。测试替身与 fixtures 不在提交包内。

公开仓库：https://github.com/mizu191/academic-slides-skill
