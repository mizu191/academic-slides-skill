# SUBMISSION

## Challenge

- `ppt-6ad93034`（学术 PPT 生成与编辑）
- Skill 名称：`academic-slides`
- 安装位置：`/skills/weekly-skill`
- 公开仓库：https://github.com/mizu191/academic-slides-skill

## 交付内容

本目录同时作为 `SKILL_DIR` 与 `OUTPUTS_DIR`，全部为 UTF-8 文本：

- `SKILL.md`：唯一行为入口，frontmatter 仅含 name/description。
- `resources/build_deck.py`：PPTX 生成/编辑、原生表格、模板保留、编辑 diff；`--case` 自动定位输入，内容问题告警不丢稿。
- `resources/find_figures.py`、`resources/crop_asset.py`：论文原图候选检测与手工裁切，均只裁切并记录 provenance。
- `resources/render_verify.py`：真实 PDF/PNG 导出与渲染检查。
- `resources/verify_fidelity.py`：证据短引与可见数字逐字校验。
- `resources/init_case.py`：输入清单、partial 超时保护与日志。
- `resources/draft_result.py`：由真实产物起草 result.json，自动证据映射与递归 output_contract。
- `resources/final_check.py`：递归契约、PPTX/PDF/PNG、页数、证据与备注终检。
- `resources/plan_schema.md`、`resources/examples/`：接口说明与示意数据（非正式案例答案）。
- `README.md`、`VALIDATION.md`、`GITHUB_URL.txt`。

不含缓存、二进制、测试替身、正式案例或预提取答案。

## 运行方式

```bash
S=/skills/weekly-skill/resources
python3 $S/init_case.py /input/case.json /app/output
python3 $S/build_deck.py /app/work/plan.json /app/output/deck.pptx --case /input/case.json
python3 $S/render_verify.py /app/output/deck.pptx /app/output/render
python3 $S/verify_fidelity.py /app/work/paper.txt /app/work/plan.json /app/output/fidelity_report.json
python3 $S/draft_result.py /input/case.json /app/work/plan.json /app/output --force
python3 $S/final_check.py /app/output/result.json /app/output /input/case.json
```

依赖 Python 3.9+、python-pptx、Pillow、LibreOffice 与 Poppler。脚本使用 Skill 相对资源路径。

## 版本说明

- 有效得分基线：67.33（v1 存档）→ 75（v3 存档）。v4 的"单一流水线 + 强制质量门"得 68.67，为退分版本，已存档不再使用。
- 本版以 75 分版为基底，只加入降低失败率和节省 Agent 工作量的改动：
  1. 内容问题（要点超限、缺证据、页数不符、缺图）不再导致无稿，改为出稿并列出 warnings。
  2. `--case` 自动定位模板/起始稿/相对图片路径。
  3. `draft_result.py` 自动起草 result.json，减少契约字段遗漏。
  4. `find_figures.py` 自动检测图表候选并裁切，附 provenance，需看图确认。
- 本地回归与边界见 `VALIDATION.md`。
