# academic-slides：学术汇报 PPT 生成与编辑 Skill

把一篇论文或科研材料组织成**结构清楚、证据可追溯、可编辑、符合模板**的学术汇报演示稿。本 Skill 面向可加载 Skill 的 Agent（Harness），也可由人按流程手工执行。

## 1. 它解决什么

科研人员高频场景：把同一份材料"翻译"成组会/开题/答辩/评审/基金汇报。常见翻车点被逐条反制：

| 常见失败 | 本 Skill 的规则 |
|---|---|
| 把摘要/段落整段塞进页面 | 一页一个主张，要点 ≤5、每条 ≤90 字符 |
| 关键数字抄错或按印象取整 | 数字逐字忠实 + `verify_fidelity.py` 逐字校验 |
| 图表放占位图或凭空生成 | 原图优先裁取，重绘仅限有数据表且明确允许 |
| 模板字体/配色/母版被覆盖 | 只填内容，不改母版/布局/主题 |
| 导出后溢出/缺字体/裁切 | `render_verify.py` 导出并逐项检查 |
| 多轮后说不清交付版 | 版本化命名 + `change_log`，交付版固定 `deck.pptx` |

## 2. 组成与依赖

```
SKILL.md                      Skill 本体（触发条件/硬性规则/六阶段流程/异常处理）
README.md                     本文件
SUBMISSION.md                 提交说明（好任务/好作品/好效果）
GITHUB_URL.txt                GitHub 公开链接
resources/
  init_case.py                读取 case.json -> 输入清单 + run.log + partial 超时保护底稿
  build_deck.py               读 plan.json -> 生成/编辑 deck.pptx + manifest.json（编辑模式含逐页 diff）
  render_verify.py            deck.pptx -> 同目录 deck.pdf + 逐页 PNG + render_manifest.json
  verify_fidelity.py          论文/数据表文本 vs plan.json 的逐字证据校验
  final_check.py              递归契约镜像 + PPTX/PDF/PNG 真实性 + 页数/证据/备注终检
  plan_schema.md              plan.json / result.json 字段契约
  examples/                   最小调用示例（示意，非正式案例结果）
```

依赖：Python 3.9+、`python-pptx`（本地实测 1.0.2）；渲染需 LibreOffice（`soffice`）与 Poppler（`pdftoppm`/`pdftotext`）。运行环境通常已提供这些工具；缺少 python-pptx 时执行 `python3 -m pip install python-pptx`。所有输入均来自案例文件，不依赖作者个人目录或手工操作。声明的模板、起始稿或图片不存在时会明确失败，不会静默换成自制模板或忽略缺图。

## 3. 使用方法（以 Agent 为例）

1. `python3 /skills/weekly-skill/resources/init_case.py /input/case.json /app/output`，读取真实案例结构并建立 partial 超时保护底稿、输入清单和运行日志。
2. 读 `/input/case.json`（案例任务、材料路径、听众/时长/页数、`output_contract`）与 `/input/task.md`。
3. 解析论文：`pdftotext -layout paper.pdf paper.txt`；`pdftoppm -png -r 150 paper.pdf page`。
4. 写 `plan.json`（页级：角色/标题/主张/要点/图/讲稿/证据）；生成模式页数等于约束页数，编辑模式只列目标页且 `slide_count` 为最终总页数。
5. `python3 /skills/weekly-skill/resources/build_deck.py plan.json /app/output/deck.pptx`。
6. `python3 /skills/weekly-skill/resources/render_verify.py /app/output/deck.pptx /app/output/render`。
7. `python3 /skills/weekly-skill/resources/verify_fidelity.py paper.txt plan.json`（有数据表文本可追加其路径）。
8. 用实际产物生成 `/app/output/result.json`（镜像 `output_contract` 全字段 + 标准字段），数字逐字复核。
9. `python3 /skills/weekly-skill/resources/final_check.py /app/output/result.json /app/output /input/case.json`，全 pass 后交付；无法满足时保留 partial 并写清限制。

## 4. 输入 / 输出

- 输入：论文 PDF（必）、母版/布局模板 .pptx（可选）、起始演示稿 .pptx（可选，进入编辑模式）、数据表（可选）、约束（听众/时长/页数/语言）、输出契约。
- 输出（`/app/output`）：`deck.pptx`（可编辑，claim/图注/原生表格均实际写入）、`deck.pdf` + `render/page-01.png` 等逐页预览、`figs/`（裁取的图）、`case_inventory.json`、`manifest.json`（含编辑模式逐页 diff）、`render_manifest.json`、`fidelity_report.json`、`final_check.json`、`result.json`、`run.log`、版本与 `change_log`。

## 5. 适用场景与边界

适用：从论文/材料生成新稿、按指令改写既有稿、插入论文图表、模板约束下的导出渲染，页数可被约束（约 6–30 页）。
不适用：论文精读综述、科研绘图算法本身、学术写作润色、PPT 软件开发；无数据来源时不做重绘/占位替代真实结果。

## 6. 限制与已知问题

- 溢出检查是启发式（估算文本框高度），不替代对 PNG 预览的人工/多模态核对。
- 扫描件需 OCR，且低置信段落应列入 `uncertainty`。
- 模板的 layout 名称不标准时按启发式映射，必要时用相近 layout 并记录。
- 重绘图表只支持"有数据表且明确允许"的情形；位图原图只能引用。

## 7. 自查清单（提交/交付前）

1. `result.json` 是合法 JSON，含 `case_id`，`output_contract` 每个字段都有值。
2. 每页每个数字都能在 `paper.txt` 逐字找到。
3. 图注/图表编号与论文一致；页数、页序符合约束。
4. `/app/output` 齐备：deck.pptx、deck.pdf、preview PNG、result.json、figs/、版本与记录。
5. 失败/不确定如实写入 `status`/`uncertainty`/`limitations`，不假装成功。
