# VALIDATION：要求核验与本地测试记录

## 1. 版本与基线

| 版本 | attempt | 有效得分 | 处置 |
|---|---|---|---|
| v1 | 172714 | 67.33 | 存档 |
| v2 | 172803 | 无（平台执行错误） | 不作为质量依据 |
| v3 | 172915 | 75 | 存档，本版基底 |
| v4 | 173298 | 68.67 | 退分版本，存档 `archive/v4-score6867`，不再使用 |

v4 引入"单一流水线 + 强制质量门 + 编辑任务要求全页 plan"，得分下降。本版回到 v3 的分阶段流程，只加入不改变评分口径的保险与省时工具。

## 2. 本版改动

| 改动 | 目的 | 失败时的表现 |
|---|---|---|
| `build_deck.py`：内容问题改为 warnings | 要点超限、缺 evidence、缺 claim、页数不符、缺图不再导致没有稿 | 仍生成完整 PPTX，返回 0，`manifest.json` 与输出列出每条 warning |
| `build_deck.py --case` | 按 case.json 与 `/input` 自动定位模板、起始稿、相对图片路径 | 模板/起始稿确实不存在仍非零退出，不改用自制模板 |
| `draft_result.py` | 从真实产物起草 result.json，自动证据映射、版本、渲染记录与递归契约镜像 | 映射不到的契约字段保持 null 并列入 uncertainty；无渲染时状态为 partial |
| `find_figures.py` | 在论文页面图上自动检测图表候选并裁切 | 纯文字页不产生候选；候选标 `needs_visual_confirmation` |
| `crop_asset.py` | 手工裁切并记录 provenance | 越界坐标拒绝 |
| SKILL.md 时间分配 | 先走通一遍可审计整稿再润色 | — |

## 3. 题目要求逐项核验

| 要求 | 实现与核验 |
|---|---|
| 运行前读 `/input/case.json` 与 `/input/task.md` | `init_case.py` 记录真实键树；SKILL 阶段 0 要求打印并确认约束 |
| `/app/output/result.json` 含正确 `case_id` | 初始化写 partial 底稿；`draft_result.py` 从 case 写入；`final_check.py` 比对 |
| 原 `output_contract` 全字段（含嵌套） | 草稿递归镜像；终检逐路径检查缺失 |
| 可编辑演示文件 | python-pptx 生成/编辑；终检校验 PPTX 包结构与页数 |
| 页级主张与结构 | 每页 title/claim/bullets/speaker_notes；claim 与要点写入正文占位符 |
| 页级证据映射 | evidence 自动汇总为 evidence_map，短引逐字核验并标 `verified` |
| 图表引用 | 原图裁切（自动候选或手工），label/caption/paper_page 进入 plan；provenance 记录来源页、坐标、哈希 |
| 讲稿备注 | 每页 speaker_notes 写入备注页 |
| 模板约束 | 只填内容；模板/起始稿缺失时失败而不替换 |
| 生成/编辑/局部修改 | 生成模式与编辑模式共用 page schema；编辑记录 old→new diff；单页稀疏编辑有回归 |
| 页数约束 | 生成页数与 `slide_count` 不符时告警；终检比对 case 页数 |
| 真实 PDF/PNG | `render_verify.py` 缺导出件非零；终检校验文件签名与数量 |
| 版本与变更记录 | `deck_v<n>.pptx`、`change_log`、`run.log` |
| 诚实状态 | 稿子/证据/渲染不完整时 `partial` 并写 limitations |

## 4. 本地回归

最终套件 **78 项断言**，连续三轮：

| 轮次 | 结果 |
|---|---|
| 1 | 78/78 |
| 2 | 78/78 |
| 3 | 78/78 |

覆盖：默认、模板、编辑、单页稀疏编辑、无占位符起始稿、原生表格、Unicode、坏 JSON、空 deck、缺模板、缺图、软性告警出稿、`--case` 自动定位、正确与伪造短引、错误数字、`draft_result` 嵌套契约与未知字段、不覆盖已有 result、无渲染时 partial、递归终检、PDF→PNG 页序、图表候选检测（文字页无候选、图表页命中、图注行索引、裁切 provenance）、手工裁切与越界拒绝。

## 5. 测试边界

- 本地 Windows 无 LibreOffice。正向 PDF→PNG 使用测试专用 `soffice` 替身，只验证编排、命名与终检接线，不代表真实字体与版式质量；正式运行必须查看真实 PNG。
- `find_figures.py` 的候选基于版面墨迹分析，在双栏、含表格或图片混排的真实论文上可能漏检或误检，因此要求看图确认后再使用。
- 测试中的论文、数字与图像均为合成 fixtures，不是正式案例结果或基准成绩。
- 测试替身、wheel 与 fixtures 位于 `localtest/`，不进入提交包。
