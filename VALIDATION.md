# 本地验证与题目要求核验

本文件记录提交前可复核的本地检查范围。测试使用合成夹具，不是组织方正式案例，也不代表平台评分。未把任何预制正式答案纳入 Skill。

## 本地测试

连续运行三轮完整回归，112 项断言全部通过。覆盖：

- 无模板生成、真实母版生成、批量编辑、仅修改第 2 页且保持邻页不变、无占位符自定义起始稿的局部编辑。
- 页数与页码约束、要点上限、claim/备注/证据缺失拦截。
- 缺模板、缺起始稿、缺图片、坏 JSON、空 deck 的非零失败与错误记录。
- claim、要点、图注写入 PPTX；Unicode/特殊符号；原生可编辑表格内容。
- 编辑 diff 的 old→new 记录。
- 正确与伪造 quote、正确与错误 claim 数字的双向检出。
- 嵌套 output_contract 的完整镜像与缺项检出。
- partial 初始化、输入清单、运行日志和重复初始化不覆盖既有结果。
- 无 soffice 时明确失败；测试专用渲染替身下的真实多页 PDF→逐页 PNG 管线、输出位置、连续零填充文件名与最终终检。

本地没有 LibreOffice，因此正向管线使用测试专用 soffice 替身，只验证 PDF/PNG 生成与检查流程，**不证明 LibreOffice 实际导出的字体、裁切和版式质量**。正式运行仍必须使用真实 office-renderer，并查看逐页预览。脚本中的文本溢出检查也是启发式，需结合 PNG 复核。

## 题目要求对照

| 要求 | 实现与检查 |
|---|---|
| 可编辑演示稿、固定页数/页序、叙事角色、备注 | build_deck 预检页数/页码；生成原生 PPTX、表格和备注；final_check 对照 case 约束与实际 PPTX 页数 |
| 数字、图注、编号、引用与材料一致 | verify_fidelity 检查证据短引和所有可见数字；原图/忠实表格约束；失败须回原文修正 |
| 论文主线、页结构、图表、讲解逻辑、模板、导出六要素 | plan.json 页角色与 claim；讲稿口播规范；母版不改；render_verify 与逐页 PNG；SKILL.md 阶段 6 六要素清单 |
| 源文件、逐页 diff、日志、版本记录 | case_inventory、manifest.diff、run.log、deck_vN、change_log、result.json |
| output_contract 全字段与 case_id | init_case 建立字段底稿；final_check 递归检查嵌套字段并比对 case_id |
| 真实 PDF/PNG 预览 | render_verify 缺件非零；final_check 验证 PDF/PNG 文件签名、逐页数量与 PPTX 页数一致 |
| 材料缺失、失败、不确定分别说明 | 严格缺件错误；partial 底稿；uncertainty/limitations 分开记录；禁止假成功 |
| 模板槽位、缺图、位图、字体、页数、导出异常 | 前置校验、layout 映射、原图规则、fc-list 告警、页数拦截、渲染非零与日志 |
| 最小示例、适用边界、依赖与已知问题 | resources/examples、README、plan_schema；所有示例均标注为示意 |

## 提交包检查

仅提交 UTF-8 文本资源；不含 PDF/PPTX、缓存、符号链接、账号凭据或 API Key。`SKILL.md` 具有 name/description YAML frontmatter。GitHub 地址见 `GITHUB_URL.txt`。
