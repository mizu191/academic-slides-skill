# VALIDATION：题目要求核验与本地测试边界

## 1. 基线选择

- 172714：有效分数 67.33，已存档。
- 172803：平台 evaluation_error，无有效内容分数，未作为质量回退依据。
- 172915：有效分数 75，高于旧基线；本轮从该版继续并另存 75 分快照。

## 2. 本轮结构性改动

| 层面 | 改动 | 防故障机理 |
|---|---|---|
| 执行架构 | 新增 `run_pipeline.py`，一个完整 plan 驱动全部交付步骤 | 固定顺序执行质量门，失败非零并保留 partial |
| 材料定位 | 新增 `prepare_materials.py` | 直接处理真实 PDF，保留逐页文本、页面图像、图表候选和 SHA-256 |
| 图像来源 | 新增 `crop_asset.py` | 只允许 crop_only，记录坐标、来源页与输入输出哈希 |
| 结果组装 | 新增 `assemble_result.py` | 从真实 manifest/report 派生 result，不再手工复制证据、渲染和版本字段 |
| 契约适配 | 递归 JSON Schema、常见别名与真实 overrides | 未知字段不编造；补齐后可重新验收 |
| PPT 内容 | claim/图注/表格/封面副题实际写入；严格图表结构校验 | 防止只写 JSON、缺图注、行列错位和封面内容丢失 |
| 科学忠实 | 校验页面、图注、表格和口播所有数字 | 覆盖负号、样本量、千分位和科学计数法，拦截未命中内容 |
| 整稿终检 | 直接解析 PPTX XML，比较 master/layout/theme 字节 | 防止内容未嵌入、备注丢失和母版被修改 |
| 可恢复性 | 自动 deck_vN、change_log、pipeline_report 和 run.log | 每轮可复跑、可定位失败步骤、可回滚 |

## 3. 题目要求逐项核验

| 题目要求 | 实现与核验 |
|---|---|
| 运行前读 `/input/case.json` 和 `/input/task.md` | `init_case` 记录真实键树；SKILL 明确要求同时读 task.md 与约束 |
| `/app/output/result.json` 含正确 case_id | 初始化即写 partial；组装器从输入重新写入；终检比较 case_id |
| 原 output_contract 全字段 | 递归镜像嵌套 Schema/对象；未知字段 unresolved；终检逐路径检查 |
| 可编辑演示文件 | 使用 python-pptx 生成/编辑；PPTX zip 与 presentation.xml 验证；原生表格与可编辑文本 |
| 页级结构与主张 | 每页 index/role/title/claim/bullets/notes；PPTX XML 反向核对实际文本 |
| 页级证据映射 | evidence 自动汇总为 evidence_map/page_audit；短引逐字匹配并标 verified |
| 图表引用与来源 | 图像存在性、编号、图注、kind、来源页前置校验；裁切 provenance 可复核 |
| 讲稿/备注 | 每页强制 speaker_notes；终检确认备注确实嵌入 PPTX |
| 模板约束 | 缺失模板非零；输出与输入 master/layout/theme 字节比较 |
| 生成/编辑/压缩/扩写/换语言 | 同一 page schema 支持整稿和编辑；编辑 diff 记录 old→new；单页稀疏编辑有独立回归 |
| 最终页数约束 | build 校验生成页数；终检比较 PPTX、result 与 case 页数 |
| 真实 PDF/PNG | PDF/PNG 文件签名、数量和连续页序检查；缺任一导出件非零 |
| 版本记录 | 每次流水线保存 deck_vN，最终 deck.pptx；change_log 记录命令、耗时和返回码 |
| 诚实 partial | 构建、证据、渲染、母版或契约失败均非零；限制/不确定性写入 result |
| 9 类通用脚本 | 全部为 UTF-8 文本，无正式案例答案、预提取分析或测试替身 |

## 4. 本地回归覆盖

最终测试套件共 **80 项断言**，包括：

1. 默认、模板、自定义无占位符起始稿和任意单页编辑。
2. claim、要点、图注、原生表格、讲稿与编辑 diff 的真实嵌入。
3. 图片纵横比保持、Unicode、坏 JSON、空 deck、页数/页码/备注/证据缺失。
4. 缺模板、缺起始稿、缺图片等路径必须失败。
5. 正确证据短引、额外数据来源、伪造短引、错误百分数、小样本量、负科学计数法。
6. 真实 PDF 文本提取、逐页文本/PNG、图表候选索引与哈希。
7. 合法原图裁切、provenance 和越界裁切拒绝。
8. 自动 result 组装、嵌套契约、未知字段 partial、真实 overrides 解除 unresolved。
9. 一键流水线完整成功、模板成功与母版字节保持。
10. 证据失败和渲染失败时返回非零、保留 PPTX/partial 和诊断。
11. 递归契约缺失检出、PPTX 内容/备注核验、真实 PDF/PNG 页序。

最终连续三轮完整回归结果：**80/80、80/80、80/80，全部通过**。

## 5. 明确测试边界

- 本地 Windows 环境无 LibreOffice。正向 PDF→PNG 使用测试专用 `soffice` 替身生成真实 PDF，再由真实 Poppler 转 PNG；只证明编排、命名、日志和终检接线，不证明 LibreOffice 字体、换行和版式质量。
- 测试替身、wheel、fixtures 和运行缓存在 `localtest/`，不进入 Skill 提交包。
- 脚本不能判断一条真实短引是否在语义上足以支撑复杂科学结论；这一步仍要求模型逐页审查 page_audit。
- OCR、扫描件识别与正式隐藏案例内容未在本地测试；遇到低置信内容必须标不确定。
- 所有本地科学文本与数字均为显式合成 fixtures，不是正式案例结果或基准成绩。
