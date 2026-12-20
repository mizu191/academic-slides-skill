# SUBMISSION

## Challenge

- `ppt-6ad93034`（学术 PPT 生成与编辑）
- Skill 名称：`academic-slides`
- 安装位置：`/skills/weekly-skill`
- 公开仓库：https://github.com/mizu191/academic-slides-skill

## 交付内容

本目录同时作为 `SKILL_DIR` 与 `OUTPUTS_DIR`。核心文件：

- `SKILL.md`：唯一行为入口，frontmatter 仅含 name/description。
- `resources/run_pipeline.py`：完整交付主流水线。
- `resources/prepare_materials.py`：真实 PDF 文本、逐页图像、图表候选索引和哈希。
- `resources/init_case.py`：输入清单、契约底稿、日志与 partial 超时保护。
- `resources/crop_asset.py`：原图裁切与 provenance。
- `resources/build_deck.py`：PPTX 生成/编辑、原生表格、模板保留和 diff。
- `resources/verify_fidelity.py`：证据短引与所有页面/口播数字校验。
- `resources/render_verify.py`：真实 PDF/PNG 导出与渲染检查。
- `resources/assemble_result.py`：自动证据映射、递归 output_contract 和 result.json 组装。
- `resources/final_check.py`：PPTX 内容、备注、母版、契约和导出件终检。
- `resources/plan_schema.md`、`resources/examples/`：通用接口说明与示意数据。
- `README.md`、`VALIDATION.md`、`GITHUB_URL.txt`：用法、测试边界与仓库地址。

未提交缓存、虚拟环境、二进制、测试替身、正式案例或预提取答案。

## 运行方式

```bash
S=/skills/weekly-skill/resources
python3 $S/init_case.py /input/case.json /app/output
python3 $S/prepare_materials.py --case /input/case.json --work /app/work --log /app/output/run.log
# 根据真实材料生成完整 /app/work/plan.json；需要时裁切论文原图。
python3 $S/run_pipeline.py --case /input/case.json --plan /app/work/plan.json \
  --paper-text /app/work/paper.txt --output /app/output
```

支持重复 `--source` 引入真实数据表文本，支持 `--overrides` 补充案例专有契约语义。

## 本轮结构性更新

1. **端到端自动化**：一个 plan 驱动生成、校验、渲染、证据映射、契约镜像、版本、diff 和最终交付。
2. **上游材料工具化**：直接处理真实 PDF，逐页文本与页面图像可定位，图表候选和来源哈希进入 manifest。
3. **图像 provenance**：原图裁切记录源页、归一化/像素坐标与输入输出哈希，操作限定为 crop_only。
4. **交付结果自动派生**：不再依赖模型手工复制 evidence_map、rendering、versions 和 contract 字段。
5. **终检深入 PPTX**：逐页比对 plan/result 与实际 XML 文本、表格、图注和备注；模板 master/layout/theme 做字节比较。
6. **科学忠实扩展**：页面、图注、表格及口播中的所有数字均校验，覆盖负号、小样本量、千分位和科学计数法。
7. **诚实降级**：构建、证据、渲染、母版或契约失败均非零退出；保留可复核 partial，不伪造成功。

## 测试状态

最终连续三轮结果及逐项要求矩阵见 `VALIDATION.md`。本地没有 LibreOffice，正向 PDF→PNG 管线使用测试专用替身验证接线与页序；该替身不在提交包中，也不作为真实字体/版式验证。正式运行必须查看真实渲染 PNG。

## 环境与回滚

依赖 Python 3.9+、python-pptx、Pillow、LibreOffice 和 Poppler；Matplotlib 只用于本地测试。脚本使用 Skill 相对资源路径，不依赖当前工作目录中的项目文件。

有效历史基线：67.33 分版与 75 分版均已存档；本轮从 75 分版继续开发。GitHub 保留可回滚提交历史。
