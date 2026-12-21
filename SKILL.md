---
name: academic-slides
description: 把一篇论文或科研材料做成可讲的学术汇报 PPT：提取研究问题/方法/结果/限制形成主线，规划页级主张与讲解顺序，按给定母版/布局生成或编辑可编辑演示稿（PPTX）并写讲稿备注，为每页保留论文定位（图/表/章节/数据）作为证据映射，导出 PDF/PNG 预览并检查溢出、字体、裁切。当任务要求生成学术演示文稿、按指令改写演示稿、插入论文图表、或在模板约束下导出渲染时使用。
---

# 学术汇报 PPT 生成与编辑（academic-slides）

把科研材料"翻译"成可讲、可查、可编辑的幻灯片。本 Skill 的核心不是把论文段落搬进页面，而是：**取舍与重排 + 页级主张 + 证据可追溯 + 模板不塌 + 导出可复核**。

## 1. 何时使用 / 完成标准

适用：给定一篇论文或研究材料（PDF 为主，可能附数据表、已有初稿、母版模板），要求产出学术汇报演示稿的场景——组会、开题/中期、答辩、评审、基金申请。

完成标准（缺一不可）：
1. **可编辑演示文件**：能打开、能播放、能编辑；页数、页序、每页叙事角色符合输入约束（听众/时长/页数）。
2. **页级证据映射**：每页内容都能定位到论文的图、表、章节或数据；数字、符号、图注与原文逐字一致，无编造、无按印象取整。
3. **渲染与版本记录**：源文件 + 导出件（PDF/PNG 预览）+ 模板/字体 + 修改记录齐备，他人可复核、可复跑。

不适用/边界：本 Skill 不负责论文精读综述、科研绘图算法本身、学术写作润色，也不开发 PPT 软件；不生成凭空捏造的曲线或"看起来像结果"的示意图——无数据来源的图一律用原图或明确标注为占位。

## 2. 输入约定（先读，再动手）

运行时原始输入固定为：
- `/input/case.json`：案例任务、材料路径、输入约束、`output_contract`（输出字段契约）。
- `/input/task.md`：题目总说明。
- 材料与工件（论文 PDF、母版模板 .pptx、起始演示稿 .pptx、数据表等）由案例提供，路径以 `case.json` 实际字段为准，**不要凭标签猜测内容**。

工作目录 `/app/work`；最终实际结果与可编辑工件写到 `/app/output`。

第一步必须**完整读取并打印 `case.json` 的结构**（键名树 + 关键值），据此确认下列各项（键名可能与示例不同，按语义定位）：
- `case_id`
- 论文/材料路径（常见键：`paper`, `material`, `materials`, `reference`, `input_file`；常见值：`/input/paper.pdf`）
- 母版模板路径（`template`, `master`, `layout_template`）
- 起始演示稿路径（`starting_deck`, `source_deck`, `existing_deck`，可能为空）
- 输入约束：`audience`（听众）、`minutes`/`duration`（时长）、`slide_count`/`page_count`/`max_slides`（页数）、`language`
- 输出契约：`output_contract` / `outputs` / `expected_outputs` / `result_schema`（**必须逐字段镜像到 result.json**）
- 任何"全源/不确定性"规则（`full_source`, `uncertainty` 等要求）

如果某个必需路径或契约字段缺失，记录下来并在 result.json 中如实标注 `uncertainty` / `limitations`，**不要补造**。

## 3. 硬性规则（每一条都针对常见翻车点）

1. **数字与符号逐字忠实**：幻灯片上出现的每个数字、单位、统计量、公式符号、引用编号，必须能从论文解析文本中逐字找到（允许仅合并连字符/换行）。禁止按印象取整、禁止"约等于"改写原文精确值、禁止用示例数字冒充结果。
2. **图不凭空生成**：论文有原图 → 从渲染 PDF 裁出原图（见流程 1）；论文有数据表且案例明确允许重绘 → 才可用脚本重绘并标注"重绘自 Table N"；否则用原图。任何情况下不放占位图替代真实结果图，确需占位要显式标注 `placeholder: true`。
3. **不破坏母版**：用 python-pptx 打开模板，只向 `slides` 添加/修改幻灯片内容（标题、正文、图片、备注），**不修改** `slide_layouts`、`slide_masters`、主题颜色/字体定义。起始稿模式下只改目标页，不改其他页与母版。
4. **一页一个主张**：每页 = 一个"页级主张"（该页的一句话结论）+ ≤5 条要点（每条 ≤90 字符，中文约 ≤45 字）+ 可选图/表。正文不整段粘贴。
5. **页数服从约束**：按 `slide_count` 规划；超限时必须合并/拆页到符合约束，不能为了塞内容违反页数。
6. **讲稿备注写全**：每页 `speaker_notes` 写"这句怎么讲 + 证据在哪"，让听众能跟上，也让复核者能对上来源。
7. **每一步可回退**：每轮生成都写版本号（`deck_v1.pptx`, `deck_v2.pptx` …）与 `change_log`，最终交付版固定命名为 `deck.pptx`，其余保留为历史版本。

## 4. 六阶段流程

时间分配：先用约一半预算走通一遍"plan → build → render → draft_result → final_check"得到可审计整稿，剩余时间用于看图修正版式与内容。不要在尚无 PPTX/PDF 时反复打磨文字。

### 阶段 0：读题与盘点（1–2 次模型请求）
- 先运行 `python3 <skill_dir>/resources/init_case.py /input/case.json /app/output`：生成 `case_inventory.json`（真实键名树与输入文件清单）、`run.log`，以及带全部契约字段的 **partial** `result.json` 超时保护底稿；随后必须用实际结果覆盖该底稿。
- 读 `/input/case.json`、`/input/task.md`，打印结构。
- 用 shell 列出 `/input` 与所有材料目录，确认论文/模板/起始稿真实存在、可读（`ls -la`、`file`）。
- 定下：听众、时长、页数、语言、输出契约字段、模板路径。
- **维护运行日志** `/app/output/run.log`：此后每一步的关键命令、输入输出路径、发现的告警/降级/失败都追加一行，供他人复跑与复核。开头记 `case_id`、材料路径、约束。

### 阶段 1：解析论文（工具为主，模型只做判断）
1. 提取全文文本：`pdftotext -layout /input/<paper>.pdf /app/work/paper.txt`（扫描件无文本时改用 OCR 工具，并记录 `ocr: true`）。
2. 逐页渲染：`pdftoppm -png -r 150 /input/<paper>.pdf /app/work/page`，得 `page-01.png …`。
3. 读 `paper.txt`，产出结构化摘记（可写在 `/app/work/notes.md`，不必进交付）：
   - 研究问题（research question）、方法（methods，压缩为步骤）、结果（results，含关键数字+其出处页码）、限制（limitations）。
   - 图清单：`Fig N — 图注原文 — 所在页 P`；表清单：`Table N — 表题 — 所在页 P`；章节结构。
   - **每个关键数字都记下出处**（第几页/第几节 + 原文短引），这是证据映射的原料。
4. 需要图时，从 `page-XX.png` 裁出该图区域。两种方式任选：
   - 自动候选：`python3 <skill_dir>/resources/find_figures.py --pages /app/work --out /app/work/figures`（目录为 `pdftoppm` 输出的 `page-*.png`；也可用 `--pdf /input/<paper>.pdf` 直接渲染）。脚本按版面墨迹找出图/表候选并裁切，输出 `figure_index.json`（页码、坐标、置信度、该页 Fig./Table 图注行）与每张裁切图的 `.provenance.json`。**候选只是"可能的图表区域"**，必须用读图工具查看裁切图，确认坐标轴/图例完整、未混入正文后再用；不合适就改用手工裁切。
   - 手工裁切：`python3 <skill_dir>/resources/crop_asset.py PAGE.png /app/output/figs/fig3.png --box X,Y,W,H --label 'Fig. 3' --source-pdf /input/<paper>.pdf --paper-page 5 --caption '原文图注'`，`X,Y,W,H` 为页面归一化坐标。需要更精细时用 `pdftoppm -r 300` 渲染该页再裁。
   两种方式都只裁切、不重绘，并记录来源页、坐标与哈希；若论文是位图、图内无矢量数据 → 只能引用原图，标注 `kind: original_raster`。

### 阶段 2：页级规划（写 plan.json，这是本 Skill 的关键中间产物）
按约束页数，把主线拆成页，每页定"角色 + 标题 + 主张 + 要点 + 图/表 + 讲稿 + 证据"。页序建议（可据案例调整，遵循"问题→方法→结果→限制→结论"主线）：
1 封面（题/作者/出处/日期场合）→ 2 背景与动机 → 3 研究问题与缺口 → 4 方法（1–2 页，压缩为步骤）→ 5..N-2 结果（每个关键结果单独成页，图/表先行，主张在后）→ N-1 限制 → N 结论/展望。参考文献页按需。

规划时自问（防"段落塞页"）：这页的一句话主张是什么？听众听完能带走什么？图 3 和图 4 谁先出现更顺？要点 ≤5 了吗？

**每页内容质量规范（逐页套用）**：
- `title`（短标签）与 `claim`（一句话主张）分开：title 是"这页讲什么"（≤12 字/词），claim 是"这页的结论"（一个完整陈述句，含关键数字或定性结论）。听众只看 title+claim 就能抓住这一页。
- `bullets` 是 claim 的**证据支撑**，不是并列的事实堆砌；每条要么给数字、要么给方法步骤、要么给对照，且能指回 `evidence`。
- `speaker_notes` 写成**可念出的完整口播**（目标语言），包含"先看什么（图/表/数字）→ 结论是什么 → 与前后页怎么衔接"，不是 bullet 的复述。
- 图注：幻灯片上的图注用论文原文图注或忠实缩写，`label`（Fig. N / Table N）必须与论文编号一致，图内标注不得与图注冲突。生成脚本会把 claim 与图注真正写入 PPTX，而非只写在 JSON。
- 表格页：`table.headers`/`table.rows` 必须是论文数据表的忠实转录，生成原生可编辑表格；表格页将结论放入 claim/caption，不再同时放 bullets 或图片，内容过多则拆页。
- 换受众（`audience`）：导师 → 突出方法严谨性与限制；评审 → 突出新颖性与证据强度；同行 → 突出技术细节与可比性；据此调整 claim 措辞与要点取舍，但**不改事实与数字**。

### 阶段 3：生成/编辑 deck（脚本 + 内联兜底）
- 首选：`python3 <skill_dir>/resources/build_deck.py /app/work/plan.json /app/output/deck.pptx --case /input/case.json`
  `<skill_dir>` 即本 SKILL.md 所在目录（通常 `/skills/weekly-skill`）；找不到脚本时，按本文件第 6 节的内联代码片段自行用 python-pptx 实现。加 `--case` 后脚本会按 case.json 与 `/input` 自动定位模板、起始稿和相对图片路径，并修正 plan 中的路径。
- 脚本打开模板（或起始稿），复用其 layout/placeholder 与主题，只填内容；**只有案例确实未提供模板/起始稿时**才用内置简洁学术风。模板或起始稿确实不存在时脚本非零退出，不得改用自制模板。
- **出稿优先**：要点过多/过长、某页缺 evidence、缺 claim、页数与 `slide_count` 不符、图片文件缺失等属于内容问题，脚本仍会生成完整 PPTX，返回 0，并把每一项写入 `manifest.json` 的 `warnings` 和命令输出。看到 warnings 必须逐条修正 plan 后重跑；缺图页在修正前不放图。不要因为 warnings 放弃已生成的稿子。
- 起始稿模式（编辑）契约：`plan.json` 只列需要修改或新增的页，页码可为递增且不重复的任意正整数（如只改第 3 页）；每页写**该页替换后的完整内容**。`slide_count` 始终指**最终总页数**，不是修改页数。脚本原子替换目标页的标题/正文/备注/图，**不删页内其它 shape、不改其它页、不改母版**；`manifest.json` 的 `diff` 数组逐字段记录 old→new（逐页 diff）。若目标页不存在，脚本按模板新增该页并记为 `new_slide`。
- 生成后立即把 `deck.pptx` 复制一份 `deck_v<n>.pptx` 备查，并把版本/变更追加 `change_log` 与 `run.log`。

### 阶段 4：渲染与校验（脚本）
1. 渲染 PDF：`python3 <skill_dir>/resources/render_verify.py /app/output/deck.pptx /app/output/render`
   （内部调用 LibreOffice `soffice --headless --convert-to pdf`，PDF 写到 `/app/output/deck.pdf`，再 `pdftoppm` 出 PNG。缺少任一真实导出件时脚本非零退出；随后应使用环境提供的 office-renderer/pdf-render-tool 修复，并记录失败原因，**不能把旧 PDF、空文件或截图占位当作成功**。）
2. 校验项：PDF 页数 == deck 页数；每页文本未丢失（PDF 文本 vs deck 文本）；字体是否可用（对比 PPTX 使用的字体与 `fc-list` 可用字体，缺失即告警）；图片是否被裁（估计文本框高度 vs 占位框高度，超限告警）。
3. 若发现溢出/缺字体/裁切：**减少要点或拆页**，改 `plan.json` 重跑阶段 3–4，直到通过或记录为已知问题。优先改内容，不靠缩小字号硬塞。

### 阶段 5：证据映射与 result.json
- 用阶段 1 的摘记生成 `evidence_map`：每页 → 论文图/表/章节/数据 + 原文短引 + 页号，并对每条短引做"原文子串校验"（可用 `python3 <skill_dir>/resources/verify_fidelity.py /app/work/paper.txt /app/work/plan.json` 辅助）。**每个关键数字都必须有出处短引**，凡 `verify_fidelity.py` 报未命中的数字/短引，一律回原文核对后再决定改页还是改短引。
- 写 `/app/output/result.json`，按以下顺序，**output_contract 镜像优先**：
  1. 先用脚本起草：`python3 <skill_dir>/resources/draft_result.py /input/case.json /app/work/plan.json /app/output --force`。它从 `manifest.json`、`render/render_manifest.json`、`fidelity_report.json`、`case_inventory.json` 和 `deck_v*.pptx` 自动生成 `pages`、`evidence_map`（含短引核验状态）、`rendering`、`versions`、`diff`、`sources`、`uncertainty`、`limitations`，并递归镜像 `output_contract`。映射不到的契约字段保持 null，并在 `uncertainty` 中列为"契约字段未能自动映射"。
  2. 打印 `case.json` 中 `output_contract` 的完整结构（键名树，含嵌套），逐字段核对草稿：自动映射的值是否语义正确；未能映射的字段按其定义用本 Skill 的真实产物补齐（路径、页结构、证据映射、渲染记录等）。不得为未知科学字段填占位值。
  3. 再核对本文件第 5 节的标准字段；若标准字段与契约字段同名，以契约的定义为准。修改 `change_log`、`uncertainty`、`limitations` 以反映真实情况；`status` 只在稿子、证据和渲染都真实完整时写 `success`。
  4. 保存后立即运行终检脚本，确认契约字段零缺失。

### 阶段 6：终检（提交前必做）
1. 运行终检脚本：`python3 <skill_dir>/resources/final_check.py /app/output/result.json /app/output /input/case.json`。有任一 fail 就定位并修复后重跑，直到全 pass 或把无法满足项写进 `limitations`。
2. `result.json` 是合法 JSON，含 `case_id`，且 `output_contract` 的每个字段（含嵌套）都有值。
3. 每页每个数字：回 `paper.txt` 用 grep 复核一遍，找不到逐字匹配的立即改回原文。
4. 图注、图表编号与论文一致；页数、页序符合约束。
5. 逐项对照六要素，缺一不可：**论文主线**（研究问题→方法→结果→限制→结论）、**页结构**（每页角色/标题/主张/要点）、**图表引用**（原图或重绘，编号与图注对齐）、**讲解逻辑**（页序顺、备注全）、**模板约束**（母版/字号/配色/页脚未破坏）、**导出渲染**（PDF/PNG 齐、无溢出缺字裁切）。任一要素缺失 → 回对应阶段补齐。
6. `/app/output` 下齐备：`deck.pptx`、`deck.pdf`、`render/page-*.png`、`result.json`、`figs/`、`manifest.json`、`render_manifest.json`、`fidelity_report.json`、`final_check.json`、`run.log`、版本与 `change_log`。
7. 有失败/不确定就写进 `status`（`success`/`partial`/`failed`）与 `uncertainty`，**不假装成功**。

## 5. 输出结构（result.json 标准字段）

`result.json` 必含：镜像 `output_contract` 全部字段 + 以下标准字段（字段名与题面三类输出对应：可编辑演示文件 / 页级证据映射 / 渲染与版本记录）。

```json
{
  "case_id": "来自 case.json",
  "status": "success | partial | failed",
  "deck": {"path": "deck.pptx", "pages": 12, "audience": "…", "minutes": 15, "title": "…", "language": "…"},
  "pages": [
    {
      "index": 1,
      "role": "title | motivation | gap | research_question | methods | results | discussion | limitations | conclusion | references",
      "title": "页标题",
      "claim": "该页一句话主张",
      "bullets": ["要点1", "要点2"],
      "figures": [{"label": "Fig. 3", "path": "figs/fig3.png", "kind": "original_crop | replotted | table", "caption": "图注原文", "paper_page": 5}],
      "speaker_notes": "讲稿：怎么讲 + 证据在哪"
    }
  ],
  "evidence_map": [
    {"page": 1, "claim": "…", "source_type": "section | figure | table | data", "source_ref": "Sec 3.2 / Fig. 3 / Table 1", "quote": "原文逐字短引", "paper_page": 5, "verified": true}
  ],
  "rendering": {
    "pdf": "deck.pdf",
    "previews": ["render/page-01.png"],
    "template": "…", "fonts_used": ["…"], "missing_fonts": [],
    "checks": [{"page": 1, "issue": "overflow | font | image_crop | none", "status": "ok | warn | fail", "detail": "…"}]
  },
  "versions": [{"file": "deck_v1.pptx", "note": "初稿", "status": "superseded"}, {"file": "deck.pptx", "note": "交付版", "status": "deliverable"}],
  "diff": [{"page": 2, "changes": [{"field": "title", "old": "旧标题", "new": "新标题"}]}],
  "change_log": [{"step": "…", "what": "…", "why": "…", "file": "…"}],
  "run_log": "run.log",
  "sources": ["/input/paper.pdf", "/input/template.pptx"],
  "uncertainty": ["不确定/无法判断处，逐条说明"],
  "limitations": ["本稿局限/缺失处，逐条说明"]
}
```

若 `output_contract` 对字段名/结构另有规定，**以其为准**，上面标准字段作为补充保留（不冲突即可）。`status` 取值建议与平台 `attempt_outcome_enum` 一致：`success | partial | failed | stuck`。

## 6. 脚本使用与内联兜底

资源脚本（与本 SKILL.md 同目录的 `resources/`）：
- `init_case.py`：读取真实 `case.json`，生成输入清单、`run.log` 与 partial 超时保护底稿；只用标准库。
- `find_figures.py`：在论文页面图上自动找图表候选并裁切，输出候选索引与 provenance；需 Pillow。
- `crop_asset.py`：按归一化坐标手工裁切原图并记录 provenance；需 Pillow。
- `build_deck.py`：读 `plan.json`，产出 `deck.pptx` + `manifest.json`（含编辑 diff 与 warnings）；`--case` 自动定位模板/起始稿/图片。依赖 `python-pptx`（`python3 -c "import pptx"` 检查，缺则 `pip install python-pptx`）。
- `render_verify.py`：`deck.pptx` → 同目录 `deck.pdf` + `render/page-*.png` + `render_manifest.json`；缺导出件返回非零。
- `verify_fidelity.py`：论文与可选数据表文本 vs `plan.json` 的逐字证据校验，覆盖标题/claim/要点/图注/表格，产出 `fidelity_report.json`。
- `draft_result.py`：由真实产物起草 `result.json`（自动证据映射与递归契约镜像），供作者复核补齐；只用标准库。
- `final_check.py`：递归契约镜像、PPTX/PDF/PNG 真实性、页数、证据覆盖与备注终检，产出 `final_check.json`。
- `plan_schema.md`：`plan.json` 与 `result.json` 的完整字段说明。

### 内联兜底（脚本缺失/失败时用 python-pptx 直接写）
```python
from pptx import Presentation
from pptx.util import Inches, Pt
# 打开模板以继承主题/布局（无模板则 Presentation() 后手动设 16:9）
prs = Presentation("/input/template.pptx")          # 有模板
# prs = Presentation(); prs.slide_width=Inches(13.333); prs.slide_height=Inches(7.5)  # 无模板
slide = prs.slides.add_slide(prs.slide_layouts[1])  # 1 = Title and Content（按模板实际布局选择）
# 填标题/正文/图片占位符，只改内容不改母版；备注用 slide.notes_slide.notes_text_frame.text
prs.save("/app/output/deck.pptx")
```
要点：`pip install python-pptx`（如缺）；图片用 `slide.shapes.add_picture(path, Inches(x), Inches(y), width=Inches(w))`；保持每页要点 ≤5；备注写全。

## 7. 异常处理（识别并处置，不假装成功）

| 情况 | 处置 |
|---|---|
| 论文为扫描件无文本层 | 用 OCR 工具；result.json 标注 `ocr: true` 且把低置信段落列入 `uncertainty` |
| 论文无图 / 图为位图无法取数 | 只引用原图，`kind: original_raster`；不重绘 |
| 模板槽位不足 | 用相近 layout 或手动文本框，`rendering.checks` 记录；不缩小字号硬塞 |
| 字体缺失 | `font-discovery`（fc-list）查可用字体，替换为同族可用字体并记录 |
| 页数超限 | 合并/拆页，重跑规划，不违反约束 |
| 导出/渲染失败 | 降级：soffice → latex-compiler → 浏览器自动化截图；记录降级与原因 |
| 数据/路径缺失 | result.json 标 `partial`/`failed` 并写 `limitations`，**不补造** |
| build 返回 0 但有 warnings | 稿已生成；逐条修正 plan（要点、证据、页数、图片）后重跑，不得忽略 |
| 契约字段未能自动映射 | 按字段定义用真实产物补齐；确实无法确定则保留 null 并写入 uncertainty |

## 8. 最小调用示例（示意，非正式案例结果）

输入 `case.json`（示意）：
```json
{"case_id":"demo-001","task":"12页、15分钟、面向导师的组会汇报","materials":{"paper":"/input/paper.pdf","template":"/input/template.pptx"},"constraints":{"audience":"导师","minutes":15,"slide_count":12,"language":"zh"},"output_contract":{"deck_path":"string","evidence_map":"list","render_record":"object"}}
```
流程：阶段 0 `init_case.py` 建输入清单、`run.log` 与 partial 底稿 → 阶段 1 `pdftotext`/`pdftoppm` 解析论文 → 阶段 2 写 `plan.json`（12 页）→ 阶段 3 `build_deck.py` 生成 `deck.pptx` → 阶段 4 `render_verify.py` 导出并校验 → 阶段 5 生成 `evidence_map` 与 `result.json`（镜像 `output_contract`）→ 阶段 6 `verify_fidelity.py` 数字逐字复核 + `final_check.py` 终检后交付。示意输出见 `resources/examples/example_result.json`（**标明为示例**）。
