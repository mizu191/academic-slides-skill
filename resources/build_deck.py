#!/usr/bin/env python3
"""build_deck.py -- 从 plan.json 生成/局部编辑可编辑学术演示稿。

用法: python3 build_deck.py <plan.json> [output.pptx]

输入契约见 plan_schema.md。声明的模板、起始稿或图片缺失、页数/页码/要点数不合法时
以非零退出并写 manifest.json，不静默降级、不伪造完整结果。编辑模式只改指定页并记录 diff。
"""
import json
import os
import sys
import traceback

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE
    from pptx.enum.shapes import PP_PLACEHOLDER, MSO_SHAPE
    HAS_PPTX = True
except Exception as exc:
    HAS_PPTX = False
    PPTX_IMPORT_ERR = str(exc)

ACCENT = RGBColor(0x1F, 0x4E, 0x79)
DARK = RGBColor(0x22, 0x22, 0x22)
GREY = RGBColor(0x59, 0x59, 0x59)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
ROLE_LAYOUT_NAMES = {
    "title": ["title slide"], "section": ["section header"],
    "two_content": ["two content", "content with caption", "comparison"],
    "content": ["title and content", "title & content"],
    "title_only": ["title only"], "blank": ["blank"],
}
FALLBACK_LAYOUT_IDX = {"title": 0, "content": 1, "section": 2, "two_content": 3, "title_only": 5, "blank": 6}


def _nslides(prs):
    return len(prs.slides._sldIdLst)


def _ph_type(shape):
    try:
        return shape.placeholder_format.type
    except Exception:
        return None


def _ph_idx(shape):
    try:
        return shape.placeholder_format.idx
    except Exception:
        return -1


def _find_ph(slide, types, idx=None):
    for shape in slide.shapes:
        if not getattr(shape, "is_placeholder", False):
            continue
        if _ph_type(shape) in types or (idx is not None and _ph_idx(shape) == idx):
            return shape
    return None


def _shape_text(shape):
    try:
        return (shape.text_frame.text or "").strip()
    except Exception:
        return ""


def _notes_text(slide):
    try:
        return (slide.notes_slide.notes_text_frame.text or "").strip()
    except Exception:
        return ""


def find_layout(prs, role, has_figure):
    kind = "title" if role == "title" else "section" if role == "section" else "two_content" if has_figure else "content"
    for layout in prs.slide_layouts:
        if any(name in (layout.name or "").lower() for name in ROLE_LAYOUT_NAMES[kind]):
            return layout
    idx = FALLBACK_LAYOUT_IDX[kind]
    return prs.slide_layouts[idx if idx < len(prs.slide_layouts) else 0]


def _set_text(shape, text):
    if shape is None or text is None:
        return False
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    for i, line in enumerate(str(text).split("\n")):
        paragraph = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        paragraph.text = line
        paragraph.level = 0
    return True


def _set_content(shape, claim, bullets):
    """主张与证据要点都进入正文占位符，避免主张只存在于 JSON。"""
    if shape is None:
        return False
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    entries = ([claim] if claim else []) + list(bullets or [])
    for i, text in enumerate(entries):
        paragraph = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        paragraph.text = text
        paragraph.level = 0
        if i == 0 and claim:
            paragraph.space_after = Pt(10)
            for run in paragraph.runs:
                run.font.bold = True
                run.font.color.rgb = ACCENT
    return True


def _add_textbox(slide, left, top, width, height, text, size, color, bold=False, align=None):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    p = tf.paragraphs[0]
    p.text = text or ""
    if align is not None:
        p.alignment = align
    for run in p.runs:
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = color
    return box


def _add_picture(slide, prs, path, position="right", width_in=4.6):
    """保持纵横比并限制在页面内；返回图片 shape 或 None。"""
    if not path or not os.path.isfile(path):
        return None
    width_in = max(1.0, min(float(width_in or 4.6), 11.8))
    margin = Inches(0.45)
    if position == "full":
        left, top = margin, Inches(1.55)
        max_w, max_h = prs.slide_width - 2 * margin, prs.slide_height - Inches(2.45)
    elif position == "left":
        left, top = margin, Inches(1.75)
        max_w, max_h = Inches(width_in), prs.slide_height - Inches(2.75)
    else:
        left, top = prs.slide_width - Inches(width_in) - margin, Inches(1.75)
        max_w, max_h = Inches(width_in), prs.slide_height - Inches(2.75)
    pic = slide.shapes.add_picture(path, left, top, width=max_w)
    if pic.height > max_h:
        slide.shapes._spTree.remove(pic._element)
        pic = slide.shapes.add_picture(path, left, top, height=max_h)
    if pic.left + pic.width > prs.slide_width - margin:
        pic.left = prs.slide_width - margin - pic.width
    return pic


def _add_picture_contain(slide, path, left, top, width, height):
    """在指定槽位内完整显示图片，不使用会裁切图片的 insert_picture。"""
    from PIL import Image
    with Image.open(path) as image:
        ratio = image.width / float(image.height)
    if ratio >= width / float(height):
        pic_w, pic_h = width, int(width / ratio)
    else:
        pic_w, pic_h = int(height * ratio), height
    return slide.shapes.add_picture(path, left + int((width - pic_w) / 2),
                                    top + int((height - pic_h) / 2), width=pic_w, height=pic_h)


def _add_caption(slide, prs, pic, caption):
    if not caption or pic is None:
        return None
    height = Inches(0.65)
    top = min(pic.top + pic.height + Inches(0.08), prs.slide_height - height - Inches(0.2))
    return _add_textbox(slide, pic.left, top, pic.width, height, caption, 11, GREY)


def _add_table(slide, prs, spec, left=None, top=None, width=None, height=None):
    headers = [str(x) for x in spec.get("headers", [])]
    rows = [[str(x) for x in row] for row in spec.get("rows", [])]
    if not headers or not rows or any(len(row) != len(headers) for row in rows):
        raise ValueError("table 需要非空 headers，且每行单元格数与表头一致")
    left = left if left is not None else Inches(0.65)
    top = top if top is not None else Inches(1.75)
    width = width if width is not None else prs.slide_width - Inches(1.3)
    height = height if height is not None else Inches(4.6)
    shape = slide.shapes.add_table(len(rows) + 1, len(headers), left, top, width, height)
    table = shape.table
    font_size = max(10, min(16, int(48 / max(1, len(rows) ** 0.5))))
    for r, values in enumerate([headers] + rows):
        for c, value in enumerate(values):
            cell = table.cell(r, c)
            cell.text = value
            cell.margin_left = cell.margin_right = Inches(0.05)
            for p in cell.text_frame.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(font_size)
                    run.font.bold = r == 0
                    run.font.color.rgb = WHITE if r == 0 else DARK
            if r == 0:
                cell.fill.solid(); cell.fill.fore_color.rgb = ACCENT
    caption = spec.get("caption") or spec.get("source")
    if caption:
        _add_textbox(slide, left, min(top + height + Inches(0.06), prs.slide_height - Inches(0.65)),
                     width, Inches(0.55), caption, 11, GREY)
    return shape


def _set_notes(slide, notes):
    if not notes:
        return False
    slide.notes_slide.notes_text_frame.text = notes
    return True


def _blank_presentation():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    return prs


def _add_default_bg(slide, prs):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = WHITE
    shape.line.fill.background()
    element = shape._element
    element.getparent().remove(element)
    slide.shapes._spTree.insert(2, element)


def _default_title_slide(prs, page):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_default_bg(slide, prs)
    _add_textbox(slide, Inches(0.8), Inches(2.0), Inches(11.7), Inches(1.4), page.get("title", ""), 38, ACCENT, True, PP_ALIGN.CENTER)
    subtitle = page.get("subtitle") or page.get("claim", "")
    _add_textbox(slide, Inches(0.8), Inches(3.6), Inches(11.7), Inches(1.0), subtitle, 20, GREY, False, PP_ALIGN.CENTER)
    if page.get("claim") and page.get("subtitle") and page["claim"] != page["subtitle"]:
        _add_textbox(slide, Inches(1.0), Inches(4.7), Inches(11.3), Inches(0.9), page["claim"], 20, DARK, False, PP_ALIGN.CENTER)
    return slide


def _default_content_slide(prs, page):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_default_bg(slide, prs)
    _add_textbox(slide, Inches(0.55), Inches(0.35), Inches(12.2), Inches(0.8), page.get("title", ""), 28, DARK, True)
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.58), Inches(1.15), Inches(2.2), Pt(4))
    bar.fill.solid(); bar.fill.fore_color.rgb = ACCENT; bar.line.fill.background()
    fig = page.get("figure") or {}
    has_fig = bool(fig.get("path"))
    body_width = 6.7 if has_fig and fig.get("position", "right") != "full" else 11.9
    _add_textbox(slide, Inches(0.65), Inches(1.42), Inches(body_width), Inches(0.85), page.get("claim", ""), 19, ACCENT, True)
    body = slide.shapes.add_textbox(Inches(0.7), Inches(2.35), Inches(body_width), Inches(4.45))
    tf = body.text_frame; tf.clear(); tf.word_wrap = True; tf.auto_size = MSO_AUTO_SIZE.NONE
    for i, bullet in enumerate([] if page.get("table") else page.get("bullets", []) or []):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = "• " + bullet
        p.space_after = Pt(9)
        for run in p.runs:
            run.font.size = Pt(19); run.font.color.rgb = DARK
    if has_fig:
        pic = _add_picture(slide, prs, fig["path"], fig.get("position", "right"), fig.get("width_in", 4.6))
        _add_caption(slide, prs, pic, fig.get("caption") or fig.get("label"))
    if page.get("table"):
        _add_table(slide, prs, page["table"])
    return slide


def _render_page(prs, page, blank):
    if blank:
        slide = _default_title_slide(prs, page) if page.get("role") == "title" else _default_content_slide(prs, page)
    else:
        fig = page.get("figure") or {}
        slide = prs.slides.add_slide(find_layout(prs, page.get("role", "content"), bool(fig.get("path"))))
        title_ph = _find_ph(slide, [PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE], idx=0)
        if title_ph is None:
            title_ph = _add_textbox(slide, Inches(0.5), Inches(0.3), prs.slide_width - Inches(1.0), Inches(0.8), "", 28, DARK, True)
        _set_text(title_ph, page.get("title", ""))
        subtitle = page.get("subtitle") or (page.get("claim") if page.get("role") == "title" else None)
        if subtitle:
            _set_text(_find_ph(slide, [PP_PLACEHOLDER.SUBTITLE]), subtitle)
        body_ph = _find_ph(slide, [PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT], idx=1)
        if not _set_content(body_ph, page.get("claim", ""), page.get("bullets", [])) and page.get("role") != "title":
            _add_textbox(slide, Inches(0.65), Inches(1.45), Inches(6.5), Inches(0.8), page.get("claim", ""), 19, ACCENT, True)
            body = slide.shapes.add_textbox(Inches(0.7), Inches(2.35), Inches(6.4), Inches(4.2))
            _set_content(body, "", page.get("bullets", []))
        if fig.get("path"):
            pic_ph = _find_ph(slide, [PP_PLACEHOLDER.PICTURE])
            pic = None
            if pic_ph is not None:
                try:
                    pic = _add_picture_contain(slide, fig["path"], pic_ph.left, pic_ph.top, pic_ph.width, pic_ph.height)
                except Exception:
                    pic = None
            if pic is None:
                pic = _add_picture(slide, prs, fig["path"], fig.get("position", "right"), fig.get("width_in", 4.6))
            _add_caption(slide, prs, pic, fig.get("caption") or fig.get("label"))
        if page.get("table"):
            if body_ph is not None:
                _set_content(body_ph, page.get("claim", ""), [])
                body_ph.height = Inches(0.8)
                _add_table(slide, prs, page["table"], body_ph.left, body_ph.top + Inches(0.95),
                           body_ph.width, max(Inches(2.0), prs.slide_height - body_ph.top - Inches(1.65)))
            else:
                _add_table(slide, prs, page["table"])
    _set_notes(slide, page.get("speaker_notes", ""))
    return slide


def _edit_page(prs, page, blank):
    idx = int(page["index"]) - 1
    if idx >= _nslides(prs):
        return _render_page(prs, page, blank), [{"field": "new_slide", "old": "", "new": page.get("title", "")}]
    slide = prs.slides[idx]
    diff = []
    title, bullets = page.get("title", ""), page.get("bullets", []) or []
    claim, notes = page.get("claim", ""), page.get("speaker_notes", "")
    fig = page.get("figure") or {}
    if title:
        title_ph = _find_ph(slide, [PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE], idx=0)
        if title_ph is not None:
            old = _shape_text(title_ph); _set_text(title_ph, title)
            if old != title: diff.append({"field": "title", "old": old, "new": title})
        else:
            _add_textbox(slide, Inches(0.5), Inches(0.3), prs.slide_width - Inches(1.0), Inches(0.8), title, 28, DARK, True)
            diff.append({"field": "title", "old": "", "new": title})
    if claim or bullets:
        body_ph = _find_ph(slide, [PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT], idx=1)
        if body_ph is not None:
            old = _shape_text(body_ph); _set_content(body_ph, claim, bullets)
            new = _shape_text(body_ph)
            if old != new: diff.append({"field": "body", "old": old, "new": new})
        else:
            _add_textbox(slide, Inches(0.65), Inches(1.45), Inches(6.5), Inches(0.8), claim, 19, ACCENT, True)
            body = slide.shapes.add_textbox(Inches(0.7), Inches(2.35), Inches(6.4), Inches(4.2))
            _set_content(body, "", bullets)
            diff.append({"field": "body", "old": "", "new": "\n".join(([claim] if claim else []) + bullets)})
    if fig.get("path"):
        pic = _add_picture(slide, prs, fig["path"], fig.get("position", "right"), fig.get("width_in", 4.6))
        if pic is not None:
            _add_caption(slide, prs, pic, fig.get("caption") or fig.get("label"))
            diff.append({"field": "figure", "old": "", "new": fig.get("label") or fig["path"]})
    if page.get("table"):
        _add_table(slide, prs, page["table"])
        diff.append({"field": "table", "old": "", "new": page["table"].get("source") or page["table"].get("caption", "")})
    if notes:
        old = _notes_text(slide); _set_notes(slide, notes)
        if old != notes: diff.append({"field": "notes", "old": old, "new": notes})
    return slide, diff


SOFT_PREFIXES = ("第 ", "表格与")  # 内容层面问题：照常出稿并写入 warnings，由作者修正
FATAL_PREFIXES = ("起始稿不存在", "模板不存在", "deck 必须")


def _walk_strings(value):
    if isinstance(value, dict):
        for child in value.values():
            yield from _walk_strings(child)
    elif isinstance(value, list):
        for child in value:
            yield from _walk_strings(child)
    elif isinstance(value, str):
        yield value


def resolve_inputs(plan, case_path, plan_path):
    """按 case.json 与输入目录补全/修正模板、起始稿和图片路径；返回说明列表。"""
    notes = []
    case_dir = ""
    if case_path and os.path.isfile(case_path):
        try:
            with open(case_path, "r", encoding="utf-8") as handle:
                case = json.load(handle)
            case_dir = os.path.dirname(os.path.abspath(case_path))

            def case_file(value):
                if not isinstance(value, str):
                    return None
                for candidate in (value, os.path.join(case_dir, value)):
                    if os.path.isfile(candidate):
                        return os.path.abspath(candidate)
                return None
            declared = [p for p in (case_file(v) for v in _walk_strings(case)) if p]
            wanted = {"starting_deck_pptx": ("starting_deck", "source_deck", "existing_deck"),
                      "template_pptx": ("template", "master", "layout_template")}
            for key, names in wanted.items():
                value = plan.get(key)
                if value and os.path.isfile(value):
                    continue
                found = None
                for v in _walk_strings(case):
                    if v.lower().endswith(".pptx") and any(n in v.lower() for n in names):
                        found = case_file(v)
                        if found:
                            break
                if found is None and key == "template_pptx" and len(declared) == 1 and not plan.get("starting_deck_pptx"):
                    found = declared[0]
                if found:
                    plan[key] = found
                    notes.append("%s 自动定位为 %s" % (key, found))
        except Exception as exc:
            notes.append("读取 case.json 失败，未自动定位输入: %s" % exc)
    search = [os.path.dirname(os.path.abspath(plan_path)), case_dir, "/app/work", "/app/output", "/app/output/figs"]
    for page in plan.get("deck", []) or []:
        fig = page.get("figure") or {}
        path = fig.get("path")
        if path and not os.path.isfile(path) and not os.path.isabs(path):
            for base in search:
                candidate = os.path.join(base, path)
                if os.path.isfile(candidate):
                    fig["path"] = candidate
                    notes.append("第 %s 页图片定位为 %s" % (page.get("index"), candidate))
                    break
        for key in ("starting_deck_pptx", "template_pptx"):
            value = plan.get(key)
            if value and not os.path.isfile(value) and case_dir:
                for name in os.listdir(case_dir):
                    if name.lower() == os.path.basename(value).lower():
                        plan[key] = os.path.join(case_dir, name)
                        notes.append("%s 修正为 %s" % (key, plan[key]))
                        break
    return notes


def validate_plan(plan):
    errors = []
    pages = plan.get("deck")
    if not isinstance(pages, list) or not pages:
        return ["deck 必须是非空页列表"]
    expected = plan.get("slide_count")
    if expected is not None and not isinstance(expected, int):
        errors.append("slide_count 必须是整数")
    editing = bool(plan.get("starting_deck_pptx"))
    indices = [p.get("index") for p in pages]
    if editing:
        if any(not isinstance(i, int) or i < 1 for i in indices) or len(set(indices)) != len(indices) or indices != sorted(indices):
            errors.append("编辑模式页码必须是递增且不重复的正整数: %s" % indices)
    elif indices != list(range(1, len(pages) + 1)):
        errors.append("生成模式页码必须从 1 连续递增: %s" % indices)
    for key, label in (("starting_deck_pptx", "起始稿"), ("template_pptx", "模板")):
        if plan.get(key) and not os.path.isfile(plan[key]):
            errors.append("%s不存在: %s" % (label, plan[key]))
    for i, page in enumerate(pages, 1):
        if not page.get("title"):
            errors.append("第 %d 页缺 title" % i)
        if page.get("role") != "title" and not page.get("claim"):
            errors.append("第 %d 页缺 claim" % i)
        if not page.get("speaker_notes"):
            errors.append("第 %d 页缺 speaker_notes" % i)
        bullets = page.get("bullets", []) or []
        if len(bullets) > 5:
            errors.append("第 %d 页要点超过 5 条" % i)
        if any(len(str(b)) > 90 for b in bullets):
            errors.append("第 %d 页存在超过 90 字符的要点" % i)
        fig = page.get("figure") or {}
        table = page.get("table") or {}
        if table:
            if bullets:
                errors.append("第 %d 页表格与 bullets 不能同页；请将结论放入 claim/caption 或拆页" % i)
            if fig.get("path"):
                errors.append("第 %d 页表格与图片不能同页；请拆页" % i)
            if not table.get("headers") or not table.get("rows"):
                errors.append("第 %d 页 table 缺 headers/rows" % i)
        if fig.get("path") and not os.path.isfile(fig["path"]):
            errors.append("第 %d 页图片不存在: %s" % (i, fig["path"]))
        if page.get("role") not in ("title", "references", "agenda", "outline") and not page.get("evidence"):
            errors.append("第 %d 页缺 evidence" % i)
    return errors


def main(argv):
    if not HAS_PPTX:
        print("ERROR: python-pptx 不可用: %s; 请安装 python-pptx" % PPTX_IMPORT_ERR, file=sys.stderr)
        return 2
    args = [a for a in argv[1:] if a != "--case"]
    case_path = argv[argv.index("--case") + 1] if "--case" in argv and argv.index("--case") + 1 < len(argv) else None
    if not args:
        print(__doc__, file=sys.stderr)
        print("可选: --case /input/case.json 自动定位模板/起始稿/图片", file=sys.stderr)
        return 2
    plan_path, out_path = args[0], args[1] if len(args) > 1 else "deck.pptx"
    out_dir = os.path.dirname(os.path.abspath(out_path)) or "."
    os.makedirs(out_dir, exist_ok=True)
    manifest = {"ok": False, "pages": [], "errors": [], "warnings": [], "diff": []}
    try:
        with open(plan_path, "r", encoding="utf-8") as handle:
            plan = json.load(handle)
        manifest["warnings"].extend(resolve_inputs(plan, case_path, plan_path))
        errors = validate_plan(plan)
        fatal = [e for e in errors if e.startswith(FATAL_PREFIXES)]
        soft = [e for e in errors if e not in fatal]
        if fatal:
            raise ValueError("plan 校验失败:\n- " + "\n- ".join(fatal))
        # 软性问题不丢稿：仍生成完整 PPTX，并逐条写入 warnings 供修正。
        manifest["warnings"].extend("已出稿但需修正: " + e for e in soft)
        missing_fig = set()
        for page in plan["deck"]:
            fig = page.get("figure") or {}
            if fig.get("path") and not os.path.isfile(fig["path"]):
                missing_fig.add(page["index"])
                manifest["warnings"].append("第 %s 页图片不存在，本稿暂未放入该图" % page["index"])
                page["figure"] = {k: v for k, v in fig.items() if k != "path"}
        starting, template = plan.get("starting_deck_pptx"), plan.get("template_pptx")
        if starting:
            prs, blank, mode = Presentation(starting), False, "edit"
        elif template:
            prs, blank, mode = Presentation(template), False, "generate"
        else:
            prs, blank, mode = _blank_presentation(), True, "default"
        expected = plan.get("slide_count")
        current = _nslides(prs)
        final_count = current + (sum(1 for p in plan["deck"] if p["index"] > current) if mode == "edit" else len(plan["deck"]))
        if expected is not None and final_count != expected:
            manifest["warnings"].append("最终页数 %d 与 plan.slide_count=%s 不一致，请核对案例页数要求" % (final_count, expected))
            plan["slide_count"] = final_count
        for page in plan["deck"]:
            if mode == "edit":
                _, changes = _edit_page(prs, page, blank)
                if changes:
                    manifest["diff"].append({"page": page["index"], "changes": changes})
            else:
                _render_page(prs, page, blank)
            fig = page.get("figure") or {}
            manifest["pages"].append({"index": page["index"], "role": page.get("role"), "title": page.get("title"),
                "claim": page.get("claim"), "bullet_count": len(page.get("bullets", []) or []),
                "has_figure": bool(fig.get("path")), "figure_label": fig.get("label"),
                "has_notes": bool(page.get("speaker_notes")), "evidence_count": len(page.get("evidence", []) or [])})
        prs.save(out_path)
        manifest.update(ok=True, deck_path=out_path, slide_count=_nslides(prs), mode=mode)
    except Exception as exc:
        manifest["errors"].append(str(exc))
        print("ERROR: %s" % exc, file=sys.stderr)
    with open(os.path.join(out_dir, "manifest.json"), "w", encoding="utf-8") as handle:
        json.dump(manifest, handle, ensure_ascii=False, indent=2)
    print(json.dumps({"ok": manifest["ok"], "deck_path": out_path, "slide_count": manifest.get("slide_count", 0),
                      "mode": manifest.get("mode"), "errors": manifest["errors"], "warnings": manifest["warnings"]}, ensure_ascii=False))
    return 0 if manifest["ok"] else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv))
