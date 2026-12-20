#!/usr/bin/env python3
"""build_deck.py -- 从 plan.json 生成/编辑可编辑学术演示稿 (PPTX)。

用法:
    python3 build_deck.py <plan.json> [output.pptx]

行为:
  * plan.json 含 starting_deck_pptx -> 编辑模式: 打开起始稿, 只改 plan 指定的页。
  * plan.json 含 template_pptx      -> 生成模式: 打开模板, 复用 layout/主题, 只填内容。
  * 两者皆无                        -> 内置简洁学术风(16:9 白底 深灰正文 单强调色)。

输出:
  * 目标 PPTX (默认 deck.pptx)
  * 同目录 manifest.json (每页 index/role/title/claim/要点数/图/备注/证据条数)

依赖: python-pptx。失败以非零退出码退出, 错误写入 stderr 与 manifest.json。
"""
import json
import os
import sys
import traceback

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt, Emu
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    from pptx.enum.shapes import PP_PLACEHOLDER, MSO_SHAPE
    HAS_PPTX = True
except Exception as e:  # pragma: no cover
    HAS_PPTX = False
    PPTX_IMPORT_ERR = str(e)

ACCENT = RGBColor(0x1F, 0x4E, 0x79)
DARK = RGBColor(0x22, 0x22, 0x22)
GREY = RGBColor(0x59, 0x59, 0x59)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

ROLE_LAYOUT_NAMES = {
    "title": ["title slide", "title"],
    "section": ["section header", "section"],
    "two_content": ["two content", "comparison", "content with caption"],
    "content": ["title and content", "title & content"],
    "title_only": ["title only"],
    "blank": ["blank"],
}
FALLBACK_LAYOUT_IDX = {"title": 0, "content": 1, "section": 2, "two_content": 3, "title_only": 5, "blank": 6}


def _nslides(prs):
    """稳健获取幻灯片数: 兼容 python-pptx 不同版本的内部结构。"""
    try:
        return len(prs.slides)
    except Exception:
        try:
            return len(prs.slides._sldIdLst)
        except Exception:
            return len(list(prs.slides))


def _ph_type(sh):
    try:
        return sh.placeholder_format.type
    except Exception:
        return None


def _ph_idx(sh):
    try:
        return sh.placeholder_format.idx
    except Exception:
        return -1


def _find_ph(slide, types, idx=None):
    for sh in slide.shapes:
        if not getattr(sh, "is_placeholder", False):
            continue
        if _ph_type(sh) in types or (idx is not None and _ph_idx(sh) == idx):
            return sh
    return None


def find_layout(prs, role, has_figure):
    if role == "title":
        kind = "title"
    elif role == "section":
        kind = "section"
    elif has_figure:
        kind = "two_content"
    else:
        kind = "content"
    names = ROLE_LAYOUT_NAMES.get(kind, ROLE_LAYOUT_NAMES["content"])
    for layout in prs.slide_layouts:
        if any(n in (layout.name or "").lower() for n in names):
            return layout
    idx = FALLBACK_LAYOUT_IDX.get(kind, 1)
    if idx < len(prs.slide_layouts):
        return prs.slide_layouts[idx]
    return prs.slide_layouts[0]


def _set_text(shape, text):
    if shape is None or text is None:
        return False
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    for i, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line
        p.level = 0
    return True


def _set_bullets(shape, bullets):
    if shape is None:
        return False
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    for i, b in enumerate(bullets or []):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = b
        p.level = 0
    return True


def _add_picture(slide, prs, path, position="right", width_in=4.6):
    if not path or not os.path.exists(path):
        return False
    try:
        if position == "full":
            slide.shapes.add_picture(path, Inches(0.5), Inches(1.5), width=Inches(width_in))
        elif position == "left":
            slide.shapes.add_picture(path, Inches(0.5), Inches(1.6), width=Inches(width_in))
        else:
            left = prs.slide_width - Inches(width_in) - Inches(0.5)
            slide.shapes.add_picture(path, left, Inches(1.6), width=Inches(width_in))
        return True
    except Exception:
        return False


def _set_notes(slide, notes):
    try:
        if notes:
            slide.notes_slide.notes_text_frame.text = notes
            return True
    except Exception:
        pass
    return False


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


def _blank_presentation():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    return prs


def _add_default_bg(slide, prs):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    sh.fill.solid()
    sh.fill.fore_color.rgb = WHITE
    sh.line.fill.background()
    sh.left = 0
    sh.top = 0
    # 把背景矩形移到最底层
    sp = sh._element
    sp.getparent().remove(sp)
    slide.shapes._spTree.insert(2, sp)
    return sh


def _default_title_slide(prs, page):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_default_bg(slide, prs)
    tb = slide.shapes.add_textbox(Inches(0.8), Inches(2.4), Inches(11.7), Inches(1.6))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = page.get("title", "")
    p.alignment = PP_ALIGN.CENTER
    for r in p.runs:
        r.font.size = Pt(40)
        r.font.bold = True
        r.font.color.rgb = ACCENT
    if page.get("subtitle"):
        sb = slide.shapes.add_textbox(Inches(0.8), Inches(4.0), Inches(11.7), Inches(1.0))
        stf = sb.text_frame
        stf.word_wrap = True
        sp = stf.paragraphs[0]
        sp.text = page["subtitle"]
        sp.alignment = PP_ALIGN.CENTER
        for r in sp.runs:
            r.font.size = Pt(20)
            r.font.color.rgb = GREY
    return slide


def _default_content_slide(prs, page):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_default_bg(slide, prs)
    tb = slide.shapes.add_textbox(Inches(0.6), Inches(0.4), Inches(12.1), Inches(1.0))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = page.get("title", "")
    for r in p.runs:
        r.font.size = Pt(28)
        r.font.bold = True
        r.font.color.rgb = DARK
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(1.25), Inches(2.2), Pt(4))
    bar.fill.solid()
    bar.fill.fore_color.rgb = ACCENT
    bar.line.fill.background()
    body = slide.shapes.add_textbox(Inches(0.7), Inches(1.7), Inches(7.0), Inches(5.2))
    btf = body.text_frame
    btf.word_wrap = True
    for i, b in enumerate(page.get("bullets", []) or []):
        pp = btf.paragraphs[0] if i == 0 else btf.add_paragraph()
        pp.text = "• " + b
        pp.level = 0
        pp.space_after = Pt(10)
        for r in pp.runs:
            r.font.size = Pt(20)
            r.font.color.rgb = DARK
    fig = page.get("figure")
    if fig and fig.get("path"):
        _add_picture(slide, prs, fig["path"], fig.get("position", "right"), fig.get("width_in", 4.6))
        if fig.get("caption"):
            cap = slide.shapes.add_textbox(Inches(8.2), Inches(6.3), Inches(4.8), Inches(0.9))
            ctf = cap.text_frame
            ctf.word_wrap = True
            cp = ctf.paragraphs[0]
            cp.text = fig["caption"]
            for r in cp.runs:
                r.font.size = Pt(11)
                r.font.color.rgb = GREY
    return slide


def _render_page(prs, page, blank):
    role = page.get("role", "content")
    title = page.get("title", "")
    bullets = page.get("bullets", []) or []
    subtitle = page.get("subtitle")
    fig = page.get("figure")
    notes = page.get("speaker_notes", "")
    has_fig = bool(fig and fig.get("path"))

    if blank:
        slide = _default_title_slide(prs, page) if role == "title" else _default_content_slide(prs, page)
    else:
        layout = find_layout(prs, role, has_fig)
        slide = prs.slides.add_slide(layout)
        _set_text(_find_ph(slide, [PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE], idx=0), title)
        if subtitle:
            _set_text(_find_ph(slide, [PP_PLACEHOLDER.SUBTITLE]), subtitle)
        _set_bullets(_find_ph(slide, [PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT], idx=1), bullets)
        if has_fig:
            pic_ph = _find_ph(slide, [PP_PLACEHOLDER.PICTURE])
            if pic_ph is not None:
                try:
                    pic_ph.insert_picture(fig["path"])
                except Exception:
                    _add_picture(slide, prs, fig["path"], fig.get("position", "right"), fig.get("width_in", 4.6))
            else:
                _add_picture(slide, prs, fig["path"], fig.get("position", "right"), fig.get("width_in", 4.6))
    _set_notes(slide, notes)
    return slide


def _edit_page(prs, page, blank):
    """编辑模式: 只改目标页(标题/正文/备注/图片), 不删其他 shape, 不改母版。
    返回 (slide, diff), diff 记录每个被改字段的 old/new, 支撑逐页 diff 复核。"""
    idx = int(page.get("index", 1)) - 1
    if idx < 0 or idx >= _nslides(prs):
        slide = _render_page(prs, page, blank)
        return slide, [{"field": "new_slide", "old": "", "new": page.get("title", "")}]
    slide = prs.slides[idx]
    diff = []
    title = page.get("title", "")
    bullets = page.get("bullets", []) or []
    fig = page.get("figure")
    notes = page.get("speaker_notes", "")
    if title:
        title_ph = _find_ph(slide, [PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE], idx=0)
        if title_ph is not None:
            old = _shape_text(title_ph)
            if old != title:
                diff.append({"field": "title", "old": old, "new": title})
            _set_text(title_ph, title)
        else:
            for sh in slide.shapes:
                if sh.has_text_frame:
                    old = _shape_text(sh)
                    if old != title:
                        diff.append({"field": "title", "old": old, "new": title})
                    _set_text(sh, title)
                    break
    if bullets:
        body_ph = _find_ph(slide, [PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT], idx=1)
        old_body = _shape_text(body_ph) if body_ph is not None else ""
        new_body = "\n".join(bullets)
        if old_body != new_body:
            diff.append({"field": "body", "old": old_body, "new": new_body})
        _set_bullets(body_ph, bullets)
    if fig and fig.get("path"):
        if _add_picture(slide, prs, fig["path"], fig.get("position", "right"), fig.get("width_in", 4.6)):
            diff.append({"field": "figure", "old": "", "new": fig.get("label") or fig.get("path", "")})
    if notes:
        old_notes = _notes_text(slide)
        if old_notes != notes:
            diff.append({"field": "notes", "old": old_notes, "new": notes})
        _set_notes(slide, notes)
    return slide, diff


def main(argv):
    if not HAS_PPTX:
        print("ERROR: python-pptx 不可用: %s" % PPTX_IMPORT_ERR, file=sys.stderr)
        print("请先: python3 -m pip install python-pptx", file=sys.stderr)
        return 2
    if len(argv) < 2:
        print(__doc__, file=sys.stderr)
        return 2
    plan_path = argv[1]
    out_path = argv[2] if len(argv) > 2 else "deck.pptx"
    out_dir = os.path.dirname(os.path.abspath(out_path)) or "."
    os.makedirs(out_dir, exist_ok=True)

    try:
        with open(plan_path, "r", encoding="utf-8") as f:
            plan = json.load(f)
    except Exception as e:
        print("ERROR: 无法读取 plan.json: %s" % e, file=sys.stderr)
        return 2

    manifest = {"ok": False, "pages": [], "errors": []}
    mode = "?"
    try:
        template = plan.get("template_pptx")
        starting = plan.get("starting_deck_pptx")
        blank = True
        if starting and os.path.exists(starting):
            prs = Presentation(starting)
            blank = False
            mode = "edit"
        elif template and os.path.exists(template):
            prs = Presentation(template)
            blank = False
            mode = "generate"
        else:
            prs = _blank_presentation()
            blank = True
            mode = "default"
            if template:
                manifest["errors"].append("模板缺失, 降级为内置风格: %s" % template)

        for page in plan.get("deck", []):
            if mode == "edit":
                _, pdiff = _edit_page(prs, page, blank)
                if pdiff:
                    manifest.setdefault("diff", []).append({"page": page.get("index"), "changes": pdiff})
            else:
                _render_page(prs, page, blank)
            fig = page.get("figure") or {}
            manifest["pages"].append({
                "index": page.get("index"),
                "role": page.get("role"),
                "title": page.get("title"),
                "claim": page.get("claim"),
                "bullet_count": len(page.get("bullets", []) or []),
                "has_figure": bool(fig.get("path")),
                "figure_label": fig.get("label"),
                "has_notes": bool(page.get("speaker_notes")),
                "evidence_count": len(page.get("evidence", []) or []),
            })

        prs.save(out_path)
        manifest["ok"] = True
        manifest["deck_path"] = out_path
        manifest["slide_count"] = _nslides(prs)
        manifest["mode"] = mode
    except Exception as e:
        manifest["errors"].append(traceback.format_exc(limit=5))
        print("ERROR: %s" % e, file=sys.stderr)
        traceback.print_exc(limit=5, file=sys.stderr)

    manifest_path = os.path.join(out_dir, "manifest.json")
    try:
        with open(manifest_path, "w", encoding="utf-8") as f:
            json.dump(manifest, f, ensure_ascii=False, indent=2)
    except Exception:
        pass
    print(json.dumps({
        "ok": manifest["ok"],
        "deck_path": out_path,
        "slide_count": len(manifest["pages"]),
        "manifest": manifest_path,
        "mode": mode,
        "errors": manifest["errors"],
    }, ensure_ascii=False))
    return 0 if manifest["ok"] else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv))
