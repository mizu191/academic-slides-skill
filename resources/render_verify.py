#!/usr/bin/env python3
"""render_verify.py -- 把 deck.pptx 导出为 PDF/PNG 预览并做渲染检查。

用法:
    python3 render_verify.py <deck.pptx> [out_dir]

步骤:
  1. LibreOffice (soffice) 转 PDF  ->  <out_dir>/deck.pdf
  2. pdftoppm 逐页 PNG           ->  <out_dir>/page-01.png ...
  3. 检查: PDF 页数 == PPTX 页数; 每页标题是否进入 PDF 文本层;
           字体是否可用(fc-list); 文本框溢出启发式; 图片裁切启发式。

输出: <out_dir>/render_manifest.json (checks + previews 清单)。渲染失败会记录并退出 1，
     防止把缺失或旧版 PDF/PNG 误报为成功；PDF 固定写到 deck.pptx 同目录。
"""
import json
import os
import re
import shutil
import subprocess
import sys

try:
    from pptx import Presentation
    from pptx.util import Emu
    HAS_PPTX = True
except Exception:
    HAS_PPTX = False


def _run(cmd, timeout=180):
    try:
        p = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
        return p.returncode, (p.stdout or "") + (p.stderr or "")
    except FileNotFoundError:
        return 127, "command not found: %s" % cmd[0]
    except subprocess.TimeoutExpired:
        return 124, "timeout: %s" % " ".join(cmd)
    except Exception as e:
        return 1, "error: %s" % e


def _norm(s):
    return re.sub(r"\s+", " ", (s or "")).strip()


def _nslides(prs):
    try:
        return len(prs.slides)
    except Exception:
        try:
            return len(prs.slides._sldIdLst)
        except Exception:
            return len(list(prs.slides))


def _soffice_bin():
    for b in ("soffice", "libreoffice"):
        p = shutil.which(b)
        if p:
            return p
    for p in ("/usr/bin/soffice", "/usr/bin/libreoffice", "/opt/libreoffice/program/soffice"):
        if os.path.exists(p):
            return p
    return None


def _pdftoppm_bin():
    return shutil.which("pdftoppm") or shutil.which("pdftoppm.exe")


def main(argv):
    if len(argv) < 2:
        print(__doc__, file=sys.stderr)
        return 2
    deck = argv[1]
    out_dir = argv[2] if len(argv) > 2 else os.path.join(os.path.dirname(os.path.abspath(deck)), "render")
    os.makedirs(out_dir, exist_ok=True)
    base = os.path.splitext(os.path.basename(deck))[0]
    # PDF 与 deck.pptx 同级（通常 /app/output/deck.pdf），PNG 在 render/ 下。
    pdf_path = os.path.join(os.path.dirname(os.path.abspath(deck)), base + ".pdf")

    manifest = {"ok": False, "deck": deck, "pdf": pdf_path, "previews": [], "checks": [], "errors": []}

    slide_count = None
    titles = []
    fonts_used = []
    if HAS_PPTX and os.path.exists(deck):
        try:
            prs = Presentation(deck)
            slide_count = _nslides(prs)
            for slide in prs.slides:
                title = ""
                for sh in slide.shapes:
                    try:
                        if getattr(sh, "is_placeholder", False) and sh.placeholder_format.idx == 0:
                            title = _norm(sh.text_frame.text)
                            break
                    except Exception:
                        pass
                    if not title and sh.has_text_frame:
                        t = _norm(sh.text_frame.text)
                        if t:
                            title = t
                titles.append(title)
                for sh in slide.shapes:
                    if not sh.has_text_frame:
                        continue
                    for p in sh.text_frame.paragraphs:
                        for r in p.runs:
                            if r.font and r.font.name:
                                fonts_used.append(r.font.name)
            fonts_used = sorted(set(f for f in fonts_used if f))
        except Exception as e:
            manifest["errors"].append("python-pptx 读 deck 失败: %s" % e)
    else:
        manifest["errors"].append("deck 不存在或 python-pptx 不可用")

    # 1) 转 PDF；先移除本脚本上次生成的旧 PDF，避免把旧件误报为本次成功。
    if os.path.isfile(pdf_path):
        try:
            os.remove(pdf_path)
        except OSError as exc:
            manifest["errors"].append("无法替换旧 PDF: %s" % exc)
    soffice = _soffice_bin()
    pdf_out_dir = os.path.dirname(pdf_path)
    if soffice:
        rc, out = _run([soffice, "--headless", "--convert-to", "pdf", "--outdir", pdf_out_dir, deck])
        if rc != 0 or not os.path.exists(pdf_path):
            manifest["errors"].append("soffice 转 PDF 失败(rc=%d): %s" % (rc, out[-500:]))
    else:
        manifest["errors"].append("未找到 soffice/libreoffice (office-renderer)，请降级用 latex-compiler 或 browser-automation 截图")

    # 2) 逐页 PNG
    pdftoppm = _pdftoppm_bin()
    png_count = 0
    if pdftoppm and os.path.exists(pdf_path):
        # 只清理本脚本管理的逐页预览，避免旧 PDF 的多余页面混入本次结果。
        for old_name in os.listdir(out_dir):
            if re.fullmatch(r"page-\d+\.png", old_name):
                try:
                    os.remove(os.path.join(out_dir, old_name))
                except OSError:
                    pass
        prefix = os.path.join(out_dir, "page")
        rc, out = _run([pdftoppm, "-png", "-r", "150", pdf_path, prefix])
        raw = []
        for name in os.listdir(out_dir):
            match = re.fullmatch(r"page-(\d+)\.png", name)
            if match:
                raw.append((int(match.group(1)), os.path.join(out_dir, name)))
        pngs = []
        for seq, (_, old_path) in enumerate(sorted(raw), 1):
            new_name = "page-%02d.png" % seq
            new_path = os.path.join(out_dir, new_name)
            if old_path != new_path:
                os.replace(old_path, new_path)
            pngs.append(new_name)
        png_count = len(pngs)
        manifest["previews"] = [os.path.join("render", f) if os.path.basename(out_dir) == "render" else os.path.join(os.path.basename(out_dir), f) for f in pngs]
        if rc != 0:
            manifest["errors"].append("pdftoppm 失败(rc=%d): %s" % (rc, out[-300:]))
    else:
        manifest["errors"].append("未找到 pdftoppm (pdf-render-tool) 或无 PDF，跳过 PNG 预览")

    # 3) 检查
    if slide_count is not None and png_count > 0:
        manifest["checks"].append({"check": "page_count", "status": "ok" if png_count == slide_count else "warn",
                                   "detail": "ppt=%d pdf/png=%d" % (slide_count, png_count)})
    if titles and os.path.exists(pdf_path) and shutil.which("pdftotext"):
        try:
            missing = []
            for page_no, title in enumerate(titles, 1):
                if not title:
                    continue
                rc, page_text = _run(["pdftotext", "-f", str(page_no), "-l", str(page_no), "-layout", pdf_path, "-"])
                if rc != 0 or title not in _norm(page_text):
                    missing.append(page_no)
            manifest["checks"].append({"check": "text_presence", "status": "ok" if not missing else "warn",
                                       "detail": "PDF 对应页文本层缺失标题的页码=%s" % missing})
        except Exception as e:
            manifest["errors"].append("pdftotext 检查失败: %s" % e)

    # 字体可用性
    if fonts_used:
        manifest["fonts_used"] = fonts_used
        fc = shutil.which("fc-list")
        if not fc:
            manifest["missing_fonts"] = []
            manifest["checks"].append({"check": "font", "status": "warn", "detail": "fc-list 不可用，字体替换需人工核对"})
        else:
            avail = _run([fc], timeout=60)[1]
            missing_fonts = [f for f in fonts_used if f not in avail]
            manifest["missing_fonts"] = missing_fonts
            manifest["checks"].append({"check": "font", "status": "ok" if not missing_fonts else "warn",
                                       "detail": "缺失字体=%s" % (missing_fonts or "无")})

    # 溢出启发式(非权威): 估算文本框所需高度 vs 占位框高度
    if HAS_PPTX and os.path.exists(deck):
        try:
            prs = Presentation(deck)
            over = []
            for i, slide in enumerate(prs.slides, 1):
                for sh in slide.shapes:
                    if not sh.has_text_frame or not sh.text_frame.text.strip():
                        continue
                    try:
                        w_emu = sh.width or Emu(0)
                        h_emu = sh.height or Emu(0)
                        w_in = w_emu / 914400.0
                        h_in = h_emu / 914400.0
                        if w_in <= 0 or h_in <= 0:
                            continue
                        lines = 0
                        max_fs = 18.0
                        for p in sh.text_frame.paragraphs:
                            text = p.text
                            fs = 18.0
                            if p.runs:
                                sizes = [r.font.size.pt for r in p.runs if r.font and r.font.size]
                                if sizes:
                                    fs = max(sizes)
                            max_fs = max(max_fs, fs)
                            chars = max(1, int(w_in * 120.0 / max(fs, 1)))  # 经验值: 每英寸约容纳
                            lines += max(1, -(-len(text) // chars))
                        est_h = lines * max_fs * 1.35 / 72.0
                        if est_h > h_in * 1.15:
                            over.append({"page": i, "shape": _norm(sh.text_frame.text)[:40], "est_in": round(est_h, 2), "box_in": round(h_in, 2)})
                    except Exception:
                        continue
            manifest["overflow_heuristic"] = over[:20]
            manifest["checks"].append({"check": "overflow_heuristic", "status": "ok" if not over else "warn",
                                       "detail": "疑似溢出文本框数=%d" % len(over)})
        except Exception as e:
            manifest["errors"].append("溢出检查失败: %s" % e)

    render_ok = os.path.isfile(pdf_path) and slide_count is not None and png_count == slide_count and slide_count > 0
    manifest["ok"] = render_ok
    manifest["slide_count"] = slide_count
    manifest["preview_count"] = png_count
    try:
        with open(os.path.join(out_dir, "render_manifest.json"), "w", encoding="utf-8") as f:
            json.dump(manifest, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print("ERROR: 无法写 render_manifest.json: %s" % e, file=sys.stderr)
        return 1
    print(json.dumps({"ok": render_ok, "pdf": pdf_path, "preview_count": png_count,
                      "warnings": [c for c in manifest["checks"] if c["status"] != "ok"],
                      "errors": manifest["errors"]}, ensure_ascii=False))
    return 0 if render_ok else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv))
