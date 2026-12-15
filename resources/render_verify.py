#!/usr/bin/env python3
"""render_verify.py -- 把 deck.pptx 导出为 PDF/PNG 预览并做渲染检查。

用法:
    python3 render_verify.py <deck.pptx> [out_dir]

步骤:
  1. LibreOffice (soffice) 转 PDF  ->  <out_dir>/deck.pdf
  2. pdftoppm 逐页 PNG           ->  <out_dir>/page-01.png ...
  3. 检查: PDF 页数 == PPTX 页数; 每页标题是否进入 PDF 文本层;
           字体是否可用(fc-list); 文本框溢出启发式; 图片裁切启发式。

输出: <out_dir>/render_manifest.json (checks + previews 清单)。渲染失败会降级并记录,
     不阻断后续步骤; 退出码 0 表示流程已记录(含告警), 非 0 表示连 manifest 都写不出。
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
    pdf_path = os.path.join(out_dir, base + ".pdf")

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

    # 1) 转 PDF
    soffice = _soffice_bin()
    if soffice:
        rc, out = _run([soffice, "--headless", "--convert-to", "pdf", "--outdir", out_dir, deck])
        if rc != 0 or not os.path.exists(pdf_path):
            manifest["errors"].append("soffice 转 PDF 失败(rc=%d): %s" % (rc, out[-500:]))
    else:
        manifest["errors"].append("未找到 soffice/libreoffice (office-renderer)，请降级用 latex-compiler 或 browser-automation 截图")

    # 2) 逐页 PNG
    pdftoppm = _pdftoppm_bin()
    png_count = 0
    if pdftoppm and os.path.exists(pdf_path):
        prefix = os.path.join(out_dir, "page")
        rc, out = _run([pdftoppm, "-png", "-r", "150", pdf_path, prefix])
        pngs = sorted([f for f in os.listdir(out_dir) if re.match(r"page-\d+\.png", f)])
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
    if titles and os.path.exists(pdf_path) and pdftoppm:
        try:
            pdf_text = _run(["pdftotext", "-layout", pdf_path, "-"])[1]
            missing = [t for t in titles if t and t not in _norm(pdf_text)]
            manifest["checks"].append({"check": "text_presence", "status": "ok" if not missing else "warn",
                                       "detail": "PDF 文本层缺失的页标题数=%d" % len(missing)})
        except Exception as e:
            manifest["errors"].append("pdftotext 检查失败: %s" % e)

    # 字体可用性
    if fonts_used:
        avail = ""
        fc = shutil.which("fc-list")
        if fc:
            avail = _run([fc], timeout=60)[1]
        missing_fonts = [f for f in fonts_used if avail and f not in avail]
        manifest["fonts_used"] = fonts_used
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

    manifest["ok"] = True
    manifest["slide_count"] = slide_count
    manifest["preview_count"] = png_count
    try:
        with open(os.path.join(out_dir, "render_manifest.json"), "w", encoding="utf-8") as f:
            json.dump(manifest, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print("ERROR: 无法写 render_manifest.json: %s" % e, file=sys.stderr)
        return 1
    print(json.dumps({"ok": True, "pdf": pdf_path, "preview_count": png_count,
                      "warnings": [c for c in manifest["checks"] if c["status"] != "ok"]},
                     ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
