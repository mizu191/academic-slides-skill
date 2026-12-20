#!/usr/bin/env python3
"""prepare_materials.py -- 从真实案例 PDF 建立可定位的文本与页面图像材料包。

用法: python3 prepare_materials.py --case /input/case.json --work /app/work
       [--log /app/output/run.log] [--no-render]

不依赖预提取答案。输出 paper.txt、每页文本、逐页 PNG、materials_manifest.json。
"""
import argparse
import datetime
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys


def run(command, timeout=240):
    try:
        proc = subprocess.run(command, capture_output=True, text=True, timeout=timeout)
        return proc.returncode, proc.stdout, proc.stderr
    except Exception as exc:
        return 125, "", str(exc)


def walk_values(value):
    if isinstance(value, dict):
        for child in value.values():
            yield from walk_values(child)
    elif isinstance(value, list):
        for child in value:
            yield from walk_values(child)
    elif isinstance(value, str):
        yield value


def sha256(path):
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--case", required=True)
    parser.add_argument("--work", required=True)
    parser.add_argument("--log")
    parser.add_argument("--no-render", action="store_true")
    args = parser.parse_args()
    with open(args.case, "r", encoding="utf-8") as handle:
        case = json.load(handle)
    os.makedirs(args.work, exist_ok=True)
    candidates = [v for v in walk_values(case) if v.lower().endswith(".pdf") and os.path.isfile(v)]
    input_dir = os.path.dirname(os.path.abspath(args.case))
    for root, dirs, files in os.walk(input_dir):
        dirs[:] = [d for d in dirs if not d.startswith(".")]
        for name in files:
            if name.lower().endswith(".pdf"):
                candidates.append(os.path.join(root, name))
    pdfs = sorted(set(os.path.abspath(p) for p in candidates))
    if not pdfs:
        print("ERROR: 未发现真实 PDF 输入", file=sys.stderr)
        return 2
    pdftotext, pdftoppm = shutil.which("pdftotext"), shutil.which("pdftoppm")
    if not pdftotext:
        print("ERROR: 缺少 pdftotext；请使用环境 pdf-text-tool/OCR", file=sys.stderr)
        return 2
    source_root = os.path.join(args.work, "sources")
    page_text_root = os.path.join(args.work, "paper_pages")
    os.makedirs(source_root, exist_ok=True)
    os.makedirs(page_text_root, exist_ok=True)
    manifest = {"case_id": case.get("case_id") or case.get("id"), "sources": [], "errors": [],
                "paper_text": os.path.join(args.work, "paper.txt"), "page_text_dir": page_text_root}
    combined, global_page = [], 0
    for source_index, pdf in enumerate(pdfs, 1):
        stem = "source%02d_%s" % (source_index, re.sub(r"[^A-Za-z0-9_.-]", "_", os.path.splitext(os.path.basename(pdf))[0]))
        text_path = os.path.join(source_root, stem + ".txt")
        code, out, err = run([pdftotext, "-layout", pdf, text_path])
        entry = {"path": pdf, "sha256": sha256(pdf), "text": text_path, "pages": [], "figure_table_candidates": []}
        if code != 0 or not os.path.isfile(text_path):
            manifest["errors"].append("pdftotext 失败 %s: %s" % (pdf, err or out))
            manifest["sources"].append(entry)
            continue
        with open(text_path, "r", encoding="utf-8", errors="replace") as handle:
            raw = handle.read()
        combined.append(raw)
        pages = raw.split("\f")
        if pages and not pages[-1].strip():
            pages.pop()
        if not any(p.strip() for p in pages):
            manifest["errors"].append("PDF 无文本层，需 OCR: " + pdf)
        render_dir = os.path.join(source_root, stem + "_pages")
        os.makedirs(render_dir, exist_ok=True)
        if not args.no_render:
            if not pdftoppm:
                manifest["errors"].append("缺少 pdftoppm，未渲染: " + pdf)
            else:
                code, out, err = run([pdftoppm, "-png", "-r", "150", pdf, os.path.join(render_dir, "page")])
                if code != 0:
                    manifest["errors"].append("pdftoppm 失败 %s: %s" % (pdf, err or out))
        for local_page, page_text in enumerate(pages, 1):
            global_page += 1
            page_file = os.path.join(page_text_root, "page_%03d.txt" % global_page)
            with open(page_file, "w", encoding="utf-8") as handle:
                handle.write(page_text)
            images = []
            for name in os.listdir(render_dir):
                match = re.fullmatch(r"page-(\d+)\.png", name)
                if match and int(match.group(1)) == local_page:
                    images.append(os.path.join(render_dir, name))
            entry["pages"].append({"paper_page": local_page, "global_page": global_page,
                                   "text": page_file, "images": sorted(images), "characters": len(page_text)})
            for line in page_text.splitlines():
                if re.match(r"^\s*(Fig(?:ure)?\.?|Table)\s+[A-Z]?[0-9]+", line, re.I):
                    entry["figure_table_candidates"].append({"paper_page": local_page, "global_page": global_page,
                                                              "text": line.strip()})
        manifest["sources"].append(entry)
    with open(os.path.join(args.work, "paper.txt"), "w", encoding="utf-8") as handle:
        handle.write("\n\n".join(combined))
    manifest["total_pages"] = global_page
    manifest["ok"] = global_page > 0 and not manifest["errors"]
    manifest_path = os.path.join(args.work, "materials_manifest.json")
    with open(manifest_path, "w", encoding="utf-8") as handle:
        json.dump(manifest, handle, ensure_ascii=False, indent=2)
    if args.log:
        os.makedirs(os.path.dirname(os.path.abspath(args.log)), exist_ok=True)
        with open(args.log, "a", encoding="utf-8") as handle:
            handle.write("[%s] prepare_materials pdfs=%d pages=%d errors=%s manifest=%s\n" % (
                datetime.datetime.now(datetime.timezone.utc).isoformat(), len(pdfs), global_page,
                json.dumps(manifest["errors"], ensure_ascii=False), manifest_path))
    print(json.dumps({"ok": manifest["ok"], "pdfs": len(pdfs), "pages": global_page,
                      "paper_text": manifest["paper_text"], "manifest": manifest_path,
                      "errors": manifest["errors"]}, ensure_ascii=False))
    return 0 if manifest["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
