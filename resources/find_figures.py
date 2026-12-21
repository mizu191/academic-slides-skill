#!/usr/bin/env python3
"""find_figures.py -- 在论文页面图上自动找出图/表候选区域并裁切（仅裁切，不重绘）。

用法:
  python3 find_figures.py --pages /app/work/pages --out /app/work/figures [--pdf /input/paper.pdf]
  python3 find_figures.py --pdf /input/paper.pdf --out /app/work/figures [--dpi 150]

--pages 目录内放 pdftoppm 生成的 page-*.png；不给 --pages 时用 pdftoppm 渲染 --pdf。
输出: <out>/page-PP-cand-K.png、同名 .provenance.json 和 <out>/figure_index.json。
候选基于版面墨迹分析，只是"可能的图表区域"，放入幻灯片前必须查看裁切图确认。
"""
import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys

try:
    from PIL import Image
except Exception as exc:  # pragma: no cover
    print("ERROR: 需要 Pillow: %s" % exc, file=sys.stderr)
    raise SystemExit(2)

TARGET_WIDTH = 240


def sha256(path):
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for block in iter(lambda: handle.read(1 << 20), b""):
            digest.update(block)
    return digest.hexdigest()


def median(values):
    values = sorted(values)
    return values[len(values) // 2] if values else 0


def analyze(path):
    """返回 (候选列表[归一化坐标], 统计信息)。"""
    with Image.open(path) as image:
        image = image.convert("L")
        width, height = image.size
        scale = TARGET_WIDTH / float(width)
        small = image.resize((TARGET_WIDTH, max(1, int(round(height * scale)))), Image.BOX)
    data = list(small.getdata())
    w, h = small.size
    ink = [1 if (255 - v) > 90 else 0 for v in data]

    def px(x, y):
        return ink[y * w + x]

    # 行分段：有墨迹的连续行为一段，段间小间隙合并（同一行字的字符间隙不拆行）。
    rows = [sum(ink[y * w:(y + 1) * w]) for y in range(h)]
    runs, start = [], None
    for y in range(h):
        if rows[y] > 0 and start is None:
            start = y
        elif rows[y] == 0 and start is not None:
            runs.append([start, y - 1])
            start = None
    if start is not None:
        runs.append([start, h - 1])
    gaps = [runs[i + 1][0] - runs[i][1] - 1 for i in range(len(runs) - 1)]
    line_gap = median([g for g in gaps if 0 < g < 14]) or 1
    merge_gap = max(1, int(round(1.6 * line_gap)))
    blocks = []
    for run in runs:
        if blocks and run[0] - blocks[-1][1] - 1 <= merge_gap:
            blocks[-1][1] = run[1]
        else:
            blocks.append(list(run))

    # 连通域：大块连通墨迹（坐标轴、照片、色块）是图表的特征；文字由小连通域组成。
    seen = [False] * (w * h)
    comps = []  # (x0, y0, x1, y1, count)
    for y in range(h):
        for x in range(w):
            idx = y * w + x
            if not ink[idx] or seen[idx]:
                continue
            stack, count, x0, y0, x1, y1 = [(x, y)], 0, x, y, x, y
            seen[idx] = True
            while stack:
                cx, cy = stack.pop()
                count += 1
                x0, y0, x1, y1 = min(x0, cx), min(y0, cy), max(x1, cx), max(y1, cy)
                for dx in (-1, 0, 1):
                    for dy in (-1, 0, 1):
                        nx, ny = cx + dx, cy + dy
                        if 0 <= nx < w and 0 <= ny < h and not seen[ny * w + nx] and ink[ny * w + nx]:
                            seen[ny * w + nx] = True
                            stack.append((nx, ny))
            comps.append((x0, y0, x1, y1, count))
    glyph_h = median([c[3] - c[2] + 1 for c in comps if 2 <= c[3] - c[2] + 1 <= 30]) or 3
    large = [c for c in comps if (c[3] - c[2] + 1 > 3 * glyph_h or c[1] - c[0] + 1 > 0.45 * w) and c[4] > 6]

    def bbox(y0, y1):
        xs = [x for y in range(y0, y1 + 1) for x in range(w) if px(x, y)]
        return (min(xs), max(xs)) if xs else (0, 0)

    candidates = []
    for (y0, y1) in blocks:
        bh = y1 - y0 + 1
        if bh / float(h) < 0.10 or y0 < 0.05 * h or y1 > 0.95 * h:
            continue
        x0, x1 = bbox(y0, y1)
        bw = x1 - x0 + 1
        if bw < 0.25 * w:
            continue
        total = sum(rows[y] for y in range(y0, y1 + 1))
        big = sum(c[4] for c in large if c[2] >= y0 - 1 and c[3] <= y1 + 1 and c[0] >= x0 - 1 and c[1] <= x1 + 1)
        large_frac = big / float(total) if total else 0
        fill = total / float(bh * bw)
        score = large_frac * 2 + fill
        if large_frac >= 0.06 or (fill >= 0.28 and bh / float(h) >= 0.14):
            confidence = "high" if (large_frac >= 0.2 and bh / float(h) >= 0.14) or fill >= 0.45 else "medium"
            candidates.append({"box": [round(x0 / w, 4), round(y0 / h, 4), round(bw / w, 4), round(bh / h, 4)],
                               "height_ratio": round(bh / float(h), 3), "fill": round(fill, 3),
                               "large_ink_fraction": round(large_frac, 3), "score": round(score, 3),
                               "confidence": confidence})
    # 纵向相邻的候选（子图）合并为一个更大的候选，保留原候选。
    merged = []
    for cand in candidates:
        prev = merged[-1] if merged else None
        if prev and cand["box"][1] - (prev["box"][1] + prev["box"][3]) < 0.06:
            x0 = min(prev["box"][0], cand["box"][0])
            x1 = max(prev["box"][0] + prev["box"][2], cand["box"][0] + cand["box"][2])
            prev["box"] = [x0, prev["box"][1], x1 - x0, cand["box"][1] + cand["box"][3] - prev["box"][1]]
            prev["confidence"] = "medium" if prev["confidence"] == cand["confidence"] == "medium" else "high"
            prev["merged"] = True
        else:
            merged.append(cand)
    return merged, {"line_gap_px": line_gap, "glyph_height_px": glyph_h, "blocks": len(blocks), "components": len(comps)}


def page_captions(pdf, page):
    pdftotext = shutil.which("pdftotext")
    if not pdf or not pdftotext:
        return []
    try:
        proc = subprocess.run([pdftotext, "-f", str(page), "-l", str(page), "-layout", pdf, "-"],
                             capture_output=True, timeout=60)
        return [line.strip() for line in proc.stdout.decode("utf-8", "replace").splitlines()
                if re.match(r"^\s*(Fig(?:ure)?\.?|Table)\s+[A-Z]?[0-9]+", line, re.I)]
    except Exception:
        return []


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--pages")
    parser.add_argument("--pdf")
    parser.add_argument("--out", required=True)
    parser.add_argument("--dpi", default="150")
    parser.add_argument("--min-confidence", choices=["high", "medium"], default="medium")
    args = parser.parse_args()
    os.makedirs(args.out, exist_ok=True)
    temp_dir = None
    if args.pages:
        pages_dir = args.pages
        import glob
        page_files = sorted(glob.glob(os.path.join(pages_dir, "page-*.png")))
    elif args.pdf:
        temp_dir = os.path.join(args.out, "_pages")
        os.makedirs(temp_dir, exist_ok=True)
        pdftoppm = shutil.which("pdftoppm")
        if not pdftoppm:
            print("ERROR: 缺少 pdftoppm", file=sys.stderr)
            return 2
        subprocess.run([pdftoppm, "-png", "-r", args.dpi, args.pdf, os.path.join(temp_dir, "page")], capture_output=True, timeout=600)
        import glob
        pages_dir = temp_dir
        page_files = sorted(glob.glob(os.path.join(temp_dir, "page-*.png")))
    else:
        parser.error("需要 --pages 或 --pdf")
        return 2
    if not page_files:
        print("ERROR: 未找到页面图像", file=sys.stderr)
        return 1
    index = {"pages": [], "candidates": 0, "note": "版面分析得到的候选区域，使用前必须查看裁切图确认"}
    for page_file in page_files:
        page_number = int(re.search(r"page-(\d+)\.png$", page_file).group(1))
        try:
            candidates, stats = analyze(page_file)
        except Exception as exc:
            index["pages"].append({"page": page_number, "error": str(exc)})
            continue
        captions = page_captions(args.pdf, page_number)
        entry = {"page": page_number, "source_image": os.path.abspath(page_file), "captions_on_page": captions,
                 "stats": stats, "candidates": []}
        for k, cand in enumerate(candidates, 1):
            if args.min_confidence == "high" and cand["confidence"] != "high":
                continue
            out_png = os.path.join(args.out, "page-%02d-cand-%d.png" % (page_number, k))
            with Image.open(page_file) as image:
                width, height = image.size
                x, y, bw, bh = cand["box"]
                pixels = (max(0, int(x * width) - 4), max(0, int(y * height) - 4),
                          min(width, int((x + bw) * width) + 4), min(height, int((y + bh) * height) + 4))
                image.crop(pixels).convert("RGB").save(out_png, format="PNG")
            provenance = {"kind": "original_crop", "operations": ["crop_only"], "label": None, "caption": None,
                          "source_page_image": os.path.abspath(page_file), "source_page_sha256": sha256(page_file),
                          "source_pdf": args.pdf, "paper_page": page_number, "normalized_box": cand["box"],
                          "pixel_box": list(pixels), "output": os.path.abspath(out_png),
                          "output_sha256": sha256(out_png), "detection": "layout_ink_analysis",
                          "confidence": cand["confidence"], "needs_visual_confirmation": True}
            with open(os.path.splitext(out_png)[0] + ".provenance.json", "w", encoding="utf-8") as handle:
                json.dump(provenance, handle, ensure_ascii=False, indent=2)
            entry["candidates"].append(dict(cand, file=os.path.abspath(out_png)))
        index["pages"].append(entry)
        index["candidates"] += len(entry["candidates"])
    with open(os.path.join(args.out, "figure_index.json"), "w", encoding="utf-8") as handle:
        json.dump(index, handle, ensure_ascii=False, indent=2)
    print(json.dumps({"ok": True, "pages": len(page_files), "candidates": index["candidates"],
                      "index": os.path.join(args.out, "figure_index.json"),
                      "summary": [{"page": p["page"], "n": len(p.get("candidates", []))} for p in index["pages"]]}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
