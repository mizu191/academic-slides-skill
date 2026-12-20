#!/usr/bin/env python3
"""crop_asset.py -- 无损裁切真实论文页面图像并记录可复核来源。

用法:
  python3 crop_asset.py PAGE_PNG OUTPUT_PNG --box X,Y,W,H --label 'Fig. 3'
    [--source-pdf /input/paper.pdf --paper-page 5 --caption '原文图注']

X,Y,W,H 为相对页面宽高的 0..1 数值。只裁切，不重绘、不改数据、不缩放内容。
"""
import argparse
import hashlib
import json
import os
from PIL import Image


def digest(path):
    h = hashlib.sha256()
    with open(path, "rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            h.update(block)
    return h.hexdigest()


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("page_image")
    parser.add_argument("output_image")
    parser.add_argument("--box", required=True)
    parser.add_argument("--label", required=True)
    parser.add_argument("--source-pdf")
    parser.add_argument("--paper-page", type=int)
    parser.add_argument("--caption")
    args = parser.parse_args()
    try:
        box = [float(v) for v in args.box.split(",")]
        if len(box) != 4:
            raise ValueError
        x, y, w, h = box
        if x < 0 or y < 0 or w <= 0 or h <= 0 or x + w > 1 or y + h > 1:
            raise ValueError
    except ValueError:
        parser.error("--box 必须是页面归一化坐标 X,Y,W,H，且位于 0..1 内")
    with Image.open(args.page_image) as image:
        width, height = image.size
        pixels = (round(x * width), round(y * height), round((x + w) * width), round((y + h) * height))
        if pixels[2] - pixels[0] < 8 or pixels[3] - pixels[1] < 8:
            raise SystemExit("ERROR: 裁切区域过小")
        cropped = image.crop(pixels)
        os.makedirs(os.path.dirname(os.path.abspath(args.output_image)), exist_ok=True)
        cropped.save(args.output_image, format="PNG")
    metadata = {"kind": "original_crop", "label": args.label, "caption": args.caption,
                "source_pdf": args.source_pdf, "paper_page": args.paper_page,
                "source_page_image": os.path.abspath(args.page_image), "source_page_sha256": digest(args.page_image),
                "normalized_box": box, "pixel_box": pixels, "output": os.path.abspath(args.output_image),
                "output_sha256": digest(args.output_image), "output_size": list(cropped.size),
                "operations": ["crop_only"]}
    metadata_path = os.path.splitext(args.output_image)[0] + ".provenance.json"
    with open(metadata_path, "w", encoding="utf-8") as handle:
        json.dump(metadata, handle, ensure_ascii=False, indent=2)
    print(json.dumps({"ok": True, "output": args.output_image, "provenance": metadata_path,
                      "size": metadata["output_size"]}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
