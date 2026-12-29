#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""从图纸裁出「零件视图」简图，并可先出预览图给用户确认。

用法（PDF 图纸，bbox 单位为 PDF 点）：
    python crop_drawing.py --src 图纸.pdf --page 1 --bbox 120,340,420,560 \
        --dpi 300 --out sketches/p1.png --preview sketches/p1_preview.png

用法（图片图纸，bbox 单位为像素）：
    python crop_drawing.py --src 图纸.png --bbox 200,300,900,1200 --out p1.png

要点：
    - 裁剪前先出 --preview 预览图（整页 + 红框），用户确认后再落最终裁剪件；
    - 只裁图纸区域，不缩放变形，默认留 6pt/px 边距防切字；
    - 输出 PNG（白底），供 build_xlsx.py 贴进简图框。
"""
from __future__ import annotations

import argparse
import os
import sys

import card_common as cc


def parse_bbox(text: str):
    parts = [p.strip() for p in text.replace("，", ",").split(",")]
    if len(parts) != 4:
        raise ValueError("--bbox 需要 4 个数字：x0,y0,x1,y1")
    x0, y0, x1, y1 = (float(p) for p in parts)
    if x1 <= x0 or y1 <= y0:
        raise ValueError("--bbox 需满足 x1>x0 且 y1>y0")
    return x0, y0, x1, y1


def crop_pdf(src, page_no, bbox, dpi, out, preview, margin):
    import fitz  # PyMuPDF
    from PIL import Image, ImageDraw

    doc = fitz.open(src)
    if not (1 <= page_no <= doc.page_count):
        raise ValueError(f"页码越界：{page_no}（共 {doc.page_count} 页）")
    page = doc[page_no - 1]
    x0, y0, x1, y1 = bbox
    rect = fitz.Rect(x0 - margin, y0 - margin, x1 + margin, y1 + margin)
    clip = rect & page.rect

    if preview:
        cc.ensure_dir(preview)
        base = page.get_pixmap(dpi=110)
        im = Image.frombytes("RGB", [base.width, base.height], base.samples)
        scale = base.width / page.rect.width
        d = ImageDraw.Draw(im)
        d.rectangle([clip.x0 * scale, clip.y0 * scale, clip.x1 * scale, clip.y1 * scale],
                    outline=(220, 0, 0), width=3)
        im.save(preview)
        print(f"[ok] 预览图（整页+红框）：{preview}")

    cc.ensure_dir(out)
    pix = page.get_pixmap(clip=clip, dpi=dpi)
    pix.save(out)
    print(f"[ok] 裁剪件：{out}　{pix.width}x{pix.height}px　dpi={dpi}　bbox={tuple(round(v, 1) for v in (clip.x0, clip.y0, clip.x1, clip.y1))} (pt)")


def crop_image(src, bbox, out, preview, margin):
    from PIL import Image, ImageDraw
    im = Image.open(src).convert("RGB")
    x0, y0, x1, y1 = bbox
    box = (max(0, x0 - margin), max(0, y0 - margin),
           min(im.width, x1 + margin), min(im.height, y1 + margin))
    if preview:
        cc.ensure_dir(preview)
        pv = im.copy()
        ImageDraw.Draw(pv).rectangle(box, outline=(220, 0, 0), width=max(2, im.width // 800))
        pv.save(preview)
        print(f"[ok] 预览图（整图+红框）：{preview}")
    cc.ensure_dir(out)
    crop = im.crop(box)
    crop.save(out)
    print(f"[ok] 裁剪件：{out}　{crop.width}x{crop.height}px　bbox={tuple(round(v) for v in box)} (px)")


def main():
    ap = argparse.ArgumentParser(description="裁出图纸零件视图用作简图")
    ap.add_argument("--src", required=True, help="图纸文件：.pdf / .png / .jpg")
    ap.add_argument("--page", type=int, default=1, help="PDF 页码（从 1 起）")
    ap.add_argument("--bbox", required=True, help="裁剪框：x0,y0,x1,y1（PDF 为 pt，图片为 px，原点左上）")
    ap.add_argument("--dpi", type=int, default=300, help="PDF 渲染分辨率（默认 300）")
    ap.add_argument("--margin", type=float, default=6, help="外扩边距（默认 6，单位同 bbox）")
    ap.add_argument("--out", required=True)
    ap.add_argument("--preview", help="预览图路径（整页/整图 + 红框），先给用户确认再落裁剪件")
    args = ap.parse_args()

    if not os.path.isfile(args.src):
        print(f"[error] 源图不存在：{args.src}", file=sys.stderr)
        sys.exit(2)
    try:
        bbox = parse_bbox(args.bbox)
    except ValueError as exc:
        print(f"[error] {exc}", file=sys.stderr)
        sys.exit(2)

    ext = os.path.splitext(args.src)[1].lower()
    if ext == ".pdf":
        crop_pdf(args.src, args.page, bbox, args.dpi, args.out, args.preview, args.margin)
    elif ext in (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff"):
        crop_image(args.src, bbox, args.out, args.preview, args.margin)
    else:
        print(f"[error] 不支持的格式：{ext}", file=sys.stderr)
        sys.exit(2)


if __name__ == "__main__":
    main()
