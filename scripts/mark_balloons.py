#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""在裁剪好的零件视图上画自建气泡（①②③ 对应阿拉伯数字圈标）。

用法：
    python mark_balloons.py --image sketches/p1.png --coords coordinates.json \
        --out sketches/p1_ballooned.png [--radius 16]

coordinates.json（坐标单位为图片像素，原点左上）：
    {
      "balloons": [
        {"no": 1, "x": 420, "y": 180},
        {"no": 2, "x": 305, "y": 420, "leader": [360, 480]}
      ]
    }

约定：
    - no 为整数序号，1 对应检验卡技术要求列里的 ①；
    - x,y 是气泡圆心落点；给了 leader 时，从 (x,y) 到 leader 点画一条引线并在被指处画黑点，
      用于气泡不能直接压在尺寸线上的场景；
    - 气泡为白底黑圈 + 居中数字，压在原图之上，不改动原图文件。
"""
from __future__ import annotations

import argparse
import json
import os
import sys

import card_common as cc

FONT_CANDIDATES = [
    r"C:\Windows\Fonts\arialbd.ttf",
    r"C:\Windows\Fonts\arial.ttf",
    r"C:\Windows\Fonts\msyhbd.ttc",
    r"C:\Windows\Fonts\simhei.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
]


def pick_font(size):
    from PIL import ImageFont
    for path in FONT_CANDIDATES:
        if os.path.isfile(path):
            try:
                return ImageFont.truetype(path, size)
            except Exception:
                continue
    return ImageFont.load_default()


def main():
    ap = argparse.ArgumentParser(description="在零件视图上绘制自建气泡")
    ap.add_argument("--image", required=True, help="裁剪件 PNG/JPG 路径")
    ap.add_argument("--coords", required=True, help="气泡坐标 JSON")
    ap.add_argument("--out", required=True)
    ap.add_argument("--radius", type=int, default=16, help="气泡半径（像素，随图尺寸调整）")
    ap.add_argument("--font-size", type=int, default=0, help="数字字号（缺省=半径*1.2）")
    ap.add_argument("--line-width", type=int, default=0, help="线宽（缺省=max(2, 图宽//700)）")
    args = ap.parse_args()

    from PIL import Image, ImageDraw

    if not os.path.isfile(args.image):
        print(f"[error] 图片不存在：{args.image}", file=sys.stderr)
        sys.exit(2)
    with open(args.coords, "r", encoding="utf-8") as fh:
        payload = json.load(fh)
    balloons = payload.get("balloons") or []
    if not balloons:
        print("[error] coords 里没有 balloons", file=sys.stderr)
        sys.exit(2)

    im = Image.open(args.image).convert("RGB")
    draw = ImageDraw.Draw(im)
    lw = args.line_width or max(2, im.width // 700)
    font = pick_font(args.font_size or max(10, int(args.radius * 1.2)))

    for b in balloons:
        no = int(b["no"])
        x, y = int(b["x"]), int(b["y"])
        r = int(b.get("radius") or args.radius)
        leader = b.get("leader")
        if leader:
            lx, ly = int(leader[0]), int(leader[1])
            draw.line([(lx, ly), (x, y)], fill=(0, 0, 0), width=lw)
            draw.ellipse([lx - lw, ly - lw, lx + lw, ly + lw], fill=(0, 0, 0))
        draw.ellipse([x - r, y - r, x + r, y + r], fill=(255, 255, 255),
                     outline=(0, 0, 0), width=lw)
        text = str(no)
        try:
            tb = draw.textbbox((0, 0), text, font=font)
        except Exception:
            tb = (0, 0, font.getlength(text) if hasattr(font, "getlength") else 8, 12)
        tw, th = tb[2] - tb[0], tb[3] - tb[1]
        draw.text((x - tw / 2 - tb[0], y - th / 2 - tb[1]), text, fill=(0, 0, 0), font=font)

    cc.ensure_dir(args.out)
    im.save(args.out)
    print(f"[ok] 已叠加 {len(balloons)} 个气泡：{args.out}　{im.width}x{im.height}px")


if __name__ == "__main__":
    main()
