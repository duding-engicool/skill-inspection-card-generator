#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""生成 card_data.json 骨架。

用法：
    # 单张（一张图纸 → 单张检验卡）
    python init_card_data.py --mode single --model XX-000 --product-name 产品名称 \
        --out card_data.json --items 外观,材质,尺寸

    # 成套（多张图纸 → 封面 + 目录 + 多张零件卡）
    python init_card_data.py --mode set --model XX-000 --product-name 产品名称 \
        --out card_data.json --items 外观,材质,尺寸,螺纹

说明：
    --items 传入「检验项目确认表」中用户确认过的项目（逗号分隔，可带说明性空格）。
    骨架只搭结构，内容全部留空字符串 —— 留空即 .xlsx 里的 [待补]，绝不预填假值。
"""
from __future__ import annotations

import argparse
import json
import os
import sys

import card_common as cc


def new_item(name: str) -> dict:
    return {
        "item": name,
        "means": "",
        "requirements": [],
        "plan": "",
        "operation": "",
    }


def new_part(seq: int, name: str = "") -> dict:
    return {
        "seq": seq,
        "name": name,
        "dwg_no": "",
        "doc_no": "",
        "file_no": "",
        "process": "采购",
        "workshop": "来料",
        "importance": "",
        "page_total": 1,
        "items": [],
        "sketch": {"image": "", "caption": ""},
    }


def build(args) -> dict:
    items = [s.strip() for s in (args.items or "").replace("，", ",").split(",") if s.strip()]
    for it in items:
        canon = cc.normalize_item(it)
        if canon is None:
            print(f"[error] 检验项目「{it}」不在枚举内；基准10类：{'/'.join(cc.ITEM_ENUM)}"
                  f"；可选：{'/'.join(cc.ITEM_OPTIONAL)}", file=sys.stderr)
            sys.exit(2)

    meta = {
        "mode": args.mode,
        "product_model": args.model or "",
        "product_name": args.product_name or "",
        "company": args.company or "",
        "doc_no": args.doc_no or "",
        "cover_doc_no": "",
        "version": args.version or "A",
        "date": args.date or "",
        "controlled_notice": "",
        "page_total": 1,
    }

    parts = []
    if args.mode == "single":
        part = new_part(1, args.part_name or "")
        part["items"] = [new_item(cc.normalize_item(i)) for i in items]
        parts.append(part)
    else:
        for i in range(1, max(1, args.parts) + 1):
            part = new_part(i)
            part["items"] = [new_item(cc.normalize_item(x)) for x in items]
            parts.append(part)

    data = {
        "meta": meta,
        "sign": {"design": "", "review": "", "standard": "", "countersign": "", "approve": ""},
        "catalog": [],
        "parts": parts,
    }
    if args.mode == "set":
        print(f"[提示] mode=set：已预置 {max(1, args.parts)} 个零件骨架；图纸有几张就补到几个 parts 元素（seq / name / dwg_no / doc_no / items / sketch）。")
    return data


def main():
    ap = argparse.ArgumentParser(description="生成 card_data.json 骨架")
    ap.add_argument("--mode", choices=["single", "set"], default="single")
    ap.add_argument("--model", help="产品型号，如 XX-000（由用户提供，不要预设）")
    ap.add_argument("--product-name", help="产品名称，如 产品名称")
    ap.add_argument("--company", help="单位名称")
    ap.add_argument("--doc-no", help="文件编号（成套编号）")
    ap.add_argument("--version", default="A")
    ap.add_argument("--date", help="日期，如 20261120")
    ap.add_argument("--part-name", help="单张模式下的零件名称")
    ap.add_argument("--parts", type=int, default=1, help="成套模式下预置的零件骨架数量（默认 1）")
    ap.add_argument("--items", help="已确认的检验项目，逗号分隔")
    ap.add_argument("--out", required=True)
    ap.add_argument("--force", action="store_true", help="覆盖已存在的文件")
    args = ap.parse_args()

    if os.path.exists(args.out) and not args.force:
        print(f"[error] 文件已存在：{args.out}（加 --force 覆盖）", file=sys.stderr)
        sys.exit(2)

    data = build(args)
    cc.ensure_dir(args.out)
    with open(args.out, "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
        fh.write("\n")
    print(f"[ok] 骨架已生成：{args.out}")
    print(f"[ok] mode={args.mode}　parts={len(data['parts'])}　items={len(args.items or '') and len([i for i in (args.items or '').split(',') if i.strip()])}")


if __name__ == "__main__":
    main()
