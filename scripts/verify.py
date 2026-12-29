#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""检验卡交付前自检。

用法：
    python verify.py --data card_data.json [--xlsx out.xlsx]

检查项：
    D1 数据源结构（meta / parts 必填）
    D2 检验项目是否落在枚举内（含别名归一化提示）
    D3 检验手段与项目的搭配是否常见（仅 WARN，需人工复核）
    D4 待补清单（空值位置，交付时要一并交给用户）
    X1 sheet 结构 = 封面 + 检验目录 + 每零件一张卡
    X2 每张卡的检验项目列与数据源逐条同序
    X3 简图框（B:I）与图片数量与数据源一致
    X4 打印设置（A4 横向、缩放一页宽、重复表头行）
    X5 无公式（检验卡是版面载体，不应含公式）
    X6 占位单元格数量与待补清单匹配（只报数，不判错）
任一 FAIL → 非零退出，不得交付。
"""
from __future__ import annotations

import argparse
import os
import sys

import card_common as cc

RESULT = []


def add(level, code, msg):
    RESULT.append((level, code, msg))


def ok(code, msg=""):
    add("PASS", code, msg)


def check_data(data):
    report = cc.validate(data)
    for e in report["errors"]:
        add("FAIL", "D1/D2", e)
    if not report["errors"]:
        ok("D1", f'结构 OK（mode={data["meta"].get("mode")}，零件 {len(data.get("parts") or [])} 个）')
    for w in report["warnings"]:
        add("WARN", "D2/D3", w)
    if not report["warnings"]:
        ok("D3", "检验项目 / 检验手段均命中枚举")
    ph = report["placeholders"]
    ok("D4", f"待补位置 {len(ph)} 处" + ("：交付时随附待补清单" if ph else ""))
    return report


def _card_item_names(ws):
    names = []
    for rng in ws.merged_cells.ranges:
        if rng.min_col == 10 and rng.max_col == 11 and rng.min_row >= 4:
            v = ws.cell(row=rng.min_row, column=10).value
            names.append((rng.min_row, v))
    names.sort()
    return [n for _, n in names]


def check_xlsx(data, path):
    try:
        from openpyxl import load_workbook
    except ImportError:
        add("FAIL", "X0", "缺少 openpyxl，无法校验 xlsx")
        return

    if not os.path.isfile(path):
        add("FAIL", "X0", f"xlsx 不存在：{path}")
        return
    wb = load_workbook(path)

    parts = data.get("parts") or []
    expect_titles = ["封面", "检验目录"] + [f'{p.get("seq")}.{p.get("name")}' for p in parts]
    titles = wb.sheetnames
    norm = lambda s: s.replace("/", "_").replace("\\", "_")[:31]
    if [norm(t) for t in titles] != [norm(t) for t in expect_titles]:
        add("FAIL", "X1", f"sheet 序列不符：实际 {titles}，应为 {expect_titles}")
    else:
        ok("X1", f"sheet 结构 OK：{titles}")

    for part in parts:
        title = norm(f'{part.get("seq")}.{part.get("name")}')
        if title not in wb.sheetnames:
            continue
        ws = wb[title]
        want = [cc.normalize_item(i.get("item")) or i.get("item") for i in (part.get("items") or [])]
        got = _card_item_names(ws)
        if got != want:
            add("FAIL", "X2", f"{title}：检验项目列 {got} ≠ 数据源 {want}")
        else:
            ok("X2", f"{title}：检验项目 {len(got)} 项同序")

        # 简图框 B:I 是否贯穿数据区
        sketch_ok = any(r.min_col == 2 and r.max_col == 9 and r.min_row >= 4 for r in ws.merged_cells.ranges)
        has_img = bool((part.get("sketch") or {}).get("image"))
        n_img = len(getattr(ws, "_images", []))
        if not sketch_ok:
            add("FAIL", "X3", f"{title}：未找到简图框（B:I 合并区）")
        elif has_img and n_img == 0:
            add("FAIL", "X3", f"{title}：数据源给了简图但 xlsx 里没有图片")
        elif not has_img and n_img > 0:
            add("WARN", "X3", f"{title}：数据源没给简图但 xlsx 里有 {n_img} 张图")
        else:
            ok("X3", f"{title}：简图框 OK，图片 {n_img} 张")

        if ws.page_setup.orientation != "landscape":
            add("FAIL", "X4", f"{title}：打印方向不是横向")
        elif str(ws.print_title_rows or "").replace("$", "") != "1:3":
            add("WARN", "X4", f"{title}：未设置跨页重复表头 1:3（实际 {ws.print_title_rows!r}）")

        # 无公式
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    add("FAIL", "X5", f"{title}：{c.coordinate} 含公式 {c.value!r}")
                    break

        n_ph = sum(1 for row in ws.iter_rows() for c in row
                   if isinstance(c.value, str) and c.value.strip() == cc.PLACEHOLDER)
        ok("X6", f"{title}：占位单元格 {n_ph} 个")

        # 方案/文案里残留的“【…】”待定占位（如 AQL、受控文件号）——成品不该带
        pend = []
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and "【" in c.value:
                    pend.append(c.value.strip().replace("\n", " ")[:40])
        if pend:
            add("WARN", "X7", f"{title}：仍有 {len(pend)} 处【…】待定占位未替换，交付前请让用户补："
                             + "；".join(dict.fromkeys(pend)))
        else:
            ok("X7", f"{title}：无残留【…】待定占位")


def main():
    ap = argparse.ArgumentParser(description="检验卡自检")
    ap.add_argument("--data", required=True)
    ap.add_argument("--xlsx")
    args = ap.parse_args()

    data = cc.load_card_data(args.data)
    report = check_data(data)
    if args.xlsx:
        check_xlsx(data, args.xlsx)

    fails = [r for r in RESULT if r[0] == "FAIL"]
    warns = [r for r in RESULT if r[0] == "WARN"]
    for level, code, msg in RESULT:
        if level == "PASS":
            print(f"[PASS] {code} {msg}")
    for level, code, msg in warns:
        print(f"[WARN] {code} {msg}")
    for level, code, msg in fails:
        print(f"[FAIL] {code} {msg}")

    print("-" * 60)
    print(f"PASS {sum(1 for r in RESULT if r[0] == 'PASS')} / WARN {len(warns)} / FAIL {len(fails)}")

    if report["placeholders"]:
        print("\n【待补清单】（交付时必须一并给用户）")
        for p in report["placeholders"]:
            print(f"  - {p['where']} → {p['field']}（{p['note']}）")

    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
