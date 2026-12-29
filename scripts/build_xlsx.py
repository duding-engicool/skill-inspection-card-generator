#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""card_data.json → 检验卡片 .xlsx

用法：
    python build_xlsx.py --data <工作目录>/card_data.json [--out <输出.xlsx>]

产物结构（与参考表同思路，但不做 34 行硬分页）：
    封面 → 检验目录 → 每个零件一张检验卡 sheet（序号.零件名）

设计要点：
    1. 版式全部由本脚本固化，AI 只改数据源 JSON，不碰版式代码；
    2. 读不到的必填内容写 [待补] 并加淡黄底，绝不编造；
    3. 行高按文本量估算自动加高，避免参考表里的文字被裁切；
    4. 仅「同一检验项目下多条技术要求」做纵向合并，其余顺排。
"""
from __future__ import annotations

import argparse
import os
import sys

from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import range_boundaries

import card_common as cc

THIN = Side(style="thin", color="000000")
MED = Side(style="medium", color="000000")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
NO_BORDER = Border()

CIRCLED = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳"

MIN_DATA_ROWS = 12          # 数据区最少行数（保证简图框有空间）


# ---------------------------------------------------------------- 样式工具
def _font(kind="body", size=None, bold=False):
    if kind == "body":
        return Font(name=cc.FONT_BODY, size=size or cc.SIZE_BODY, bold=bold)
    if kind == "head":
        return Font(name=cc.FONT_HEAD, size=size or cc.SIZE_HEAD, bold=bold)
    if kind == "title":
        return Font(name=cc.FONT_TITLE, size=size or cc.SIZE_TITLE, bold=True)
    return Font(name=cc.FONT_NOTE, size=size or cc.SIZE_NOTE, bold=bold)


def _align(h="center", v="center", wrap=True, indent=0):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap, indent=indent)


def _fill(color):
    return PatternFill("solid", fgColor=color)


def put(ws, rng, value=None, font=None, align=None, fill=None):
    """写入一个单元格或合并区（合并区先 merge，再写左上角，再整格铺边框/底色）。"""
    min_col, min_row, max_col, max_row = range_boundaries(rng)
    if max_col > min_col or max_row > min_row:
        try:
            ws.merge_cells(rng)
        except ValueError:
            pass  # 已被合并，忽略
    cell = ws.cell(row=min_row, column=min_col)
    cell.value = value
    cell.font = font or _font("body")
    cell.alignment = align or _align()
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            cc_cell = ws.cell(row=r, column=c)
            cc_cell.border = BORDER
            if fill:
                cc_cell.fill = _fill(fill)
    return cell


def fill_grid(ws, min_row, max_row, min_col, max_col):
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            ws.cell(row=r, column=c).border = BORDER


def blank_or(value, placeholder=cc.PLACEHOLDER):
    return value if cc.has_text(value) else placeholder


def circled(i):
    return CIRCLED[i - 1] if 1 <= i <= 20 else f"({i})"


# ---------------------------------------------------------------- 检验卡 sheet
def _plan_blocks(items, part):
    """第一遍：算出每个检验项目块的逐条行高与整体行高。"""
    part_plan = part.get("plan")
    any_item_plan = any(cc.has_text(it.get("plan")) for it in items)
    card_level_plan = cc.has_text(part_plan) and not any_item_plan

    blocks = []
    for idx, it in enumerate(items):
        entries = list(cc.iter_requirement_entries(it))
        if not entries:
            entries = [{"text": None}]
        numbered = any(cc.has_text(e.get("no")) for e in entries)
        heights = []
        for e in entries:
            text = e.get("text")
            if numbered:
                h = max(1, cc.est_lines(text, cc.W_REQ_SPEC),
                        cc.est_lines(e.get("means") or it.get("means"), cc.W_MEANS))
            else:
                h = max(1, cc.est_lines(text, cc.W_REQ_FULL),
                        cc.est_lines(it.get("means"), cc.W_MEANS))
            heights.append(h)

        plan_text = None if card_level_plan else (it.get("plan") or part_plan)
        plan_lines = cc.est_lines(plan_text, cc.W_PLAN) if not card_level_plan else 0
        oper_lines = cc.est_lines(it.get("operation"), cc.W_OPER)

        blocks.append({
            "item": it,
            "entries": entries,
            "heights": heights,
            "numbered": numbered,
            "plan_text": plan_text,
            "plan_lines": plan_lines,
            "oper_lines": oper_lines,
            "rows": sum(heights),
        })

    # 块内加高：检验方案 / 检验操作要求 需要的高度大于条目行高之和时，补到最后一条
    for b in blocks:
        need = max(b["rows"], b["plan_lines"], b["oper_lines"])
        if need > b["rows"]:
            b["heights"][-1] += need - b["rows"]
            b["rows"] = need

    total = sum(b["rows"] for b in blocks)

    # 整卡共用检验方案：整列合并，整卡高度须容得下该段文本
    card_plan_lines = cc.est_lines(part_plan, cc.W_PLAN) if card_level_plan else 0
    need_total = max(total, card_plan_lines, MIN_DATA_ROWS)
    if need_total > total and blocks:
        blocks[-1]["heights"][-1] += need_total - total
        blocks[-1]["rows"] += need_total - total
    return blocks, card_level_plan


def build_card(wb, part, meta, base_dir, top_sign=None):
    name = f'{part.get("seq", 0)}.{part.get("name", "零件")}'
    ws = wb.create_sheet(title=sanitize_sheet_title(name))
    ws.sheet_view.showGridLines = False

    for col, width in cc.COL_WIDTHS.items():
        ws.column_dimensions[col].width = width

    # ---- 页眉（rows 1-2）
    company = meta.get("company")
    put(ws, "B1:D2", company if cc.has_text(company) else "单位名称",
        font=_font("body", 12, bold=True),
        fill=None if cc.has_text(company) else cc.PH_FILL)
    put(ws, "E1:H2", "检  验  卡  片", font=_font("title"))
    put(ws, "I1:J1", "产品型号", font=_font("head"))
    put(ws, "K1:L1", blank_or(meta.get("product_model")), fill=None)
    put(ws, "M1:N1", "零/部件图号", font=_font("head"))
    put(ws, "O1:P1", blank_or(part.get("dwg_no")),
        fill=None if cc.has_text(part.get("dwg_no")) else cc.PH_FILL)
    file_no = part.get("file_no") or part.get("doc_no")
    put(ws, "Q1:R1", f"文件编号：{file_no}" if cc.has_text(file_no) else cc.PLACEHOLDER,
        fill=None if cc.has_text(file_no) else cc.PH_FILL)

    put(ws, "I2:J2", "产品名称", font=_font("head"))
    put(ws, "K2:L2", blank_or(meta.get("product_name")))
    put(ws, "M2:N2", "零/部件名称", font=_font("head"))
    put(ws, "O2:P2", blank_or(part.get("name")))
    page_total = part.get("page_total") or meta.get("page_total") or 1
    put(ws, "Q2", f"共 {page_total} 页", font=_font("body", 10))
    put(ws, "R2", "第 1 页", font=_font("body", 10))

    # ---- 表头（row 3）
    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 30
    heads = [
        ("B3:D3", "工 序 号/工 序 名 称"),
        ("E3:G3", "车   间"),
        ("H3:I3", "零 部 件 重 要 度 级 别"),
        ("J3:K3", "检验项目"),
        ("L3:N3", "技术要求"),
        ("O3", "检验手段"),
        ("P3:Q3", "检验方案"),
        ("R3", "检验操作要求"),
    ]
    for rng, text in heads:
        put(ws, rng, text, font=_font("head"))

    # ---- 工序 / 车间 / 重要度（row 4）
    ws.row_dimensions[4].height = 20
    put(ws, "B4:D4", blank_or(part.get("process")), fill=None if cc.has_text(part.get("process")) else cc.PH_FILL)
    put(ws, "E4:G4", blank_or(part.get("workshop")), fill=None if cc.has_text(part.get("workshop")) else cc.PH_FILL)
    put(ws, "H4:I4", blank_or(part.get("importance")), fill=None if cc.has_text(part.get("importance")) else cc.PH_FILL)

    # ---- 数据区
    items = part.get("items") or []
    blocks, card_level_plan = _plan_blocks(items, part)
    data_start = 5
    data_end = data_start + sum(b["rows"] for b in blocks) - 1

    cursor = data_start
    for b in blocks:
        it = b["item"]
        block_top = cursor
        no_idx = 0
        for e, h in zip(b["entries"], b["heights"]):
            r1, r2 = cursor, cursor + h - 1
            if b["numbered"]:
                no_idx += 1
                put(ws, f"L{r1}:L{r2}", e.get("no") or circled(no_idx))
                text = e.get("text")
                put(ws, f"M{r1}:N{r2}", blank_or(text),
                    fill=None if cc.has_text(text) else cc.PH_FILL)
                m = e.get("means") or it.get("means")
                put(ws, f"O{r1}:O{r2}", blank_or(m),
                    fill=None if cc.has_text(m) else cc.PH_FILL)
            else:
                text = e.get("text")
                put(ws, f"L{r1}:N{r2}", blank_or(text),
                    fill=None if cc.has_text(text) else cc.PH_FILL)
            for r in range(r1, r2 + 1):
                ws.row_dimensions[r].height = cc.ROW_H
            cursor = r2 + 1

        raw_item = it.get("item")
        put(ws, f"J{block_top}:K{cursor - 1}", blank_or(cc.normalize_item(raw_item) or raw_item))
        if not b["numbered"]:
            m = it.get("means")
            put(ws, f"O{block_top}:O{cursor - 1}", blank_or(m),
                fill=None if cc.has_text(m) else cc.PH_FILL)
        if not card_level_plan:
            plan = b["plan_text"]
            put(ws, f"P{block_top}:Q{cursor - 1}", blank_or(plan),
                fill=None if cc.has_text(plan) else cc.PH_FILL)
        oper = it.get("operation")
        put(ws, f"R{block_top}:R{cursor - 1}", blank_or(oper),
            fill=None if cc.has_text(oper) else cc.PH_FILL)

    if card_level_plan:
        plan = part.get("plan")
        put(ws, f"P{data_start}:Q{data_end}", plan)

    # ---- 简图框：B:I 贯通数据区（首行放标签，其余放图）
    put(ws, f"B{data_start}:I{data_start}", "  简 图：",
        font=_font("body", cc.SIZE_SKETCH_LABEL),
        align=_align("left", "center"))
    if data_end > data_start:
        put(ws, f"B{data_start + 1}:I{data_end}", None)
        ws.row_dimensions[data_start].height = 18
        insert_sketch(ws, part, data_start + 1, data_end)

    # ---- 左侧归档栏（版本号 / 描图 / 描校 / 底图号 / 装订号）
    side = [
        ("版本号", meta.get("version") or ""),
        ("描图", ""),
        ("描校", ""),
        ("底图号", ""),
        ("装订号", ""),
    ]
    r = data_start
    for label, value in side:
        if r > data_end:
            break
        put(ws, f"A{r}", label, font=_font("body", 10))
        r += 1
        if r > data_end:
            break
        put(ws, f"A{r}", value, font=_font("body", 10))
        r += 1

    # ---- 签署栏
    sign = part.get("sign") or top_sign or {}
    date = part.get("date") or meta.get("date") or ""
    r_sig = data_end + 1
    ws.row_dimensions[r_sig].height = 18
    ws.row_dimensions[r_sig + 1].height = 28
    put(ws, f"J{r_sig}:L{r_sig}", "设计（日期）", font=_font("head"))
    put(ws, f"M{r_sig}:N{r_sig}", "审核（日期）", font=_font("head"))
    put(ws, f"O{r_sig}:P{r_sig}", "标准化（日期）", font=_font("head"))
    put(ws, f"Q{r_sig}:R{r_sig}", "会签（日期）", font=_font("head"))
    for col_rng, key in (("J:L", "design"), ("M:N", "review"), ("O:P", "standard"), ("Q:R", "countersign")):
        v = sign.get(key)
        text = f"{v}\n{date}" if cc.has_text(v) else (date or cc.PLACEHOLDER)
        put(ws, f"{col_rng.split(':')[0][0]}{r_sig + 1}:{col_rng.split(':')[1][0]}{r_sig + 1}",
            text, font=_font("body", 10),
            fill=None if cc.has_text(v) else cc.PH_FILL)

    # ---- 更改栏
    r_rev = r_sig + 2
    ws.row_dimensions[r_rev].height = 18
    put(ws, f"B{r_rev}", "标记", font=_font("head", 9))
    put(ws, f"C{r_rev}", "处数", font=_font("head", 9))
    put(ws, f"D{r_rev}:E{r_rev}", "更改文件号", font=_font("head", 9))
    put(ws, f"F{r_rev}:G{r_rev}", "签  字", font=_font("head", 9))
    put(ws, f"H{r_rev}:I{r_rev}", "日  期", font=_font("head", 9))
    ws.row_dimensions[r_rev + 1].height = 18
    put(ws, f"B{r_rev + 1}", "")
    put(ws, f"C{r_rev + 1}", "")
    put(ws, f"D{r_rev + 1}:E{r_rev + 1}", "")
    put(ws, f"F{r_rev + 1}:G{r_rev + 1}", "")
    put(ws, f"H{r_rev + 1}:I{r_rev + 1}", "")

    # ---- 受控声明
    r_note = r_rev + 2
    ws.row_dimensions[r_note].height = 22
    notice = meta.get("controlled_notice")
    put(ws, f"H{r_note}:M{r_note}", blank_or(notice), font=_font("note"),
        fill=None if cc.has_text(notice) else cc.PH_FILL)

    # ---- 整卡描边补齐（数据区与页眉之间的空白格也画线）
    fill_grid(ws, 1, r_note, 1, 18)

    # ---- 打印设置
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:3"
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.16
    ws.page_margins.top = ws.page_margins.bottom = 0.16
    ws.print_area = f"A1:R{r_note}"
    return ws


def insert_sketch(ws, part, top_row, bottom_row):
    """把零件视图贴进简图框（等比例缩放到框内）。"""
    sketch = part.get("sketch") or {}
    img_path = sketch.get("image")
    if not cc.has_text(img_path):
        return
    if not os.path.isabs(img_path):
        img_path = os.path.join(os.path.dirname(os.path.abspath(sketch.get("_base", ""))), img_path)
    if not os.path.isfile(img_path):
        print(f"[warn] 简图文件不存在，已跳过：{img_path}", file=sys.stderr)
        return

    box_w = sum(round(cc.COL_WIDTHS[c] * 7) + 5 for c in "BCDEFGHI")
    box_h = (bottom_row - top_row + 1) * int(cc.ROW_H * 96 / 72)

    from PIL import Image as PILImage  # 仅用于读取像素尺寸
    with PILImage.open(img_path) as im:
        iw, ih = im.size
    scale = min(box_w / iw, box_h / ih, 1.0)
    img = XLImage(img_path)
    img.width = max(1, int(iw * scale))
    img.height = max(1, int(ih * scale))
    ws.add_image(img, f"B{top_row}")


def sanitize_sheet_title(title: str) -> str:
    for ch in "[]:*?/\\":
        title = title.replace(ch, "_")
    return title[:31]


# ---------------------------------------------------------------- 封面 / 目录
COVER_WIDTHS = {"A": 11.1, "B": 13.0, "C": 11.0, "D": 9.0, "E": 9.0, "F": 11.0,
                "G": 14.6, "H": 15.6, "I": 14.1, "J": 13.9, "K": 23.4}


def build_cover(wb, data):
    meta = data.get("meta") or {}
    sign = data.get("sign") or {}
    date = meta.get("date") or ""
    ws = wb.create_sheet(title="封面")
    ws.sheet_view.showGridLines = False
    for col, width in COVER_WIDTHS.items():
        ws.column_dimensions[col].width = width

    model = meta.get("product_model") or cc.PLACEHOLDER
    pname = meta.get("product_name") or ""
    put(ws, "D7:I7", f"{model}   {pname}".strip(), font=_font("body", 16))
    put(ws, "A10:K13", "检  验  卡  片", font=_font("title", 28))
    put(ws, "A15:K15", meta.get("cover_doc_no") or meta.get("doc_no") or cc.PLACEHOLDER,
        font=_font("body", 14))

    def sign_text(label, key):
        v = sign.get(key)
        return f"{label}：{v}" if cc.has_text(v) else f"{label}："

    put(ws, "B20", sign_text("设计", "design"), font=_font("body", 12), align=_align("left"))
    put(ws, "F20", sign_text("审核", "review"), font=_font("body", 12), align=_align("left"))
    put(ws, "I20", sign_text("标准化", "standard"), font=_font("body", 12), align=_align("left"))
    put(ws, "C22:F22", sign_text("会签", "countersign"), font=_font("body", 12), align=_align("left"))
    put(ws, "H22:J22", sign_text("批准", "approve"), font=_font("body", 12), align=_align("left"))

    company = meta.get("company")
    put(ws, "E27:I28", blank_or(company), font=_font("body", 14),
        fill=None if cc.has_text(company) else cc.PH_FILL)
    put(ws, "F29:H29", date or cc.PLACEHOLDER, font=_font("body", 12),
        fill=None if cc.has_text(date) else cc.PH_FILL)
    notice = meta.get("controlled_notice")
    put(ws, "E31:I31", blank_or(notice), font=_font("note", 12),
        fill=None if cc.has_text(notice) else cc.PH_FILL)

    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.3
    return ws


CATALOG_WIDTHS = {"A": 6, "B": 20, "C": 20, "D": 18, "E": 6, "F": 12}


def build_catalog(wb, data):
    meta = data.get("meta") or {}
    sign = data.get("sign") or {}
    date = meta.get("date") or ""
    ws = wb.create_sheet(title="检验目录")
    ws.sheet_view.showGridLines = False
    for col, width in CATALOG_WIDTHS.items():
        ws.column_dimensions[col].width = width

    company = meta.get("company")
    put(ws, "A1:C1", blank_or(company), font=_font("body", 12),
        fill=None if cc.has_text(company) else cc.PH_FILL)
    put(ws, "D1:F1", "检 验 卡 片 目 录", font=_font("title", 16))
    put(ws, "A2", "产品型号", font=_font("head"))
    put(ws, "B2:C2", blank_or(meta.get("product_model")))
    put(ws, "D2", "产品名称", font=_font("head"))
    put(ws, "E2:F2", blank_or(meta.get("product_name")))
    put(ws, "A3", "版本", font=_font("head"))
    put(ws, "B3", meta.get("version") or "")
    put(ws, "D3", "文件编号", font=_font("head"))
    put(ws, "E3:F3", meta.get("doc_no") or cc.PLACEHOLDER,
        fill=None if cc.has_text(meta.get("doc_no")) else cc.PH_FILL)

    for col, text in zip("ABCDEF", ("序号", "文 件 编 号", "图 样 代 号", "文件名称", "页数", "备注")):
        put(ws, f"{col}4", text, font=_font("head"))

    catalog = data.get("catalog")
    if not catalog:
        catalog = [{
            "seq": p.get("seq"), "doc_no": p.get("doc_no") or p.get("file_no") or "",
            "dwg_no": p.get("dwg_no") or "", "name": p.get("name") or "",
            "pages": p.get("page_total") or 1, "remark": "",
        } for p in (data.get("parts") or [])]

    r = 5
    for entry in catalog:
        put(ws, f"A{r}", entry.get("seq"))
        put(ws, f"B{r}", entry.get("doc_no") or cc.PLACEHOLDER)
        put(ws, f"C{r}", entry.get("dwg_no") or cc.PLACEHOLDER)
        put(ws, f"D{r}", entry.get("name") or cc.PLACEHOLDER)
        put(ws, f"E{r}", entry.get("pages"))
        put(ws, f"F{r}", entry.get("remark") or "")
        ws.row_dimensions[r].height = 20
        r += 1

    r += 1
    wsign = [
        ("编制（日期）", "design"),
        ("审核（日期）", "review"),
        ("标准化（日期）", "standard"),
        ("会签（日期）", "countersign"),
    ]
    for i in range(0, 4, 2):
        put(ws, f"A{r}", wsign[i][0], font=_font("head"))
        put(ws, f"B{r}:C{r}", _sign_cell(sign, wsign[i][1], date))
        put(ws, f"D{r}", wsign[i + 1][0], font=_font("head"))
        put(ws, f"E{r}:F{r}", _sign_cell(sign, wsign[i + 1][1], date))
        ws.row_dimensions[r].height = 24
        r += 1

    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.3
    return ws


def _sign_cell(sign, key, date):
    v = sign.get(key)
    if cc.has_text(v):
        return f"{v}\n{date}" if date else v
    return date or cc.PLACEHOLDER


# ---------------------------------------------------------------- 入口
def build(data, out_path):
    meta = data.get("meta") or {}
    base_dir = os.path.dirname(os.path.abspath(out_path))
    wb = Workbook()
    wb.remove(wb.active)

    build_cover(wb, data)
    build_catalog(wb, data)
    for part in data.get("parts") or []:
        sketch = part.get("sketch")
        if isinstance(sketch, dict) and cc.has_text(sketch.get("image")) and not os.path.isabs(sketch["image"]):
            # 相对路径按数据源所在目录解析
            sketch = dict(sketch)
            sketch["image"] = os.path.normpath(os.path.join(meta.get("_data_dir", base_dir), sketch["image"]))
            part = dict(part, sketch=sketch)
        build_card(wb, part, meta, base_dir, data.get("sign"))

    cc.ensure_dir(out_path)
    wb.save(out_path)
    return out_path


def main():
    ap = argparse.ArgumentParser(description="card_data.json → 检验卡片 .xlsx")
    ap.add_argument("--data", required=True, help="card_data.json 路径")
    ap.add_argument("--out", help="输出 .xlsx 路径（缺省：<数据源目录>/<型号>_检验卡片.xlsx）")
    args = ap.parse_args()

    data = cc.load_card_data(args.data)
    data.setdefault("meta", {})
    data["meta"]["_data_dir"] = os.path.dirname(os.path.abspath(args.data))

    report = cc.validate(data)
    for w in report["warnings"]:
        print(f"[warn] {w}", file=sys.stderr)
    if report["errors"]:
        for e in report["errors"]:
            print(f"[error] {e}", file=sys.stderr)
        sys.exit(2)

    out = args.out or os.path.join(
        os.path.dirname(os.path.abspath(args.data)),
        f'{data["meta"].get("product_model") or "检验卡片"}_检验卡片.xlsx')
    build(data, out)
    print(f"[ok] 已生成：{out}")
    print(f"[ok] 零件数：{len(data.get('parts') or [])}　待补项：{len(report['placeholders'])}")


if __name__ == "__main__":
    main()
