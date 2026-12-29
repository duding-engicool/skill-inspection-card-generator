# -*- coding: utf-8 -*-
"""inspection-card-generator 共享模块。

职责：
1. 读取与校验数据源 card_data.json
2. 检验项目 / 检验手段枚举与别名归一化（原表笔误在此收口，不再往下传）
3. 单元格文本度量（估算换行行数，用于自动加高行，避免裁字）
4. 版式常量（列宽、字体、占位符、填充色）

本模块只读输入，不修改任何用户原始文件。
"""
from __future__ import annotations

import json
import math
import os

# ---------------------------------------------------------------- 占位与样式
PLACEHOLDER = "[待补]"          # 读不到 / 未提供的必填内容一律落此标记
PH_FILL = "FFF2CC"              # 占位单元格淡黄底
FIELD_FILL = "F2F2F2"           # 字段标签淡灰底（可选）

FONT_BODY = "仿宋"              # 主体字体
FONT_HEAD = "微软雅黑"          # 表头 / 签署栏标签
FONT_TITLE = "微软雅黑"         # 大标题
FONT_NOTE = "宋体"              # 受控声明

SIZE_BODY = 11
SIZE_HEAD = 11
SIZE_TITLE = 20
SIZE_NOTE = 14
SIZE_SKETCH_LABEL = 10

ROW_H = 15.0                    # 数据行标准行高（pt）

# 列宽（沿用受控检验卡原表列宽，单位：Excel 字符宽）
COL_WIDTHS = {
    "A": 10.5, "B": 5.0, "C": 5.8, "D": 11.9, "E": 6.5, "F": 9.4, "G": 4.2,
    "H": 9.8, "I": 11.2, "J": 2.8, "K": 6.2, "L": 7.2, "M": 5.2, "N": 10.5,
    "O": 10.9, "P": 6.0, "Q": 9.1, "R": 12.9,
}

# 数据区各列组宽度（供文本度量使用）
W_ITEM = COL_WIDTHS["J"] + COL_WIDTHS["K"]                 # 检验项目  9.0
W_REQ_FULL = COL_WIDTHS["L"] + COL_WIDTHS["M"] + COL_WIDTHS["N"]   # 技术要求（整行）22.9
W_REQ_NO = COL_WIDTHS["L"]                                 # 技术要求-序号列 7.2
W_REQ_SPEC = COL_WIDTHS["M"] + COL_WIDTHS["N"]             # 技术要求-数值列 15.7
W_MEANS = COL_WIDTHS["O"]                                  # 检验手段 10.9
W_PLAN = COL_WIDTHS["P"] + COL_WIDTHS["Q"]                 # 检验方案 15.1
W_OPER = COL_WIDTHS["R"]                                   # 检验操作要求 12.9
W_SKETCH = sum(COL_WIDTHS[c] for c in "BCDEFGHI")          # 简图框 63.8

# ---------------------------------------------------------------- 枚举
# 检验项目基准 10 类（来自参考表去重后的常用项）
ITEM_ENUM = ["外观", "材质", "尺寸", "硬度", "螺纹", "盐雾", "特性", "铆接牢固性", "扭矩", "环保检测"]
# 可选项目：非常见，仅在用户明确提出时纳入
ITEM_OPTIONAL = ["圈数"]
# 别名归一化：原表里并存的写法/笔误，统一收口到基准词
ITEM_ALIAS = {
    "材料": "材质",
    "卡尺": "尺寸",          # 参考表里曾把检验项目误写成量具名
    "盐雾试验": "盐雾",
    "盐雾测试": "盐雾",
    "铆接": "铆接牢固性",
    "环保": "环保检测",
    "硬度检测": "硬度",
    "尺寸检测": "尺寸",
    "外观检测": "外观",
    "螺纹检测": "螺纹",
    "材质检测": "材质",
}

# 检验手段（来自参考表去重后的 19 个写法）
MEANS_ENUM = [
    "目测", "目视", "核对质保书", "查材质保证书", "游标卡尺", "投影仪",
    "销式塞规", "通止规", "肖氏硬度计", "布氏硬度计", "盐雾试验机",
    "查看RoHS报告", "查RoHS报告", "热裂解测试仪", "光谱仪",
    "检测工装", "弹簧扭转试验机", "数显测力计", "扭矩扳手",
]

# 扩展推荐量具（参考表 19 词之外、按尺寸类型可推荐的量具/仪器；
# 只作为推荐候选，写入前必须经用户确认；与参考 19 词同等待遇，不触发"非reference口径"告警）
MEANS_EXTENDED = [
    "千分尺", "数显千分尺", "内径千分尺", "高度尺", "深度尺",
    "影像测量仪", "三坐标测量机", "R 样板", "角度尺", "百分表", "塞尺",
]

# 检验项目 → 可选检验手段（证据：参考表各卡实际搭配）
MEANS_BY_ITEM = {
    "外观": ["目测", "目视"],
    "材质": ["核对质保书", "查材质保证书"],
    "尺寸": ["游标卡尺", "投影仪", "销式塞规", "检测工装"],
    "硬度": ["肖氏硬度计", "布氏硬度计"],
    "螺纹": ["通止规"],
    "盐雾": ["盐雾试验机"],
    "特性": ["弹簧扭转试验机", "检测工装"],
    "铆接牢固性": ["数显测力计"],
    "扭矩": ["扭矩扳手"],
    "环保检测": ["查看RoHS报告", "查RoHS报告", "热裂解测试仪", "光谱仪"],
    "圈数": [],
}

# 注：检验方案 / 检验操作要求的话术**不写进脚本**。
# 本工具是通用工具，不预置任何公司的受控文件号、抽样方案或话术口径；
# 话术库（references/wording-library.md）里的示例文件号一律用 *** 占位，
# 必须由用户给出或确认替换后才填进 card_data.json。


# ---------------------------------------------------------------- 文本度量
def visual_len(text: str) -> int:
    """按 Excel 字符宽单位估算文本长度：CJK/全角 = 2，ASCII = 1。"""
    if text is None:
        return 0
    n = 0
    for ch in str(text):
        n += 1 if ord(ch) < 128 else 2
    return n


def est_lines(text: str, width_units: float) -> int:
    """估算文本在给定列宽下的换行行数（逐段落求和，至少 1 行）。"""
    if text is None or str(text).strip() == "":
        return 1
    total = 0
    for seg in str(text).split("\n"):
        if width_units <= 0:
            total += 1
            continue
        total += max(1, math.ceil(visual_len(seg) / width_units))
    return max(1, total)


def has_text(value) -> bool:
    return value is not None and str(value).strip() != ""


# ---------------------------------------------------------------- 数据加载
REQUIRED_META = ("product_model", "product_name")   # 至少要有其一；缺的那一项走 [待补]
REQUIRED_PART = ("seq", "name", "items")


def load_card_data(path: str) -> dict:
    with open(path, "r", encoding="utf-8") as fh:
        return json.load(fh)


def normalize_item(value: str):
    """检验项目归一化：能归一化返回基准词，否则返回 None。"""
    if not has_text(value):
        return None
    v = str(value).strip()
    if v in ITEM_ENUM or v in ITEM_OPTIONAL:
        return v
    if v in ITEM_ALIAS:
        return ITEM_ALIAS[v]
    return None


def normalize_means(value: str):
    """检验手段归一化（仅去空白），返回原词或 None。"""
    if not has_text(value):
        return None
    v = str(value).strip().replace(" ", "")
    for m in MEANS_ENUM:
        if m.replace(" ", "") == v:
            return m
    return v


# ---------------------------------------------------------------- 校验与待补清单
def iter_requirement_entries(item: dict):
    """统一技术要求条目：纯字符串 → {'text': ...}；对象 → 原样。"""
    for entry in item.get("requirements") or []:
        if isinstance(entry, dict):
            yield entry
        else:
            yield {"text": str(entry)}


def find_pending_tokens(value) -> list:
    """找出文本里的【…】待定占位符（推荐草案未拍板的部分）。"""
    if not has_text(value):
        return []
    import re as _re
    return _re.findall(r"【[^】]*】", str(value))


def audit_placeholders(data: dict) -> list:
    """列出所有会落 [待补] 的位置，交付时作为「待补清单」交给用户。"""
    out = []
    meta = data.get("meta") or {}
    for key, label in (("product_model", "产品型号"), ("product_name", "产品名称")):
        if not has_text(meta.get(key)):
            out.append({"where": "页眉", "field": label, "note": "图纸/用户未提供"})
    sign = data.get("sign") or {}
    for key, label in (("design", "设计"), ("review", "审核"), ("standard", "标准化"), ("countersign", "会签")):
        if not has_text(sign.get(key)):
            out.append({"where": "封面/签署栏", "field": label, "note": "签署人未提供"})
    if not has_text((data.get("meta") or {}).get("controlled_notice")):
        out.append({"where": "页脚/受控声明", "field": "controlled_notice", "note": "未提供受控声明文本"})
    if not has_text((data.get("meta") or {}).get("date")):
        out.append({"where": "签署栏/封面", "field": "日期", "note": "未提供"})
    for part in data.get("parts") or []:
        tag = f'{part.get("seq", "?")}.{part.get("name", "?")}'
        if not has_text(part.get("dwg_no")):
            out.append({"where": tag, "field": "零/部件图号", "note": "图纸未读到"})
        if not has_text(part.get("process")):
            out.append({"where": tag, "field": "工序号/工序名称", "note": "图纸未给出"})
        if not has_text(part.get("workshop")):
            out.append({"where": tag, "field": "车间", "note": "图纸未给出"})
        if not has_text(part.get("importance")):
            out.append({"where": tag, "field": "重要度级别", "note": "未提供"})
        if not (part.get("sketch") or {}).get("image"):
            out.append({"where": tag, "field": "简图", "note": "无零件视图（未裁剪或用户选择不做）"})
        part_plan = part.get("plan")
        for item in part.get("items") or []:
            name = item.get("item") or "?"
            if not (item.get("requirements") or []):
                out.append({"where": tag, "field": f"{name}/技术要求", "note": "未读到"})
            if not has_text(item.get("means")):
                out.append({"where": tag, "field": f"{name}/检验手段", "note": "未读到"})
            if not has_text(item.get("operation")):
                out.append({"where": tag, "field": f"{name}/检验操作要求", "note": "未读到"})
            if not has_text(part_plan) and not has_text(item.get("plan")):
                out.append({"where": tag, "field": f"{name}/检验方案", "note": "未读到"})
            for fld in ("plan", "means", "operation"):
                for tok in find_pending_tokens(item.get(fld)):
                    out.append({"where": tag, "field": f"{name}/{fld}", "note": f"含待定占位 {tok}"})
        for fld in ("plan",):
            for tok in find_pending_tokens(part_plan):
                out.append({"where": tag, "field": f"整卡/{fld}", "note": f"含待定占位 {tok}"})
    return out


def validate(data: dict) -> dict:
    """结构 / 枚举 / 映射校验。返回 {'errors': [...], 'warnings': [...], 'placeholders': [...]}。"""
    errors, warnings = [], []
    meta = data.get("meta") or {}
    if not any(has_text(meta.get(k)) for k in REQUIRED_META):
        errors.append("meta.product_model 与 meta.product_name 至少要填一个（都没有说明这不是一张检验卡）")

    parts = data.get("parts") or []
    if not parts:
        errors.append("parts 为空：至少需要 1 个零件")

    mode = meta.get("mode", "set")
    if mode not in ("set", "single"):
        errors.append(f'meta.mode 非法：{mode!r}（只允许 "set" / "single"）')

    seen_seq = set()
    for part in parts:
        tag = f'零件 {part.get("seq", "?")}（{part.get("name", "?")}）'
        for key in REQUIRED_PART:
            if key == "items":
                if not part.get("items"):
                    errors.append(f"{tag}：items 为空")
            elif not has_text(part.get(key)):
                errors.append(f"{tag}：缺少 {key}")
        if part.get("seq") in seen_seq:
            errors.append(f"{tag}：seq 重复")
        seen_seq.add(part.get("seq"))

        for item in part.get("items") or []:
            raw = item.get("item")
            canon = normalize_item(raw)
            if canon is None:
                errors.append(f'{tag}：检验项目「{raw}」不在枚举内（基准10类：{"/".join(ITEM_ENUM)}）')
            elif canon != str(raw).strip():
                warnings.append(f'{tag}：检验项目「{raw}」已归一化为「{canon}」（原词疑似笔误或别名）')

            cans = MEANS_ENUM
            entries = list(iter_requirement_entries(item))
            means_list = [item.get("means")] + [e.get("means") for e in entries]
            for m in means_list:
                if not has_text(m):
                    continue
                nm = normalize_means(m)
                if nm in MEANS_EXTENDED:
                    continue  # 推荐词表内的量具，无需告警
                if nm not in MEANS_ENUM:
                    warnings.append(f'{tag}：检验手段「{m}」不在常用 19 词内，已按原文保留')
                elif canon:
                    allowed = MEANS_BY_ITEM.get(canon, [])
                    if allowed and nm not in allowed:
                        warnings.append(f'{tag}：检验手段「{nm}」与检验项目「{canon}」非参考表常见搭配，请复核')

    return {"errors": errors, "warnings": warnings, "placeholders": audit_placeholders(data)}


def ensure_dir(path: str):
    d = os.path.dirname(os.path.abspath(path))
    if d and not os.path.isdir(d):
        os.makedirs(d, exist_ok=True)
