#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""检验手段 + 检验方案 推荐（只读，不改 card_data.json）。

用法：
    python recommend.py --data card_data.json [--out recommendations.md] [--json recommendations.json]

做什么：
    1. 解析每条技术要求（尺寸类）→ 类型 / 公称值 / 公差带宽 / 特性等级 [A]/[B]
    2. 按 references/means-recommendation.md 的规则给出「主推 + 备选 + 依据」
    3. 按 references/plan-recommendation.md 的规则给出「检验水平 / 频次」建议，并拼一份整卡方案草案
    4. 输出确认表（markdown）+ 机器可读 json

不做什么（红线）：
    - 不写入 card_data.json；不替用户定案（推荐必须经用户在确认表上勾选）
    - 不编 AQL / Ac / Re；整卡草案里这些位置写【待补】占位
    - 只做「频次 + 检验水平」推荐，不内置 GB/T 2828 抽样表去算样本量
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys

import card_common as cc

# ---------------------------------------------------------------- 未注公差（GB/T 1804-2000 表1，线性尺寸 ± 值，单位 mm）
UNNOTED_TABLES = {
    "f": [(0.5, 3, 0.05), (3, 6, 0.05), (6, 30, 0.1), (30, 120, 0.15), (120, 400, 0.2)],
    "m": [(0.5, 3, 0.1), (3, 6, 0.1), (6, 30, 0.2), (30, 120, 0.3), (120, 400, 0.5)],
    "c": [(0.5, 3, 0.2), (3, 6, 0.3), (6, 30, 0.5), (30, 120, 0.8), (120, 400, 1.2)],
    "v": [(3, 6, 0.5), (6, 30, 1.0), (30, 120, 1.5), (120, 400, 2.5)],
}
UNNOTED_SPEC_RE = re.compile(r"1804[^a-zA-Z0-9]*(?:[-–—]\s*)?([fmcv])", re.I)

# ---------------------------------------------------------------- 手段推荐规则（带公差的量具门槛）
# 公差带 T（上偏差 - 下偏差）。门槛按「量具分辨力不宜大于公差带的 1/5~1/10」的常用做法分档。
LINEAR_TIERS = [
    (0.10, ["游标卡尺"], ["千分尺", "投影仪"],
     "≥0.1：卡尺分辨力 0.02 已达 1/5~1/10，够用"),
    (0.02, ["千分尺", "投影仪"], ["数显千分尺", "游标卡尺"],
     "0.02~0.1：千分尺（0.01）/投影仪可读；卡尺 0.02 仅公差的 1/2.5，低于常用门槛，只能粗判"),
    (0.005, ["数显千分尺", "影像测量仪", "投影仪"], ["千分尺"],
     "0.005~0.02：需 0.001 级数显量具或光学/影像测量，卡尺不可用"),
    (0.0, ["影像测量仪", "三坐标测量机"], ["检测工装"],
     "<0.005：常规量具不够，需影像/三坐标或专用检具，并确认量具不确定度"),
]
HOLE_TIERS = [
    (0.10, ["销式塞规", "内径千分尺"], ["影像测量仪"],
     "孔径 ≥0.1：通止规（销式塞规）判定或内径千分尺读数"),
    (0.02, ["销式塞规", "影像测量仪"], ["内径千分尺"],
     "孔径 0.02~0.1：小孔径优先通止规/影像测量仪；内径千分尺受孔径与结构限制"),
    (0.005, ["影像测量仪", "三坐标测量机"], ["销式塞规"],
     "孔径 0.005~0.02：以影像/三坐标读数为主，通止规需专门设计"),
    (0.0, ["三坐标测量机", "影像测量仪"], [],
     "孔径 <0.005：需影像/三坐标并做不确定度确认"),
]

TYPE_MEANS = {
    "radius": (["投影仪"], ["R 样板", "影像测量仪"],
               "半径/圆角：投影仪放大比对最常用；R 样板需按名义半径配套"),
    "chamfer": (["投影仪"], ["目测", "影像测量仪"],
                "倒角多作装配避让/外观控制；图纸未给公差时可用目测+投影仪抽核"),
    "angle": (["角度尺"], ["影像测量仪", "投影仪"],
              "角度：角度尺便携；影像/投影仪读数更稳"),
    "thread": (["通止规"], ["影像测量仪"],
               "螺纹：通止规按螺纹规格与精度等级配套"),
    "gdt": (["三坐标测量机", "检测工装"], ["百分表"],
            "形位公差：需按基准建立坐标系/模拟基准；通用量具不能直接判定"),
    "diameter": (["销式塞规", "内径千分尺"], ["千分尺", "影像测量仪"],
                 "φ 直径：内孔→销式塞规/内径千分尺；外圆→千分尺；请按图面确认孔或轴"),
}
TYPE_TITLES = {
    "linear": "线性尺寸", "diameter": "直径 φ", "radius": "半径 R", "chamfer": "倒角 C",
    "angle": "角度", "thread": "螺纹", "gdt": "形位公差", "unknown": "未识别",
}

# ---------------------------------------------------------------- 方案推荐规则（只看频次 + 检验水平）
PLAN_RULES = {
    "外观": {"level": "一般水平 II", "freq": "1次/批", "reason": "外观按一般水平 II 抽检"},
    "尺寸": {"level": "特殊水平 S-2", "freq": "1次/批", "reason": "尺寸类按特殊水平 S-2（性能/尺寸一档）"},
    "螺纹": {"level": "特殊水平 S-2", "freq": "1次/批", "reason": "螺纹按尺寸/性能档特殊水平 S-2"},
    "硬度": {"level": "特殊水平 S-2", "freq": "1批/3件", "reason": "硬度属破坏性/半破坏检测，按 1批/3件 抽取"},
    "特性": {"level": "特殊水平 S-2", "freq": "1次/批", "reason": "特性/性能按特殊水平 S-2"},
    "铆接牢固性": {"level": "特殊水平 S-2", "freq": "1次/批", "reason": "铆接强度按特殊水平 S-2"},
    "扭矩": {"level": "特殊水平 S-2", "freq": "1次/批", "reason": "扭矩按特殊水平 S-2"},
    "材质": {"level": "", "freq": "1次/批", "reason": "材质凭质保书随批核验"},
    "盐雾": {"level": "", "freq": "1次/年", "reason": "盐雾多按年度/型式验证"},
    "环保检测": {"level": "", "freq": "1次/年", "reason": "环保按报告有效期/年度更新"},
    "圈数": {"level": "", "freq": "1次/批", "reason": "圈数无参考资料，需用户确认频次"},
}
FREQ_ONLY_HINT = "方案只做「频次 + 检验水平」推荐；AQL/Ac/Re 一律写【待补】占位，不内置抽样表算样本量"


# ---------------------------------------------------------------- 解析
GD_MARKS = ("⊥", "∥", "◎", "⌖", "○", "⌭", "⌓", "⌯", "↗")
GD_WORDS = ("垂直度", "平行度", "平面度", "同轴度", "位置度", "圆度", "圆柱度", "跳动", "对称度", "倾斜度")


def _num(s):
    s = (s or "").strip().replace("＋", "+").replace("－", "-").replace("—", "-")
    if s in ("", "+", "-"):
        return 0.0
    try:
        return float(s)
    except ValueError:
        return None


def parse_entry(text: str) -> dict:
    """把一条技术要求解析成 {type, nominal, upper, lower, tol, marks, raw}。"""
    raw = str(text or "")
    marks = re.findall(r"\[([AB])\]", raw)
    core = re.sub(r"\[[AB]\]", "", raw).strip()
    core = core.replace("（", "(").replace("）", ")").replace("Φ", "φ").replace("Ø", "φ").replace("ø", "φ")
    out = {"raw": raw, "marks": marks, "type": "unknown", "nominal": None,
           "upper": None, "lower": None, "tol": None}

    # 1) 形位公差
    if any(core.startswith(m) for m in GD_MARKS) or any(w in core for w in GD_WORDS):
        out["type"] = "gdt"
        m = re.search(r"(\d+(?:\.\d+)?)", core)
        if m:
            out["tol"] = float(m.group(1))
        return out

    # 2) 半径 / 倒角
    m = re.match(r"^[Rr]\s*(\d+(?:\.\d+)?)", core)
    if m:
        out.update(type="radius", nominal=float(m.group(1)))
        return out
    m = re.match(r"^[Cc]\s*(\d+(?:\.\d+)?)", core)
    if m:
        out.update(type="chamfer", nominal=float(m.group(1)))
        return out

    # 3) 直径
    m = re.match(r"^[φ]\s*(\d+(?:\.\d+)?)", core)
    typ = None
    if m:
        typ, nominal = "diameter", float(m.group(1))
    else:
        m = re.match(r"^[Mm]\s*(\d+(?:\.\d+)?)", core)
        if m:
            typ, nominal = "thread", float(m.group(1))
        elif "°" in core:
            typ, nominal = "angle", None
            mm = re.search(r"(\d+(?:\.\d+)?)\s*°", core)
            if mm:
                nominal = float(mm.group(1))
        else:
            m = re.match(r"^(\d+(?:\.\d+)?)", core)
            if m:
                typ, nominal = "linear", float(m.group(1))
    if typ is None:
        return out
    out["type"], out["nominal"] = typ, nominal

    # 4) 公差
    pm = re.search(r"\(([^()]*)\)", core)
    inner = pm.group(1) if pm else None
    if inner and "±" in inner:
        v = _num(inner.split("±")[-1])
        if v is not None:
            out["upper"], out["lower"] = v, -v
    elif inner and ("/" in inner or "," in inner):
        a, b = re.split(r"[/,]", inner, maxsplit=1)
        ua, lb = _num(a), _num(b)
        if ua is not None and lb is not None:
            out["upper"], out["lower"] = ua, lb
    else:
        sm = re.search(r"±\s*(\d+(?:\.\d+)?)", core)
        if sm:
            v = float(sm.group(1))
            out["upper"], out["lower"] = v, -v
    if out["upper"] is not None and out["lower"] is not None:
        out["tol"] = round(out["upper"] - out["lower"], 6)
    return out


def unnoted_tol(meta: dict, nominal: float):
    """未注公差：按 meta.unnoted_tolerance（如 GB/T 1804-m）查内置表，返回 (半值, 来源说明) 或 (None, 原因)。"""
    spec = str(meta.get("unnoted_tolerance") or "").strip()
    if not spec:
        return None, "未提供未注公差标准（meta.unnoted_tolerance 空）"
    m = UNNOTED_SPEC_RE.search(spec)
    if not m:
        return None, f"未注公差标准「{spec}」不在内置表（内置 f/m/c/v 线性尺寸档）"
    cls = m.group(1).lower()
    if nominal is None:
        return None, "公称值缺失，无法查未注公差表"
    for lo, hi, half in UNNOTED_TABLES[cls]:
        if lo <= nominal < hi:
            return half, f"未注公差按 {spec}（内置表 GB/T 1804 {cls} 级：{lo}~{hi} → ±{half}）"
    return None, f"公称值 {nominal} 超出内置未注公差表范围（0.5~400）"


def _tier(tiers, tol):
    for threshold, primary, backup, note in tiers:
        if tol >= threshold:
            return primary, backup, note
    return [], [], ""


def _level_note(marks):
    if "A" in marks:
        return "特性等级 A：建议优先仪器读数并记录实测值"
    if "B" in marks:
        return ""
    return ""


def recommend_means(parsed: dict, meta: dict) -> dict:
    """按解析结果给「主推/备选/依据」。拿不准时 confidence=低 且 primary 为空。"""
    typ = parsed["type"]
    tol = parsed["tol"]
    marks = parsed.get("marks") or []
    res = {"primary": [], "backup": [], "confidence": "低", "reason": "", "tol_source": ""}

    if typ in ("linear", "diameter"):
        if tol is None:
            half, why = unnoted_tol(meta, parsed.get("nominal"))
            if half is not None:
                tol = 2 * half
                res["tol_source"] = why
            else:
                res["reason"] = f"未给公差，且{why}；只能按类型给候选，请人工确认公差"
                res["primary"] = ["游标卡尺"] if typ == "linear" else ["游标卡尺", "影像测量仪"]
                res["backup"] = []
                return res
        tiers = LINEAR_TIERS if typ == "linear" else HOLE_TIERS
        primary, backup, note = _tier(tiers, tol)
        res.update(primary=primary, backup=backup, confidence="中", reason=f"公差带 {tol:g} → {note}")
        if typ == "diameter":
            base = TYPE_MEANS["diameter"]
            if tol >= 0.02:
                res["primary"], res["backup"], res["reason"] = base[0], base[1], base[2] + f"；公差带 {tol:g}"
                res["confidence"] = "中"
            else:
                res["reason"] = f"公差带 {tol:g} → " + note
        ln = _level_note(marks)
        if ln:
            res["reason"] += f"；{ln}"
        return res

    if typ in TYPE_MEANS:
        primary, backup, note = TYPE_MEANS[typ]
        res.update(primary=list(primary), backup=list(backup), confidence="中", reason=note)
        ln = _level_note(marks)
        if ln:
            res["reason"] += f"；{ln}"
        return res

    res["reason"] = "文本无法判断尺寸类型（常规形如 4.6（0/-0.05）/ φ2.9（+0.05/0）/ R1.2 / ⊥0.03[A]），请人工给手段"
    return res


def recommend_plan(item_name: str, marks: list) -> dict:
    canon = cc.normalize_item(item_name) or item_name
    rule = PLAN_RULES.get(canon)
    if not rule:
        return {"level": "", "freq": "", "reason": f"「{canon}」无内置频次/水平规则，需用户给出"}
    note = rule["reason"]
    if "A" in (marks or []) and canon in ("尺寸", "螺纹", "特性", "铆接牢固性", "扭矩", "硬度"):
        note += "；含 A 类特性：建议加严（提高检验水平或 100% 全检），由质量负责人确认"
    return {"level": rule["level"], "freq": rule["freq"], "reason": note}


def card_plan_draft(items: list) -> str:
    """整卡共用检验方案草案：只拼「频次 + 检验水平」，AQL 等留【待补】。"""
    names = {cc.normalize_item(i.get("item")) or i.get("item") for i in items}
    lines = ["检验按", "【公司受控文件号】《检验作业指导书》抽检比例",
             "参照【抽样标准，例如 GB/T 2828.1】："]
    if "外观" in names:
        lines.append("外观检测按一般水平 II 抽检")
    if names & {"尺寸", "螺纹", "特性", "铆接牢固性", "扭矩", "硬度"}:
        lines.append("性能/尺寸等检测按特殊水平 S-2 抽检")
    lines.append("接收准则：【AQL / Ac=Re 待补】")
    if "硬度" in names:
        lines.append("破坏性、硬度：【1批/3件 待确认】")
    return "\n".join(lines)


# ---------------------------------------------------------------- 主流程
def run(data: dict) -> dict:
    meta = data.get("meta") or {}
    out = {"meta": {"product_model": meta.get("product_model"), "product_name": meta.get("product_name"),
                    "unnoted_tolerance": meta.get("unnoted_tolerance", "")},
           "parts": [], "hint": FREQ_ONLY_HINT}
    for part in data.get("parts") or []:
        p = {"part": f'{part.get("seq")}.{part.get("name")}', "items": [],
             "card_plan_draft": card_plan_draft(part.get("items") or [])}
        for item in part.get("items") or []:
            name = item.get("item")
            canon = cc.normalize_item(name) or name
            if canon == "尺寸":
                entries = list(cc.iter_requirement_entries(item)) or [{"text": ""}]
                for e in entries:
                    parsed = parse_entry(e.get("text") or "")
                    marks = parsed.get("marks") or []
                    p["items"].append({
                        "item": name, "entry": e.get("no") or "", "text": e.get("text") or "",
                        "type": parsed["type"],
                        "type_title": TYPE_TITLES.get(parsed["type"], parsed["type"]),
                        "nominal": parsed["nominal"], "upper": parsed["upper"], "lower": parsed["lower"],
                        "tol": parsed["tol"], "marks": marks,
                        "current_means": e.get("means") or item.get("means") or "",
                        "means": recommend_means(parsed, meta),
                        "plan": recommend_plan(name, marks),
                    })
                continue
            # 非尺寸项目：不解析数值，按「项目 → 常见手段」给候选
            reqs = [(e.get("text") or "") for e in cc.iter_requirement_entries(item)]
            text = "；".join(t for t in reqs if t)
            marks = re.findall(r"\[([AB])\]", text)
            cands = cc.MEANS_BY_ITEM.get(canon, [])
            means = {
                "primary": cands[:1], "backup": cands[1:],
                "confidence": "中" if cands else "低",
                "reason": ("按检验项目对应手段（参考表口径）：" + "、".join(cands)) if cands
                          else f"「{canon}」无常见手段样本，需人工给出",
                "tol_source": "",
            }
            p["items"].append({
                "item": name, "entry": "-", "text": text,
                "type": "item", "type_title": canon,
                "nominal": None, "upper": None, "lower": None, "tol": None, "marks": marks,
                "current_means": item.get("means") or "",
                "means": means, "plan": recommend_plan(name, marks),
            })
        out["parts"].append(p)
    return out


def to_markdown(rec: dict) -> str:
    L = ["# 检验手段 / 检验方案 确认表（推荐草案，未写入卡片）", ""]
    L.append(f"> {rec['hint']}")
    L.append("> 未注公差标准：`{0}`".format(rec["meta"].get("unnoted_tolerance") or "未提供"))
    for p in rec["parts"]:
        L += ["", f"## {p['part']}", "",
              "| # | 检验项目 | 条目 | 技术要求 | 类型 | 公差带 | 主推手段 | 备选 | 推荐依据 | 推荐方案 |",
              "|---|---|---|---|---|---|---|---|---|---|"]
        for i, it in enumerate(p["items"], 1):
            m, pl = it["means"], it["plan"]
            means = "、".join(m["primary"]) or "需人工确认"
            plan_txt = "；".join(x for x in (pl.get("level"), pl.get("freq")) if x)
            L.append("| {0} | {1} | {2} | {3} | {4} | {5} | {6} | {7} | {8} | {9} |".format(
                i, it["item"], it["entry"] or "-", it["text"] or "-", it["type_title"],
                ("{0:g}".format(it["tol"]) if it.get("tol") else "-"),
                means, "、".join(m["backup"]) or "-",
                (m["reason"] or "-").replace("|", "/"),
                plan_txt or "需用户给出"))
        L += ["", "**整卡检验方案草案**（可整段采用 / 改写 / 留空）：", "```", p["card_plan_draft"], "```"]
    L += ["", "> 主意：以上只是草案。请逐条确认（改/删/留空），确认后我才写入 `card_data.json` 的 `means` / `plan`；未确认的保持 `[待补]`。"]
    return "\n".join(L) + "\n"


def main():
    ap = argparse.ArgumentParser(description="检验手段 + 检验方案 推荐（只读）")
    ap.add_argument("--data", required=True, help="card_data.json")
    ap.add_argument("--out", help="markdown 确认表输出路径")
    ap.add_argument("--json", dest="json_out", help="机器可读推荐结果输出路径")
    args = ap.parse_args()

    data = cc.load_card_data(args.data)
    rec = run(data)
    md = to_markdown(rec)
    if args.out:
        cc.ensure_dir(args.out)
        with open(args.out, "w", encoding="utf-8") as fh:
            fh.write(md)
        print(f"[ok] 确认表：{args.out}")
    else:
        sys.stdout.write(md)
    if args.json_out:
        cc.ensure_dir(args.json_out)
        with open(args.json_out, "w", encoding="utf-8") as fh:
            json.dump(rec, fh, ensure_ascii=False, indent=2)
        print(f"[ok] 推荐数据：{args.json_out}")


if __name__ == "__main__":
    main()
