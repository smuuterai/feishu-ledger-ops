#!/usr/bin/env python3
"""生成/刷新私账视图：待确认（含）＋库存台账＋现货库存＋借出登记＋客户主数据。
用法：ledger_views.py [账本路径 ...]（缺省两店）"""
from __future__ import annotations

import hashlib
from ledger_lock import workbook_lock
from customer_rules import rates_for, alias_groups
import re
import shutil
import sys
import time
from collections import Counter, defaultdict
from datetime import datetime, timedelta
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

sys.path.insert(0, "/opt/data/scripts")
import pending_view  # noqa: E402  复用「待确认」视图

STORES = {"北京路店": ["/opt/data/我的文档/记账/蟹庄园北京路店/蟹庄园北京路店.xlsx"],
          "中环店": ["/opt/data/我的文档/记账/蟹庄园中环店/蟹庄园中环店.xlsx"]}
HEAD = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
WARN = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
TITLE = Font(bold=True, size=12)
NOWS = (datetime.utcnow() + timedelta(hours=8)).strftime("%Y-%m-%d %H:%M")
IN_DIRS = ("入库", "库存流转", "分配")
OUT_DIRS = ("销售出卡", "流转出卡", "送礼", "广告", "新卡换出", "换卡出卡", "提货", "兑换出卡", "借出", "核销", "客户提货")


def excludes_inventory_outflow(direction: str, status: str, description: str) -> bool:
    """Skip evidence, void, merge, and already-counted lifecycle rows."""
    return (
        "证据" in status
        or "归并" in status
        or "证据" in direction
        or "作废" in status
        or "作废" in description
        or "不重复计数" in description
        or "不新增出卡" in direction
        or "不新增出卡" in description
        or "不重复扣库存" in description
        or "非卡片流转" in direction
    )


class BuiltSheets(dict):
    source_digest = None


def file_digest(path):
    h = hashlib.sha256()
    with Path(path).open('rb') as handle:
        for chunk in iter(lambda: handle.read(65536), b''):
            h.update(chunk)
    return h.hexdigest()


def view_write(path: str, sheets: dict, timeout=20) -> None:
    """Write derived sheets only while holding the source-compatible lock."""
    p = Path(path)
    with workbook_lock(p, timeout=timeout):
        expected = getattr(sheets, 'source_digest', None)
        if expected is not None and file_digest(p) != expected:
            raise RuntimeError('视图生成期间源账已变化，请重新刷新')
        wb = load_workbook(p)
        try:
            for name, aoa in sheets.items():
                if name in wb.sheetnames:
                    del wb[name]
                ws = wb.create_sheet(name)
                for r in aoa:
                    ws.append(r)
                ws["A1"].font = TITLE
                ncol = max((len(r) for r in aoa), default=0)
                for i in range(1, ncol + 1):
                    w = max((len(str(r[i - 1])) for r in aoa if len(r) >= i), default=6)
                    ws.column_dimensions[get_column_letter(i)].width = min(46, max(10, w + 4))
                for c in ws[2]:
                    c.fill = HEAD
                    c.font = Font(bold=True)
                # 红标：行内出现 ⚠️ 或 待归还/无入库
                for row in ws.iter_rows(min_row=3):
                    if any("⚠️" in str(c.value or "") for c in row):
                        for c in row:
                            c.fill = WARN
                wb.move_sheet(name, offset=wb.sheetnames.index("账目明细") + 1 - (len(wb.sheetnames) - 1) + list(sheets).index(name))
            tmp = p.with_name(p.name + ".tmp-views")
            wb.save(tmp)
            shutil.move(str(tmp), str(p))
        finally:
            wb.close()


def build(path: str):
    before = file_digest(path)
    wb = load_workbook(path, read_only=True, data_only=True)

    def load(nm):
        rows = list(wb[nm].iter_rows(values_only=True))
        h = [str(c).strip() if c is not None else "" for c in rows[0]]
        return {n: i for i, n in enumerate(h)}, rows[1:]

    ti, txs = load("账目明细")
    fi, fls = load("卡片流转") if "卡片流转" in wb.sheetnames else ({}, [])
    store = "北京路店" if "北京路店" in str(path) else "中环店"

    # ---- 库存台账（按型号）----
    # 卡段→型号（依据手写库存页 MSG-000011/MSG-000012 原图）
    SEG = [(41012, 41511, "398"), (41512, 42511, "500"), (42512, 43011, "888"), (43012, 45211, "1000"),
           (45212, 45711, "1588"), (45712, 46211, "2000"), (46212, 46311, "3000"), (46312, 46411, "5000")]

    def seg_of(lo, hi):
        return next((m for a, b, m in SEG if lo >= a and hi <= b), None)

    IN_STOCK = ("入库", "分配", "库存流转")
    VAR_IN = ("旧卡回收入库", "换卡入库", "旧卡换入")
    inv_in, inv_var, inv_out, inv_cat = Counter(), Counter(), Counter(), defaultdict(Counter)
    seen_in, seen_out, lumps = set(), set(), []
    for r in fls:
        if not any(r):
            continue
        d = str(r[fi["流转方向"]] or "")
        st = str(r[fi["关系状态"]] or "")
        desc = str(r[fi["说明"]] or "")
        if excludes_inventory_outflow(d, st, desc):
            continue
        qty = r[fi["卡片数量"]] if isinstance(r[fi["卡片数量"]], (int, float)) and r[fi["卡片数量"]] else 1
        ranges = [(int(a), int(b)) for a, b in re.findall(r"卡片ID范围[:：]ID(\d+)-ID(\d+)", desc)]
        m0 = re.search(r"卡片ID[:：](ID\d+)", desc) or re.search(r"ID\d+", desc)
        single = [int(re.sub(r"\D", "", m0.group(0)))] if m0 else []
        if any(k in d for k in VAR_IN):
            for lo, hi in ranges:
                m = seg_of(lo, hi)
                if m and (lo, hi) not in seen_in:
                    seen_in.add((lo, hi))
                    inv_var[m] += hi - lo + 1
            continue
        if any(k in d for k in IN_STOCK):
            if ranges:
                for lo, hi in ranges:
                    m = seg_of(lo, hi)
                    if not m:
                        lumps.append({"方向": d, "数量": hi - lo + 1, "说明": f"ID{lo}-ID{hi}（超出登记卡段）"})
                        continue
                    if (lo, hi) in seen_in:
                        continue
                    seen_in.add((lo, hi))
                    inv_in[m] += hi - lo + 1
            elif single:
                for x in single:
                    m = seg_of(x, x)
                    if m and (x, x) not in seen_in:
                        seen_in.add((x, x))
                        inv_in[m] += 1
            else:
                mdl = re.search(r"蟹卡(\d+)型", desc)
                if mdl and qty <= 300:
                    inv_in[mdl.group(1)] += qty
                else:
                    lumps.append({"方向": d, "数量": qty, "说明": desc[:60]})
            continue
        mid = re.search(r"卡片ID：(ID\d+)", desc) or re.search(r"ID\d+", desc)
        if not mid:
            continue
        if ranges:
            for lo, hi in ranges:
                m = seg_of(lo, hi)
                if m and (lo, hi) not in seen_out:
                    seen_out.add((lo, hi))
                    inv_out[m] += hi - lo + 1
                    cat = ("销售" if "销售" in d or "蟹券" in d else "流转/送礼/广告" if ("流转" in d or "送礼" in d or "广告" in d)
                           else "换出" if "换出" in d else "提货/兑换" if ("提货" in d or "兑换" in d)
                           else "借出" if "借出" in d else "核销" if ("核销" in d or "退款" in d) else "其他")
                    inv_cat[m][cat] += hi - lo + 1
        elif single:
            x = single[0]
            m = seg_of(x, x)
            key = (str(r[fi["子记录号"]]), x)
            if m and key not in seen_out:
                seen_out.add(key)
                inv_out[m] += qty
                cat = ("销售" if "销售" in d or "蟹券" in d else "流转/送礼/广告" if ("流转" in d or "送礼" in d or "广告" in d)
                       else "换出" if "换出" in d else "提货/兑换" if ("提货" in d or "兑换" in d)
                       else "借出" if "借出" in d else "核销" if ("核销" in d or "退款" in d) else "其他")
                inv_cat[m][cat] += qty
    inv_rows = [["库存台账（按型号·自动统计；入库以盒段/入库登记为准，出库逐卡流转）", f"更新 {NOWS}", "", "", "", "", "", "", "", "", "", ""],
                ["型号", "库存入库(张)", "换卡/回收流入(张)", "已出卡(张)", "其中:销售", "其中:流转/送礼/广告", "其中:换出", "其中:提货/兑换", "其中:借出", "其中:核销/退款", "在库(张)", "口径备注"]]
    for md in sorted(set(list(inv_in) + list(inv_out) + list(inv_var)), key=lambda x: int(x) if x.isdigit() else 9999):
        inn, outt, var = inv_in.get(md, 0), inv_out.get(md, 0), inv_var.get(md, 0)
        left = inn - outt
        note = ""
        if inn == 0 and outt:
            note = "⚠️ 无入库登记但已有出卡——需补入库/分配记录"
        elif left < 0:
            note = f"⚠️ 在库为负（{left}）——入库登记不完整（含未录整盒）"
        inv_rows.append([f"蟹卡{md}型", inn, var, outt, inv_cat[md].get("销售", 0), inv_cat[md].get("流转/送礼/广告", 0),
                         inv_cat[md].get("换出", 0), inv_cat[md].get("提货/兑换", 0), inv_cat[md].get("借出", 0),
                         inv_cat[md].get("核销", 0) + inv_cat[md].get("其他", 0), left, note])
    if lumps:
        inv_rows.append(["未拆分总量/其他入库（不计入型号）", "", "", "", "", "", "", "", "", "", "", "；".join(f"{x['方向']}{x['数量']}张" for x in lumps[:6])])
    inv_rows.append(["", "", "", "", "", "", "", "", "", "", "", "口径：出库=逐卡流转行（排除证据/作废行）；在库=库存入库−已出卡；同号段只计一次。若行内引用了其他卡号，可能造成少量偏差，重大差异以卡片流转逐卡明细为准。"])

    # ---- 其他产品出库（非蟹卡产品只登记出库，创建者2026-09-18） ----
    live_rows = [["其他产品出库登记（自动统计·非蟹卡产品只记出库）", f"更新 {NOWS}", "", "", "", "", ""],
                 ["商品", "规格", "出库合计", "其中销售", "其中赠礼/兑换", "参考:已录入库", "备注"]]
    skus = {"即食海参": ("即食海参", "598型", "袋"), "干海参": ("干海参", "2980型", "盒"),
            "燕窝粥": ("燕窝粥", "498型", "盒"), "海参": ("海参（其他）", "-", "份"),
            "饮料": ("饮料", "-", "箱"), "蟹子": ("蟹子", "现货", "只"), "母蟹": ("母蟹", "现货", "只"),
            "大闸蟹": ("大闸蟹", "现货", "份")}
    CN_NUM = {"一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}
    agg = {k: Counter() for k in skus}
    for r in txs:
        if not any(r):
            continue
        proj, note = str(r[ti["项目"]] or ""), str(r[ti["备注"]] or "")
        for key, (nm, spec, unit) in skus.items():
            m = re.search(rf"{key}[^；。\n]*?[×xX*]\s*(\d+)", proj)
            if m:
                q = int(m.group(1))
            else:
                m2 = re.search(
                    rf"{key}(?:\s*\d+\s*(?:型|规格|元))?\s*(\d+|[一二两三四五六七八九十])\s*(?:袋|盒|箱|只|份|瓶|套)",
                    proj,
                )
                if not m2:
                    continue
                tok = m2.group(1)
                q = int(tok) if tok.isdigit() else CN_NUM.get(tok, 0)
                if q <= 0:
                    continue
            if "入库" in proj or "入库" in note:
                agg[key]["入库"] += q
            elif "赠品" in proj or "赠品" in note or "送礼" in proj:
                agg[key]["赠"] += q
            elif any(tok in proj for tok in ("兑换", "提货", "换")) or "REDEEM" in note:
                agg[key]["兑"] += q
            else:
                agg[key]["售"] += q
            break
    for key, (nm, spec, unit) in skus.items():
        a = agg[key]
        if not a:
            continue
        out_total = a["售"] + a["赠"] + a["兑"]
        note = "只登记出库；无入库记录属正常" if a["入库"] == 0 else f"参考已录入库 {a['入库']}{unit}"
        live_rows.append([nm, spec, out_total, a["售"], a["赠"] + a["兑"], a["入库"], note])
    live_rows.append(["", "", "", "", "", "", "非蟹卡产品只登记出库（创建者2026-09-18）；有入库时仅作参考，不做结存核算。"])

    # ---- 借出登记 ----
    lend_rows = [["借出登记（待归还跟踪）", f"更新 {NOWS}", "", "", "", "", "", ""],
                 ["借出流水", "日期", "借出人", "用途", "型号", "数量", "卡片ID", "状态", "备注"]]
    for r in txs:
        if not any(r) or "借出" not in str(r[ti["项目"]] or ""):
            continue
        cards = str(r[ti["卡片ID"]] or "")
        qty = sum(int(x) for x in re.findall(r"×(\d+)张", str(r[ti["项目"]] or ""))) or len(re.findall(r"ID\d+", cards))
        note = str(r[ti["备注"]] or "")
        status = "待归还" if "待归还" not in note and "已归还" not in note else ("已归还" if "已归还" in note else "待归还")
        who = re.search(r"（([^）]+)）", str(r[ti["项目"]] or ""))
        mdl = re.search(r"蟹卡(\d+)型", str(r[ti["项目"]] or ""))
        lend_rows.append([r[ti["流水号"]], str(r[ti["北京时间"]]), who.group(1) if who else "",
                          "借出（非销售）", f"蟹卡{mdl.group(1)}型" if mdl else "-", qty, cards[:80],
                          status, note[-90:]])
    if len(lend_rows) == 2:
        lend_rows.append(["（无借出记录）", "", "", "", "", "", "", "", ""])

    # ---- 客户主数据：按已确认身份展示，同折扣不合并客户 ----
    rates = rates_for(store)
    groups = alias_groups()
    cust_rows = [["客户主数据（本店折扣规则·已确认别名）", f"更新 {NOWS}", "", ""],
                 ["折扣率", "客户/已确认别名", "适用", "备注"]]
    covered = set()
    for name, rate in sorted(rates.items()):
        if name in covered:
            continue
        names = next((list(aliases) for aliases in groups.values() if name in aliases), [name])
        names = [alias for alias in names if alias in rates]
        covered.update(names)
        cust_rows.append([f"面值×{rate}", "、".join(names), "蟹卡销售", "同折扣不代表同一客户；仅对完整可核实卡面值计价"])
    cust_rows.append(["", "", "", "现货不套用卡折扣；新增规则经创建者确认后维护 customer_rules.json，不重算历史账目。"])

    wb.close()
    warned = any("⚠️" in str(c) for row in (inv_rows + live_rows + lend_rows) for c in row)
    if file_digest(path) != before:
        raise RuntimeError('源账在读取期间变化，请重新刷新')
    sheets = BuiltSheets({"库存台账": inv_rows, "现货库存": live_rows, "借出登记": lend_rows, "客户主数据": cust_rows})
    sheets.source_digest = before
    return sheets, warned


def refresh(path: str, timeout=20):
    with workbook_lock(path, timeout=timeout):
        info = pending_view.refresh(path, timeout=timeout)
        if 'error' in info or 'skipped' in info:
            raise RuntimeError('待确认视图未完成')
        sheets, warned = build(path)
        view_write(path, sheets, timeout=timeout)
        return {"file": Path(path).name, "待确认视图": info, "新视图": list(sheets), "库存警示": warned}


if __name__ == "__main__":
    targets = sys.argv[1:] or [p for v in STORES.values() for p in v]
    for t in targets:
        if not Path(t).exists():
            print({"file": t, "error": "不存在"})
            continue
        print(refresh(t))
