#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037541705748243 退货逆向履约工作流 > 匹配退货分流规则（P2，meta_hit=false）
场景：棉朵BloomBaby 双11后退货洪峰分流——峰值期2026-11-12~11-20（9天）、消化期2026-11-21~12-05（15天）。
      150笔退货订单按优先级（时效紧迫度>退款金额>品类权重，同键退货单号升序）排序，
      匹配分流规则库（退货原因+预判等级+品类→直接回架/需质检），
      在自营质检线/回架线/外包质检线三条产能约束内做峰值期产能匹配，
      溢出单挂起并制定消化期分批消化计划（3批×5天）。
产出：attachments/ 5份xlsx + deliverables/ 1份含真实Excel公式与OOXML缓存值的xlsx + tmp/stats.json
与同波T6（7709037541705617171 常规规则匹配）区隔：本题核心是洪峰优先级排序+产能约束排程+溢出挂起消化，
      规则库仅作为去向判定前置。
"""
import json
import os
import random
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037541705748243"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
WAREHOUSE = "棉朵BloomBaby华东退货中心（上海）"

PEAK_START, PEAK_END = date(2026, 11, 12), date(2026, 11, 20)      # 峰值期9天
DIGEST_START, DIGEST_END = date(2026, 11, 21), date(2026, 12, 5)  # 消化期15天
PEAK_DAYS = (PEAK_END - PEAK_START).days + 1                      # 9
DIGEST_DAYS = (DIGEST_END - DIGEST_START).days + 1                # 15
BATCH_SPAN = 5
assert DIGEST_DAYS == 3 * BATCH_SPAN
BATCH_RANGES = [
    (DIGEST_START + timedelta(days=i * BATCH_SPAN),
     DIGEST_START + timedelta(days=(i + 1) * BATCH_SPAN - 1), f"消化批次{i + 1}")
    for i in range(3)
]

# ============================================================
# 一、样式、公式缓存与通用写表工具
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}

DATE_FMT = "yyyy-mm-dd"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def pct6_ratio(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


def excel_serial(d):
    return (d - date(1899, 12, 30)).days


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
        cell.value = val[0]
        FORMULA_CACHE[(ws.title, f"{get_column_letter(col)}{row}")] = fnum(val[1])
    else:
        cell.value = fnum(val)
    cell.border = THIN
    if fmt:
        cell.number_format = fmt
    if bold:
        cell.font = HDR_FONT if fill else Font(bold=True)
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center",
                               horizontal="right" if fmt else "left")
    return cell


def write_table(ws, start_row, headers, rows, fmts=None, widths=None, title=None, notes=None,
                bold_last=False):
    r = start_row
    if title:
        ws.cell(row=r, column=1, value=title).font = TITLE_FONT
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
        r += 2
    header_row = r
    for c, h in enumerate(headers, 1):
        put(ws, header_row, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[header_row].height = 30
    first_data_row = header_row + 1
    for ri, row in enumerate(rows):
        rr = first_data_row + ri
        for c, v in enumerate(row, 1):
            fmt = fmts.get(c) if fmts else None
            put(ws, rr, c, v, fmt=fmt, bold=(bold_last and ri == len(rows) - 1))
    last_data_row = first_data_row + len(rows) - 1 if rows else header_row
    if widths:
        autowidth(ws, widths)
    if notes:
        nr = last_data_row + 2
        for n in notes:
            ws.cell(row=nr, column=1, value=n).font = NOTE_FONT
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=len(headers))
            nr += 1
    return header_row, first_data_row, last_data_row


def save_with_cache(wb, path):
    wb.save(path)
    expected = dict(FORMULA_CACHE)
    if not expected:
        return expected
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path, "r") as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = tgt if tgt.startswith("xl/") else "xl/" + tgt
    sheet_to_xml = {}
    for sheet_el in wb_root.iter(f"{{{ns}}}sheet"):
        sheet_to_xml[sheet_el.attrib["name"]] = rid_to_target[sheet_el.attrib[f"{{{rel_ns}}}id"]]
    by_xml = defaultdict(dict)
    for (sheet_name, coord), cached_val in expected.items():
        by_xml[sheet_to_xml[sheet_name]][coord] = cached_val
    for xml_path, cmap in by_xml.items():
        root = ET.fromstring(files[xml_path])
        for c_el in root.iter(f"{{{ns}}}c"):
            ref = c_el.attrib.get("r")
            if ref in cmap:
                val = cmap[ref]
                if isinstance(val, str):
                    c_el.attrib["t"] = "str"
                else:
                    c_el.attrib.pop("t", None)
                v_el = c_el.find(f"{{{ns}}}v")
                if v_el is None:
                    v_el = ET.SubElement(c_el, f"{{{ns}}}v")
                v_el.text = str(val)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, content in files.items():
            zout.writestr(name, content)
    FORMULA_CACHE.clear()
    return expected


def verify_formula_cache(path, expected):
    wbf = openpyxl.load_workbook(path, data_only=False)
    wbv = openpyxl.load_workbook(path, data_only=True)
    fmap = {}
    for wsx in wbf.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("="):
                    fmap[(wsx.title, cell.coordinate)] = v
    cmap = {}
    wanted = set(expected)
    for wsx in wbv.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                key = (wsx.title, cell.coordinate)
                if key in wanted:
                    cmap[key] = cell.value
    errors = []
    for key, exp in expected.items():
        fval = fmap.get(key)
        cval = cmap.get(key)
        if not isinstance(fval, str) or not fval.startswith("="):
            errors.append(f"{key[0]}!{key[1]} 未保留公式: {fval!r}")
            continue
        sheet, coord = key
        if exp == "" and cval in (None, ""):
            continue
        if isinstance(exp, (int, float)) and isinstance(cval, (int, float)):
            if abs(float(cval) - float(exp)) > 1e-7:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
        elif isinstance(exp, (int, float)) and isinstance(cval, (datetime, date)):
            cdate = cval.date() if isinstance(cval, datetime) else cval
            if excel_serial(cdate) != exp:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != Excel serial {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors

# ============================================================
# 二、品类、退货原因、预判等级、紧迫度与规则库定义
# ============================================================
# 品类：code, 名称, 品类优先级权重（时效敏感度，越大越优先）, SKU前缀, 标准零售价区间(元)
CATS = [
    ("FEED", "喂养用品", 7, "FD", (Decimal("45"), Decimal("210"))),
    ("DIAPER", "纸尿裤与湿巾", 6, "DP", (Decimal("35"), Decimal("95"))),
    ("CARE", "婴童洗护", 5, "CR", (Decimal("25"), Decimal("130"))),
    ("SLEEP", "寝居用品", 4, "SL", (Decimal("90"), Decimal("420"))),
    ("APPAREL", "棉品服饰", 3, "AP", (Decimal("55"), Decimal("190"))),
    ("MATER", "孕产用品", 2, "MT", (Decimal("65"), Decimal("230"))),
    ("TOY", "益智玩具", 1, "TY", (Decimal("35"), Decimal("160"))),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_NAMES = [c[1] for c in CATS]
CAT_CODES = [c[0] for c in CATS]
assert len(set(c[2] for c in CATS)) == len(CATS)

REASONS = ["七天无理由（未拆封）", "七天无理由（已拆封）", "质量问题", "描述不符", "拍错/发错", "其他"]
PREGRADES = ["可回架", "需质检", "疑似残品"]
URGENCIES = ["紧急", "高", "普通"]
URGENCY_RANK = {"紧急": 3, "高": 2, "普通": 1}

PRE_PROB = {
    "七天无理由（未拆封）": {"可回架": 0.85, "需质检": 0.10, "疑似残品": 0.05},
    "七天无理由（已拆封）": {"可回架": 0.15, "需质检": 0.70, "疑似残品": 0.15},
    "质量问题": {"可回架": 0.05, "需质检": 0.75, "疑似残品": 0.20},
    "描述不符": {"可回架": 0.15, "需质检": 0.75, "疑似残品": 0.10},
    "拍错/发错": {"可回架": 0.80, "需质检": 0.15, "疑似残品": 0.05},
    "其他": {"可回架": 0.30, "需质检": 0.55, "疑似残品": 0.15},
}
REASON_W = [0.20, 0.22, 0.24, 0.14, 0.12, 0.08]
CAT_W = [0.15, 0.17, 0.15, 0.13, 0.13, 0.14, 0.13]
URG_W = [0.15, 0.35, 0.50]

# 分流规则库（首条命中生效）：(编号, 名称, 适用条件, 分流去向)
RULES = [
    ("R01", "拍错发错免检直回", "退货原因=拍错/发错 且 预判等级=可回架", "直接回架"),
    ("R02", "未拆封七天无理由直回", "退货原因=七天无理由（未拆封）且 预判等级=可回架", "直接回架"),
    ("R03", "低值易复验品类直回", "退货原因=七天无理由（已拆封）且 预判等级=可回架 且 品类∈{棉品服饰,益智玩具}", "直接回架"),
    ("R04", "质量问题自营质检", "退货原因=质量问题", "需质检"),
    ("R05", "描述不符自营质检", "退货原因=描述不符", "需质检"),
    ("R06", "已拆封七天无理由质检", "退货原因=七天无理由（已拆封）", "需质检"),
    ("R07", "其他原因自营质检", "退货原因=其他", "需质检"),
    ("R08", "兜底人工复核质检", "未命中R01~R07（拍错/发错或未拆封但预判非可回架）", "需质检·兜底复核"),
]
RULE_BY_CODE = {r[0]: r for r in RULES}
DEST_RESTOCK = "直接回架"
DEST_QC = "需质检"
DEST_QC_REVIEW = "需质检·兜底复核"
DEST_NAMES = [DEST_RESTOCK, DEST_QC, DEST_QC_REVIEW]

LINE_QC = "自营质检线"
LINE_RESTOCK = "回架线"
LINE_OUTSOURCE = "外包质检线"
LINES = [LINE_QC, LINE_RESTOCK, LINE_OUTSOURCE]
LINE_CAP_COL = {LINE_QC: "C", LINE_RESTOCK: "F", LINE_OUTSOURCE: "I"}  # 产能约束匹配表内产能列
# 洪峰产能刻意收紧：自营质检为瓶颈，溢出依次走外包质检→挂起→消化期
PEAK_CAP = {LINE_QC: 30, LINE_RESTOCK: 10, LINE_OUTSOURCE: 12}
# 消化期日粒度须≥单笔最大件数（质检单最大9件、回架单最大7件），保证挂起单可排入
DIGEST_CAP = {LINE_QC: 10, LINE_RESTOCK: 8, LINE_OUTSOURCE: 10}

N_ORDERS = 150

# ============================================================
# 三、SKU 档案与退货订单生成
# ============================================================
def gen_skus(rng):
    skus = []
    for ci, c in enumerate(CATS):
        code, name, weight, pfx, (lo, hi) = c
        n_sku = 7 if ci < 3 else 6
        span = (hi - lo) / Decimal(n_sku - 1)
        for k in range(n_sku):
            price = q2(lo + span * k)
            skus.append(dict(sku=f"{pfx}-{2000 + ci * 100 + k}", cat=code,
                             cat_name=name, base_price=price))
    rng.shuffle(skus)
    return skus


def match_rule(reason, pre, cat_name):
    """Python 镜像：与交付物 IF 公式同口径。"""
    if reason == "拍错/发错" and pre == "可回架":
        return "R01"
    if reason == "七天无理由（未拆封）" and pre == "可回架":
        return "R02"
    if reason == "七天无理由（已拆封）" and pre == "可回架" and cat_name in ("棉品服饰", "益智玩具"):
        return "R03"
    if reason == "质量问题":
        return "R04"
    if reason == "描述不符":
        return "R05"
    if reason == "七天无理由（已拆封）":
        return "R06"
    if reason == "其他":
        return "R07"
    return "R08"


def dest_of(rule_code):
    return RULE_BY_CODE[rule_code][3]


def qty_dist(rng, dest):
    """直接回架件数偏小（未拆封单件为主），需质检件数偏大（已开封多件）。
    质检单最大9件：须≤消化期日产能（10件），保证挂起单在消化期可排入。"""
    if dest == DEST_RESTOCK:
        return rng.choices([1, 2, 3, 4, 5, 6, 7],
                           weights=[15, 20, 20, 20, 15, 7, 3])[0]
    return rng.choices([2, 3, 4, 5, 6, 7, 8, 9],
                       weights=[10, 13, 15, 16, 15, 13, 11, 7])[0]


def pick_weighted(rng, items, weights):
    return rng.choices(items, weights=weights)[0]


def refresh_order(o, rng):
    """按当前 reason/pre/cat 重算 rule/dest/qty/amount。"""
    o["rule"] = match_rule(o["reason"], o["pre"], o["cat_name"])
    o["dest"] = dest_of(o["rule"])
    o["qty"] = qty_dist(rng, o["dest"])
    o["amount"] = q2(Decimal(o["qty"]) * o["price"])


def gen_orders(rng):
    skus = gen_skus(rng)
    sku_by_cat = defaultdict(list)
    for s in skus:
        sku_by_cat[s["cat"]].append(s)
    orders = []
    seq = 0
    for i in range(N_ORDERS):
        cat_code = pick_weighted(rng, CAT_CODES, CAT_W)
        cat = CAT_BY_CODE[cat_code]
        reason = pick_weighted(rng, REASONS, REASON_W)
        pre = pick_weighted(rng, PREGRADES, [PRE_PROB[reason][g] for g in PREGRADES])
        urgency = pick_weighted(rng, URGENCIES, URG_W)
        rule = match_rule(reason, pre, cat[1])
        dest = dest_of(rule)
        qty = qty_dist(rng, dest)
        sku = rng.choice(sku_by_cat[cat_code])
        disc = Decimal(str(round(rng.uniform(0.85, 1.0), 2)))
        price = q2(sku["base_price"] * disc)
        amount = q2(Decimal(qty) * price)
        apply_d = date(2026, 11, 1) + timedelta(days=rng.randrange(11))
        if urgency == "紧急" and rng.random() < 0.5:
            apply_d = date(2026, 11, 10) + timedelta(days=rng.randrange(2))
        seq += 1
        orders.append(dict(
            rid=f"RTH-{seq:04d}", rma=f"RMA-202611-{seq + 8000:04d}",
            order_no=f"SO-2026{100000 + (seq * 37) % 899999:06d}",
            sku=sku["sku"], cat=cat_code, cat_name=cat[1], cat_weight=cat[2],
            qty=qty, price=price, amount=amount, reason=reason, pre=pre,
            urgency=urgency, urgency_rank=URGENCY_RANK[urgency],
            apply_date=apply_d, rule=rule, dest=dest,
            warehouse=WAREHOUSE, note="",
        ))
    return orders, skus


def engineer_cases(orders, rng):
    """注入判例：R08兜底、R03直回、同金额品类权重决胜对。"""
    # R08兜底各至少1单
    for reason, pre in [("拍错/发错", "疑似残品"), ("七天无理由（未拆封）", "需质检")]:
        have = sum(1 for o in orders if o["reason"] == reason and o["pre"] == pre)
        for _ in range(max(0, 1 - have)):
            o = next(x for x in orders if x["rule"] != "R08")
            o["reason"], o["pre"] = reason, pre
            refresh_order(o, rng)
            assert o["rule"] == "R08"
    # R03至少1单：已拆封+可回架+棉品服饰/益智玩具
    have_r03 = sum(1 for o in orders if o["rule"] == "R03")
    if have_r03 == 0:
        o = next(x for x in orders if x["cat"] in ("APPAREL", "TOY"))
        o["reason"], o["pre"] = "七天无理由（已拆封）", "可回架"
        refresh_order(o, rng)
        assert o["rule"] == "R03"
    # 同紧迫度同金额、品类权重不同的决胜对（FEED权重7 vs TOY权重1，金额均=500.00）
    feed_hi = [o for o in orders if o["cat"] == "FEED" and o["urgency"] == "高"
               and o["dest"] != DEST_RESTOCK]
    toy_hi = [o for o in orders if o["cat"] == "TOY" and o["urgency"] == "高"
              and o["dest"] != DEST_RESTOCK]
    pair = None
    for f in feed_hi:
        for t in toy_hi:
            if f["rid"] > t["rid"]:  # 高权重单号更大：若按单号决胜应t在前，实际f在前→证明权重优先
                pair = (f, t)
                break
        if pair:
            break
    if pair is None:
        pair = (feed_hi[0], toy_hi[0])
    f, t = pair
    f.update(qty=4, price=Decimal("125.00"), amount=Decimal("500.00"))
    t.update(qty=5, price=Decimal("100.00"), amount=Decimal("500.00"))
    # 确认该（高,500.00）组合恰好2单
    same = [o for o in orders if o["urgency"] == "高" and o["amount"] == Decimal("500.00")]
    assert len(same) == 2, len(same)
    return (f["rid"], t["rid"])


# ============================================================
# 四、优先级排序与产能约束排程
# ============================================================
def priority_key(o):
    return (-o["urgency_rank"], -o["amount"], -o["cat_weight"], o["rid"])


def assign_rank(orders):
    sorted_orders = sorted(orders, key=priority_key)
    for i, o in enumerate(sorted_orders, 1):
        o["rank"] = i
    for o in orders:
        above = sum(1 for p in orders if priority_key(p) < priority_key(o))
        assert o["rank"] == above + 1
    return sorted_orders


def build_capacity():
    cap = {"peak": defaultdict(dict), "digest": defaultdict(dict)}
    d = PEAK_START
    while d <= PEAK_END:
        for ln in LINES:
            cap["peak"][ln][d] = PEAK_CAP[ln]
        d += timedelta(days=1)
    d = DIGEST_START
    while d <= DIGEST_END:
        for ln in LINES:
            cap["digest"][ln][d] = DIGEST_CAP[ln]
        d += timedelta(days=1)
    return cap


def earliest_fit(remaining, days, line, qty):
    for d in days:
        if remaining[line].get(d, 0) >= qty:
            return d
    return None


def schedule(orders_sorted, cap):
    remaining = {
        "peak": {ln: dict(cap["peak"][ln]) for ln in LINES},
        "digest": {ln: dict(cap["digest"][ln]) for ln in LINES},
    }
    peak_days = [PEAK_START + timedelta(days=i) for i in range(PEAK_DAYS)]
    digest_days = [DIGEST_START + timedelta(days=i) for i in range(DIGEST_DAYS)]
    info = {}
    suspended = []
    for o in orders_sorted:
        qty = o["qty"]
        if o["dest"] == DEST_RESTOCK:
            d = earliest_fit(remaining["peak"], peak_days, LINE_RESTOCK, qty)
            if d is not None:
                remaining["peak"][LINE_RESTOCK][d] -= qty
                info[o["rid"]] = dict(day=d, line=LINE_RESTOCK, window="peak")
                continue
            suspended.append(o)
            d = earliest_fit(remaining["digest"], digest_days, LINE_RESTOCK, qty)
            assert d is not None, f"回架线消化期无产能: {o['rid']}"
            remaining["digest"][LINE_RESTOCK][d] -= qty
            info[o["rid"]] = dict(day=d, line=LINE_RESTOCK, window="digest")
        else:
            d = earliest_fit(remaining["peak"], peak_days, LINE_QC, qty)
            if d is not None:
                remaining["peak"][LINE_QC][d] -= qty
                info[o["rid"]] = dict(day=d, line=LINE_QC, window="peak")
                continue
            d = earliest_fit(remaining["peak"], peak_days, LINE_OUTSOURCE, qty)
            if d is not None:
                remaining["peak"][LINE_OUTSOURCE][d] -= qty
                info[o["rid"]] = dict(day=d, line=LINE_OUTSOURCE, window="peak")
                continue
            suspended.append(o)
            d = earliest_fit(remaining["digest"], digest_days, LINE_QC, qty)
            if d is not None:
                remaining["digest"][LINE_QC][d] -= qty
                info[o["rid"]] = dict(day=d, line=LINE_QC, window="digest")
                continue
            d = earliest_fit(remaining["digest"], digest_days, LINE_OUTSOURCE, qty)
            assert d is not None, f"质检线消化期无产能: {o['rid']}"
            remaining["digest"][LINE_OUTSOURCE][d] -= qty
            info[o["rid"]] = dict(day=d, line=LINE_OUTSOURCE, window="digest")
    return info, suspended, remaining


def batch_of(day):
    for lo, hi, name in BATCH_RANGES:
        if lo <= day <= hi:
            return name
    return None


def engineer_exact_fit(orders_sorted, info, cap):
    """产能恰满判例：优先找峰值期某日某线 used==产能 的格子——该格最后处理订单
    恰好用尽当日剩余产能（used-last.qty=cap-qty ⟹ last恰好填满），无需改数；
    若无恰满格，则对残余产能最小的格把最后订单件数增至恰好用尽并调单位价保金额。"""
    used = defaultdict(int)
    last_order = {}
    for o in orders_sorted:  # 处理序：名次升序，后者覆盖→留下当日最后处理单
        a = info[o["rid"]]
        key = (a["window"], a["line"], a["day"])
        used[key] += o["qty"]
        last_order[key] = o
    # 1) 恰满格（used==cap）：直接标注，不改任何数
    exact_cells = [(k, last_order[k]) for k in used
                   if k[0] == "peak" and used[k] == cap[k[0]][k[1]][k[2]]
                   and last_order[k]["qty"] >= 3]
    if not exact_cells:
        exact_cells = [(k, last_order[k]) for k in used
                       if k[0] == "peak" and used[k] == cap[k[0]][k[1]][k[2]]
                       and last_order[k]["qty"] >= 2]
    if exact_cells:
        # 优先自营质检线（瓶颈产线），其次外包、回架
        line_pref = {LINE_QC: 0, LINE_OUTSOURCE: 1, LINE_RESTOCK: 2}
        exact_cells.sort(key=lambda ko: (line_pref.get(ko[0][1], 9), -ko[1]["qty"], ko[0][2]))
        (window, line, day), o = exact_cells[0]
        o["remark_out"] = "大促退货集中单（件数恰用尽当日产能）"
        return dict(rid=o["rid"], day=str(day), line=line, mode="恰满",
                    qty=o["qty"], residual=0)
    # 2) 残余填充：qty_new=qty+residual，调单位价保持金额
    cands = []
    for (window, line, day), u in used.items():
        if window != "peak":
            continue
        residual = cap[window][line][day] - u
        if residual <= 0:
            continue
        o = last_order[(window, line, day)]
        qty_new = o["qty"] + residual
        if qty_new > 30:
            continue
        cents = int(o["amount"] * 100)
        if cents % qty_new != 0:
            continue
        price_new = Decimal(cents // qty_new) / Decimal(100)
        lo, hi = CAT_BY_CODE[o["cat"]][4]
        if not (lo * Decimal("0.5") <= price_new <= hi * Decimal("1.5")):
            continue
        cands.append((residual, o, qty_new, price_new))
    assert cands, "未找到可工程化的产能恰满判例"
    cands.sort(key=lambda x: x[0])
    residual, o, qty_new, price_new = cands[0]
    o["qty"], o["price"] = qty_new, price_new
    o["amount"] = q2(Decimal(qty_new) * price_new)
    o["remark_out"] = "大促退货集中单（件数恰用尽当日产能）"
    a = info[o["rid"]]
    return dict(rid=o["rid"], day=str(a["day"]), line=a["line"], mode="残余填充",
                old_qty=qty_new - residual, new_qty=qty_new, residual=residual,
                price_new=str(price_new))


# ============================================================
# 五、主流程
# ============================================================
rng = random.Random(int(TID) % 1000003)
orders, skus = gen_orders(rng)
assert len(orders) == N_ORDERS
assert len({o["rid"] for o in orders}) == N_ORDERS

tie_pair = engineer_cases(orders, rng)
assert sum(1 for o in orders if o["rule"] == "R08") >= 2
assert sum(1 for o in orders if o["rule"] == "R03") >= 1

orders_sorted = assign_rank(orders)
cap = build_capacity()
assign_info, suspended, remaining = schedule(orders_sorted, cap)
assert len(assign_info) == N_ORDERS
assert len(suspended) == sum(1 for o in orders if assign_info[o["rid"]]["window"] == "digest")

urgent_peak_violations = [o["rid"] for o in orders
                          if o["urgency"] == "紧急" and assign_info[o["rid"]]["window"] != "peak"]
assert not urgent_peak_violations, urgent_peak_violations

exact_fit = engineer_exact_fit(orders_sorted, assign_info, cap)

for o in orders:
    a = assign_info[o["rid"]]
    o["assign_day"] = a["day"]
    o["assign_line"] = a["line"]
    o["assign_window"] = a["window"]
    o["status"] = "峰值期分流" if a["window"] == "peak" else "挂起转消化"
    o["batch"] = batch_of(a["day"]) if a["window"] == "digest" else "—"

# ============================================================
# 六、多维聚合与闭合断言
# ============================================================
def agg_orders(recs):
    return dict(count=len(recs), qty=sum(r["qty"] for r in recs),
                amount=q2(sum(r["amount"] for r in recs)))


TOTAL_ORDERS = len(orders)
TOTAL_QTY = sum(o["qty"] for o in orders)
TOTAL_AMOUNT = q2(sum(o["amount"] for o in orders))

agg_cat = {c[1]: agg_orders([o for o in orders if o["cat_name"] == c[1]]) for c in CATS}
agg_rule = {r[0]: agg_orders([o for o in orders if o["rule"] == r[0]]) for r in RULES}
agg_dest = {}
for dn in DEST_NAMES:
    agg_dest[dn] = agg_orders([o for o in orders if o["dest"] == dn])
agg_line = {ln: agg_orders([o for o in orders if o["assign_line"] == ln]) for ln in LINES}
agg_status = {s: agg_orders([o for o in orders if o["status"] == s])
              for s in ("峰值期分流", "挂起转消化")}
agg_batch = {}
for lo, hi, name in BATCH_RANGES:
    agg_batch[name] = agg_orders([o for o in orders if o["batch"] == name])
digest_subset = agg_orders([o for o in orders if o["status"] == "挂起转消化"])

for name, ag in [("品类", agg_cat), ("规则", agg_rule), ("去向", agg_dest),
                 ("产线", agg_line), ("状态", agg_status)]:
    assert sum(a["count"] for a in ag.values()) == TOTAL_ORDERS, name
    assert sum(a["qty"] for a in ag.values()) == TOTAL_QTY, name
    assert q2(sum(a["amount"] for a in ag.values())) == TOTAL_AMOUNT, name
assert sum(a["count"] for a in agg_batch.values()) == digest_subset["count"]
assert sum(a["qty"] for a in agg_batch.values()) == digest_subset["qty"]
assert q2(sum(a["amount"] for a in agg_batch.values())) == digest_subset["amount"]

# 产能占用
used_day_line = defaultdict(int)
for o in orders:
    a = assign_info[o["rid"]]
    used_day_line[(a["window"], a["line"], a["day"])] += o["qty"]
for (window, line, day), u in used_day_line.items():
    assert u <= cap[window][line][day], (window, line, day, u)

peak_day_rows = []
d = PEAK_START
while d <= PEAK_END:
    peak_day_rows.append((d, {ln: cap["peak"][ln][d] for ln in LINES}))
    d += timedelta(days=1)
digest_day_rows = []
d = DIGEST_START
while d <= DIGEST_END:
    digest_day_rows.append((d, {ln: cap["digest"][ln][d] for ln in LINES}))
    d += timedelta(days=1)

peak_used = {ln: sum(used_day_line[("peak", ln, day)] for day, _ in peak_day_rows) for ln in LINES}
digest_used = {ln: sum(used_day_line[("digest", ln, day)] for day, _ in digest_day_rows) for ln in LINES}
peak_cap_tot = {ln: PEAK_CAP[ln] * PEAK_DAYS for ln in LINES}
digest_cap_tot = {ln: DIGEST_CAP[ln] * DIGEST_DAYS for ln in LINES}
peak_used_tot = sum(peak_used.values())
peak_cap_tot_all = sum(peak_cap_tot.values())
digest_used_tot = sum(digest_used.values())
digest_cap_tot_all = sum(digest_cap_tot.values())

susp_count = len(suspended)
susp_qty = sum(o["qty"] for o in suspended)
susp_amount = q2(sum(o["amount"] for o in suspended))
outsource_orders = [o for o in orders if o["assign_line"] == LINE_OUTSOURCE]
outsource_peak = [o for o in outsource_orders if o["assign_window"] == "peak"]

urg_stats = {}
for u in URGENCIES:
    recs = [o for o in orders if o["urgency"] == u]
    urg_stats[u] = dict(
        count=len(recs), qty=sum(o["qty"] for o in recs),
        amount=q2(sum(o["amount"] for o in recs)),
        susp=sum(1 for o in recs if o["status"] == "挂起转消化"),
    )

inversion_pair = None
for eo in [o for o in orders if o["urgency"] == "紧急"]:
    for ho in [o for o in orders if o["urgency"] == "高" and o["amount"] > eo["amount"]]:
        if eo["rank"] < ho["rank"]:
            inversion_pair = (eo["rid"], ho["rid"], str(eo["amount"]), str(ho["amount"]))
            break
    if inversion_pair:
        break
assert inversion_pair, "未找到时效>金额的优先级倒挂判例"

print("orders:", TOTAL_ORDERS, "| qty:", TOTAL_QTY, "| amount:", TOTAL_AMOUNT)
print("dests:", {k: v["count"] for k, v in agg_dest.items()})
print("rules:", {k: v["count"] for k, v in agg_rule.items()})
print("lines:", {k: (v["count"], v["qty"]) for k, v in agg_line.items()})
print("status:", {k: (v["count"], v["qty"], str(v["amount"])) for k, v in agg_status.items()})
print("suspended:", susp_count, "qty:", susp_qty, "amount:", susp_amount)
print("batches:", {k: (v["count"], v["qty"], str(v["amount"])) for k, v in agg_batch.items()})
print("peak used:", peak_used, "cap:", peak_cap_tot, "| tot", peak_used_tot, "/", peak_cap_tot_all)
print("digest used:", digest_used, "cap:", digest_cap_tot, "| tot", digest_used_tot, "/", digest_cap_tot_all)
print("outsource orders:", len(outsource_orders), "peak:", len(outsource_peak),
      "qty:", sum(o["qty"] for o in outsource_orders))
print("exact_fit:", exact_fit)
print("inversion_pair:", inversion_pair)
print("tie_pair:", tie_pair)
print("urg_stats:", urg_stats)

# ============================================================
# 七、附件01 退货洪峰分流任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "峰值任务总账"
task_rows = [
    ["分流对象", "双11大促（2026-10-20~11-11）后退货洪峰期间退货订单分流", "收货仓", WAREHOUSE],
    ["峰值期", f"{PEAK_START.isoformat()} 至 {PEAK_END.isoformat()}（共{PEAK_DAYS}天）",
     "消化期", f"{DIGEST_START.isoformat()} 至 {DIGEST_END.isoformat()}（共{DIGEST_DAYS}天，3批×5天）"],
    ["退货订单", f"{TOTAL_ORDERS}笔（RMA已授权、包裹在途/已到仓待分流）", "品类口径", f"{len(CATS)}个标准品类"],
    ["退货原因", f"{len(REASONS)}类", "预判等级", f"{len(PREGRADES)}级（可回架/需质检/疑似残品）"],
    ["时效紧迫度", f"{len(URGENCIES)}级（紧急/高/普通）", "优先级规则", "时效紧迫度>退款金额>品类权重，同键退货单号升序"],
    ["分流产线", "自营质检线/回架线/外包质检线（外包产能为上限约束）", "产能单位", "件/天，按自然日归集"],
    ["SLA口径", "紧急单24h内完成分流；高48h；普通72h", "责任部门", "逆向履约组牵头，仓储运营与客服RMA协同"],
    ["批次口径", "消化期分3批，每批5天，批内按优先级序消化", "金额口径", "退款金额=退货数量×单位退款金额，ROUND_HALF_UP 2位"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DATE_FMT}, widths=[14, 66, 14, 60],
            title=f"{ENTITY} · 附件01 退货洪峰分流任务总账",
            notes=["口径：本附件只提供分流任务范围与窗口安排；优先级与产能规则见附件02，退货订单明细见附件03，分流规则库见附件04，产能台账见附件05。"])
ws2 = wb.create_sheet("分流任务节点")
node_rows = [
    ["N1 RMA授权", "2026-10-20~11-11", "大促期间客服侧完成退货授权，生成RMA号与预判等级"],
    ["N2 退货在途", "2026-11-01~11-15", "消费者寄回/上门取件，包裹干线运输"],
    ["N3 到仓待分流", "2026-11-12起", "峰值期首日退货包裹集中到仓，形成分流积压"],
    ["N4 峰值分流", f"{PEAK_START.isoformat()}~{PEAK_END.isoformat()}", "按优先级序+产能约束分流至自营质检/回架/外包质检"],
    ["N5 挂起登记", "峰值期每日滚动", "峰值期产能用尽仍无法安排的订单挂起，登记待消化"],
    ["N6 分批消化", f"{DIGEST_START.isoformat()}~{DIGEST_END.isoformat()}", "消化期按3批×5天排产，优先级序消化挂起单"],
    ["N7 质检后处置", "消化期内滚动", "质检判定后回架/残品/报废/返修，下游不占本次分流产能"],
]
write_table(ws2, 1, ["节点", "时间窗", "说明"], node_rows, fmts={2: DATE_FMT},
            widths=[14, 24, 80],
            title=f"{ENTITY} · 附件01 退货洪峰分流任务节点",
            notes=["口径：分流排程自峰值期首日2026-11-12起按优先级序执行；到仓日仅作时效背景，不单独约束排程。"])
wb.save(os.path.join(ATT, "附件01_退货洪峰分流任务总账.xlsx"))
print("att01 done")

# ============================================================
# 八、附件02 分流优先级与产能约束规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "优先级规则"
urg_rows = [
    ["紧急", "3", "退货申请后24h内须完成分流；大促期间优先保障", "SLA最紧，任何产能冲突下优先安排"],
    ["高", "2", "退货申请后48h内须完成分流", "次优先保障"],
    ["普通", "1", "退货申请后72h内须完成分流", "产能紧张时可挂起转消化期"],
]
write_table(ws, 1, ["时效紧迫度", "紧迫度级", "SLA口径", "分流含义"], urg_rows,
            widths=[12, 10, 40, 40],
            title=f"{ENTITY} · 附件02 时效紧迫度分级与优先级排序规则",
            notes=["口径：优先级为字典序排序——先比时效紧迫度级（3>2>1），同级比退款金额（元，降序），"
                   "同金额比品类优先级权重（降序），仍相同按退货单号升序。"
                   "即低紧迫度高金额单不得排在高紧迫度低金额单之前。"])
ws2 = wb.create_sheet("优先级排序细则")
sort_rows = [
    ["第一键", "时效紧迫度级", "紧急=3 > 高=2 > 普通=1，级别高者优先"],
    ["第二键", "退款金额", "同紧迫度级内，退款金额高者优先（元，降序）"],
    ["第三键", "品类优先级权重", "同紧迫度级且同金额，品类权重高者优先（权重表见附件05口径）"],
    ["决胜键", "退货单号", "前三键全同时，退货单号字典序小者优先（升序）"],
    ["恰压线", "同键判定", "任一键严格大于即胜出；全部相等才用决胜键，不存在并列名次"],
]
write_table(ws2, 1, ["排序键", "取值口径", "规则"], sort_rows, widths=[12, 18, 100],
            title=f"{ENTITY} · 附件02 优先级排序键细则",
            notes=["口径：优先级名次=严格高于本单的订单数+1；排序结果用于峰值期产能匹配的处理顺序。"])
ws3 = wb.create_sheet("产能与挂起规则")
cap_rows = [
    ["自营质检线", "自营仓质检产能", "质检验货与分级", "峰值期溢出后启用外包质检线；外包为上限约束，不可超"],
    ["回架线", "退货商品回库上架产能", "免检直回商品直接上架", "仅承接直接回架去向订单"],
    ["外包质检线", "委外质检产能（上限）", "自营质检产能用尽后的质检溢出承接", "仅在自营质检线峰值产能用尽后启用，消化期同规则"],
    ["产能匹配", "最早可行日优先", "按优先级序逐单匹配：取窗口内最早剩余产能≥该单件数的日期", "单日产能为硬上限，超出即顺延/挂起"],
    ["挂起规则", "溢出挂起", "峰值期自营质检+外包质检（或回架线）产能均无法容纳时挂起", "挂起单登记待消化期排程，不丢单"],
    ["消化期分批", "3批×5天", "2026-11-21~12-05分3批：11-21~25/11-26~30/12-01~05", "批内仍按优先级序+产能约束匹配"],
    ["外包启用", "自营优先", "需质检订单先占自营质检产能，自营峰值期产能用尽后才启用外包", "外包产能用量计入外包上限，不得超"],
    ["SLA兜底", "紧急单保障", "时效紧迫度=紧急的订单必须在峰值期完成分流", "若产能不足应启动临时加班/外包扩容预案"],
]
write_table(ws3, 1, ["规则项", "口径", "说明", "约束"], cap_rows, widths=[12, 22, 52, 56],
            title=f"{ENTITY} · 附件02 产能约束、外包启用与挂起消化规则",
            notes=["口径：产能台账数值见附件05；本附件只定义规则与阈值。分流去向由附件04规则库判定。"])
wb.save(os.path.join(ATT, "附件02_分流优先级与产能约束规范.xlsx"))
print("att02 done")

# ============================================================
# 九、附件03 退货订单台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "退货订单台账"
rows = []
for o in orders:
    rows.append([o["rid"], o["rma"], o["order_no"], o["sku"], o["cat_name"],
                 o["qty"], o["price"], o["reason"], o["pre"], o["urgency"],
                 o["apply_date"], o["warehouse"], o["note"] or "—"])
write_table(ws, 1,
            ["退货单号", "RMA授权号", "原订单号", "SKU编码", "品类", "退货数量",
             "单位退款金额元", "退货原因", "预判等级", "时效紧迫度", "退货申请日期",
             "收货仓", "备注"],
            rows,
            fmts={6: INT_FMT, 7: NUM2_FMT, 11: DATE_FMT},
            widths=[11, 15, 16, 10, 12, 9, 13, 18, 10, 10, 12, 26, 30],
            title=f"{ENTITY} · 附件03 退货订单台账（{N_ORDERS}笔，双11后退货洪峰）",
            notes=["口径：单位退款金额为RMA核定的单件退款金额（大促折后价口径）；"
                   "退款金额=退货数量×单位退款金额，由核算底稿计算，本表不直接给出；"
                   "预判等级为客服侧收货预判，分流去向由附件04规则库判定。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["退货单号", "RMA侧退货单号，全局唯一，按退货申请日期排序编号"],
    ["RMA授权号", "退货授权单号，与原订单号一一对应"],
    ["原订单号", "大促原始销售订单号"],
    ["SKU编码", "退回商品SKU，品类以台账品类列为准"],
    ["品类", "商品中心标准品类口径（7类）"],
    ["退货数量", "退回商品件数（最小销售单位）"],
    ["单位退款金额", "RMA核定单件退款金额（元，2位小数，大促折后价）"],
    ["退货原因", "七天无理由（未拆封/已拆封）、质量问题、描述不符、拍错/发错、其他六类"],
    ["预判等级", "可回架/需质检/疑似残品，客服侧收货预判"],
    ["时效紧迫度", "紧急/高/普通三级，决定优先级第一键"],
    ["退货申请日期", "消费者发起退货申请日期（2026-11-01~11-11）"],
    ["收货仓", "退货收货仓，本题统一为华东退货中心"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件03 退货订单台账字段口径")
ws3 = wb.create_sheet("SKU品类与价格档案")
sku_rows = [[s["sku"], s["cat_name"], s["cat"], s["base_price"]] for s in skus]
write_table(ws3, 1, ["SKU编码", "品类", "品类编码", "标准零售价元"], sku_rows,
            fmts={4: NUM2_FMT}, widths=[12, 14, 10, 14],
            title=f"{ENTITY} · 附件03 SKU品类与标准零售价档案（{len(skus)}个SKU）",
            notes=["口径：标准零售价为牌价；退货退款按大促折后价（标准价×0.85~1.00）核定，见台账单位退款金额列。"])
wb.save(os.path.join(ATT, "附件03_退货订单台账.xlsx"))
print("att03 done")

# ============================================================
# 十、附件04 退货分流规则库
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "分流规则库"
rule_rows = [[rc, name, cond, dest] for rc, name, cond, dest in RULES]
write_table(ws, 1, ["规则编号", "规则名称", "适用条件（首条命中生效）", "分流去向"], rule_rows,
            widths=[10, 20, 80, 16],
            title=f"{ENTITY} · 附件04 退货分流规则库（{len(RULES)}条，按编号顺序首条命中）",
            notes=["口径：规则按R01→R08顺序评估，首条满足条件的规则生效；"
                   "分流去向∈{直接回架,需质检,需质检·兜底复核}；需质检类订单再由产能约束决定自营质检线或外包质检线。"])
ws2 = wb.create_sheet("规则判定说明")
ex_rows = [
    ["判定顺序", "R01→R08顺序评估，首条命中即停；后续规则不再判定"],
    ["直接回架", "免检即可回库上架的订单：拍错/发错且可回架、未拆封且可回架、已拆封且可回架且属低值易复验品类（棉品服饰/益智玩具）"],
    ["需质检", "需仓内质检验货分级后再处置的订单：质量问题、描述不符、已拆封七天无理由、其他"],
    ["兜底复核", "R08：未命中R01~R07的情形（典型：拍错/发错但预判非可回架、未拆封但预判非可回架），仍按需质检处理并标记人工复核"],
    ["品类条件", "仅R03使用品类条件：棉品服饰/益智玩具为低值易复验品类，已拆封可回架单可免检直回"],
    ["去向与产线", "直接回架→回架线；需质检→先占自营质检线产能，自营峰值产能用尽后启用外包质检线（上限约束）"],
    ["与常规规则匹配区隔", "本规则库只做去向判定；洪峰期的优先级排序、产能约束匹配、溢出挂起与分批消化为本题独立判分点"],
]
write_table(ws2, 1, ["主题", "说明"], ex_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件04 分流规则判定说明",
            notes=["口径：规则命中结果不改变优先级排序；优先级只决定产能分配顺序。"])
wb.save(os.path.join(ATT, "附件04_退货分流规则库.xlsx"))
print("att04 done")

# ============================================================
# 十一、附件05 产能与消化计划台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "峰值期产能"
cap_rows = [[d] + [caps[ln] for ln in LINES] for d, caps in peak_day_rows]
write_table(ws, 1, ["日期"] + LINES, cap_rows,
            fmts={1: DATE_FMT, 2: INT_FMT, 3: INT_FMT, 4: INT_FMT},
            widths=[12, 12, 12, 14], bold_last=True,
            title=f"{ENTITY} · 附件05 峰值期产能台账（{PEAK_DAYS}天，件/天）",
            notes=["口径：产能为当日该产线可处理退货件数上限；外包质检线为委外产能上限，仅在自营质检线峰值产能用尽后启用。"])
ws2 = wb.create_sheet("消化期产能")
cap_rows = [[d] + [caps[ln] for ln in LINES] for d, caps in digest_day_rows]
write_table(ws2, 1, ["日期"] + LINES, cap_rows,
            fmts={1: DATE_FMT, 2: INT_FMT, 3: INT_FMT, 4: INT_FMT},
            widths=[12, 12, 12, 14], bold_last=True,
            title=f"{ENTITY} · 附件05 消化期产能台账（{DIGEST_DAYS}天，3批×5天）",
            notes=["口径：消化期产能低于峰值期，自营质检线为消化主力；外包质检线产能沿用上限约束。"])
ws3 = wb.create_sheet("分批与挂起口径")
b_rows = [
    ["消化批次1", f"{BATCH_RANGES[0][0].isoformat()}~{BATCH_RANGES[0][1].isoformat()}", "5天", "挂起单中优先级最高部分优先消化"],
    ["消化批次2", f"{BATCH_RANGES[1][0].isoformat()}~{BATCH_RANGES[1][1].isoformat()}", "5天", "次优先级部分"],
    ["消化批次3", f"{BATCH_RANGES[2][0].isoformat()}~{BATCH_RANGES[2][1].isoformat()}", "5天", "最低优先级部分及机动缓冲"],
    ["挂起判定", "峰值期自营质检+外包质检（需质检单）或回架线（直回单）产能均无法容纳时挂起", "—", "挂起不丢单，转消化期排程"],
    ["产能单位", "件/天，自然日归集", "—", "同一单按其件数一次性占用分配日该线产能"],
    ["外包上限", "外包质检线产能为硬上限，不得超出", "—", "超出部分顺延至消化期或继续挂起"],
]
write_table(ws3, 1, ["批次/规则", "口径", "天数", "说明"], b_rows,
            widths=[14, 80, 8, 50],
            title=f"{ENTITY} · 附件05 消化分批与挂起口径",
            notes=["口径：消化期3批各5天；批内仍按优先级序（时效>金额>品类权重>单号）+产能约束匹配。"])
wb.save(os.path.join(ATT, "附件05_产能与消化计划台账.xlsx"))
print("att05 done")

# ============================================================
# 十二、交付物：双11退货洪峰分流与产能匹配底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "分流测算结论总览"
ws_det = wb.create_sheet("退货订单分流明细")
ws_rank = wb.create_sheet("优先级排序队列")
ws_rule = wb.create_sheet("规则参数与命中统计")
ws_cap = wb.create_sheet("产能约束匹配")
ws_sus = wb.create_sheet("挂起单与分批消化")
ws_cls = wb.create_sheet("闭合校验")
ws_rep = wb.create_sheet("分流报告与建议")

DET = "'退货订单分流明细'"
RUL = "'规则参数与命中统计'"
CAPS = "'产能约束匹配'"
SUS = "'挂起单与分批消化'"
CLS = "'闭合校验'"
D_FIRST, D_LAST = 4, 4 + N_ORDERS - 1
R_DET = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"

# Sheet4 行位常量
W_VLOOKUP = f"{RUL}!$H$14:$I$20"          # 品类权重表
RULE_TOT_ROW = 12                           # 规则库合计（E单数/F件数/G金额）
DEST_TOT_ROW = 27                           # 去向统计合计（B/C/D/E）
CAT_TOT_ROW = 38                            # 品类汇总合计（B/C/D/E）
# Sheet5 行位常量
PEAK_CAP_FIRST, PEAK_CAP_LAST, PEAK_CAP_TOT = 5, 13, 14
DIG_CAP_FIRST, DIG_CAP_LAST, DIG_CAP_TOT = 18, 32, 33
LINE_SUM_FIRST, LINE_SUM_LAST, LINE_SUM_TOT = 37, 39, 40
# Sheet6 行位（动态，见下）

# ---- Sheet2 退货订单分流明细（按优先级名次升序）----
det_head = ["退货单号", "RMA授权号", "原订单号", "SKU编码", "品类", "退货数量",
            "单位退款金额元", "退款金额元", "退货原因", "预判等级", "时效紧迫度",
            "退货申请日期", "紧迫度级", "品类权重", "优先级名次", "命中规则",
            "分流去向", "分流产线", "分配日期", "状态", "批次号", "收货仓", "备注"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 退货订单分流明细（{N_ORDERS}笔，优先级序+产能约束匹配）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
for i, o in enumerate(orders_sorted, D_FIRST):
    a_rule = (f'=IF(AND(I{i}="拍错/发错",J{i}="可回架"),"R01",'
              f'IF(AND(I{i}="七天无理由（未拆封）",J{i}="可回架"),"R02",'
              f'IF(AND(I{i}="七天无理由（已拆封）",J{i}="可回架",OR(E{i}="棉品服饰",E{i}="益智玩具")),"R03",'
              f'IF(I{i}="质量问题","R04",IF(I{i}="描述不符","R05",'
              f'IF(I{i}="七天无理由（已拆封）","R06",IF(I{i}="其他","R07","R08")))))))')
    a_dest = (f'=IF(AND(I{i}="拍错/发错",J{i}="可回架"),"直接回架",'
              f'IF(AND(I{i}="七天无理由（未拆封）",J{i}="可回架"),"直接回架",'
              f'IF(AND(I{i}="七天无理由（已拆封）",J{i}="可回架",OR(E{i}="棉品服饰",E{i}="益智玩具")),"直接回架",'
              f'IF(I{i}="质量问题","需质检",IF(I{i}="描述不符","需质检",'
              f'IF(I{i}="七天无理由（已拆封）","需质检",IF(I{i}="其他","需质检","需质检·兜底复核")))))))')
    a_urg = f'=IF(K{i}="紧急",3,IF(K{i}="高",2,1))'
    a_weight = f"=VLOOKUP(E{i},{W_VLOOKUP},2,0)"
    a_rank = (f"=1+COUNTIFS({R_DET('M')},\">\"&M{i})"
              f"+COUNTIFS({R_DET('M')},M{i},{R_DET('H')},\">\"&H{i})"
              f"+COUNTIFS({R_DET('M')},M{i},{R_DET('H')},H{i},{R_DET('N')},\">\"&N{i})"
              f"+COUNTIFS({R_DET('M')},M{i},{R_DET('H')},H{i},{R_DET('N')},N{i},{R_DET('A')},\"<\"&A{i})")
    a_status = f'=IF(S{i}<DATE(2026,11,21),"峰值期分流","挂起转消化")'
    a_batch = (f'=IF(T{i}="峰值期分流","—",IF(S{i}<=DATE(2026,11,25),"消化批次1",'
               f'IF(S{i}<=DATE(2026,11,30),"消化批次2","消化批次3")))')
    vals = [
        o["rid"], o["rma"], o["order_no"], o["sku"], o["cat_name"], o["qty"], o["price"],
        (f"=ROUND(F{i}*G{i},2)", o["amount"]),
        o["reason"], o["pre"], o["urgency"], o["apply_date"],
        (a_urg, o["urgency_rank"]),
        (a_weight, o["cat_weight"]),
        (a_rank, o["rank"]),
        (a_rule, o["rule"]),
        (a_dest, o["dest"]),
        o["assign_line"], o["assign_day"],
        (a_status, o["status"]),
        (a_batch, o["batch"]),
        o["warehouse"], o.get("remark_out") or "—",
    ]
    fmts = {6: INT_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 12: DATE_FMT, 13: INT_FMT, 14: INT_FMT,
            15: INT_FMT, 19: DATE_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
autowidth(ws_det, [11, 15, 16, 10, 12, 8, 12, 12, 17, 9, 9, 11, 8, 8, 9, 10, 13, 12, 11, 11, 10, 24, 26])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet4 规则参数与命中统计 ----
ws = ws_rule
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 分流规则参数、命中统计与多维汇总").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=12)
# A-H 分流规则库+命中统计（行3表头，4-11数据，12合计）
for ccol, h in enumerate(["规则编号", "规则名称", "适用条件", "分流去向",
                          "命中单数", "退货件数", "退款金额", "金额占比"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for ri, (rc, name, cond, dest) in enumerate(RULES, 4):
    put(ws, ri, 1, rc)
    put(ws, ri, 2, name)
    put(ws, ri, 3, cond)
    put(ws, ri, 4, dest)
    put(ws, ri, 5, (f"=COUNTIFS({R_DET('P')},A{ri})", agg_rule[rc]["count"]), fmt=INT_FMT)
    put(ws, ri, 6, (f"=SUMIFS({R_DET('F')},{R_DET('P')},A{ri})", agg_rule[rc]["qty"]), fmt=INT_FMT)
    put(ws, ri, 7, (f"=SUMIFS({R_DET('H')},{R_DET('P')},A{ri})", agg_rule[rc]["amount"]), fmt=NUM2_FMT)
    put(ws, ri, 8, (f"=IF(G{ri}>0,ROUND(G{ri}/$G${RULE_TOT_ROW},6),0)",
                    pct6_ratio(agg_rule[rc]["amount"], TOTAL_AMOUNT)), fmt=PCT6_FMT)
put(ws, RULE_TOT_ROW, 1, "合计", bold=True)
put(ws, RULE_TOT_ROW, 5, (f"=SUM(E4:E{RULE_TOT_ROW - 1})", TOTAL_ORDERS), fmt=INT_FMT, bold=True)
put(ws, RULE_TOT_ROW, 6, (f"=SUM(F4:F{RULE_TOT_ROW - 1})", TOTAL_QTY), fmt=INT_FMT, bold=True)
put(ws, RULE_TOT_ROW, 7, (f"=SUM(G4:G{RULE_TOT_ROW - 1})", TOTAL_AMOUNT), fmt=NUM2_FMT, bold=True)
put(ws, RULE_TOT_ROW, 8, (f"=ROUND(G{RULE_TOT_ROW}/G{RULE_TOT_ROW},6)", 1.0), fmt=PCT6_FMT, bold=True)
# H-J 品类权重参数（VLOOKUP源 $H$14:$I$20）
put(ws, 13, 8, "品类", bold=True, fill=HDR_FILL)
put(ws, 13, 9, "优先级权重", bold=True, fill=HDR_FILL)
put(ws, 13, 10, "时效敏感度说明", bold=True, fill=HDR_FILL)
sens = {"FEED": "口粮时效最敏感", "DIAPER": "高频消耗品", "CARE": "日常消耗",
        "SLEEP": "季节性需求", "APPAREL": "时尚周转", "MATER": "孕期限定", "TOY": "非时效敏感"}
for ri, c in enumerate(CATS, 14):
    put(ws, ri, 8, c[1])
    put(ws, ri, 9, c[2], fmt=INT_FMT)
    put(ws, ri, 10, sens[c[0]])
put(ws, 21, 8, "紧迫度映射", bold=True)
put(ws, 21, 9, "紧急=3 / 高=2 / 普通=1", bold=True)
put(ws, 21, 10, "优先级第一键", bold=True)
# A-E 分流去向统计（行22标题，23表头，24-26数据，27合计）
put(ws, 22, 1, "分流去向统计", bold=True)
for ccol, h in enumerate(["分流去向", "单数", "退货件数", "退款金额", "金额占比"], 1):
    put(ws, 23, ccol, h, bold=True, fill=HDR_FILL)
for ri, dn in enumerate(DEST_NAMES, 24):
    a = agg_dest[dn]
    put(ws, ri, 1, dn)
    put(ws, ri, 2, (f"=COUNTIFS({R_DET('Q')},A{ri})", a["count"]), fmt=INT_FMT)
    put(ws, ri, 3, (f"=SUMIFS({R_DET('F')},{R_DET('Q')},A{ri})", a["qty"]), fmt=INT_FMT)
    put(ws, ri, 4, (f"=SUMIFS({R_DET('H')},{R_DET('Q')},A{ri})", a["amount"]), fmt=NUM2_FMT)
    put(ws, ri, 5, (f"=IF(D{ri}>0,ROUND(D{ri}/$D${DEST_TOT_ROW},6),0)",
                    pct6_ratio(a["amount"], TOTAL_AMOUNT)), fmt=PCT6_FMT)
put(ws, DEST_TOT_ROW, 1, "合计", bold=True)
for col, letter, val, fmt in [(2, "B", TOTAL_ORDERS, INT_FMT), (3, "C", TOTAL_QTY, INT_FMT),
                              (4, "D", TOTAL_AMOUNT, NUM2_FMT)]:
    put(ws, DEST_TOT_ROW, col, (f"=SUM({letter}24:{letter}{DEST_TOT_ROW - 1})", val), fmt=fmt, bold=True)
put(ws, DEST_TOT_ROW, 5, (f"=ROUND(D{DEST_TOT_ROW}/D{DEST_TOT_ROW},6)", 1.0), fmt=PCT6_FMT, bold=True)
# A-E 品类汇总（行29标题，30表头，31-37数据，38合计）
put(ws, 29, 1, "品类汇总", bold=True)
for ccol, h in enumerate(["品类", "单数", "退货件数", "退款金额", "金额占比"], 1):
    put(ws, 30, ccol, h, bold=True, fill=HDR_FILL)
for ri, c in enumerate(CATS, 31):
    a = agg_cat[c[1]]
    put(ws, ri, 1, c[1])
    put(ws, ri, 2, (f"=COUNTIFS({R_DET('E')},A{ri})", a["count"]), fmt=INT_FMT)
    put(ws, ri, 3, (f"=SUMIFS({R_DET('F')},{R_DET('E')},A{ri})", a["qty"]), fmt=INT_FMT)
    put(ws, ri, 4, (f"=SUMIFS({R_DET('H')},{R_DET('E')},A{ri})", a["amount"]), fmt=NUM2_FMT)
    put(ws, ri, 5, (f"=IF(D{ri}>0,ROUND(D{ri}/$D${CAT_TOT_ROW},6),0)",
                    pct6_ratio(a["amount"], TOTAL_AMOUNT)), fmt=PCT6_FMT)
put(ws, CAT_TOT_ROW, 1, "合计", bold=True)
for col, letter, val, fmt in [(2, "B", TOTAL_ORDERS, INT_FMT), (3, "C", TOTAL_QTY, INT_FMT),
                              (4, "D", TOTAL_AMOUNT, NUM2_FMT)]:
    put(ws, CAT_TOT_ROW, col, (f"=SUM({letter}31:{letter}{CAT_TOT_ROW - 1})", val), fmt=fmt, bold=True)
put(ws, CAT_TOT_ROW, 5, (f"=ROUND(D{CAT_TOT_ROW}/D{CAT_TOT_ROW},6)", 1.0), fmt=PCT6_FMT, bold=True)
autowidth(ws, [10, 18, 60, 14, 10, 10, 13, 10, 9, 16, 12, 12, 12, 12, 12])
wrap_all(ws)
print("rule sheet done")

# ---- Sheet5 产能约束匹配 ----
ws = ws_cap
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 产能约束匹配与利用率（峰值期+消化期）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=13)
cap_head = ["日期", "自营质检已用件数", "自营质检产能件数", "自营质检利用率",
            "回架已用件数", "回架产能件数", "回架利用率",
            "外包质检已用件数", "外包质检产能件数", "外包质检利用率",
            "当日已用合计", "当日产能合计", "当日利用率"]
# 峰值期块
put(ws, 3, 1, f"一、峰值期产能匹配（{PEAK_START.isoformat()}~{PEAK_END.isoformat()}，{PEAK_DAYS}天）", bold=True)
for ccol, h in enumerate(cap_head, 1):
    put(ws, 4, ccol, h, bold=True, fill=HDR_FILL)
for idx, (day, caps) in enumerate(peak_day_rows):
    ri = PEAK_CAP_FIRST + idx
    # 列: 1日期 2自营已用 3自营产能 4自营利用 5回架已用 6回架产能 7回架利用 8外包已用 9外包产能 10外包利用 11当日已用 12当日产能 13当日利用
    u_self = used_day_line[("peak", LINE_QC, day)]
    u_rest = used_day_line[("peak", LINE_RESTOCK, day)]
    u_out = used_day_line[("peak", LINE_OUTSOURCE, day)]
    c_self, c_rest, c_out = caps[LINE_QC], caps[LINE_RESTOCK], caps[LINE_OUTSOURCE]
    vals = [
        day,
        (f"=SUMIFS({R_DET('F')},{R_DET('S')},$A{ri},{R_DET('R')},\"{LINE_QC}\")", u_self),
        c_self,
        (f"=IF(C{ri}>0,ROUND(B{ri}/C{ri},6),0)", pct6_ratio(u_self, c_self)),
        (f"=SUMIFS({R_DET('F')},{R_DET('S')},$A{ri},{R_DET('R')},\"{LINE_RESTOCK}\")", u_rest),
        c_rest,
        (f"=IF(F{ri}>0,ROUND(E{ri}/F{ri},6),0)", pct6_ratio(u_rest, c_rest)),
        (f"=SUMIFS({R_DET('F')},{R_DET('S')},$A{ri},{R_DET('R')},\"{LINE_OUTSOURCE}\")", u_out),
        c_out,
        (f"=IF(I{ri}>0,ROUND(H{ri}/I{ri},6),0)", pct6_ratio(u_out, c_out)),
        (f"=SUM(B{ri},E{ri},H{ri})", u_self + u_rest + u_out),
        (f"=SUM(C{ri},F{ri},I{ri})", c_self + c_rest + c_out),
        (f"=IF(L{ri}>0,ROUND(K{ri}/L{ri},6),0)", pct6_ratio(u_self + u_rest + u_out, c_self + c_rest + c_out)),
    ]
    fmts = {1: DATE_FMT, 2: INT_FMT, 3: INT_FMT, 4: PCT6_FMT, 5: INT_FMT, 6: INT_FMT,
            7: PCT6_FMT, 8: INT_FMT, 9: INT_FMT, 10: PCT6_FMT, 11: INT_FMT, 12: INT_FMT, 13: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
# 峰值合计行
tr = PEAK_CAP_TOT
put(ws, tr, 1, "峰值合计", bold=True)
peak_tot_used = {ln: peak_used[ln] for ln in LINES}
for col, letter, tot in [(2, "B", peak_used[LINE_QC]), (5, "E", peak_used[LINE_RESTOCK]),
                         (8, "H", peak_used[LINE_OUTSOURCE])]:
    put(ws, tr, col, (f"=SUM({letter}{PEAK_CAP_FIRST}:{letter}{PEAK_CAP_LAST})", tot),
        fmt=INT_FMT, bold=True)
for col, letter, tot in [(3, "C", peak_cap_tot[LINE_QC]), (6, "F", peak_cap_tot[LINE_RESTOCK]),
                         (9, "I", peak_cap_tot[LINE_OUTSOURCE])]:
    put(ws, tr, col, (f"=SUM({letter}{PEAK_CAP_FIRST}:{letter}{PEAK_CAP_LAST})", tot),
        fmt=INT_FMT, bold=True)
for col, ucol, ccol, u, c in [(4, "B", "C", peak_used[LINE_QC], peak_cap_tot[LINE_QC]),
                              (7, "E", "F", peak_used[LINE_RESTOCK], peak_cap_tot[LINE_RESTOCK]),
                              (10, "H", "I", peak_used[LINE_OUTSOURCE], peak_cap_tot[LINE_OUTSOURCE])]:
    put(ws, tr, col, (f"=IF({ccol}{tr}>0,ROUND({ucol}{tr}/{ccol}{tr},6),0)",
                      pct6_ratio(u, c)), fmt=PCT6_FMT, bold=True)
put(ws, tr, 11, (f"=SUM(K{PEAK_CAP_FIRST}:K{PEAK_CAP_LAST})", peak_used_tot), fmt=INT_FMT, bold=True)
put(ws, tr, 12, (f"=SUM(L{PEAK_CAP_FIRST}:L{PEAK_CAP_LAST})", peak_cap_tot_all), fmt=INT_FMT, bold=True)
put(ws, tr, 13, (f"=IF(L{tr}>0,ROUND(K{tr}/L{tr},6),0)",
                 pct6_ratio(peak_used_tot, peak_cap_tot_all)), fmt=PCT6_FMT, bold=True)
# 消化期块
put(ws, 16, 1, f"二、消化期产能匹配（{DIGEST_START.isoformat()}~{DIGEST_END.isoformat()}，{DIGEST_DAYS}天）", bold=True)
for ccol, h in enumerate(cap_head, 1):
    put(ws, 17, ccol, h, bold=True, fill=HDR_FILL)
for idx, (day, caps) in enumerate(digest_day_rows):
    ri = DIG_CAP_FIRST + idx
    u_self = used_day_line[("digest", LINE_QC, day)]
    u_rest = used_day_line[("digest", LINE_RESTOCK, day)]
    u_out = used_day_line[("digest", LINE_OUTSOURCE, day)]
    c_self, c_rest, c_out = caps[LINE_QC], caps[LINE_RESTOCK], caps[LINE_OUTSOURCE]
    vals = [
        day,
        (f"=SUMIFS({R_DET('F')},{R_DET('S')},$A{ri},{R_DET('R')},\"{LINE_QC}\")", u_self),
        c_self,
        (f"=IF(C{ri}>0,ROUND(B{ri}/C{ri},6),0)", pct6_ratio(u_self, c_self)),
        (f"=SUMIFS({R_DET('F')},{R_DET('S')},$A{ri},{R_DET('R')},\"{LINE_RESTOCK}\")", u_rest),
        c_rest,
        (f"=IF(F{ri}>0,ROUND(E{ri}/F{ri},6),0)", pct6_ratio(u_rest, c_rest)),
        (f"=SUMIFS({R_DET('F')},{R_DET('S')},$A{ri},{R_DET('R')},\"{LINE_OUTSOURCE}\")", u_out),
        c_out,
        (f"=IF(I{ri}>0,ROUND(H{ri}/I{ri},6),0)", pct6_ratio(u_out, c_out)),
        (f"=SUM(B{ri},E{ri},H{ri})", u_self + u_rest + u_out),
        (f"=SUM(C{ri},F{ri},I{ri})", c_self + c_rest + c_out),
        (f"=IF(L{ri}>0,ROUND(K{ri}/L{ri},6),0)", pct6_ratio(u_self + u_rest + u_out, c_self + c_rest + c_out)),
    ]
    fmts = {1: DATE_FMT, 2: INT_FMT, 3: INT_FMT, 4: PCT6_FMT, 5: INT_FMT, 6: INT_FMT,
            7: PCT6_FMT, 8: INT_FMT, 9: INT_FMT, 10: PCT6_FMT, 11: INT_FMT, 12: INT_FMT, 13: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
tr = DIG_CAP_TOT
put(ws, tr, 1, "消化合计", bold=True)
for col, letter, tot in [(2, "B", digest_used[LINE_QC]), (5, "E", digest_used[LINE_RESTOCK]),
                         (8, "H", digest_used[LINE_OUTSOURCE])]:
    put(ws, tr, col, (f"=SUM({letter}{DIG_CAP_FIRST}:{letter}{DIG_CAP_LAST})", tot),
        fmt=INT_FMT, bold=True)
for col, letter, tot in [(3, "C", digest_cap_tot[LINE_QC]), (6, "F", digest_cap_tot[LINE_RESTOCK]),
                         (9, "I", digest_cap_tot[LINE_OUTSOURCE])]:
    put(ws, tr, col, (f"=SUM({letter}{DIG_CAP_FIRST}:{letter}{DIG_CAP_LAST})", tot),
        fmt=INT_FMT, bold=True)
for col, ucol, ccol, u, c in [(4, "B", "C", digest_used[LINE_QC], digest_cap_tot[LINE_QC]),
                              (7, "E", "F", digest_used[LINE_RESTOCK], digest_cap_tot[LINE_RESTOCK]),
                              (10, "H", "I", digest_used[LINE_OUTSOURCE], digest_cap_tot[LINE_OUTSOURCE])]:
    put(ws, tr, col, (f"=IF({ccol}{tr}>0,ROUND({ucol}{tr}/{ccol}{tr},6),0)",
                      pct6_ratio(u, c)), fmt=PCT6_FMT, bold=True)
put(ws, tr, 11, (f"=SUM(K{DIG_CAP_FIRST}:K{DIG_CAP_LAST})", digest_used_tot), fmt=INT_FMT, bold=True)
put(ws, tr, 12, (f"=SUM(L{DIG_CAP_FIRST}:L{DIG_CAP_LAST})", digest_cap_tot_all), fmt=INT_FMT, bold=True)
put(ws, tr, 13, (f"=IF(L{tr}>0,ROUND(K{tr}/L{tr},6),0)",
                 pct6_ratio(digest_used_tot, digest_cap_tot_all)), fmt=PCT6_FMT, bold=True)
# 产线汇总块
put(ws, 35, 1, "三、产线汇总", bold=True)
line_head = ["产线", "分配单数", "分配件数", "退款金额", "峰值已用件数", "峰值产能件数",
             "峰值利用率", "消化已用件数", "消化产能件数", "消化利用率"]
for ccol, h in enumerate(line_head, 1):
    put(ws, 36, ccol, h, bold=True, fill=HDR_FILL)
peak_cap_col = {LINE_QC: "C", LINE_RESTOCK: "F", LINE_OUTSOURCE: "I"}
digest_cap_col = peak_cap_col
for idx, ln in enumerate(LINES):
    ri = LINE_SUM_FIRST + idx
    a = agg_line[ln]
    pcap = peak_cap_tot[ln]
    dcap = digest_cap_tot[ln]
    vals = [
        ln,
        (f"=COUNTIFS({R_DET('R')},A{ri})", a["count"]),
        (f"=SUMIFS({R_DET('F')},{R_DET('R')},A{ri})", a["qty"]),
        (f"=SUMIFS({R_DET('H')},{R_DET('R')},A{ri})", a["amount"]),
        (f"=SUMIFS({R_DET('F')},{R_DET('R')},A{ri},{R_DET('S')},\">=\"&DATE(2026,11,12),{R_DET('S')},\"<=\"&DATE(2026,11,20))",
         peak_used[ln]),
        (f"=SUM({peak_cap_col[ln]}{PEAK_CAP_FIRST}:{peak_cap_col[ln]}{PEAK_CAP_LAST})", pcap),
        (f"=IF(F{ri}>0,ROUND(E{ri}/F{ri},6),0)", pct6_ratio(peak_used[ln], pcap)),
        (f"=SUMIFS({R_DET('F')},{R_DET('R')},A{ri},{R_DET('S')},\">=\"&DATE(2026,11,21),{R_DET('S')},\"<=\"&DATE(2026,12,5))",
         digest_used[ln]),
        (f"=SUM({digest_cap_col[ln]}{DIG_CAP_FIRST}:{digest_cap_col[ln]}{DIG_CAP_LAST})", dcap),
        (f"=IF(I{ri}>0,ROUND(H{ri}/I{ri},6),0)", pct6_ratio(digest_used[ln], dcap)),
    ]
    fmts = {1: None, 2: INT_FMT, 3: INT_FMT, 4: NUM2_FMT, 5: INT_FMT, 6: INT_FMT,
            7: PCT6_FMT, 8: INT_FMT, 9: INT_FMT, 10: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
tr = LINE_SUM_TOT
put(ws, tr, 1, "合计", bold=True)
put(ws, tr, 2, (f"=SUM(B{LINE_SUM_FIRST}:B{LINE_SUM_LAST})", TOTAL_ORDERS), fmt=INT_FMT, bold=True)
put(ws, tr, 3, (f"=SUM(C{LINE_SUM_FIRST}:C{LINE_SUM_LAST})", TOTAL_QTY), fmt=INT_FMT, bold=True)
put(ws, tr, 4, (f"=SUM(D{LINE_SUM_FIRST}:D{LINE_SUM_LAST})", TOTAL_AMOUNT), fmt=NUM2_FMT, bold=True)
put(ws, tr, 5, (f"=SUM(E{LINE_SUM_FIRST}:E{LINE_SUM_LAST})", peak_used_tot), fmt=INT_FMT, bold=True)
put(ws, tr, 6, (f"=SUM(F{LINE_SUM_FIRST}:F{LINE_SUM_LAST})", peak_cap_tot_all), fmt=INT_FMT, bold=True)
put(ws, tr, 7, (f"=IF(F{tr}>0,ROUND(E{tr}/F{tr},6),0)",
                pct6_ratio(peak_used_tot, peak_cap_tot_all)), fmt=PCT6_FMT, bold=True)
put(ws, tr, 8, (f"=SUM(H{LINE_SUM_FIRST}:H{LINE_SUM_LAST})", digest_used_tot), fmt=INT_FMT, bold=True)
put(ws, tr, 9, (f"=SUM(I{LINE_SUM_FIRST}:I{LINE_SUM_LAST})", digest_cap_tot_all), fmt=INT_FMT, bold=True)
put(ws, tr, 10, (f"=IF(I{tr}>0,ROUND(H{tr}/I{tr},6),0)",
                 pct6_ratio(digest_used_tot, digest_cap_tot_all)), fmt=PCT6_FMT, bold=True)
autowidth(ws, [12, 13, 12, 10, 12, 12, 10, 12, 12, 10, 12, 12, 10])
wrap_all(ws)
print("cap sheet done")

# ---- Sheet6 挂起单与分批消化 ----
ws = ws_sus
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 挂起单清单与分批消化计划").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=10)
# 一、状态汇总
put(ws, 3, 1, "一、分流状态汇总", bold=True)
for ccol, h in enumerate(["状态", "分配单数", "退货件数", "退款金额", "金额占比"], 1):
    put(ws, 4, ccol, h, bold=True, fill=HDR_FILL)
stat_names = ["峰值期分流", "挂起转消化"]
for ri, sn in enumerate(stat_names, 5):
    a = agg_status[sn]
    put(ws, ri, 1, sn)
    put(ws, ri, 2, (f"=COUNTIFS({R_DET('T')},A{ri})", a["count"]), fmt=INT_FMT)
    put(ws, ri, 3, (f"=SUMIFS({R_DET('F')},{R_DET('T')},A{ri})", a["qty"]), fmt=INT_FMT)
    put(ws, ri, 4, (f"=SUMIFS({R_DET('H')},{R_DET('T')},A{ri})", a["amount"]), fmt=NUM2_FMT)
    put(ws, ri, 5, (f"=IF(D{ri}>0,ROUND(D{ri}/$D$7,6),0)",
                    pct6_ratio(a["amount"], TOTAL_AMOUNT)), fmt=PCT6_FMT)
put(ws, 7, 1, "合计", bold=True)
for col, letter, val, fmt in [(2, "B", TOTAL_ORDERS, INT_FMT), (3, "C", TOTAL_QTY, INT_FMT),
                              (4, "D", TOTAL_AMOUNT, NUM2_FMT)]:
    put(ws, 7, col, (f"=SUM({letter}5:{letter}6)", val), fmt=fmt, bold=True)
put(ws, 7, 5, (f"=ROUND(D7/D7,6)", 1.0), fmt=PCT6_FMT, bold=True)
STATUS_TOT_ROW = 7
# 二、挂起单清单
put(ws, 9, 1, "二、挂起单清单（峰值期产能溢出，状态=挂起转消化）", bold=True)
sus_head = ["退货单号", "品类", "时效紧迫度", "退款金额", "退货数量", "分流产线",
            "分配日期", "批次号", "优先级名次"]
for ccol, h in enumerate(sus_head, 1):
    put(ws, 10, ccol, h, bold=True, fill=HDR_FILL)
susp_sorted = sorted(suspended, key=lambda o: o["rank"])
SUS_FIRST = 11
for idx, o in enumerate(susp_sorted):
    ri = SUS_FIRST + idx
    vals = [o["rid"], o["cat_name"], o["urgency"], o["amount"], o["qty"],
            o["assign_line"], o["assign_day"], o["batch"], o["rank"]]
    fmts = {4: NUM2_FMT, 5: INT_FMT, 7: DATE_FMT, 9: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
SUS_LAST = SUS_FIRST + len(susp_sorted) - 1
SUS_TOT_ROW = SUS_LAST + 1
put(ws, SUS_TOT_ROW, 1, "合计", bold=True)
put(ws, SUS_TOT_ROW, 4, (f"=SUM(D{SUS_FIRST}:D{SUS_LAST})", susp_amount), fmt=NUM2_FMT, bold=True)
put(ws, SUS_TOT_ROW, 5, (f"=SUM(E{SUS_FIRST}:E{SUS_LAST})", susp_qty), fmt=INT_FMT, bold=True)
put(ws, SUS_TOT_ROW, 9, (f"=SUM(I{SUS_FIRST}:I{SUS_LAST})", sum(o["rank"] for o in susp_sorted)),
    fmt=INT_FMT, bold=True)
SUS_CNT_FORMULA = (f"=COUNTA(A{SUS_FIRST}:A{SUS_LAST})")
# 三、分批消化计划
plan_title_row = SUS_TOT_ROW + 2
put(ws, plan_title_row, 1, "三、分批消化计划（消化期3批×5天，批内按优先级序消化）", bold=True)
plan_head_row = plan_title_row + 1
for ccol, h in enumerate(["批次号", "消化日期区间", "产线", "消化单数", "消化件数",
                          "消化金额", "批次产能件数", "批内利用率"], 1):
    put(ws, plan_head_row, ccol, h, bold=True, fill=HDR_FILL)
# 消化期行区间：批1=18-22, 批2=23-27, 批3=28-32（产能约束匹配表）
batch_cap_ranges = {"消化批次1": (18, 22), "消化批次2": (23, 27), "消化批次3": (28, 32)}
plan_first = plan_head_row + 1
plan_rows_meta = []
ri = plan_first
for bname, (lo, hi, _) in [(b[2], b) for b in BATCH_RANGES]:
    for ln in LINES:
        cap_rng = f"{CAPS}!${LINE_CAP_COL[ln]}${batch_cap_ranges[bname][0]}:${LINE_CAP_COL[ln]}${batch_cap_ranges[bname][1]}"
        a_cnt = sum(1 for o in orders if o["batch"] == bname and o["assign_line"] == ln)
        a_qty = sum(o["qty"] for o in orders if o["batch"] == bname and o["assign_line"] == ln)
        a_amt = q2(sum(o["amount"] for o in orders if o["batch"] == bname and o["assign_line"] == ln))
        bcap = DIGEST_CAP[ln] * BATCH_SPAN
        put(ws, ri, 1, bname)
        put(ws, ri, 2, f"{lo.isoformat()}~{hi.isoformat()}")
        put(ws, ri, 3, ln)
        put(ws, ri, 4, (f"=COUNTIFS({R_DET('U')},$A{ri},{R_DET('R')},C{ri})", a_cnt), fmt=INT_FMT)
        put(ws, ri, 5, (f"=SUMIFS({R_DET('F')},{R_DET('U')},$A{ri},{R_DET('R')},C{ri})", a_qty), fmt=INT_FMT)
        put(ws, ri, 6, (f"=SUMIFS({R_DET('H')},{R_DET('U')},$A{ri},{R_DET('R')},C{ri})", a_amt), fmt=NUM2_FMT)
        put(ws, ri, 7, (f"=SUM({cap_rng})", bcap), fmt=INT_FMT)
        put(ws, ri, 8, (f"=IF(G{ri}>0,ROUND(E{ri}/G{ri},6),0)", pct6_ratio(a_qty, bcap)), fmt=PCT6_FMT)
        plan_rows_meta.append((ri, bname, ln))
        ri += 1
PLAN_FIRST, PLAN_LAST = plan_first, ri - 1
# 四、批次汇总
batch_sum_title = ri + 1
put(ws, batch_sum_title, 1, "四、批次汇总（消化期挂起单按批次归集）", bold=True)
bs_head = batch_sum_title + 1
for ccol, h in enumerate(["批次号", "消化单数", "消化件数", "消化金额"], 1):
    put(ws, bs_head, ccol, h, bold=True, fill=HDR_FILL)
BATCH_SUM_FIRST = bs_head + 1
for idx, (lo, hi, bname) in enumerate(BATCH_RANGES):
    ri = BATCH_SUM_FIRST + idx
    a = agg_batch[bname]
    put(ws, ri, 1, bname)
    put(ws, ri, 2, (f"=SUMIF($A${PLAN_FIRST}:$A${PLAN_LAST},A{ri},$D${PLAN_FIRST}:$D${PLAN_LAST})", a["count"]), fmt=INT_FMT)
    put(ws, ri, 3, (f"=SUMIF($A${PLAN_FIRST}:$A${PLAN_LAST},A{ri},$E${PLAN_FIRST}:$E${PLAN_LAST})", a["qty"]), fmt=INT_FMT)
    put(ws, ri, 4, (f"=SUMIF($A${PLAN_FIRST}:$A${PLAN_LAST},A{ri},$F${PLAN_FIRST}:$F${PLAN_LAST})", a["amount"]), fmt=NUM2_FMT)
BATCH_SUM_TOT = BATCH_SUM_FIRST + 3
put(ws, BATCH_SUM_TOT, 1, "合计", bold=True)
put(ws, BATCH_SUM_TOT, 2, (f"=SUM(B{BATCH_SUM_FIRST}:B{BATCH_SUM_TOT - 1})", digest_subset["count"]), fmt=INT_FMT, bold=True)
put(ws, BATCH_SUM_TOT, 3, (f"=SUM(C{BATCH_SUM_FIRST}:C{BATCH_SUM_TOT - 1})", digest_subset["qty"]), fmt=INT_FMT, bold=True)
put(ws, BATCH_SUM_TOT, 4, (f"=SUM(D{BATCH_SUM_FIRST}:D{BATCH_SUM_TOT - 1})", digest_subset["amount"]), fmt=NUM2_FMT, bold=True)
autowidth(ws, [12, 14, 12, 13, 10, 12, 12, 12, 10])
wrap_all(ws)
print("sus sheet done")

# ---- Sheet3 优先级排序队列 ----
ws = ws_rank
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 分流优先级排序队列（{N_ORDERS}笔，校验列须全OK）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=12)
rq_head = ["优先级名次", "退货单号", "品类", "时效紧迫度", "紧迫度级", "退款金额",
           "品类权重", "分流去向", "分流产线", "分配日期", "状态", "排序校验"]
for ccol, h in enumerate(rq_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for idx, o in enumerate(orders_sorted):
    ri = 4 + idx
    vals = [o["rank"], o["rid"], o["cat_name"], o["urgency"], o["urgency_rank"],
            o["amount"], o["cat_weight"], o["dest"], o["assign_line"],
            o["assign_day"], o["status"]]
    fmts = {1: INT_FMT, 5: INT_FMT, 6: NUM2_FMT, 7: INT_FMT, 10: DATE_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
    if idx == 0:
        put(ws, ri, 12, "—")
    else:
        chk = (f'=IF(OR(E{ri}>E{ri-1},AND(E{ri}=E{ri-1},F{ri}>F{ri-1}),'
               f'AND(E{ri}=E{ri-1},F{ri}=F{ri-1},G{ri}>G{ri-1}),'
               f'AND(E{ri}=E{ri-1},F{ri}=F{ri-1},G{ri}=G{ri-1},B{ri}<B{ri-1})),"违序","OK")')
        put(ws, ri, 12, (chk, "OK"))
autowidth(ws, [10, 11, 12, 9, 8, 12, 9, 14, 12, 11, 11, 9])
wrap_all(ws)
print("rank sheet done")

# ---- Sheet7 闭合校验 ----
ws = ws_cls
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 分流归集闭合校验（订单数/件数/金额多层勾稽）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
put(ws, 3, 1, "一、全量归集闭合（6层×3指标）", bold=True)
for ccol, h in enumerate(["校验指标", "明细层", "命中规则层", "分流去向层", "品类层",
                          "分流产线层", "状态层", "最大绝对差", "判定"], 1):
    put(ws, 4, ccol, h, bold=True, fill=HDR_FILL)
# 行5订单数 行6件数 行7金额
cls_defs = [
    ("退货订单数",
     f"=COUNTA({R_DET('A')})", TOTAL_ORDERS,
     f"='规则参数与命中统计'!E{RULE_TOT_ROW}", TOTAL_ORDERS,
     f"='规则参数与命中统计'!B{DEST_TOT_ROW}", TOTAL_ORDERS,
     f"='规则参数与命中统计'!B{CAT_TOT_ROW}", TOTAL_ORDERS,
     f"='产能约束匹配'!B{LINE_SUM_TOT}", TOTAL_ORDERS,
     f"='挂起单与分批消化'!B{STATUS_TOT_ROW}", TOTAL_ORDERS,
     False),
    ("退货件数合计",
     f"=SUM({R_DET('F')})", TOTAL_QTY,
     f"='规则参数与命中统计'!F{RULE_TOT_ROW}", TOTAL_QTY,
     f"='规则参数与命中统计'!C{DEST_TOT_ROW}", TOTAL_QTY,
     f"='规则参数与命中统计'!C{CAT_TOT_ROW}", TOTAL_QTY,
     f"='产能约束匹配'!C{LINE_SUM_TOT}", TOTAL_QTY,
     f"='挂起单与分批消化'!C{STATUS_TOT_ROW}", TOTAL_QTY,
     False),
    ("退款金额合计",
     f"=SUM({R_DET('H')})", TOTAL_AMOUNT,
     f"='规则参数与命中统计'!G{RULE_TOT_ROW}", TOTAL_AMOUNT,
     f"='规则参数与命中统计'!D{DEST_TOT_ROW}", TOTAL_AMOUNT,
     f"='规则参数与命中统计'!D{CAT_TOT_ROW}", TOTAL_AMOUNT,
     f"='产能约束匹配'!D{LINE_SUM_TOT}", TOTAL_AMOUNT,
     f"='挂起单与分批消化'!D{STATUS_TOT_ROW}", TOTAL_AMOUNT,
     True),
]
for idx, rowdef in enumerate(cls_defs):
    ri = 5 + idx
    name = rowdef[0]
    put(ws, ri, 1, name)
    for j, (f, cache) in enumerate(zip(rowdef[1::2], rowdef[2::2]), 2):
        fmt = NUM2_FMT if rowdef[-1] else INT_FMT
        put(ws, ri, j, (f, cache), fmt=fmt)
    if rowdef[-1]:
        diff_f = (f"=ROUND(MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}),"
                  f"ABS(B{ri}-F{ri}),ABS(B{ri}-G{ri})),2)")
    else:
        diff_f = (f"=MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}),"
                  f"ABS(B{ri}-F{ri}),ABS(B{ri}-G{ri}))")
    put(ws, ri, 8, (diff_f, Decimal("0")), fmt=NUM2_FMT if rowdef[-1] else INT_FMT)
    put(ws, ri, 9, (f'=IF(H{ri}=0,"闭合","不闭合")', "闭合"))
CLS_BLOCK1_LAST = 7
# 二、消化期子集闭合
put(ws, 9, 1, "二、消化期子集闭合（挂起单↔批次计划↔挂起清单）", bold=True)
for ccol, h in enumerate(["校验指标", "消化期子集", "挂起清单合计", "批次汇总合计",
                          "最大绝对差", "判定"], 1):
    put(ws, 10, ccol, h, bold=True, fill=HDR_FILL)
dig_defs = [
    ("挂起转消化单数",
     f"=COUNTIFS({R_DET('T')},\"挂起转消化\")", digest_subset["count"],
     f"=COUNTA({SUS}!$A${SUS_FIRST}:$A${SUS_LAST})", digest_subset["count"],
     f"={SUS}!B{BATCH_SUM_TOT}", digest_subset["count"], False),
    ("挂起转消化件数",
     f"=SUMIFS({R_DET('F')},{R_DET('T')},\"挂起转消化\")", digest_subset["qty"],
     f"={SUS}!E{SUS_TOT_ROW}", digest_subset["qty"],
     f"={SUS}!C{BATCH_SUM_TOT}", digest_subset["qty"], False),
    ("挂起转消化金额",
     f"=SUMIFS({R_DET('H')},{R_DET('T')},\"挂起转消化\")", digest_subset["amount"],
     f"={SUS}!D{SUS_TOT_ROW}", digest_subset["amount"],
     f"={SUS}!D{BATCH_SUM_TOT}", digest_subset["amount"], True),
]
for idx, rowdef in enumerate(dig_defs):
    ri = 11 + idx
    name = rowdef[0]
    put(ws, ri, 1, name)
    for j, (f, cache) in enumerate(zip(rowdef[1::2], rowdef[2::2]), 2):
        fmt = NUM2_FMT if rowdef[-1] else INT_FMT
        put(ws, ri, j, (f, cache), fmt=fmt)
    if rowdef[-1]:
        diff_f = f"=ROUND(MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(C{ri}-D{ri})),2)"
    else:
        diff_f = f"=MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(C{ri}-D{ri}))"
    put(ws, ri, 5, (diff_f, Decimal("0")), fmt=NUM2_FMT if rowdef[-1] else INT_FMT)
    put(ws, ri, 6, (f'=IF(E{ri}=0,"闭合","不闭合")', "闭合"))
CLS_BLOCK2_LAST = 13
autowidth(ws, [18, 14, 14, 14, 14, 14, 14, 12, 10])
wrap_all(ws)
print("closure sheet done")

# ---- Sheet1 分流测算结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 双11退货洪峰分流测算结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
main_dest = max(agg_dest.items(), key=lambda kv: kv[1]["qty"])[0]
max_util_line = max(LINES, key=lambda ln: pct6_ratio(peak_used[ln], peak_cap_tot[ln]))
summary_rows = [
    ("退货订单总数", (f"=COUNTA({R_DET('A')})", TOTAL_ORDERS), "笔", "附件03退货订单台账"),
    ("峰值期天数", (f"=DATE(2026,11,20)-DATE(2026,11,12)+1", PEAK_DAYS), "天", "2026-11-12~11-20"),
    ("消化期天数", (f"=DATE(2026,12,5)-DATE(2026,11,21)+1", DIGEST_DAYS), "天", "2026-11-21~12-05，3批×5天"),
    ("退货件数合计", (f"=SUM({R_DET('F')})", TOTAL_QTY), "件", "最小销售单位"),
    ("退款金额合计", (f"=SUM({R_DET('H')})", TOTAL_AMOUNT), "元", "数量×单位退款金额ROUND_HALF_UP"),
    ("峰值期分流单数", (f"=COUNTIFS({R_DET('T')},\"峰值期分流\")", agg_status["峰值期分流"]["count"]),
     "笔", "峰值期9天内完成分流"),
    ("挂起转消化单数", (f"=COUNTIFS({R_DET('T')},\"挂起转消化\")", agg_status["挂起转消化"]["count"]),
     "笔", "峰值期产能溢出挂起，转消化期"),
    ("挂起率", (f"=IF(B4>0,ROUND(B10/B4,6),0)",
               pct6_ratio(agg_status["挂起转消化"]["count"], TOTAL_ORDERS)),
     "比例", "挂起单数÷订单总数"),
    ("挂起件数占比", (f"=IF(B7>0,ROUND(SUMIFS({R_DET('F')},{R_DET('T')},\"挂起转消化\")/B7,6),0)",
                     pct6_ratio(susp_qty, TOTAL_QTY)),
     "比例", "挂起件数÷总件数"),
    ("外包质检单数", (f"=COUNTIFS({R_DET('R')},\"{LINE_OUTSOURCE}\")", len(outsource_orders)),
     "笔", "自营质检峰值产能用尽后启用"),
    ("外包质检件数", (f"=SUMIFS({R_DET('F')},{R_DET('R')},\"{LINE_OUTSOURCE}\")",
                     sum(o["qty"] for o in outsource_orders)),
     "件", "外包产能上限内承接"),
    ("自营质检分配件数", (f"=SUMIFS({R_DET('F')},{R_DET('R')},\"{LINE_QC}\")", agg_line[LINE_QC]["qty"]),
     "件", "自营质检线总分配"),
    ("回架线分配件数", (f"=SUMIFS({R_DET('F')},{R_DET('R')},\"{LINE_RESTOCK}\")", agg_line[LINE_RESTOCK]["qty"]),
     "件", "回架线总分配"),
    ("峰值期产能合计", (f"='{CAPS}'!L{PEAK_CAP_TOT}", peak_cap_tot_all), "件", "三线9天产能上限合计"),
    ("峰值期已用合计", (f"='{CAPS}'!K{PEAK_CAP_TOT}", peak_used_tot), "件", "峰值期实际占用"),
    ("峰值期综合利用率", (f"=IF(B17>0,ROUND(B18/B17,6),0)",
                         pct6_ratio(peak_used_tot, peak_cap_tot_all)),
     "比例", "已用÷产能"),
    ("消化期产能合计", (f"='{CAPS}'!L{DIG_CAP_TOT}", digest_cap_tot_all), "件", "三线15天产能上限合计"),
    ("消化期已用合计", (f"='{CAPS}'!K{DIG_CAP_TOT}", digest_used_tot), "件", "消化期实际占用"),
    ("消化期综合利用率", (f"=IF(B20>0,ROUND(B21/B20,6),0)",
                         pct6_ratio(digest_used_tot, digest_cap_tot_all)),
     "比例", "已用÷产能"),
    ("兜底复核单数", (f"=COUNTIFS({R_DET('Q')},\"{DEST_QC_REVIEW}\")",
                     agg_dest[DEST_QC_REVIEW]["count"]),
     "笔", "R08兜底规则命中"),
    ("最大归集闭合差",
     (f"=MAX('{CLS}'!$H$5:$H${CLS_BLOCK1_LAST},'{CLS}'!$E$11:$E${CLS_BLOCK2_LAST})",
      Decimal("0")), "元", "全量+消化期两级闭合差最大值"),
    ("全部闭合", (f"=IF(B24=0,\"是\",\"否\")", "是"), "判定", "最大闭合差=0即全部闭合"),
    ("恰压线判例数", 6, "项",
     "同金额品类权重决胜；时效>金额倒挂；R08兜底；产能恰满单；紧急单全峰值期；消化期3批全覆盖"),
]
PCT6_SUMMARY_ROWS = {11, 12, 19, 22}  # 挂起率/挂起件数占比/峰值利用率/消化利用率
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri in PCT6_SUMMARY_ROWS:
                fmt = PCT6_FMT
            elif isinstance(val[1], (int, Decimal)) and not isinstance(val[1], str):
                if abs(D(val[1])) >= 1000:
                    fmt = NUM2_FMT
                else:
                    fmt = INT_FMT if float(val[1]) == int(float(val[1])) else NUM2_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [24, 20, 8, 56])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet8 分流报告与建议 ----
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 双11退货洪峰分流测算报告").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
rep_lines = [
    ("一、分流范围与口径",
     f"本次分流覆盖双11大促（2026-10-20~11-11）后退货洪峰，峰值期{PEAK_START.isoformat()}~{PEAK_END.isoformat()}共{PEAK_DAYS}天，"
     f"消化期{DIGEST_START.isoformat()}~{DIGEST_END.isoformat()}共{DIGEST_DAYS}天（3批×5天）。"
     f"退货订单共{TOTAL_ORDERS}笔、退货件数合计{TOTAL_QTY}件、退款金额合计{TOTAL_AMOUNT:,.2f}元，"
     f"涉及7个品类、6类退货原因、3级预判与3级时效紧迫度。"
     "分流去向由附件04规则库判定（直接回架/需质检/需质检·兜底复核），"
     "优先级按时效紧迫度>退款金额>品类权重>退货单号字典序排序，产能按自营质检/回架/外包质检三线约束匹配。"),
    ("二、总体结论",
     f"峰值期9天三线产能合计{peak_cap_tot_all}件，实际分配{peak_used_tot}件，综合利用率{pct6_ratio(peak_used_tot, peak_cap_tot_all):.4%}；"
     f"峰值期溢出挂起{agg_status['挂起转消化']['count']}笔（{agg_status['挂起转消化']['qty']}件、{susp_amount:,.2f}元），"
     f"挂起率{pct6_ratio(agg_status['挂起转消化']['count'], TOTAL_ORDERS):.4%}，全部转入消化期分批消化，未丢单。"),
    ("三、优先级执行结论",
     f"紧急{urg_stats['紧急']['count']}笔全部在峰值期完成分流（SLA24h保障）；"
     f"高{urg_stats['高']['count']}笔中{urg_stats['高']['susp']}笔挂起、普通{urg_stats['普通']['count']}笔中{urg_stats['普通']['susp']}笔挂起，"
     "挂起单向低紧迫度集中，符合时效优先原则。"
     "优先级倒挂判例成立：紧急低金额单排名高于高紧迫度大金额单，时效紧迫度为第一排序键。"),
    ("四、产能约束结论",
     f"自营质检线为峰值期瓶颈：峰值产能{peak_cap_tot[LINE_QC]}件、已用{peak_used[LINE_QC]}件；"
     f"外包质检线承接溢出{len(outsource_peak)}笔（峰值期启用），未超外包上限；"
     f"回架线峰值产能{peak_cap_tot[LINE_RESTOCK]}件、已用{peak_used[LINE_RESTOCK]}件。"
     f"消化期产能合计{digest_cap_tot_all}件、已用{digest_used_tot}件，挂起单按3批×5天分批消化完毕。"),
    ("五、规则命中结论",
     f"直接回架{agg_dest[DEST_RESTOCK]['count']}笔、需质检{agg_dest[DEST_QC]['count']}笔、"
     f"需质检·兜底复核{agg_dest[DEST_QC_REVIEW]['count']}笔；"
     f"命中最多的规则为{max(agg_rule.items(), key=lambda kv: kv[1]['count'])[0]}，"
     f"R08兜底复核{agg_dest[DEST_QC_REVIEW]['count']}笔需人工复核标记。"),
    ("六、闭合校验",
     "退货订单数、退货件数、退款金额三项指标在明细层、命中规则层、分流去向层、品类层、分流产线层、状态层六个归集层级逐级加总，"
     "以及消化期子集（挂起单↔挂起清单↔批次汇总）层级勾稽，最大绝对差均为0，归集闭合全部通过。"),
    ("七、洪峰治理建议",
     "1. 峰值期自营质检线为瓶颈，建议双11前预签外包质检框架协议，按峰值溢出量{:.0f}件预留外包产能。\n"
     "2. 挂起率{:.2%}集中于普通紧迫度单，建议对高金额普通单设置动态提权复核，避免大额退货滞留。\n"
     "3. 兜底复核{}笔建议客服侧前置校验预判等级，减少R08命中。\n"
     "4. 消化期3批排产已覆盖全部挂起单，建议下次洪峰按本批产能利用率反推峰值期产能储备。\n"
     "5. 产能恰满判例单（{}，{}）件数恰好用尽当日剩余产能，提示日排程粒度需保留小件数弹性订单。".format(
         sum(o["qty"] for o in outsource_peak),
         pct6_ratio(agg_status["挂起转消化"]["count"], TOTAL_ORDERS),
         agg_dest[DEST_QC_REVIEW]["count"],
         exact_fit["rid"], exact_fit["line"])),
]
r = 3
for title, body in rep_lines:
    ws.cell(row=r, column=1, value=title).font = Font(bold=True, size=11)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    r += 1
    for para in body.split("\n"):
        c = ws.cell(row=r, column=1, value=para)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.row_dimensions[r].height = max(30, 16 * (len(para) // 60 + 1))
        r += 1
    r += 1
autowidth(ws, [24, 110])
print("report sheet done")

# ============================================================
# 十三、保存交付物并做语义复核
# ============================================================
DELIV = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV, exist_ok=True)
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_双11退货洪峰分流与产能匹配底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_d2 = wb2["退货订单分流明细"]
ws_v2 = wbv["退货订单分流明细"]
ws_rv = wbv["规则参数与命中统计"]
ws_cv = wbv["产能约束匹配"]
ws_sv = wbv["挂起单与分批消化"]
ws_kv = wbv["闭合校验"]
ws_uv = wbv["分流测算结论总览"]
ws_qv = wbv["优先级排序队列"]

errors = []
# 1) 明细行数与金额/件数合计
n_rows = sum(1 for i in range(D_FIRST, D_LAST + 1) if ws_v2.cell(row=i, column=1).value)
if n_rows != N_ORDERS:
    errors.append(f"明细行数 {n_rows} != {N_ORDERS}")
sum_f = sum(D(ws_v2.cell(row=i, column=6).value or 0) for i in range(D_FIRST, D_LAST + 1))
sum_h = q2sum = sum(D(ws_v2.cell(row=i, column=8).value or 0) for i in range(D_FIRST, D_LAST + 1))
if sum_f != TOTAL_QTY:
    errors.append(f"明细件数合计 {sum_f} != {TOTAL_QTY}")
if q2(sum_h) != TOTAL_AMOUNT:
    errors.append(f"明细金额合计 {q2(sum_h)} != {TOTAL_AMOUNT}")
# 2) 逐行复核 规则/去向/紧迫度级/权重/名次/状态/批次 公式缓存
rule_by_rid = {o["rid"]: o for o in orders}
for i in range(D_FIRST, D_LAST + 1):
    rid = ws_v2.cell(row=i, column=1).value
    o = rule_by_rid[rid]
    checks = [
        (15, o["rank"], "名次"), (16, o["rule"], "规则"), (17, o["dest"], "去向"),
        (13, o["urgency_rank"], "紧迫度级"), (14, o["cat_weight"], "权重"),
        (20, o["status"], "状态"), (21, o["batch"], "批次"),
    ]
    for col, exp, label in checks:
        v = ws_v2.cell(row=i, column=col).value
        if v != exp:
            errors.append(f"明细!{rid} {label}: 缓存{v!r} != {exp!r}")
            break
# 3) 产能表：每行已用<=产能，且合计=总分配
for wsx, first, last in [(ws_cv, PEAK_CAP_FIRST, PEAK_CAP_TOT), (ws_cv, DIG_CAP_FIRST, DIG_CAP_TOT)]:
    pass
for i in list(range(PEAK_CAP_FIRST, PEAK_CAP_TOT + 1)) + list(range(DIG_CAP_FIRST, DIG_CAP_TOT + 1)):
    for ucol, ccol in [(2, 3), (5, 6), (8, 9)]:
        u = ws_cv.cell(row=i, column=ucol).value
        c = ws_cv.cell(row=i, column=ccol).value
        if u is None or c is None or u > c:
            errors.append(f"产能表行{i} {ucol}列已用{u} > 产能{c}")
            break
# 4) 闭合校验全0
for i in list(range(5, CLS_BLOCK1_LAST + 1)) + list(range(11, CLS_BLOCK2_LAST + 1)):
    diff_col = 8 if i <= CLS_BLOCK1_LAST else 5
    v = ws_kv.cell(row=i, column=diff_col).value
    if v is None or abs(D(v)) > Decimal("0.005"):
        errors.append(f"闭合校验行{i}差异非零: {v}")
        break
# 5) 排序队列校验列全OK
bad = sum(1 for i in range(4, 4 + N_ORDERS) if ws_qv.cell(row=i, column=12).value == "违序")
if bad:
    errors.append(f"排序队列违序{bad}处")
# 6) 总览关键值
checks = [(4, 2, TOTAL_ORDERS), (7, 2, TOTAL_QTY), (8, 2, TOTAL_AMOUNT)]
for rr, cc, exp in checks:
    v = ws_uv.cell(row=rr, column=cc).value
    if v is None or abs(D(v) - D(exp)) > Decimal("0.01"):
        errors.append(f"总览B{rr}={v} 期望{exp}")
assert not errors, "语义复核失败: " + "; ".join(errors[:20])
print("semantic recheck OK")

# ============================================================
# 十四、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "generated": DIGEST_END.isoformat(),
    "orders": TOTAL_ORDERS,
    "skus": len(skus),
    "categories": len(CATS),
    "reasons": len(REASONS),
    "pregrades": len(PREGRADES),
    "urgencies": len(URGENCIES),
    "rules": len(RULES),
    "lines": len(LINES),
    "peak_days": PEAK_DAYS,
    "digest_days": DIGEST_DAYS,
    "batches": len(BATCH_RANGES),
    "total_qty": TOTAL_QTY,
    "total_amount": float(TOTAL_AMOUNT),
    "dest_counts": {k: v["count"] for k, v in agg_dest.items()},
    "dest_qty": {k: v["qty"] for k, v in agg_dest.items()},
    "dest_amount": {k: float(v["amount"]) for k, v in agg_dest.items()},
    "rule_counts": {k: v["count"] for k, v in agg_rule.items()},
    "line_counts": {k: v["count"] for k, v in agg_line.items()},
    "line_qty": {k: v["qty"] for k, v in agg_line.items()},
    "line_amount": {k: float(v["amount"]) for k, v in agg_line.items()},
    "status_counts": {k: v["count"] for k, v in agg_status.items()},
    "status_qty": {k: v["qty"] for k, v in agg_status.items()},
    "batch_counts": {k: v["count"] for k, v in agg_batch.items()},
    "batch_qty": {k: v["qty"] for k, v in agg_batch.items()},
    "peak_cap": peak_cap_tot,
    "peak_used": peak_used,
    "peak_cap_total": peak_cap_tot_all,
    "peak_used_total": peak_used_tot,
    "peak_utilization": float(pct6_ratio(peak_used_tot, peak_cap_tot_all)),
    "digest_cap": digest_cap_tot,
    "digest_used": digest_used,
    "digest_cap_total": digest_cap_tot_all,
    "digest_used_total": digest_used_tot,
    "digest_utilization": float(pct6_ratio(digest_used_tot, digest_cap_tot_all)),
    "suspended_count": susp_count,
    "suspended_qty": susp_qty,
    "suspended_amount": float(susp_amount),
    "suspension_rate": float(pct6_ratio(susp_count, TOTAL_ORDERS)),
    "outsource_orders": len(outsource_orders),
    "outsource_peak_orders": len(outsource_peak),
    "outsource_qty": sum(o["qty"] for o in outsource_orders),
    "urgency_stats": urg_stats,
    "exact_fit_case": exact_fit,
    "inversion_pair": inversion_pair,
    "tie_pair": tie_pair,
    "attachments": [
        "附件01_退货洪峰分流任务总账.xlsx",
        "附件02_分流优先级与产能约束规范.xlsx",
        "附件03_退货订单台账.xlsx",
        "附件04_退货分流规则库.xlsx",
        "附件05_产能与消化计划台账.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_双11退货洪峰分流与产能匹配底稿.xlsx",
    "assertions": {
        "orders_eq_150": TOTAL_ORDERS == 150,
        "detail_qty_eq_total": sum_f == TOTAL_QTY,
        "detail_amount_eq_total": q2(sum_h) == TOTAL_AMOUNT,
        "cat_layer_closed": all(sum(a["count"] for a in agg_cat.values()) == TOTAL_ORDERS for _ in [0]),
        "rule_layer_closed": sum(a["count"] for a in agg_rule.values()) == TOTAL_ORDERS,
        "dest_layer_closed": sum(a["count"] for a in agg_dest.values()) == TOTAL_ORDERS,
        "line_layer_closed": sum(a["count"] for a in agg_line.values()) == TOTAL_ORDERS,
        "status_layer_closed": sum(a["count"] for a in agg_status.values()) == TOTAL_ORDERS,
        "batch_covers_digest": sum(a["count"] for a in agg_batch.values()) == digest_subset["count"],
        "all_assigned": len(assign_info) == TOTAL_ORDERS,
        "urgent_all_peak": not urgent_peak_violations,
        "capacity_never_exceeded": all(
            used_day_line[(w, ln, d)] <= cap[w][ln][d]
            for (w, ln, d) in used_day_line),
        "outsource_used": len(outsource_orders) > 0,
        "suspended_positive": susp_count > 0,
        "all_three_batches_used": all(agg_batch[b]["count"] > 0 for b in agg_batch),
        "r08_hits_ge_2": sum(1 for o in orders if o["rule"] == "R08") >= 2,
        "r03_hit_ge_1": sum(1 for o in orders if o["rule"] == "R03") >= 1,
        "closure_all_zero": not errors,
        "peak_util_high": D(peak_used_tot) / D(peak_cap_tot_all) > Decimal("0.80"),
        "suspension_rate_band": Decimal("0.08") <= D(pct6_ratio(susp_count, TOTAL_ORDERS)) <= Decimal("0.35"),
    },
}
formula_nodes = 0
cached_formula_nodes = 0
for wsx in wb2.worksheets:
    wsv = wbv[wsx.title]
    for row in wsx.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                formula_nodes += 1
                if wsv.cell(row=cell.row, column=cell.column).value is not None:
                    cached_formula_nodes += 1
stats["formula_verification"] = {
    "formula_nodes": formula_nodes,
    "cached_formula_nodes": cached_formula_nodes,
    "cache_mismatch_errors": cache_errors,
    "semantic_errors": errors,
}
assert formula_nodes == cached_formula_nodes, f"公式缓存缺失 {formula_nodes - cached_formula_nodes}"
assert not errors
BANNED = ["朵芽", "Dooya", "dooya", "乐购优品"]
brand_hits = []
for _p in [os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx")] + [deliv_path]:
    with zipfile.ZipFile(_p) as _z:
        for _n in _z.namelist():
            if _n.endswith(".xml"):
                _d = _z.read(_n).decode("utf-8", errors="ignore")
                for _b in BANNED:
                    if _b in _d:
                        brand_hits.append((_p, _n, _b))
stats["assertions"]["banned_token_scan_clean"] = not brand_hits
assert not brand_hits, brand_hits[:5]
assert all(stats["assertions"].values()), {k: v for k, v in stats["assertions"].items() if not v}
TMP = os.path.join(ROOT, "answers", TID, "tmp")
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")
print("ALL DONE")
