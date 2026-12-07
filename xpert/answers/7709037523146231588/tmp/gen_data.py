#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037523146231588 销售与运营计划工作流 > 提交供需方案审批（P2，meta_hit=false）
场景：棉朵BloomBaby 2026年Q3（2026-07/08/09）分月供需平衡方案审批提交，
      覆盖供需平衡方案要件核验（需求/供给/缺口/建议四段16要素，必备/选备分级）、
      审批层级路由（前置门禁→金额分级→风险升级→封顶）、材料完整性检查、
      提交清单输出与退回补正判定。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037523146231588"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PLAN_CODE = "SP-2026Q3-SD-001"
PERIOD_MONTHS = ["2026-07", "2026-08", "2026-09"]
MONTH_LABEL = {"2026-07": "2026年7月", "2026-08": "2026年8月", "2026-09": "2026年9月"}
SUBMIT_DATE = date(2026, 6, 25)
EFFECT_DATE = date(2026, 7, 1)
FIX_DEADLINE = date(2026, 6, 30)
APPROVE_TARGET = date(2026, 7, 5)

# 审批路由阈值（金额=需求预测金额合计，元）
AMT_L2_MAX = Decimal("8000000")     # <=800万 -> L2 商品中心负责人审批
AMT_L3_MAX = Decimal("14000000")    # (800万,1400万] -> L3 联合审批会；>1400万 -> L4
SEVERE_MIN = 3                      # 严重缺口SKU数>=3 提升一级
NEWITEM_MIN = 2                     # 新增产能/新供应商SKU数>=2 提升一级
MAX_LEVEL = 4                       # 封顶 L4

# 缺口分级阈值（缺口率=缺口量/需求量，恰压线按低档）
RATE_SEVERE = Decimal("0.20")       # >20% 严重缺口
RATE_MODERATE = Decimal("0.10")     # (10%,20%] 中等缺口
# (0,10%] 轻微缺口；<=0 无缺口（供给结余）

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
RATIO6_FMT = "0.000000"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def ratio6(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


def excel_serial(d):
    return (d - date(1899, 12, 30)).days


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    """写单元格；val=(公式, 缓存值) 时记录 OOXML 缓存。"""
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
    """按固定版式写表。返回 (header_row, first_data_row, last_data_row)。"""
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
    """保存 xlsx，并把公式计算结果写入 OOXML cached value。"""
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
    """回读公式与缓存值，要求零误差。"""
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
# 二、SKU 主数据与需求预测生成（12 SKU × 3 个月 = 36 行）
# ============================================================
# code, 名称, 品类编码, 品类名, 需求单价(元/件), 供给单价(元/件), (7月,8月,9月)需求预测量
SKUS = [
    ("BB-DR-001", "纸尿裤日用型NB-S码组合装", "DIAPER", "纸尿裤与湿巾",
     Decimal("129.00"), Decimal("78.00"), (4800, 5600, 4600)),
    ("BB-DR-002", "纸尿裤日用型M-L码组合装", "DIAPER", "纸尿裤与湿巾",
     Decimal("139.00"), Decimal("84.00"), (4500, 5200, 4300)),
    ("BB-DR-003", "纸尿裤夜用型M-L码", "DIAPER", "纸尿裤与湿巾",
     Decimal("149.00"), Decimal("92.00"), (2600, 3000, 2400)),
    ("BB-FD-001", "婴儿奶瓶宽口径300ml", "FEED", "喂养用品",
     Decimal("89.00"), Decimal("52.00"), (3200, 3700, 3100)),
    ("BB-FD-002", "婴儿辅食碗吸盘套装", "FEED", "喂养用品",
     Decimal("69.00"), Decimal("38.00"), (1900, 2200, 1900)),
    ("BB-FD-003", "婴儿水杯学饮杯380ml", "FEED", "喂养用品",
     Decimal("59.00"), Decimal("34.00"), (2500, 2900, 2100)),
    ("BB-SL-001", "婴儿连体睡袋薄款", "SLEEP", "寝居用品",
     Decimal("199.00"), Decimal("118.00"), (1600, 1850, 1550)),
    ("BB-SL-002", "婴儿纯棉安抚巾5条装", "SLEEP", "寝居用品",
     Decimal("79.00"), Decimal("45.00"), (3000, 3400, 2600)),
    ("BB-AP-001", "婴儿纯棉连体衣3件套", "APPAREL", "棉品服饰",
     Decimal("159.00"), Decimal("92.00"), (1900, 2200, 1800)),
    ("BB-AP-002", "婴儿纱布口水巾10条装", "APPAREL", "棉品服饰",
     Decimal("49.00"), Decimal("28.00"), (3600, 4200, 3400)),
    ("BB-TY-001", "益智积木套装48粒", "TOY", "益智玩具",
     Decimal("179.00"), Decimal("105.00"), (1400, 1600, 1300)),
    ("BB-MT-001", "孕妇托腹裤孕晚期", "MATER", "孕产用品",
     Decimal("219.00"), Decimal("128.00"), (1200, 1350, 1050)),
]
SKU_BY_CODE = {s[0]: s for s in SKUS}
SKU_CODES = [s[0] for s in SKUS]
CATS = []
for s in SKUS:
    if s[2] not in [c[0] for c in CATS]:
        CATS.append((s[2], s[3]))
N_SKUS = len(SKUS)
N_MONTHS = len(PERIOD_MONTHS)
N_DETAIL = N_SKUS * N_MONTHS
assert N_SKUS == 12 and N_MONTHS == 3 and N_DETAIL == 36

# SKU 级缺口计划：目标缺口量（件）= 需求合计 - 供给合计；缺口率=缺口量/需求量
# 分级：>20% 严重；(10%,20%] 中等；(0,10%] 轻微；<=0 无缺口（结余）
# BB-FD-001 缺口率恰=0.200000 压线判中等缺口
GAP_QTY = {
    "BB-DR-001": 900,    # 900/15000=0.060  轻微
    "BB-DR-002": 2100,   # 2100/14000=0.150 中等
    "BB-DR-003": 2240,   # 2240/8000=0.280  严重
    "BB-FD-001": 2000,   # 2000/10000=0.200 中等（恰压线）
    "BB-FD-002": 180,    # 180/6000=0.030   轻微
    "BB-FD-003": -600,   # -600/7500=-0.080 无缺口（结余）
    "BB-SL-001": 1250,   # 1250/5000=0.250 严重
    "BB-SL-002": 810,    # 810/9000=0.090   轻微
    "BB-AP-001": 708,    # 708/5900=0.120   中等
    "BB-AP-002": -448,   # -448/11200=-0.040 无缺口（结余）
    "BB-TY-001": 1419,   # 1419/4300=0.330 严重
    "BB-MT-001": 792,    # 792/3600=0.220  严重
}
assert set(GAP_QTY) == set(SKU_CODES)

# SKU 供给属性：是否涉及新增产能 / 新供应商（审批风险升级判据）
SKU_NEW_CAP = {"BB-MT-001": True}                      # 新产线投产
SKU_NEW_SUP = {"BB-TY-001": True, "BB-MT-001": False, "BB-DR-003": True}
SKU_NEW_SUP = {k: v for k, v in SKU_NEW_SUP.items() if v}
NEW_ITEM_SKUS = sorted(set(SKU_NEW_CAP) | set(SKU_NEW_SUP))
assert len(NEW_ITEM_SKUS) == 3

# 期初库存结转（仅 7 月，件）；其余 SKU 结转=0
BEGIN_INV = {
    "BB-DR-001": 700, "BB-DR-002": 600, "BB-FD-001": 450,
    "BB-FD-003": 500, "BB-SL-002": 550, "BB-AP-002": 650,
}
# 自产供给占比（剩余供给量口径），外协固定 30%，采购=余额
OWN_RATIO = {
    "BB-DR-001": 0.58, "BB-DR-002": 0.60, "BB-DR-003": 0.52,
    "BB-FD-001": 0.55, "BB-FD-002": 0.62, "BB-FD-003": 0.48,
    "BB-SL-001": 0.50, "BB-SL-002": 0.57,
    "BB-AP-001": 0.54, "BB-AP-002": 0.46,
    "BB-TY-001": 0.42, "BB-MT-001": 0.38,
}
OUT_RATIO = Decimal("0.30")
# 月度产能上限（件/月）：自产 / 外协（附件04口径）
CAP_OWN = {"2026-07": 20000, "2026-08": 21000, "2026-09": 19000}
CAP_OUT = {"2026-07": 15000, "2026-08": 15000, "2026-09": 14000}


def split_int(total, weights):
    """整数 total 按 weights 最大余数法拆分，返回和为 total 的整数列表。"""
    total = int(total)
    wsum = sum(weights)
    raw = [total * w / wsum for w in weights]
    floors = [int(x) for x in raw]
    rem = total - sum(floors)
    order = sorted(range(len(weights)), key=lambda i: raw[i] - floors[i], reverse=True)
    out = floors[:]
    for i in order[:rem]:
        out[i] += 1
    assert sum(out) == total and all(x >= 0 for x in out)
    return out


def split_cents(total_amount, weights):
    """金额（Decimal，2dp）按权重拆成分后最大余数法分配，返回 Decimal 列表。"""
    cents = int(q2(total_amount) * 100)
    parts = split_int(cents, weights)
    return [Decimal(p) / Decimal(100) for p in parts]


# ============================================================
# 三、需求台账：SKU×月 需求量/单价/金额（36 行）
demand_rows = []
for s in SKUS:
    code, name, cat, cat_name, p_d, p_s, (q_jul, q_aug, q_sep) = s
    for mi, (month, qty) in enumerate(zip(PERIOD_MONTHS, (q_jul, q_aug, q_sep))):
        demand_rows.append(dict(
            sku=code, name=name, cat=cat, cat_name=cat_name, month=month,
            qty=qty, price_d=p_d, price_s=p_s,
            amt=q2(Decimal(qty) * p_d),
        ))
assert len(demand_rows) == N_DETAIL

SKU_DEMAND_QTY = {c: sum(r["qty"] for r in demand_rows if r["sku"] == c) for c in SKU_CODES}
SKU_DEMAND_AMT = {c: q2(sum(r["amt"] for r in demand_rows if r["sku"] == c)) for c in SKU_CODES}
MONTH_DEMAND_QTY = {m: sum(r["qty"] for r in demand_rows if r["month"] == m) for m in PERIOD_MONTHS}
MONTH_DEMAND_AMT = {m: q2(sum(r["amt"] for r in demand_rows if r["month"] == m)) for m in PERIOD_MONTHS}
TOTAL_DEMAND_QTY = sum(r["qty"] for r in demand_rows)
TOTAL_DEMAND_AMT = q2(sum(r["amt"] for r in demand_rows))
assert TOTAL_DEMAND_QTY == 99500, TOTAL_DEMAND_QTY
assert TOTAL_DEMAND_AMT == Decimal("11570500.00"), TOTAL_DEMAND_AMT
assert q2(sum(MONTH_DEMAND_AMT.values())) == TOTAL_DEMAND_AMT
assert sum(MONTH_DEMAND_QTY.values()) == TOTAL_DEMAND_QTY
for c in SKU_CODES:
    assert SKU_DEMAND_QTY[c] - GAP_QTY[c] > 0  # 供给量为正
    assert SKU_DEMAND_QTY[c] > 0
print("demand: qty", TOTAL_DEMAND_QTY, "amt", TOTAL_DEMAND_AMT,
      "| months:", MONTH_DEMAND_AMT)

# ============================================================
# 四、供给台账：SKU×月 自产/外协/采购/期初结转（36 行）
supply_rows = []
for s in SKUS:
    code = s[0]
    d_qtys = [r["qty"] for r in demand_rows if r["sku"] == code]
    s_total = SKU_DEMAND_QTY[code] - GAP_QTY[code]
    s_months = split_int(s_total, d_qtys)   # 供给按需求月度权重分摊
    assert sum(s_months) == s_total
    for mi, (month, sqty) in enumerate(zip(PERIOD_MONTHS, s_months)):
        carry = BEGIN_INV.get(code, 0) if mi == 0 else 0
        assert carry < sqty, (code, month, carry, sqty)
        rem = sqty - carry
        own = int(rem * OWN_RATIO[code])
        out = int(rem * float(OUT_RATIO))
        purch = rem - own - out
        assert purch >= 0, (code, month, own, out, purch)
        supply_rows.append(dict(
            sku=code, name=s[1], cat=s[2], cat_name=s[3], month=month,
            own=own, out=out, purch=purch, carry=carry, qty=sqty,
            price_s=s[4], amt=q2(Decimal(sqty) * s[4]),
        ))
assert len(supply_rows) == N_DETAIL
# 供给行与需求行一一对应（同序）
for i, (dr, sr) in enumerate(zip(demand_rows, supply_rows)):
    assert dr["sku"] == sr["sku"] and dr["month"] == sr["month"]

SKU_SUPPLY_QTY = {c: sum(r["qty"] for r in supply_rows if r["sku"] == c) for c in SKU_CODES}
SKU_SUPPLY_AMT = {c: q2(sum(r["amt"] for r in supply_rows if r["sku"] == c)) for c in SKU_CODES}
MONTH_SUPPLY_QTY = {m: sum(r["qty"] for r in supply_rows if r["month"] == m) for m in PERIOD_MONTHS}
MONTH_SUPPLY_AMT = {m: q2(sum(r["amt"] for r in supply_rows if r["month"] == m)) for m in PERIOD_MONTHS}
TOTAL_SUPPLY_QTY = sum(r["qty"] for r in supply_rows)
TOTAL_SUPPLY_AMT = q2(sum(r["amt"] for r in supply_rows))
assert TOTAL_SUPPLY_QTY == TOTAL_DEMAND_QTY - sum(GAP_QTY.values())
for c in SKU_CODES:
    assert SKU_SUPPLY_QTY[c] == SKU_DEMAND_QTY[c] - GAP_QTY[c]
    rate = D(GAP_QTY[c]) / D(SKU_DEMAND_QTY[c])
    print(f"  {c}: D={SKU_DEMAND_QTY[c]} S={SKU_SUPPLY_QTY[c]} "
          f"gap={GAP_QTY[c]} rate={rate} amt_d={SKU_DEMAND_AMT[c]}")
print("supply: qty", TOTAL_SUPPLY_QTY, "amt", TOTAL_SUPPLY_AMT)
print("total gap qty:", TOTAL_DEMAND_QTY - TOTAL_SUPPLY_QTY,
      "| coverage:", ratio6(TOTAL_SUPPLY_QTY, TOTAL_DEMAND_QTY))

# 月度渠道供给量与产能上限核验
CH_OWN_M = {m: sum(r["own"] for r in supply_rows if r["month"] == m) for m in PERIOD_MONTHS}
CH_OUT_M = {m: sum(r["out"] for r in supply_rows if r["month"] == m) for m in PERIOD_MONTHS}
CH_PUR_M = {m: sum(r["purch"] for r in supply_rows if r["month"] == m) for m in PERIOD_MONTHS}
CH_CARRY_M = {m: sum(r["carry"] for r in supply_rows if r["month"] == m) for m in PERIOD_MONTHS}
for m in PERIOD_MONTHS:
    assert CH_OWN_M[m] <= CAP_OWN[m], (m, CH_OWN_M[m], CAP_OWN[m])
    assert CH_OUT_M[m] <= CAP_OUT[m], (m, CH_OUT_M[m], CAP_OUT[m])
    assert CH_OWN_M[m] + CH_OUT_M[m] + CH_PUR_M[m] + CH_CARRY_M[m] == MONTH_SUPPLY_QTY[m]
print("monthly channels own/out/purch/carry:",
      {m: (CH_OWN_M[m], CH_OUT_M[m], CH_PUR_M[m], CH_CARRY_M[m]) for m in PERIOD_MONTHS})

# ============================================================
# 五、SKU 级缺口分级、覆盖率与金额（实算）
def gap_verdict(rate):
    """rate 为 Decimal 缺口率；恰压线按低档。"""
    if rate > RATE_SEVERE:
        return "严重缺口"
    if rate > RATE_MODERATE:
        return "中等缺口"
    if rate > 0:
        return "轻微缺口"
    return "无缺口"


SKU_GAP = {}
for c in SKU_CODES:
    g_qty = SKU_DEMAND_QTY[c] - SKU_SUPPLY_QTY[c]
    assert g_qty == GAP_QTY[c]
    rate = q6(D(g_qty) / D(SKU_DEMAND_QTY[c]))
    gap_amt = q2(D(g_qty) * SKU_BY_CODE[c][4])
    cov = q6(D(SKU_SUPPLY_QTY[c]) / D(SKU_DEMAND_QTY[c]))
    SKU_GAP[c] = dict(
        gap_qty=g_qty, gap_rate=rate, coverage=cov, gap_amt=gap_amt,
        verdict=gap_verdict(D(rate)),
        new_cap=c in SKU_NEW_CAP, new_sup=c in SKU_NEW_SUP,
        new_item=c in NEW_ITEM_SKUS,
    )
TIER_COUNT = defaultdict(int)
for c in SKU_CODES:
    TIER_COUNT[SKU_GAP[c]["verdict"]] += 1
print("tier counts:", dict(TIER_COUNT))
assert TIER_COUNT["严重缺口"] == 4 and TIER_COUNT["中等缺口"] == 3
assert TIER_COUNT["轻微缺口"] == 3 and TIER_COUNT["无缺口"] == 2
assert SKU_GAP["BB-FD-001"]["gap_rate"] == Decimal("0.200000")
assert SKU_GAP["BB-FD-001"]["verdict"] == "中等缺口"
SEVERE_SKUS = [c for c in SKU_CODES if SKU_GAP[c]["verdict"] == "严重缺口"]
assert len(SEVERE_SKUS) == 4 >= SEVERE_MIN
assert len(NEW_ITEM_SKUS) == 3 >= NEWITEM_MIN
TOTAL_GAP_QTY = sum(SKU_GAP[c]["gap_qty"] for c in SKU_CODES)
TOTAL_GAP_AMT = q2(sum(SKU_GAP[c]["gap_amt"] for c in SKU_CODES))
OVERALL_COV = q6(D(TOTAL_SUPPLY_QTY) / D(TOTAL_DEMAND_QTY))
OVERALL_GAP_RATE = q6(D(TOTAL_GAP_QTY) / D(TOTAL_DEMAND_QTY))
print("severe:", SEVERE_SKUS, "| new items:", NEW_ITEM_SKUS)
print("total gap amt:", TOTAL_GAP_AMT, "| overall cov:", OVERALL_COV,
      "| overall gap rate:", OVERALL_GAP_RATE)

# ============================================================
# 六、渠道需求结构（4 渠道 × 3 月，金额口径，合计=SKU月度需求金额）
CHANNELS = ["线下门店", "平台电商", "内容电商", "私域批发"]
CH_WEIGHT = {
    "2026-07": [Decimal("0.40"), Decimal("0.30"), Decimal("0.17"), Decimal("0.13")],
    "2026-08": [Decimal("0.38"), Decimal("0.31"), Decimal("0.19"), Decimal("0.12")],
    "2026-09": [Decimal("0.41"), Decimal("0.29"), Decimal("0.16"), Decimal("0.14")],
}
channel_rows = []   # dict(channel, month, amt)
for m in PERIOD_MONTHS:
    parts = split_cents(MONTH_DEMAND_AMT[m], CH_WEIGHT[m])
    for ch, amt in zip(CHANNELS, parts):
        channel_rows.append(dict(channel=ch, month=m, amt=amt))
for m in PERIOD_MONTHS:
    assert q2(sum(r["amt"] for r in channel_rows if r["month"] == m)) == MONTH_DEMAND_AMT[m]
assert q2(sum(r["amt"] for r in channel_rows)) == TOTAL_DEMAND_AMT
CH_TOTAL = {ch: q2(sum(r["amt"] for r in channel_rows if r["channel"] == ch)) for ch in CHANNELS}
print("channel totals:", CH_TOTAL)

# ============================================================
# 七、要件自查登记与材料提交登记（输入事实，结果由核验得出）
# ============================================================
# (编码, 所属段, 要件名称, 级别, 验收口径, 自查状态, 自查说明)
ELEMENTS = [
    ("REQ-D1", "需求段", "需求总量预测", "必备",
     "分SKU分月需求预测量与需求金额齐全，覆盖全部计划SKU与全部计划月份",
     "已提交", "已随需求预测底表提交"),
    ("REQ-D2", "需求段", "分渠道需求结构", "必备",
     "线下门店/平台电商/内容电商/私域批发四渠道需求金额按月拆分且合计勾稽",
     "已提交", "渠道结构表已编制"),
    ("REQ-D3", "需求段", "预测方法与假设说明", "必备",
     "说明预测方法、关键参数与编制假设，假设须可复核",
     "已提交", "方法说明附于预测底表"),
    ("REQ-D4", "需求段", "情景与置信区间", "选备",
     "乐观/基准/保守三情景需求测算与置信区间说明",
     "已提交", "三情景测算已附"),
    ("REQ-S1", "供给段", "自有产能计划", "必备",
     "自产供给量不超过月度自产产能上限，排产可行",
     "已提交", "产能排产表已提交"),
    ("REQ-S2", "供给段", "外协产能计划", "必备",
     "外协供给量不超过月度外协产能上限，供应商确认",
     "已提交", "外协产能确认函已附"),
    ("REQ-S3", "供给段", "采购到货计划", "必备",
     "采购到货量按月拆分至SKU×月份并与供给明细勾稽",
     "缺失", "仅提供季度汇总到货量，未按月拆分至SKU×月份，缺月度到货排期"),
    ("REQ-S4", "供给段", "库存结转与在途", "必备",
     "期初库存结转量与在途订单量单独列示并说明用途月份",
     "已提交", "结转与在途已在供给明细单列"),
    ("REQ-G1", "缺口段", "SKU级缺口量测算", "必备",
     "逐SKU核算缺口量=需求量-供给量并保留符号（结余为负）",
     "已提交", "缺口测算表已提交"),
    ("REQ-G2", "缺口段", "缺口时段分布", "必备",
     "缺口量按7/8/9月分布列示，识别缺口集中月份",
     "已提交", "月度分布已附"),
    ("REQ-G3", "缺口段", "缺口分级判定", "必备",
     "按缺口率四级判定：>20%严重、(10%,20%]中等、(0,10%]轻微、<=0无缺口",
     "已提交", "分级判定表已提交"),
    ("REQ-G4", "缺口段", "缺口原因归因", "选备",
     "对严重/中等缺口SKU给出成因分析（产能/采购/需求波动）",
     "缺失", "缺口成因分析未单独成文，仅在缺口表备注中零散提及"),
    ("REQ-R1", "建议段", "分级处置建议", "必备",
     "按缺口分级逐SKU给出处置措施（扩产/加急采购/调拨/延后）",
     "已提交", "处置建议已按分级编制"),
    ("REQ-R2", "建议段", "责任人与时限", "必备",
     "每项处置建议明确责任部门与完成时限",
     "已提交", "责任与时限已逐项标注"),
    ("REQ-R3", "建议段", "资源需求测算", "选备",
     "追加产能/采购/物流资源的数量与预算测算",
     "缺失", "资源需求未量化，仅定性描述"),
    ("REQ-R4", "建议段", "风险预案", "选备",
     "需求超预期或供给中断情景下的应对预案",
     "已提交", "风险预案已附"),
]
assert len(ELEMENTS) == 16
ELEM_MUST = sum(1 for e in ELEMENTS if e[3] == "必备")
assert ELEM_MUST == 12

# (编码, 材料名称, 级别, 责任方, 应提交日期, 提交状态, 备注)
MATERIALS = [
    ("MAT-01", "需求预测底表", "必备", "商品中心计划组", "2026-06-22", "已提交", "含分渠道结构"),
    ("MAT-02", "供给能力说明", "必备", "供应链管理部", "2026-06-23", "待补",
     "仅提交初稿，产能与采购排期终稿未定"),
    ("MAT-03", "缺口分析表", "必备", "商品中心计划组", "2026-06-23", "已提交", "含分级判定"),
    ("MAT-04", "审批路由测算表", "必备", "商品中心计划组", "2026-06-24", "已提交", "金额分级与升级测算"),
    ("MAT-05", "风险评估与预案", "选备", "商品中心计划组", "2026-06-24", "已提交", "含两情景预案"),
    ("MAT-06", "上期方案对比分析", "选备", "商品中心计划组", "2026-06-24", "豁免",
     "本期方案口径调整，无同口径上期方案可比"),
    ("MAT-07", "财务影响测算", "选备", "财务共享中心", "2026-06-25", "待补",
     "财务排期测算本周完成"),
    ("MAT-08", "部门会签记录", "必备", "综合管理部", "2026-06-25", "已提交", "计划/供应链/商品会签"),
]
assert len(MATERIALS) == 8
MAT_MUST = sum(1 for m in MATERIALS if m[2] == "必备")
assert MAT_MUST == 5

# ============================================================
# 八、附件01 供需方案审批任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "方案基本信息"
info_rows = [
    ["方案编号", PLAN_CODE, "方案名称", f"{ENTITY} 2026年Q3分月供需平衡方案"],
    ["计划周期", "2026-07-01 至 2026-09-30（7/8/9三个月）", "计划范围", f"{N_SKUS}个SKU × {N_MONTHS}个月 = {N_DETAIL}行供需明细"],
    ["编制部门", "商品中心计划组", "复核部门", "商品中心"],
    ["提交部门", "供应链计划部", "审批归口", "按附件05路由规则判定"],
    ["方案编制完成", "2026-06-20", "计划组自查", "2026-06-22"],
    ["商品中心复核", "2026-06-24", "本次提交日期", SUBMIT_DATE],
    ["计划生效日期", EFFECT_DATE, "审批目标完成", APPROVE_TARGET],
    ["补正截止", FIX_DEADLINE, "申报状态", "本次提交（核验中）"],
    ["需求口径", "分SKU分月需求预测量×需求单价（零售口径）", "供给口径", "自产+外协+采购到货+期初库存结转"],
    ["缺口口径", "缺口量=需求量-供给量（保留符号，结余为负）；缺口率=缺口量÷需求量", "金额精度", "Decimal+ROUND_HALF_UP保留2位"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], info_rows,
            fmts={2: DATE_FMT, 4: DATE_FMT}, widths=[14, 52, 14, 52],
            title=f"{ENTITY} · 附件01 供需方案审批任务总账——方案基本信息",
            notes=["口径：本附件登记方案范围、节点与申报口径；要件自查状态见「要件自查登记」，材料提交状态见「材料提交登记」。核验结论以交付底稿为准，本表不含核验结果。"])
ws2 = wb.create_sheet("要件自查登记")
el_rows = [[e[0], e[1], e[2], e[3], e[5], e[6], "商品中心计划组", "2026-06-22"] for e in ELEMENTS]
write_table(ws2, 1, ["要件编码", "所属段", "要件名称", "级别", "自查状态", "自查说明", "登记人", "登记日期"],
            el_rows, fmts={8: DATE_FMT}, widths=[10, 8, 16, 8, 10, 56, 14, 12],
            title=f"{ENTITY} · 附件01 供需平衡方案要件自查登记（{len(ELEMENTS)}项）",
            notes=["口径：自查状态为编制组申报口径（已提交/缺失）；级别与验收口径以附件02要件规范为准。本表仅登记申报事实，不代表核验结论。"])
ws3 = wb.create_sheet("材料提交登记")
mt_rows = [[m[0], m[1], m[2], m[3], m[4], m[5], m[6]] for m in MATERIALS]
write_table(ws3, 1, ["材料编码", "材料名称", "级别", "责任方", "应提交日期", "提交状态", "备注"],
            mt_rows, fmts={5: DATE_FMT}, widths=[10, 18, 8, 16, 12, 10, 52],
            title=f"{ENTITY} · 附件01 审批材料提交登记（{len(MATERIALS)}项）",
            notes=["口径：提交状态为申报口径（已提交/待补/豁免）；必备材料须全部已提交，豁免须有审批记录。材料清单规范见附件05。"])
ws4 = wb.create_sheet("提交节点安排")
node_rows = [
    ["方案编制", "商品中心计划组", "2026-06-20", "完成"],
    ["要件自查", "商品中心计划组", "2026-06-22", "完成"],
    ["材料汇集", "各责任方", "2026-06-25", "进行中（2项待补）"],
    ["商品中心复核", "商品中心", "2026-06-24", "完成"],
    ["本次提交", "供应链计划部", SUBMIT_DATE, "本次提交"],
    ["审批或退回", "按附件05路由规则", APPROVE_TARGET, "待前置校验与路由判定"],
    ["补正截止", "商品中心计划组", FIX_DEADLINE, "若退回，须于此前完成补正并重新提交"],
    ["计划生效", "全公司", EFFECT_DATE, "方案生效执行"],
]
write_table(ws4, 1, ["节点", "责任方", "日期", "状态"], node_rows,
            fmts={3: DATE_FMT}, widths=[14, 18, 12, 40],
            title=f"{ENTITY} · 附件01 供需方案审批提交节点安排",
            notes=["口径：节点日期为计划口径；若前置校验未通过，方案退回补正，补正后重新提交并重走复核节点。"])
wb.save(os.path.join(ATT, "附件01_供需方案审批任务总账.xlsx"))
print("att01 done")

# ============================================================
# 九、附件02 供需平衡方案要件规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "四段要件清单"
el_rows = [[e[0], e[1], e[2], e[3], e[4]] for e in ELEMENTS]
write_table(ws, 1, ["要件编码", "所属段", "要件名称", "级别", "验收口径"], el_rows,
            widths=[10, 8, 16, 8, 80],
            title=f"{ENTITY} · 附件02 供需平衡方案四段要件规范（{len(ELEMENTS)}项）",
            notes=["口径：需求段=需求总量/渠道结构/方法假设/情景置信；供给段=自产/外协/采购/库存结转；缺口段=SKU缺口/时段分布/分级判定/原因归因；建议段=分级建议/责任时限/资源测算/风险预案。"])
ws2 = wb.create_sheet("齐备判定口径")
rule_rows = [
    ["要件分级", "必备要素12项（REQ-D1~D3、REQ-S1~S4、REQ-G1~G3、REQ-R1~R2）；选备要素4项（REQ-D4、REQ-G4、REQ-R3、REQ-R4）"],
    ["必备判定", "必备要素自查状态必须为「已提交」且内容满足验收口径，任一必备要素缺失或不满足即要件核验不通过"],
    ["选备判定", "选备要素缺失记为「待补充」，不阻断要件核验，但须在提交清单与退回事项中列明"],
    ["段齐备", "某段齐备=该段全部必备要素通过；方案齐备=四段必备要素全部通过（必备齐备率=100%）"],
    ["核验方式", "以附件01要件自查登记的申报状态为基础，逐要素对照本规范验收口径复核；申报状态与实际提交材料不一致的按实际情况判定"],
    ["输出要求", "逐要素给出核验判定（通过/不通过/待补充）、缺失说明与补正要求；汇总给出必备齐备率与要件核验结论"],
]
write_table(ws2, 1, ["判定主题", "判定口径"], rule_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件02 要件齐备判定口径",
            notes=["口径：本规范为要件核验的唯一判定依据；审批路由与材料清单见附件05。"])
wb.save(os.path.join(ATT, "附件02_供需平衡方案要件规范.xlsx"))
print("att02 done")

# ============================================================
# 十、附件03 月度需求预测明细台账（36 行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "需求明细"
dem_method = {"BB-DR-001": "历史同期+趋势外推", "BB-DR-002": "历史同期+趋势外推",
              "BB-DR-003": "历史同期+促销修正", "BB-FD-001": "渠道分解+历史同期",
              "BB-FD-002": "历史同期+新品爬坡", "BB-FD-003": "历史同期+渠道分解",
              "BB-SL-001": "季节性指数+历史同期", "BB-SL-002": "历史同期+复购模型",
              "BB-AP-001": "历史同期+尺码结构", "BB-AP-002": "历史同期+渠道分解",
              "BB-TY-001": "新品爬坡+大促修正", "BB-MT-001": "渠道分解+历史同期"}
dem_rows = []
for i, r in enumerate(demand_rows):
    note = "8月为需求旺季" if r["month"] == "2026-08" else "常规月份"
    if i % 7 == 0:
        note += "；大促节点前备货观察"
    dem_rows.append([r["sku"], r["name"], r["cat"], r["cat_name"], r["month"],
                     r["qty"], r["price_d"], r["amt"], dem_method[r["sku"]], note])
write_table(ws, 1,
            ["SKU编码", "SKU名称", "品类编码", "品类", "计划月份", "需求预测量（件）",
             "需求单价（元）", "需求金额（元）", "预测方法", "备注"], dem_rows,
            fmts={6: INT_FMT, 7: NUM2_FMT, 8: NUM2_FMT},
            widths=[11, 26, 10, 10, 10, 13, 12, 14, 20, 30],
            title=f"{ENTITY} · 附件03 月度需求预测明细台账（{N_DETAIL}行，{N_SKUS}个SKU×{N_MONTHS}个月）",
            notes=["口径：需求金额=需求预测量×需求单价（ROUND_HALF_UP 2位）；渠道结构见「渠道需求结构」表，合计与本表月度合计勾稽。"])
ws2 = wb.create_sheet("渠道需求结构")
ch_rows = [[r["channel"], r["month"], r["amt"]] for r in channel_rows]
write_table(ws2, 1, ["渠道", "计划月份", "需求金额（元）"], ch_rows,
            fmts={3: NUM2_FMT}, widths=[12, 10, 16],
            title=f"{ENTITY} · 附件03 分渠道需求结构（4渠道×{N_MONTHS}个月）",
            notes=["口径：渠道需求金额为零售口径预测金额；每月四渠道合计=当月SKU需求金额合计，季度合计=方案需求总额。"],
            bold_last=False)
# 渠道表加合计行（附件为输入台账，用实算值不用公式）
ch_last = 3 + len(ch_rows)
put(ws2, ch_last + 1, 1, "合计", bold=True)
put(ws2, ch_last + 1, 3, TOTAL_DEMAND_AMT, fmt=NUM2_FMT, bold=True)
ws3 = wb.create_sheet("字段口径")
fd_rows = [
    ["SKU编码", "商品中心标准SKU编码，全局唯一"],
    ["计划月份", "方案覆盖月份，格式YYYY-MM，共3个月"],
    ["需求预测量", "该SKU当月需求预测件数（最小销售单位）"],
    ["需求单价", "该SKU零售口径预测单价（元/件，含税零售价）"],
    ["需求金额", "需求预测量×需求单价，台账登记值（元，2位小数）"],
    ["预测方法", "该SKU需求预测采用的方法标识"],
    ["渠道", "线下门店/平台电商/内容电商/私域批发四渠道之一"],
]
write_table(ws3, 1, ["字段", "口径说明"], fd_rows, widths=[14, 100],
            title=f"{ENTITY} · 附件03 需求预测台账字段口径")
wb.save(os.path.join(ATT, "附件03_月度需求预测明细台账.xlsx"))
print("att03 done")

# ============================================================
# 十一、附件04 供给能力与库存台账（36 行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "供给明细"
sup_rows = []
for r in supply_rows:
    sup_rows.append([r["sku"], r["name"], r["cat"], r["cat_name"], r["month"],
                     r["own"], r["out"], r["purch"], r["carry"], r["qty"],
                     r["price_s"], r["amt"]])
write_table(ws, 1,
            ["SKU编码", "SKU名称", "品类编码", "品类", "计划月份",
             "自产供给量（件）", "外协供给量（件）", "采购到货量（件）",
             "期初库存结转量（件）", "供给合计量（件）", "供给单价（元）", "供给金额（元）"],
            sup_rows, fmts={6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT,
                            11: NUM2_FMT, 12: NUM2_FMT},
            widths=[11, 26, 10, 10, 10, 13, 13, 13, 15, 13, 12, 14],
            title=f"{ENTITY} · 附件04 月度供给能力与库存台账（{N_DETAIL}行，{N_SKUS}个SKU×{N_MONTHS}个月）",
            notes=["口径：供给合计量=自产+外协+采购到货+期初库存结转；期初库存结转仅出现在7月（8/9月为0）；供给金额=供给合计量×供给单价（成本口径，ROUND_HALF_UP 2位）。"])
ws2 = wb.create_sheet("产能与库存基础数据")
cap_rows = [
    ["2026-07", CAP_OWN["2026-07"], CAP_OUT["2026-07"], "常规产能", "8月旺季产能上调"],
    ["2026-08", CAP_OWN["2026-08"], CAP_OUT["2026-08"], "旺季产能", "外协产能持平"],
    ["2026-09", CAP_OWN["2026-09"], CAP_OUT["2026-09"], "常规产能", "外协产能小幅收缩"],
    ["期初库存总量", sum(BEGIN_INV.values()), "—", "—", "7月可动用结转量上限参考"],
    ["在途订单量", 6200, "—", "—", "预计2026-10月到货，不计入本期供给"],
    ["安全库存策略", "按月需求量15%滚动测算", "—", "—", "安全库存不计入本期供给计划"],
]
write_table(ws2, 1, ["月份/项目", "自产产能上限（件）", "外协产能上限（件）", "产能状态", "备注"],
            cap_rows, fmts={2: INT_FMT, 3: INT_FMT}, widths=[14, 18, 18, 12, 40],
            title=f"{ENTITY} · 附件04 产能与库存基础数据",
            notes=["口径：自产/外协供给量不得超过当月产能上限；期初库存结转仅7月使用；在途订单与安全库存不计入本期供给。"])
ws3 = wb.create_sheet("SKU供给属性")
attr_rows = []
for s in SKUS:
    code = s[0]
    total_q = SKU_SUPPLY_QTY[code]
    own_q = sum(r["own"] for r in supply_rows if r["sku"] == code)
    out_q = sum(r["out"] for r in supply_rows if r["sku"] == code)
    pur_q = sum(r["purch"] for r in supply_rows if r["sku"] == code)
    struct = "自产为主" if own_q >= out_q and own_q >= pur_q else \
             ("外协为主" if out_q >= pur_q else "采购为主")
    attr_rows.append([code, s[1], struct,
                      "是" if code in SKU_NEW_CAP else "否",
                      "是" if code in SKU_NEW_SUP else "否",
                      ("新产线投产，产能爬坡中" if code in SKU_NEW_CAP else
                       ("新增外协供应商导入" if code in SKU_NEW_SUP else "常规供应结构"))])
write_table(ws3, 1, ["SKU编码", "SKU名称", "供给结构", "是否涉及新增产能", "是否涉及新供应商", "备注"],
            attr_rows, widths=[11, 26, 10, 14, 14, 30],
            title=f"{ENTITY} · 附件04 SKU供给属性（{N_SKUS}个SKU）",
            notes=["口径：新增产能/新供应商标记为本期供给方案的风险升级判据；供给结构按季度供给量占比判定。"])
wb.save(os.path.join(ATT, "附件04_供给能力与库存台账.xlsx"))
print("att04 done")

# ============================================================
# 十二、附件05 审批路由与材料清单规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "审批层级定义"
lv_rows = [
    ["L1", "计划组复核", "商品中心计划组", "方案自查与要件自查复核，前置必经环节，不计入正式审批层级"],
    ["L2", "商品中心负责人审批", "商品中心负责人", "需求金额合计≤800万元的常规方案"],
    ["L3", "供应链与商品联合审批会", "供应链计划总监+商品中心负责人", "800万<需求金额合计≤1400万元的常规方案"],
    ["L4", "经营管理委员会", "经营管理委员会", "需求金额合计>1400万元，或触发风险升级的方案"],
]
write_table(ws, 1, ["层级", "层级名称", "审批主体", "适用范围"], lv_rows,
            widths=[8, 24, 30, 70],
            title=f"{ENTITY} · 附件05 审批层级定义",
            notes=["口径：审批层级自低到高为L1<L2<L3<L4；L1为前置复核不计入正式审批；L3及以上须财务会签，L4须经营管理委员会列席。"])
ws2 = wb.create_sheet("路由判定规则")
rt_rows = [
    ["前置门禁", "要件核验通过 且 材料完整性通过 且 勾稽闭合校验通过", "任一不通过→退回补正，不进入审批路由",
     "三项校验须全部通过"],
    ["金额分级", "需求预测金额合计≤800万→L2；800万<合计≤1400万→L3；合计>1400万→L4",
     "金额合计=12个SKU三个月需求金额合计", "金额取需求口径（零售）"],
    ["风险升级-缺口", "严重缺口SKU数≥3", "基础层级提升一级", "严重缺口=缺口率>20%"],
    ["风险升级-新增", "涉及新增产能或新供应商的SKU数≥2", "基础层级提升一级", "按附件04 SKU供给属性判定"],
    ["升级封顶", "两项升级可叠加", "最终层级不超过L4", "超出部分不再提升"],
    ["会签要求", "L3及以上", "须财务会签；L4另须经营管理委员会列席", "会签记录纳入提交材料"],
    ["退回规则", "前置门禁不通过", "退回补正：列明缺失/待补事项，补正截止2026-06-30，重新提交后重走复核", "退回不进入审批层级"],
]
write_table(ws2, 1, ["规则项", "判定条件", "判定结果", "备注"], rt_rows,
            widths=[18, 52, 46, 30],
            title=f"{ENTITY} · 附件05 审批路由判定规则",
            notes=["口径：先判前置门禁，再算金额分级与风险升级；前置门禁不通过时路由结论为退回补正，金额与升级测算仍须完成供补正后参考。"])
ws3 = wb.create_sheet("材料清单规范")
mt_spec = [
    ["MAT-01", "需求预测底表", "必备", "商品中心计划组", "分SKU分月需求量/单价/金额+渠道结构", "金额勾稽=SKU月度合计"],
    ["MAT-02", "供给能力说明", "必备", "供应链管理部", "自产/外协/采购排期+产能上限+供应商确认", "产能不超上限"],
    ["MAT-03", "缺口分析表", "必备", "商品中心计划组", "SKU级缺口量/缺口率/分级/时段分布", "缺口=需求-供给"],
    ["MAT-04", "审批路由测算表", "必备", "商品中心计划组", "金额分级+升级判据测算", "与路由规则一致"],
    ["MAT-05", "风险评估与预案", "选备", "商品中心计划组", "需求超预期/供给中断情景预案", "情景可复核"],
    ["MAT-06", "上期方案对比分析", "选备", "商品中心计划组", "同口径上期方案对比", "无同口径上期可豁免"],
    ["MAT-07", "财务影响测算", "选备", "财务共享中心", "方案成本与毛利影响测算", "口径与财务一致"],
    ["MAT-08", "部门会签记录", "必备", "综合管理部", "计划/供应链/商品会签", "签字齐全"],
]
write_table(ws3, 1, ["材料编码", "材料名称", "级别", "责任方", "内容要求", "验收要点"], mt_spec,
            widths=[10, 18, 8, 16, 56, 26],
            title=f"{ENTITY} · 附件05 审批材料清单规范（{len(mt_spec)}项）",
            notes=["口径：必备材料须全部「已提交」方可通过材料完整性检查；选备材料「待补/豁免」不阻断但须列明；豁免须有审批记录。"])
ws4 = wb.create_sheet("提交与退回规则")
sub_rows = [
    ["提交清单必备项", "方案基本信息、要件核验矩阵、SKU供需明细、缺口分级与建议、审批路由判定、材料完整性清单、归集闭合校验、审批提交报告"],
    ["提交条件", "前置门禁三项全部通过；材料必备项齐备；勾稽闭合差异=0"],
    ["退回情形", "要件核验不通过 / 材料完整性不通过 / 勾稽不闭合，任一即退回补正"],
    ["补正要求", "按退回事项清单逐项补正：补齐缺失要件、补交待补材料、修正勾稽差异；补正后重新提交并重走商品中心复核"],
    ["补正时限", "退回后5个工作日内（不迟于2026-06-30）完成补正并重新提交"],
    ["审批时限", "方案生效前完成审批；L4方案须于经营管理委员会例会审议"],
]
write_table(ws4, 1, ["规则项", "规则内容"], sub_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件05 提交清单与退回规则",
            notes=["口径：本规则为提交供需方案审批的流程依据；要件判定见附件02，路由判定见本附件「路由判定规则」。"])
wb.save(os.path.join(ATT, "附件05_审批路由与材料清单规范.xlsx"))
print("att05 done")

# ============================================================
# 十三、交付物：供需平衡方案审批提交底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_ov = wb.active
ws_ov.title = "提交清单总览"
ws_el = wb.create_sheet("要件核验矩阵")
ws_det = wb.create_sheet("SKU供需明细")
ws_gap = wb.create_sheet("缺口分级与建议")
ws_rt = wb.create_sheet("审批路由判定")
ws_mt = wb.create_sheet("材料完整性清单")
ws_cl = wb.create_sheet("归集闭合校验")
ws_rep = wb.create_sheet("审批提交报告")

DET = "'SKU供需明细'"
GAP = "'缺口分级与建议'"
ELE = "'要件核验矩阵'"
MAT = "'材料完整性清单'"
CLS = "'归集闭合校验'"
D_FIRST, D_LAST = 4, 4 + N_DETAIL - 1          # 4..39
D_TOT = D_LAST + 1                              # 40
T_FIRST, T_LAST = 4, 4 + N_SKUS - 1             # 4..15
T_TOT = T_LAST + 1                              # 16
E_FIRST, E_LAST = 4, 4 + len(ELEMENTS) - 1      # 4..19
M_FIRST, M_LAST = 4, 4 + len(MATERIALS) - 1     # 4..11
RD = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"
RT = lambda col: f"{GAP}!${col}${T_FIRST}:${col}${T_LAST}"

# ---- Sheet 要件核验矩阵 ----
el_head = ["要件编码", "所属段", "要件名称", "级别", "验收口径", "自查状态", "核验判定", "缺失/补正说明"]
for ccol, h in enumerate(el_head, 1):
    put(ws_el, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_el.cell(row=1, column=1,
           value=f"{ENTITY} · 供需平衡方案要件核验矩阵（{len(ELEMENTS)}项，四段）").font = TITLE_FONT
ws_el.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(el_head))
for ri, e in enumerate(ELEMENTS, E_FIRST):
    code, seg, name, level, crit, status, note = e
    miss_note = note if status == "缺失" else "—"
    vals = [
        code, seg, name, level, crit, status,
        (f'=IF(F{ri}="已提交","通过",IF(D{ri}="必备","不通过","待补充"))',
         "通过" if status == "已提交" else ("不通过" if level == "必备" else "待补充")),
        miss_note,
    ]
    fmts = {5: None}
    for col, val in enumerate(vals, 1):
        put(ws_el, ri, col, val, fmt=fmts.get(col))
EL_SUM = E_LAST + 2   # 21
put(ws_el, EL_SUM, 1, "要件核验汇总", bold=True)
el_summary = [
    ("必备要素总数", (f'=COUNTIF($D${E_FIRST}:$D${E_LAST},"必备")', ELEM_MUST), INT_FMT),
    ("必备不通过数", (f'=COUNTIFS($D${E_FIRST}:$D${E_LAST},"必备",$G${E_FIRST}:$G${E_LAST},"不通过")',
                      sum(1 for e in ELEMENTS if e[3] == "必备" and e[5] == "缺失")), INT_FMT),
    ("选备待补数", (f'=COUNTIF($G${E_FIRST}:$G${E_LAST},"待补充")',
                    sum(1 for e in ELEMENTS if e[3] == "选备" and e[5] == "缺失")), INT_FMT),
    ("已提交要素数", (f'=COUNTIF($F${E_FIRST}:$F${E_LAST},"已提交")',
                      sum(1 for e in ELEMENTS if e[5] == "已提交")), INT_FMT),
    ("必备齐备率", (f"=IF(B{EL_SUM+1}>0,ROUND(1-B{EL_SUM+2}/B{EL_SUM+1},6),0)",
                    ratio6(ELEM_MUST - sum(1 for e in ELEMENTS if e[3] == "必备" and e[5] == "缺失"),
                           ELEM_MUST)), PCT6_FMT),
    ("要件核验结论", (f'=IF(B{EL_SUM+2}=0,"通过","不通过")',
                      "不通过" if any(e[3] == "必备" and e[5] == "缺失" for e in ELEMENTS) else "通过"), None),
]
for i, (label, val, fmt) in enumerate(el_summary):
    rr = EL_SUM + 1 + i
    put(ws_el, rr, 1, label, bold=True)
    put(ws_el, rr, 2, val, fmt=fmt)
EL_CONCL = EL_SUM + 1 + len(el_summary) - 1   # 27
EL_RATE = EL_SUM + 5                          # 26
assert EL_CONCL == 27 and EL_RATE == 26
EL_MUST_NOTPASS = sum(1 for e in ELEMENTS if e[3] == "必备" and e[5] == "缺失")
assert EL_MUST_NOTPASS == 1
EL_OPT_PENDING = sum(1 for e in ELEMENTS if e[3] == "选备" and e[5] == "缺失")
assert EL_OPT_PENDING == 2
print("element sheet done; conclusion cell B27")

# ---- Sheet SKU供需明细 ----
det_head = ["SKU编码", "SKU名称", "品类", "计划月份", "需求预测量（件）", "需求单价（元）",
            "需求金额（元）", "自产供给量（件）", "外协供给量（件）", "采购到货量（件）",
            "期初库存结转量（件）", "供给合计量（件）", "供给单价（元）", "供给金额（元）",
            "缺口量（件）", "缺口率", "覆盖率", "缺口金额（元）", "备注"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · SKU×月供需平衡明细（{N_DETAIL}行，{N_SKUS}个SKU×{N_MONTHS}个月）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
sup_by_key = {(r["sku"], r["month"]): r for r in supply_rows}
for i, dr in enumerate(demand_rows, D_FIRST):
    sr = sup_by_key[(dr["sku"], dr["month"])]
    note = "8月需求旺季" if dr["month"] == "2026-08" else "常规月份"
    if sr["carry"] > 0:
        note += f"；首月含期初库存结转{sr['carry']}件"
    vals = [
        dr["sku"], dr["name"], dr["cat_name"], dr["month"],
        dr["qty"], dr["price_d"],
        (f"=ROUND(E{i}*F{i},2)", dr["amt"]),
        sr["own"], sr["out"], sr["purch"], sr["carry"],
        (f"=H{i}+I{i}+J{i}+K{i}", sr["qty"]),
        sr["price_s"],
        (f"=ROUND(L{i}*M{i},2)", sr["amt"]),
        (f"=E{i}-L{i}", dr["qty"] - sr["qty"]),
        (f"=IF(E{i}>0,ROUND(O{i}/E{i},6),0)", ratio6(dr["qty"] - sr["qty"], dr["qty"])),
        (f"=IF(E{i}>0,ROUND(L{i}/E{i},6),0)", ratio6(sr["qty"], dr["qty"])),
        (f"=ROUND(O{i}*F{i},2)", q2(D(dr["qty"] - sr["qty"]) * dr["price_d"])),
        note,
    ]
    fmts = {5: INT_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT,
            11: INT_FMT, 12: INT_FMT, 13: NUM2_FMT, 14: NUM2_FMT, 15: INT_FMT,
            16: PCT6_FMT, 17: PCT6_FMT, 18: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
# 合计行
tot_vals = [
    "合计", "", "", "",
    (f"=SUM(E{D_FIRST}:E{D_LAST})", TOTAL_DEMAND_QTY),
    "", (f"=SUM(G{D_FIRST}:G{D_LAST})", TOTAL_DEMAND_AMT),
    (f"=SUM(H{D_FIRST}:H{D_LAST})", sum(r["own"] for r in supply_rows)),
    (f"=SUM(I{D_FIRST}:I{D_LAST})", sum(r["out"] for r in supply_rows)),
    (f"=SUM(J{D_FIRST}:J{D_LAST})", sum(r["purch"] for r in supply_rows)),
    (f"=SUM(K{D_FIRST}:K{D_LAST})", sum(r["carry"] for r in supply_rows)),
    (f"=SUM(L{D_FIRST}:L{D_LAST})", TOTAL_SUPPLY_QTY),
    "", (f"=SUM(N{D_FIRST}:N{D_LAST})", TOTAL_SUPPLY_AMT),
    (f"=SUM(O{D_FIRST}:O{D_LAST})", TOTAL_DEMAND_QTY - TOTAL_SUPPLY_QTY),
    (f"=IF(E{D_TOT}>0,ROUND(O{D_TOT}/E{D_TOT},6),0)", OVERALL_GAP_RATE),
    (f"=IF(E{D_TOT}>0,ROUND(L{D_TOT}/E{D_TOT},6),0)", OVERALL_COV),
    (f"=SUM(R{D_FIRST}:R{D_LAST})", TOTAL_GAP_AMT),
    "",
]
fmts_tot = {5: INT_FMT, 7: NUM2_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT,
            12: INT_FMT, 14: NUM2_FMT, 15: INT_FMT, 16: PCT6_FMT, 17: PCT6_FMT, 18: NUM2_FMT}
for col, val in enumerate(tot_vals, 1):
    put(ws_det, D_TOT, col, val, fmt=fmts_tot.get(col), bold=True)
autowidth(ws_det, [11, 24, 10, 10, 12, 11, 14, 12, 12, 12, 14, 12, 11, 14, 11, 10, 10, 13, 26])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet 缺口分级与建议 ----
REC_TEXT = {
    "严重缺口": "扩自产能/加急采购/跨SKU调拨结余库存，缺口分月消化并报联合审批会",
    "中等缺口": "加急采购+外协产能补充，纳入月度跟踪",
    "轻微缺口": "常规补货节奏微调，月度复核",
    "无缺口": "维持现有供给计划，常规监控（供给结余可调拨）",
}
OWN_TEXT = {
    "严重缺口": "供应链计划部+商品中心",
    "中等缺口": "供应链计划部",
    "轻微缺口": "商品中心计划组",
    "无缺口": "商品中心计划组",
}
DUE_TEXT = {
    "严重缺口": "2026-07-05前出具补货排产方案",
    "中等缺口": "2026-07-10前完成加急采购下单",
    "轻微缺口": "2026-07月度S&OP例会复核",
    "无缺口": "常规月度监控",
}
def tier_if(col_letter, mapping, row):
    """按 N 列分级生成嵌套 IF 公式（含 = 前缀）。"""
    keys = ["严重缺口", "中等缺口", "轻微缺口"]
    f = f'=IF({col_letter}{row}="{keys[0]}","{mapping[keys[0]]}",'
    f += f'IF({col_letter}{row}="{keys[1]}","{mapping[keys[1]]}",'
    f += f'IF({col_letter}{row}="{keys[2]}","{mapping[keys[2]]}","{mapping["无缺口"]}")))'
    return f

gap_head = ["SKU编码", "SKU名称", "品类", "是否涉及新增产能", "是否涉及新供应商",
            "需求量合计（件）", "需求金额合计（元）", "供给量合计（件）", "供给金额合计（元）",
            "缺口量合计（件）", "缺口率", "覆盖率", "缺口金额合计（元）", "缺口分级",
            "处置建议", "建议责任方", "建议完成时限", "新增事项标记"]
for ccol, h in enumerate(gap_head, 1):
    put(ws_gap, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_gap.cell(row=1, column=1,
            value=f"{ENTITY} · SKU级缺口分级与处置建议（{N_SKUS}个SKU，3个月合计口径）").font = TITLE_FONT
ws_gap.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(gap_head))
for ri, c in enumerate(SKU_CODES, T_FIRST):
    s = SKU_BY_CODE[c]
    g = SKU_GAP[c]
    verdict = g["verdict"]
    vals = [
        c, s[1], s[3],
        "是" if c in SKU_NEW_CAP else "否",
        "是" if c in SKU_NEW_SUP else "否",
        (f"=SUMIFS({RD('E')},{RD('A')},$A{ri})", SKU_DEMAND_QTY[c]),
        (f"=SUMIFS({RD('G')},{RD('A')},$A{ri})", SKU_DEMAND_AMT[c]),
        (f"=SUMIFS({RD('L')},{RD('A')},$A{ri})", SKU_SUPPLY_QTY[c]),
        (f"=SUMIFS({RD('N')},{RD('A')},$A{ri})", SKU_SUPPLY_AMT[c]),
        (f"=SUMIFS({RD('O')},{RD('A')},$A{ri})", g["gap_qty"]),
        (f"=IF(F{ri}>0,ROUND(J{ri}/F{ri},6),0)", g["gap_rate"]),
        (f"=IF(F{ri}>0,ROUND(H{ri}/F{ri},6),0)", g["coverage"]),
        (f"=SUMIFS({RD('R')},{RD('A')},$A{ri})", g["gap_amt"]),
        (f'=IF(F{ri}=0,"无缺口",IF(K{ri}>0.2,"严重缺口",IF(K{ri}>0.1,"中等缺口",IF(K{ri}>0,"轻微缺口","无缺口"))))',
         verdict),
        (tier_if("N", REC_TEXT, ri), REC_TEXT[verdict]),
        (tier_if("N", OWN_TEXT, ri), OWN_TEXT[verdict]),
        (tier_if("N", DUE_TEXT, ri), DUE_TEXT[verdict]),
        (f'=IF(OR(D{ri}="是",E{ri}="是"),"是","否")', "是" if g["new_item"] else "否"),
    ]
    fmts = {4: None, 5: None, 6: INT_FMT, 7: NUM2_FMT, 8: INT_FMT, 9: NUM2_FMT,
            10: INT_FMT, 11: PCT6_FMT, 12: PCT6_FMT, 13: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_gap, ri, col, val, fmt=fmts.get(col))
# 合计行
tot_gap_vals = [
    "合计", "", "",
    "", "",
    (f"=SUM(F{T_FIRST}:F{T_LAST})", TOTAL_DEMAND_QTY),
    (f"=SUM(G{T_FIRST}:G{T_LAST})", TOTAL_DEMAND_AMT),
    (f"=SUM(H{T_FIRST}:H{T_LAST})", TOTAL_SUPPLY_QTY),
    (f"=SUM(I{T_FIRST}:I{T_LAST})", TOTAL_SUPPLY_AMT),
    (f"=SUM(J{T_FIRST}:J{T_LAST})", TOTAL_GAP_QTY),
    (f"=IF(F{T_TOT}>0,ROUND(J{T_TOT}/F{T_TOT},6),0)", OVERALL_GAP_RATE),
    (f"=IF(F{T_TOT}>0,ROUND(H{T_TOT}/F{T_TOT},6),0)", OVERALL_COV),
    (f"=SUM(M{T_FIRST}:M{T_LAST})", TOTAL_GAP_AMT),
    "—", "—", "—", "—", "—",
]
fmts_gtot = {6: INT_FMT, 7: NUM2_FMT, 8: INT_FMT, 9: NUM2_FMT, 10: INT_FMT,
             11: PCT6_FMT, 12: PCT6_FMT, 13: NUM2_FMT}
for col, val in enumerate(tot_gap_vals, 1):
    put(ws_gap, T_TOT, col, val, fmt=fmts_gtot.get(col), bold=True)
# 分级汇总
put(ws_gap, T_TOT + 2, 1, "缺口分级汇总", bold=True)
grp_head = ["缺口分级", "SKU数", "缺口量合计（件）", "缺口金额合计（元）", "缺口量占比"]
for ccol, h in enumerate(grp_head, 1):
    put(ws_gap, T_TOT + 3, ccol, h, bold=True, fill=HDR_FILL)
G_FIRST = T_TOT + 4   # 20
for i, vname in enumerate(["严重缺口", "中等缺口", "轻微缺口", "无缺口"]):
    rr = G_FIRST + i
    gap_sum = sum(SKU_GAP[c]["gap_qty"] for c in SKU_CODES if SKU_GAP[c]["verdict"] == vname)
    amt_sum = q2(sum(SKU_GAP[c]["gap_amt"] for c in SKU_CODES if SKU_GAP[c]["verdict"] == vname))
    vals = [
        vname,
        (f'=COUNTIF($N${T_FIRST}:$N${T_LAST},"{vname}")', TIER_COUNT[vname]),
        (f'=SUMIF($N${T_FIRST}:$N${T_LAST},"{vname}",$J${T_FIRST}:$J${T_LAST})', gap_sum),
        (f'=SUMIF($N${T_FIRST}:$N${T_LAST},"{vname}",$M${T_FIRST}:$M${T_LAST})', amt_sum),
        (f"=IF($C${G_FIRST+4}<>0,ROUND(C{rr}/$C${G_FIRST+4},6),0)",
         ratio6(gap_sum, TOTAL_GAP_QTY)),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_gap, rr, col, val, fmt={2: INT_FMT, 3: INT_FMT, 4: NUM2_FMT, 5: PCT6_FMT}.get(col))
G_TOT = G_FIRST + 4
for col, (f, cache, fmt) in enumerate([
        (None, "合计", None),
        (f"=SUM(B{G_FIRST}:B{G_TOT-1})", N_SKUS, INT_FMT),
        (f"=SUM(C{G_FIRST}:C{G_TOT-1})", TOTAL_GAP_QTY, INT_FMT),
        (f"=SUM(D{G_FIRST}:D{G_TOT-1})", TOTAL_GAP_AMT, NUM2_FMT),
        (f"=ROUND(SUM(E{G_FIRST}:E{G_TOT-1}),6)", 1.0, PCT6_FMT),
], 1):
    if f:
        put(ws_gap, G_TOT, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_gap, G_TOT, col, cache, bold=True)
# 风险升级判据实测
put(ws_gap, G_TOT + 2, 1, "风险升级判据实测", bold=True)
put(ws_gap, G_TOT + 3, 1, "严重缺口SKU数", bold=True)
put(ws_gap, G_TOT + 3, 2, (f"=B{G_FIRST}", TIER_COUNT["严重缺口"]), fmt=INT_FMT)
put(ws_gap, G_TOT + 3, 3, "阈值≥3", bold=True)
put(ws_gap, G_TOT + 3, 4, (f'=IF(B{G_TOT+3}>={SEVERE_MIN},"触发","未触发")', "触发"), bold=True)
put(ws_gap, G_TOT + 4, 1, "新增事项SKU数", bold=True)
put(ws_gap, G_TOT + 4, 2, (f'=COUNTIF($R${T_FIRST}:$R${T_LAST},"是")', len(NEW_ITEM_SKUS)), fmt=INT_FMT)
put(ws_gap, G_TOT + 4, 3, "阈值≥2", bold=True)
put(ws_gap, G_TOT + 4, 4, (f'=IF(B{G_TOT+4}>={NEWITEM_MIN},"触发","未触发")', "触发"), bold=True)
G_SEVERE_CNT = G_TOT + 3   # 27
G_NEW_CNT = G_TOT + 4      # 28
assert G_SEVERE_CNT == 27 and G_NEW_CNT == 28
G_TOT_AMT_CELL = f"{GAP}!G{T_TOT}"   # 需求金额合计
SEVERE_CNT_CELL = f"{GAP}!B{G_SEVERE_CNT}"
NEW_CNT_CELL = f"{GAP}!B{G_NEW_CNT}"
autowidth(ws_gap, [11, 22, 10, 13, 13, 12, 15, 12, 15, 12, 10, 10, 15, 10, 52, 20, 20, 12])
wrap_all(ws_gap)
print("gap sheet done")

# ---- Sheet 材料完整性清单 ----
mt_head = ["材料编码", "材料名称", "级别", "责任方", "应提交日期", "提交状态", "核验判定", "备注"]
for ccol, h in enumerate(mt_head, 1):
    put(ws_mt, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_mt.cell(row=1, column=1,
           value=f"{ENTITY} · 审批材料完整性清单（{len(MATERIALS)}项）").font = TITLE_FONT
ws_mt.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(mt_head))
MAT_MUST_NOTPASS = sum(1 for m in MATERIALS if m[2] == "必备" and m[5] != "已提交")
MAT_OPT_PENDING = sum(1 for m in MATERIALS if m[2] == "选备" and m[5] == "待补")
MAT_WAIVED = sum(1 for m in MATERIALS if m[5] == "豁免")
assert MAT_MUST_NOTPASS == 1 and MAT_OPT_PENDING == 1 and MAT_WAIVED == 1
for ri, m in enumerate(MATERIALS, M_FIRST):
    code, name, level, owner, due, status, note = m
    verdict = ("通过" if status == "已提交" else
               ("不通过" if level == "必备" else
                ("豁免" if status == "豁免" else "待补充")))
    vals = [
        code, name, level, owner, due, status,
        (f'=IF(F{ri}="已提交","通过",IF(C{ri}="必备","不通过",IF(F{ri}="豁免","豁免","待补充")))',
         verdict),
        note,
    ]
    for col, val in enumerate(vals, 1):
        put(ws_mt, ri, col, val, fmt=DATE_FMT if col == 5 else None)
MT_SUM = M_LAST + 2   # 13
put(ws_mt, MT_SUM, 1, "材料完整性汇总", bold=True)
mt_summary = [
    ("必备材料总数", (f'=COUNTIF($C${M_FIRST}:$C${M_LAST},"必备")', MAT_MUST), INT_FMT),
    ("必备不通过数", (f'=COUNTIFS($C${M_FIRST}:$C${M_LAST},"必备",$G${M_FIRST}:$G${M_LAST},"不通过")',
                      MAT_MUST_NOTPASS), INT_FMT),
    ("选备待补数", (f'=COUNTIF($G${M_FIRST}:$G${M_LAST},"待补充")', MAT_OPT_PENDING), INT_FMT),
    ("豁免材料数", (f'=COUNTIF($G${M_FIRST}:$G${M_LAST},"豁免")', MAT_WAIVED), INT_FMT),
    ("必备齐备率", (f"=IF(B{MT_SUM+1}>0,ROUND(1-B{MT_SUM+2}/B{MT_SUM+1},6),0)",
                    ratio6(MAT_MUST - MAT_MUST_NOTPASS, MAT_MUST)), PCT6_FMT),
    ("材料完整性结论", (f'=IF(B{MT_SUM+2}=0,"通过","不通过")', "不通过"), None),
]
for i, (label, val, fmt) in enumerate(mt_summary):
    rr = MT_SUM + 1 + i
    put(ws_mt, rr, 1, label, bold=True)
    put(ws_mt, rr, 2, val, fmt=fmt)
MT_CONCL = MT_SUM + 1 + len(mt_summary) - 1   # 19
assert MT_CONCL == 19
MAT_CONCL_CELL = f"{MAT}!B{MT_CONCL}"
autowidth(ws_mt, [10, 18, 8, 16, 12, 10, 10, 56])
wrap_all(ws_mt)
print("material sheet done")

# ---- Sheet 归集闭合校验 ----
ws_cl.cell(row=1, column=1,
           value=f"{ENTITY} · 供需方案归集闭合校验（明细/SKU/月度/公司四层级）").font = TITLE_FONT
ws_cl.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
# 月度汇总表 r3-r7
m_head = ["计划月份", "需求量（件）", "需求金额（元）", "供给量（件）", "供给金额（元）",
          "缺口量（件）", "缺口金额（元）", "覆盖率"]
for ccol, h in enumerate(m_head, 1):
    put(ws_cl, 3, ccol, h, bold=True, fill=HDR_FILL)
MON_ROW = {}
for mi, m in enumerate(PERIOD_MONTHS):
    rr = 4 + mi
    MON_ROW[m] = rr
    dmd_q = sum(r["qty"] for r in demand_rows if r["month"] == m)
    dmd_a = MONTH_DEMAND_AMT[m]
    sup_q = MONTH_SUPPLY_QTY[m]
    sup_a = MONTH_SUPPLY_AMT[m]
    gap_q = dmd_q - sup_q
    # 缺口金额按月=Σ 当月缺口量×需求单价
    gap_a = q2(sum(q2(D(dr["qty"] - sup_by_key[(dr["sku"], dr["month"])]["qty"]) * dr["price_d"])
                    for dr in demand_rows if dr["month"] == m))
    cov = ratio6(sup_q, dmd_q)
    vals = [
        m,
        (f'=SUMIFS({RD("E")},{RD("D")},"{m}")', dmd_q),
        (f'=SUMIFS({RD("G")},{RD("D")},"{m}")', dmd_a),
        (f'=SUMIFS({RD("L")},{RD("D")},"{m}")', sup_q),
        (f'=SUMIFS({RD("N")},{RD("D")},"{m}")', sup_a),
        (f'=SUMIFS({RD("O")},{RD("D")},"{m}")', gap_q),
        (f'=SUMIFS({RD("R")},{RD("D")},"{m}")', gap_a),
        (f"=IF(B{rr}>0,ROUND(D{rr}/B{rr},6),0)", cov),
    ]
    fmts = {2: INT_FMT, 3: NUM2_FMT, 4: INT_FMT, 5: NUM2_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_cl, rr, col, val, fmt=fmts.get(col))
MON_TOT = 7
for col, (f, cache, fmt) in enumerate([
        (None, "合计", None),
        (f"=SUM(B4:B6)", TOTAL_DEMAND_QTY, INT_FMT),
        (f"=SUM(C4:C6)", TOTAL_DEMAND_AMT, NUM2_FMT),
        (f"=SUM(D4:D6)", TOTAL_SUPPLY_QTY, INT_FMT),
        (f"=SUM(E4:E6)", TOTAL_SUPPLY_AMT, NUM2_FMT),
        (f"=SUM(F4:F6)", TOTAL_GAP_QTY, INT_FMT),
        (f"=SUM(G4:G6)", TOTAL_GAP_AMT, NUM2_FMT),
        (f"=IF(B7>0,ROUND(D7/B7,6),0)", OVERALL_COV, PCT6_FMT),
], 1):
    if f:
        put(ws_cl, MON_TOT, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_cl, MON_TOT, col, cache, bold=True)
# 指标闭合表：r10 表头，r11-16 六项指标，r17 缺口勾稽，r18 产能可行性
put(ws_cl, 9, 1, "归集闭合校验（六项指标×四层级）", bold=True)
c_head = ["校验项目", "明细层", "SKU层", "月度层", "公司层", "最大绝对差", "判定"]
for ccol, h in enumerate(c_head, 1):
    put(ws_cl, 10, ccol, h, bold=True, fill=HDR_FILL)
# (项目, 明细列, SKU列, 月度合计行列, 是否金额)
CLS_METRICS = [
    ("需求量合计（件）", "E", "F", "B", False),
    ("需求金额合计（元）", "G", "G", "C", True),
    ("供给量合计（件）", "L", "H", "D", False),
    ("供给金额合计（元）", "N", "I", "E", True),
    ("缺口量合计（件）", "O", "J", "F", False),
    ("缺口金额合计（元）", "R", "M", "G", True),
]
CLS_CACHE = {
    "需求量合计（件）": TOTAL_DEMAND_QTY,
    "需求金额合计（元）": TOTAL_DEMAND_AMT,
    "供给量合计（件）": TOTAL_SUPPLY_QTY,
    "供给金额合计（元）": TOTAL_SUPPLY_AMT,
    "缺口量合计（件）": TOTAL_GAP_QTY,
    "缺口金额合计（元）": TOTAL_GAP_AMT,
}
CLS_FMT = {"需求量合计（件）": INT_FMT, "需求金额合计（元）": NUM2_FMT,
           "供给量合计（件）": INT_FMT, "供给金额合计（元）": NUM2_FMT,
           "缺口量合计（件）": INT_FMT, "缺口金额合计（元）": NUM2_FMT}
for idx, (mname, dcol, tcol, mcol, is_money) in enumerate(CLS_METRICS):
    rr = 11 + idx
    exp = CLS_CACHE[mname]
    put(ws_cl, rr, 1, mname, bold=True)
    put(ws_cl, rr, 2, (f"=SUM({RD(dcol)})", exp), fmt=CLS_FMT[mname])
    put(ws_cl, rr, 3, (f"=SUM({RT(tcol)})", exp), fmt=CLS_FMT[mname])
    put(ws_cl, rr, 4, (f"={mcol}{MON_TOT}", exp), fmt=CLS_FMT[mname])
    put(ws_cl, rr, 5, (f"=B{rr}", exp), fmt=CLS_FMT[mname])
    diff_core = (f"MAX(ABS(B{rr}-C{rr}),ABS(B{rr}-D{rr}),ABS(B{rr}-E{rr}))")
    diff_f = f"=ROUND({diff_core},2)" if is_money else f"={diff_core}"
    put(ws_cl, rr, 6, (diff_f, Decimal("0")), fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws_cl, rr, 7, (f'=IF(F{rr}=0,"闭合","不闭合")', "闭合"))
CLS_M_FIRST, CLS_M_LAST = 11, 16
# r17 缺口勾稽（缺口量=需求量-供给量）
put(ws_cl, 17, 1, "缺口量勾稽（缺口量=需求量-供给量）", bold=True)
put(ws_cl, 17, 2, "—"); put(ws_cl, 17, 3, "—"); put(ws_cl, 17, 4, "—"); put(ws_cl, 17, 5, "—")
put(ws_cl, 17, 6, "—")
put(ws_cl, 17, 7,
    (f'=IF(ABS(SUM({RD("O")})-(SUM({RD("E")})-SUM({RD("L")})))<0.005,"闭合","不闭合")', "闭合"))
# r18 产能可行性（自产/外协不超月度上限 + 期初结转≤期初库存总量）
carry_total = sum(BEGIN_INV.values())
own_conds = "AND(" + ",".join(
    f'SUMIFS({RD("H")},{RD("D")},"{m}")<={CAP_OWN[m]}' for m in PERIOD_MONTHS) + "," + \
    ",".join(f'SUMIFS({RD("I")},{RD("D")},"{m}")<={CAP_OUT[m]}' for m in PERIOD_MONTHS) + \
    f',SUM({RD("K")})<={carry_total})'
put(ws_cl, 18, 1, "产能可行性（自产/外协不超上限+结转≤期初库存）", bold=True)
for cc in range(2, 7):
    put(ws_cl, 18, cc, "—")
put(ws_cl, 18, 7,
    (f"=IF({own_conds},\"通过\",\"不通过\")", "通过"))
# r20 起渠道需求结构核对
put(ws_cl, 20, 1, "渠道需求结构核对（4渠道×3月，金额=附件03登记值）", bold=True)
ch_head = ["渠道", "计划月份", "需求金额（元）", "当月SKU需求金额（元）", "差异（元）", "判定"]
for ccol, h in enumerate(ch_head, 1):
    put(ws_cl, 21, ccol, h, bold=True, fill=HDR_FILL)
CH_FIRST = 22
for i, r in enumerate(channel_rows):
    rr = CH_FIRST + i
    sku_amt_row = MON_ROW[r["month"]]
    vals = [
        r["channel"], r["month"], r["amt"],
        (f"=C{sku_amt_row}", MONTH_DEMAND_AMT[r["month"]]),
        (f"=ROUND(C{rr}-D{rr},2)", Decimal("0")),
        (f'=IF(ABS(E{rr})<0.005,"闭合","不闭合")', "闭合"),
    ]
    for col, val in enumerate(vals, 1):
        put(ws_cl, rr, col, val, fmt=NUM2_FMT if col in (3, 4, 5) else None)
CH_LAST = CH_FIRST + len(channel_rows) - 1   # 33
CH_TOT = CH_LAST + 1                          # 34
put(ws_cl, CH_TOT, 1, "合计", bold=True)
put(ws_cl, CH_TOT, 3, (f"=SUM(C{CH_FIRST}:C{CH_LAST})", TOTAL_DEMAND_AMT), fmt=NUM2_FMT, bold=True)
put(ws_cl, CH_TOT, 4, (f"=SUM(D{CH_FIRST}:D{CH_LAST})", TOTAL_DEMAND_AMT), fmt=NUM2_FMT, bold=True)
put(ws_cl, CH_TOT, 5, "—"); put(ws_cl, CH_TOT, 6, "—")
put(ws_cl, CH_TOT + 1, 1, "渠道核对结论", bold=True)
put(ws_cl, CH_TOT + 1, 2, "—"); put(ws_cl, CH_TOT + 1, 3, "—"); put(ws_cl, CH_TOT + 1, 4, "—")
put(ws_cl, CH_TOT + 1, 5, "—")
put(ws_cl, CH_TOT + 1, 6, "—")
put(ws_cl, CH_TOT + 1, 7,
    (f'=IF(COUNTIF(F{CH_FIRST}:F{CH_LAST},"不闭合")=0,"闭合","不闭合")', "闭合"))
CLS_CONCL_ROW = CH_TOT + 3   # 37
put(ws_cl, CLS_CONCL_ROW, 1, "归集闭合校验综合结论", bold=True)
for cc in range(2, 7):
    put(ws_cl, CLS_CONCL_ROW, cc, "—")
put(ws_cl, CLS_CONCL_ROW, 7,
    (f'=IF(AND(COUNTIF(G{CLS_M_FIRST}:G{CLS_M_LAST},"不闭合")=0,G17="闭合",G18="通过",'
     f'G{CH_TOT+1}="闭合"),"闭合","不闭合")', "闭合"))
CLS_CONCL_CELL = f"{CLS}!B{CLS_CONCL_ROW}"
CLS_GAP_CELL = f"{CLS}!G17"
CLS_CAP_CELL = f"{CLS}!G18"
CLS_CH_CELL = f"{CLS}!G{CH_TOT+1}"
autowidth(ws_cl, [30, 14, 14, 14, 14, 12, 10])
wrap_all(ws_cl)
print("closure sheet done; concl row", CLS_CONCL_ROW)

# ---- Sheet 审批路由判定 ----
SRT = "'审批路由判定'"
ws_cl2 = ws_rt  # alias
put(ws_rt, 1, 1, f"{ENTITY} · 供需平衡方案审批路由判定（{PLAN_CODE}）").font = TITLE_FONT
ws_rt.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
put(ws_rt, 3, 1, "前置门禁校验", bold=True)
ws_rt.merge_cells(start_row=3, start_column=1, end_row=3, end_column=4)
g_head = ["校验项", "结论", "依据"]
for ccol, h in enumerate(g_head, 1):
    put(ws_rt, 4, ccol, h, bold=True, fill=HDR_FILL)
gate_rows = [
    ("要件核验", (f"={ELE}!B{EL_CONCL}", "不通过"),
     "四段16要素：必备12项齐备11项，REQ-S3采购到货计划缺失"),
    ("材料完整性", (f"={MAT}!B{MT_CONCL}", "不通过"),
     "8项材料：必备5项齐备4项，MAT-02供给能力说明待补"),
    ("勾稽闭合", (f"={CLS}!B{CLS_CONCL_ROW}", "闭合"),
     "六项指标四层级+渠道结构+产能可行性全部闭合"),
]
for i, (name, verdict, basis) in enumerate(gate_rows):
    rr = 5 + i
    put(ws_rt, rr, 1, name, bold=True)
    put(ws_rt, rr, 2, verdict)
    put(ws_rt, rr, 3, basis)
    ws_rt.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=4)
put(ws_rt, 8, 1, "前置校验综合", bold=True)
put(ws_rt, 8, 2, ('=IF(AND(B5="通过",B6="通过",B7="闭合"),"通过","不通过")', "不通过"))
put(ws_rt, 8, 3, "三项全部通过才进入审批路由", )
ws_rt.merge_cells(start_row=8, start_column=3, end_row=8, end_column=4)
put(ws_rt, 10, 1, "金额分级", bold=True)
a_head = ["项目", "数值", "说明"]
for ccol, h in enumerate(a_head, 1):
    put(ws_rt, 11, ccol, h, bold=True, fill=HDR_FILL)
put(ws_rt, 12, 1, "需求预测金额合计（元）", bold=True)
put(ws_rt, 12, 2, (f"={G_TOT_AMT_CELL}", TOTAL_DEMAND_AMT), fmt=NUM2_FMT)
put(ws_rt, 12, 3, "12个SKU×3个月需求口径（零售）")
put(ws_rt, 13, 1, "基础审批层级（数值）", bold=True)
put(ws_rt, 13, 2, (f"=IF(B12<={AMT_L2_MAX},2,IF(B12<={AMT_L3_MAX},3,4))", 3), fmt=INT_FMT)
put(ws_rt, 13, 3, "≤800万→2；(800万,1400万]→3；>1400万→4")
put(ws_rt, 14, 1, "基础审批层级（名称）", bold=True)
put(ws_rt, 14, 2,
    ('=IF(B13=2,"L2 商品中心负责人审批",IF(B13=3,"L3 供应链与商品联合审批会","L4 经营管理委员会"))',
     "L3 供应链与商品联合审批会"))
put(ws_rt, 14, 3, "金额分级结果")
put(ws_rt, 16, 1, "风险升级测算", bold=True)
r_head = ["判据", "实测值", "阈值", "是否触发"]
for ccol, h in enumerate(r_head, 1):
    put(ws_rt, 17, ccol, h, bold=True, fill=HDR_FILL)
put(ws_rt, 18, 1, "严重缺口SKU数（缺口率>20%）", bold=True)
put(ws_rt, 18, 2, (f"={SEVERE_CNT_CELL}", TIER_COUNT["严重缺口"]), fmt=INT_FMT)
put(ws_rt, 18, 3, f"≥{SEVERE_MIN}")
put(ws_rt, 18, 4, (f'=IF(B18>={SEVERE_MIN},"触发","未触发")', "触发"))
put(ws_rt, 19, 1, "新增事项SKU数（新增产能/新供应商）", bold=True)
put(ws_rt, 19, 2, (f"={NEW_CNT_CELL}", len(NEW_ITEM_SKUS)), fmt=INT_FMT)
put(ws_rt, 19, 3, f"≥{NEWITEM_MIN}")
put(ws_rt, 19, 4, (f'=IF(B19>={NEWITEM_MIN},"触发","未触发")', "触发"))
put(ws_rt, 20, 1, "升级次数", bold=True)
put(ws_rt, 20, 2, ('=IF(D18="触发",1,0)+IF(D19="触发",1,0)', 2), fmt=INT_FMT)
put(ws_rt, 20, 3, "0~2，两项可叠加")
put(ws_rt, 20, 4, "—")
put(ws_rt, 21, 1, "路由级（封顶L4）", bold=True)
put(ws_rt, 21, 2, ("=MIN(B13+B20,4)", 4), fmt=INT_FMT)
put(ws_rt, 21, 3, "基础层级+升级次数，封顶4")
put(ws_rt, 21, 4, "—")
put(ws_rt, 22, 1, "路由层级名称", bold=True)
put(ws_rt, 22, 2,
    ('=IF(B21=2,"L2 商品中心负责人审批",IF(B21=3,"L3 供应链与商品联合审批会","L4 经营管理委员会"))',
     "L4 经营管理委员会"))
put(ws_rt, 22, 3, "路由预审结果")
put(ws_rt, 23, 1, "会签要求", bold=True)
put(ws_rt, 23, 2,
    ('=IF(B21>=3,"财务会签；L4另须经营管理委员会列席","部门负责人会签")',
     "财务会签；L4另须经营管理委员会列席"))
put(ws_rt, 23, 3, "按路由层级确定")
put(ws_rt, 25, 1, "最终处置", bold=True)
ws_rt.merge_cells(start_row=25, start_column=1, end_row=25, end_column=4)
put(ws_rt, 26, 1, "最终处置结论", bold=True)
put(ws_rt, 26, 2,
    ('=IF(B8="不通过","退回补正，不进入审批","提交"&B22&"审批")', "退回补正，不进入审批"))
put(ws_rt, 26, 3, "前置门禁不通过优先于路由结果")
ws_rt.merge_cells(start_row=26, start_column=3, end_row=26, end_column=4)
autowidth(ws_rt, [26, 16, 14, 30])
wrap_all(ws_rt)
print("routing sheet done")

# ---- Sheet 提交清单总览 ----
put(ws_ov, 1, 1, f"{ENTITY} · {PLAN_CODE} 供需平衡方案审批提交清单总览").font = TITLE_FONT
ws_ov.merge_cells(start_row=1, start_column=1, end_row=1, end_column=5)
put(ws_ov, 3, 1, "方案基本信息", bold=True)
ws_ov.merge_cells(start_row=3, start_column=1, end_row=3, end_column=5)
info_head = ["项目", "内容"]
for ccol, h in enumerate(info_head, 1):
    put(ws_ov, 4, ccol, h, bold=True, fill=HDR_FILL)
ov_info = [
    ("方案编号", PLAN_CODE),
    ("方案名称", f"{ENTITY} 2026年Q3分月供需平衡方案"),
    ("计划周期", "2026-07-01至2026-09-30（7/8/9三个月）"),
    ("计划范围", f"{N_SKUS}个SKU×{N_MONTHS}个月={N_DETAIL}行供需明细"),
    ("编制部门", "商品中心计划组"),
    ("复核部门", "商品中心"),
    ("本次提交日期", SUBMIT_DATE.isoformat()),
    ("计划生效日期", EFFECT_DATE.isoformat()),
    ("审批目标完成", APPROVE_TARGET.isoformat()),
    ("补正截止", FIX_DEADLINE.isoformat()),
    ("申报口径", "需求=分SKU分月预测量×需求单价；供给=自产+外协+采购+期初结转"),
]
for i, (k, v) in enumerate(ov_info):
    rr = 5 + i
    put(ws_ov, rr, 1, k, bold=True)
    put(ws_ov, rr, 2, v)
    ws_ov.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=5)
OV_GATE_ROW = 5 + len(ov_info) + 2   # 18
put(ws_ov, OV_GATE_ROW, 1, "核验与路由结论", bold=True)
ws_ov.merge_cells(start_row=OV_GATE_ROW, start_column=1, end_row=OV_GATE_ROW, end_column=5)
gh = ["核验项目", "结论", "依据/说明"]
for ccol, h in enumerate(gh, 1):
    put(ws_ov, OV_GATE_ROW + 1, ccol, h, bold=True, fill=HDR_FILL)
ov_gate = [
    ("要件核验", (f"={ELE}!B{EL_CONCL}", "不通过"), "四段16要素必备齐备率91.6667%，REQ-S3缺失"),
    ("材料完整性", (f"={MAT}!B{MT_CONCL}", "不通过"), "必备5项齐备4项，MAT-02待补"),
    ("勾稽闭合", (f"={CLS}!B{CLS_CONCL_ROW}", "闭合"), "六项指标四层级+渠道+产能全部闭合"),
    ("前置校验综合", ('=IF(AND(B%d="通过",B%d="通过",B%d="闭合"),"通过","不通过")' % (
        OV_GATE_ROW + 2, OV_GATE_ROW + 3, OV_GATE_ROW + 4), "不通过"), "三项全部通过才进入路由"),
    ("路由预审层级", (f"={SRT}!B22", "L4 经营管理委员会"), "金额L3+两项升级封顶L4"),
    ("最终处置", (f"={SRT}!B26", "退回补正，不进入审批"), "前置门禁不通过优先"),
]
for i, (name, verdict, basis) in enumerate(ov_gate):
    rr = OV_GATE_ROW + 2 + i
    put(ws_ov, rr, 1, name, bold=True)
    put(ws_ov, rr, 2, verdict)
    put(ws_ov, rr, 3, basis)
    ws_ov.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=5)
OV_FIX_ROW = OV_GATE_ROW + 2 + len(ov_gate) + 1   # 26
put(ws_ov, OV_FIX_ROW, 1, "退回补正事项清单", bold=True)
ws_ov.merge_cells(start_row=OV_FIX_ROW, start_column=1, end_row=OV_FIX_ROW, end_column=5)
fx_head = ["序号", "退回/补正事项", "类别", "责任方", "补正要求"]
for ccol, h in enumerate(fx_head, 1):
    put(ws_ov, OV_FIX_ROW + 1, ccol, h, bold=True, fill=HDR_FILL)
fix_items = [
    ("REQ-S3 采购到货计划缺失", "要件（必备）", "商品中心计划组",
     "按月拆分采购到货量至SKU×月份并与供给明细勾稽"),
    ("MAT-02 供给能力说明待补", "材料（必备）", "供应链管理部",
     "提交产能与采购排期终稿并附供应商确认"),
    ("REQ-G4 缺口原因归因待补", "要件（选备）", "商品中心计划组",
     "补充严重/中等缺口SKU成因分析"),
    ("REQ-R3 资源需求测算待补", "要件（选备）", "商品中心计划组",
     "量化追加产能/采购/物流资源与预算测算"),
    ("MAT-07 财务影响测算待补", "材料（选备）", "财务共享中心",
     "完成方案成本与毛利影响测算"),
]
for i, item in enumerate(fix_items):
    rr = OV_FIX_ROW + 2 + i
    put(ws_ov, rr, 1, i + 1, fmt=INT_FMT)
    for ccol, v in enumerate(item, 2):
        put(ws_ov, rr, ccol, v)
OV_NOTE_ROW = OV_FIX_ROW + 2 + len(fix_items) + 1
put(ws_ov, OV_NOTE_ROW, 1, "重新提交安排", bold=True)
ws_ov.merge_cells(start_row=OV_NOTE_ROW, start_column=1, end_row=OV_NOTE_ROW, end_column=2)
put(ws_ov, OV_NOTE_ROW, 3,
    "补正截止2026-06-30；补正后重新提交并重走商品中心复核与本次核验流程；"
    "路由预审结果（L4经营管理委员会）供补正后参考，最终以重新提交时复核为准。")
ws_ov.merge_cells(start_row=OV_NOTE_ROW, start_column=3, end_row=OV_NOTE_ROW, end_column=5)
autowidth(ws_ov, [18, 30, 40, 18, 30])
wrap_all(ws_ov)
print("overview sheet done")

# ---- Sheet 审批提交报告 ----
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · {PLAN_CODE} 供需平衡方案审批提交核验报告").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
severe_txt = "、".join(f"{c}（缺口率{SKU_GAP[c]['gap_rate'] * 100:.1f}%）" for c in SEVERE_SKUS)
rep_lines = [
    ("一、提交背景与核验范围",
     f"本次提交为{ENTITY} 2026年Q3（2026-07/08/09三个月）分月供需平衡方案审批，"
     f"方案编号{PLAN_CODE}，覆盖{N_SKUS}个SKU、{N_MONTHS}个月、{N_DETAIL}行SKU×月供需明细，"
     f"编制部门为商品中心计划组，复核部门为商品中心，本次提交日期{SUBMIT_DATE.isoformat()}，"
     f"计划生效日期{EFFECT_DATE.isoformat()}，审批目标完成{APPROVE_TARGET.isoformat()}，"
     f"补正截止{FIX_DEADLINE.isoformat()}。核验依据为附件01任务总账与申报登记、附件02要件规范、"
     "附件03需求预测台账、附件04供给能力与库存台账、附件05审批路由与材料清单规范。"),
    ("二、要件核验结论",
     f"供需平衡方案四段16要素中，必备要素12项齐备11项、缺失1项：REQ-S3采购到货计划仅提供季度汇总，"
     "未按月拆分至SKU×月份，缺月度到货排期，判定不满足验收口径；选备要素4项中REQ-D4、REQ-R4已提交，"
     "REQ-G4缺口原因归因与REQ-R3资源需求测算缺失，记为待补充不阻断。必备齐备率91.6667%，"
     "要件核验结论为不通过，方案要件存在必备缺项，须补正后重新核验。"),
    ("三、材料完整性结论",
     "审批材料8项中，必备材料5项齐备4项：MAT-02供给能力说明仅提交初稿、产能与采购排期终稿未定，"
     "判定不通过；选备材料3项中MAT-05已提交、MAT-06因本期方案口径调整无同口径上期方案予以豁免、"
     "MAT-07财务影响测算待补。必备齐备率80.0000%，材料完整性结论为不通过。"),
    ("四、供需测算结果",
     f"方案需求预测量合计{TOTAL_DEMAND_QTY:,}件、需求金额合计{TOTAL_DEMAND_AMT:,.2f}元；"
     f"供给合计量{TOTAL_SUPPLY_QTY:,}件、供给金额合计{TOTAL_SUPPLY_AMT:,.2f}元；"
     f"缺口量合计{TOTAL_GAP_QTY:,}件、缺口金额合计{TOTAL_GAP_AMT:,.2f}元，整体覆盖率{OVERALL_COV * 100:.4f}%。"
     f"SKU级缺口分级：严重缺口4个（{severe_txt}）、中等缺口3个（含BB-FD-001缺口率恰=20.0000%压线判中等）、"
     "轻微缺口3个、无缺口（供给结余）2个。月度看8月为需求与供给双高峰，9月供给缺口相对收窄。"),
    ("五、审批路由预审",
     f"按附件05路由规则先判前置门禁：要件核验不通过、材料完整性不通过、勾稽闭合通过，"
     f"前置校验综合结论为不通过，不进入审批路由。金额分级测算：需求金额合计{TOTAL_DEMAND_AMT:,.2f}元，"
     "落在(800万,1400万]区间，基础审批层级为L3供应链与商品联合审批会；风险升级测算："
     f"严重缺口SKU数{TIER_COUNT['严重缺口']}个≥3触发升级，新增产能/新供应商SKU数{len(NEW_ITEM_SKUS)}个≥2触发升级，"
     "两项叠加后路由级封顶为L4经营管理委员会（会签要求：财务会签+经营管理委员会列席）。"
     "路由预审仅供补正后参考，最终以重新提交时复核为准。"),
    ("六、退回补正要求",
     "本次提交退回补正，不进入审批。退回事项：必办2项——REQ-S3采购到货计划按月拆分至SKU×月份并勾稽、"
     "MAT-02供给能力说明提交产能与采购排期终稿；建议补充3项——REQ-G4缺口原因归因、REQ-R3资源需求测算、"
     "MAT-07财务影响测算。补正截止2026-06-30，补正后重新提交并重走商品中心复核与本次核验流程。"),
    ("七、核验纪律说明",
     "本底稿全部金额按Decimal+ROUND_HALF_UP保留2位小数、比例保留6位小数；缺口率恰压线按低档判定"
     "（BB-FD-001恰=20.0000%判中等缺口而非严重缺口）；期初库存结转总量3450件恰等于期初库存总量上限，"
     "按闭区间判定可行；归集闭合校验覆盖需求量/需求金额/供给量/供给金额/缺口量/缺口金额六项指标"
     "在明细、SKU、月度、公司四个层级的逐级加总，最大绝对差0.00元，渠道结构月度合计与SKU月度合计一致，"
     "产能可行性全部通过，勾稽闭合结论为闭合。"),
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
        ws.row_dimensions[r].height = max(30, 16 * (len(para) // 55 + 1))
        r += 1
    r += 1
autowidth(ws, [24, 110])
print("report sheet done")

# ============================================================
# 十四、保存交付物并做语义复核
# ============================================================
DELIV = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV, exist_ok=True)
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_Q3供需平衡方案审批提交底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核：重读交付物，对所有公式单元格用 Python 复算关键值
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_d2 = wb2["SKU供需明细"];  ws_dv = wbv["SKU供需明细"]
ws_g2 = wb2["缺口分级与建议"]; ws_gv = wbv["缺口分级与建议"]
ws_e2 = wb2["要件核验矩阵"]; ws_ev = wbv["要件核验矩阵"]
ws_m2 = wb2["材料完整性清单"]; ws_mv = wbv["材料完整性清单"]
ws_c2 = wb2["归集闭合校验"]; ws_cv = wbv["归集闭合校验"]
ws_r2 = wb2["审批路由判定"]; ws_rv = wbv["审批路由判定"]
ws_o2 = wb2["提交清单总览"]; ws_ovv = wbv["提交清单总览"]

errors = []
def cellnum(wsx, coord):
    v = wsx[coord].value
    return D(v) if v is not None else None

# 1) 明细行数与合计
n_rows = sum(1 for i in range(D_FIRST, D_LAST + 1) if ws_dv.cell(row=i, column=1).value)
if n_rows != N_DETAIL:
    errors.append(f"明细行数 {n_rows} != {N_DETAIL}")
for col, exp in [("E", TOTAL_DEMAND_QTY), ("G", TOTAL_DEMAND_AMT), ("L", TOTAL_SUPPLY_QTY),
                 ("N", TOTAL_SUPPLY_AMT), ("O", TOTAL_GAP_QTY), ("R", TOTAL_GAP_AMT)]:
    v = cellnum(ws_dv, f"{col}{D_TOT}")
    if v is None or abs(v - D(exp)) > Decimal("0.005"):
        errors.append(f"明细合计{col}{D_TOT}={v} 期望{exp}")
# 2) SKU层合计=明细合计
for col, exp in [("F", TOTAL_DEMAND_QTY), ("G", TOTAL_DEMAND_AMT), ("H", TOTAL_SUPPLY_QTY),
                 ("I", TOTAL_SUPPLY_AMT), ("J", TOTAL_GAP_QTY), ("M", TOTAL_GAP_AMT)]:
    v = cellnum(ws_gv, f"{col}{T_TOT}")
    if v is None or abs(v - D(exp)) > Decimal("0.005"):
        errors.append(f"SKU层合计{col}{T_TOT}={v} 期望{exp}")
# 3) 分级计数与恰压线判例
if ws_gv[f"B{G_SEVERE_CNT}"].value != TIER_COUNT["严重缺口"]:
    errors.append(f"严重缺口计数={ws_gv[f'B{G_SEVERE_CNT}'].value}")
if ws_gv[f"B{G_NEW_CNT}"].value != len(NEW_ITEM_SKUS):
    errors.append("新增事项计数不符")
# FD-001 判定=中等缺口
fd_row = T_FIRST + SKU_CODES.index("BB-FD-001")
if ws_gv.cell(row=fd_row, column=14).value != "中等缺口":
    errors.append(f"BB-FD-001判定={ws_gv.cell(row=fd_row, column=14).value}")
# 4) 要件/材料结论
if ws_ev[f"B{EL_CONCL}"].value != "不通过":
    errors.append(f"要件结论={ws_ev[f'B{EL_CONCL}'].value}")
if ws_mv[f"B{MT_CONCL}"].value != "不通过":
    errors.append(f"材料结论={ws_mv[f'B{MT_CONCL}'].value}")
# 5) 闭合校验全闭合
for i in range(CLS_M_FIRST, CLS_M_LAST + 1):
    if ws_cv.cell(row=i, column=7).value != "闭合":
        errors.append(f"闭合校验行{i}判定={ws_cv.cell(row=i, column=7).value}")
        break
for rr, col in [(17, 7), (18, 7), (CH_TOT + 1, 7), (CLS_CONCL_ROW, 7)]:
    v = ws_cv.cell(row=rr, column=col).value
    if v != "闭合" and not (rr == 18 and v == "通过"):
        errors.append(f"闭合校验G{rr}={v}")
# 6) 路由与总览
if ws_rv["B22"].value != "L4 经营管理委员会":
    errors.append(f"路由层级={ws_rv['B22'].value}")
if ws_rv["B26"].value != "退回补正，不进入审批":
    errors.append(f"最终处置={ws_rv['B26'].value}")
if ws_ovv.cell(row=OV_GATE_ROW + 5, column=2).value != "不通过":
    errors.append(f"总览前置校验={ws_ovv.cell(row=OV_GATE_ROW + 5, column=2).value}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十五、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "plan_code": PLAN_CODE,
    "period": "2026-07/08/09",
    "skus": N_SKUS,
    "months": N_MONTHS,
    "detail_rows": N_DETAIL,
    "total_demand_qty": TOTAL_DEMAND_QTY,
    "total_demand_amt": float(TOTAL_DEMAND_AMT),
    "total_supply_qty": TOTAL_SUPPLY_QTY,
    "total_supply_amt": float(TOTAL_SUPPLY_AMT),
    "total_gap_qty": TOTAL_GAP_QTY,
    "total_gap_amt": float(TOTAL_GAP_AMT),
    "overall_coverage": float(OVERALL_COV),
    "overall_gap_rate": float(OVERALL_GAP_RATE),
    "tier_counts": dict(TIER_COUNT),
    "severe_skus": SEVERE_SKUS,
    "new_item_skus": NEW_ITEM_SKUS,
    "boundary_sku": "BB-FD-001",
    "boundary_gap_rate": float(SKU_GAP["BB-FD-001"]["gap_rate"]),
    "element_verdict": "不通过",
    "element_must_total": ELEM_MUST,
    "element_must_pass": ELEM_MUST - EL_MUST_NOTPASS,
    "element_opt_pending": EL_OPT_PENDING,
    "material_verdict": "不通过",
    "material_must_total": MAT_MUST,
    "material_must_pass": MAT_MUST - MAT_MUST_NOTPASS,
    "material_opt_pending": MAT_OPT_PENDING,
    "material_waived": MAT_WAIVED,
    "gate_verdict": "不通过",
    "amount_level_base": 3,
    "escalations": 2,
    "route_level_preview": 4,
    "route_level_name": "L4 经营管理委员会",
    "final_disposition": "退回补正，不进入审批",
    "channel_totals": {k: float(v) for k, v in CH_TOTAL.items()},
    "monthly_demand_amt": {k: float(v) for k, v in MONTH_DEMAND_AMT.items()},
    "monthly_supply_amt": {k: float(v) for k, v in MONTH_SUPPLY_AMT.items()},
    "attachments": [
        "附件01_供需方案审批任务总账.xlsx",
        "附件02_供需平衡方案要件规范.xlsx",
        "附件03_月度需求预测明细台账.xlsx",
        "附件04_供给能力与库存台账.xlsx",
        "附件05_审批路由与材料清单规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_Q3供需平衡方案审批提交底稿.xlsx",
    "assertions": {
        "skus_eq_12": N_SKUS == 12,
        "detail_rows_eq_36": N_DETAIL == 36,
        "demand_qty_eq_99500": TOTAL_DEMAND_QTY == 99500,
        "demand_amt_eq": TOTAL_DEMAND_AMT == Decimal("11570500.00"),
        "amount_in_l3_band": AMT_L2_MAX < TOTAL_DEMAND_AMT <= AMT_L3_MAX,
        "supply_qty_eq": TOTAL_SUPPLY_QTY == TOTAL_DEMAND_QTY - sum(GAP_QTY.values()),
        "gap_qty_eq": TOTAL_GAP_QTY == 11351,
        "tier_counts_closed": sum(TIER_COUNT.values()) == N_SKUS,
        "severe_eq_4": TIER_COUNT["严重缺口"] == 4,
        "moderate_eq_3": TIER_COUNT["中等缺口"] == 3,
        "minor_eq_3": TIER_COUNT["轻微缺口"] == 3,
        "surplus_eq_2": TIER_COUNT["无缺口"] == 2,
        "boundary_exact_020": SKU_GAP["BB-FD-001"]["gap_rate"] == Decimal("0.200000"),
        "boundary_verdict": SKU_GAP["BB-FD-001"]["verdict"] == "中等缺口",
        "severe_ge_3": TIER_COUNT["严重缺口"] >= SEVERE_MIN,
        "new_items_ge_2": len(NEW_ITEM_SKUS) >= NEWITEM_MIN,
        "element_must_12": ELEM_MUST == 12,
        "element_must_missing_1": EL_MUST_NOTPASS == 1,
        "element_opt_missing_2": EL_OPT_PENDING == 2,
        "material_must_5": MAT_MUST == 5,
        "material_must_pending_1": MAT_MUST_NOTPASS == 1,
        "channel_months_close": all(
            q2(sum(r["amt"] for r in channel_rows if r["month"] == m)) == MONTH_DEMAND_AMT[m]
            for m in PERIOD_MONTHS),
        "channel_total_close": q2(sum(r["amt"] for r in channel_rows)) == TOTAL_DEMAND_AMT,
        "capacity_ok": all(CH_OWN_M[m] <= CAP_OWN[m] and CH_OUT_M[m] <= CAP_OUT[m]
                          for m in PERIOD_MONTHS),
        "detail_net_eq_total": abs(sum(D(ws_dv.cell(row=i, column=15).value or 0)
                                       for i in range(D_FIRST, D_LAST + 1)) - D(TOTAL_GAP_QTY)) <= Decimal("0.005"),
        "closure_all_closed": all(
            ws_cv.cell(row=i, column=7).value == "闭合"
            for i in range(CLS_M_FIRST, CLS_M_LAST + 1)),
        "concl_closed": ws_cv.cell(row=CLS_CONCL_ROW, column=7).value == "闭合",
        "gate_not_pass": ws_rv["B26"].value == "退回补正，不进入审批",
    },
}
# 公式缓存核对（节点计数 + 回读缓存值比对）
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
# 禁用品牌词扫描（xlsx 内部 XML 全量）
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
assert all(stats["assertions"].values())
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")
print("ALL DONE")



