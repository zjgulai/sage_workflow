#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037497002921771 库存分配与调拨工作流 > 评估库存分配优先级（P2，meta_hit=false）
场景：棉朵BloomBaby 日常销售周期常规库存分配。按销量预测、库存覆盖周数、毛利贡献、
      断货风险排序，输出常规分配序列；不包含大促锁库、峰值需求或物流截仓时效。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份真实公式 xlsx + tmp/spec.json + tmp/stats.json
"""
import json
import os
import random
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
DOCS = os.path.join(ROOT, "docs", "tasks")
for d in (ATT, DEL, DOCS):
    os.makedirs(d, exist_ok=True)

TID = "7709037497002921771"
ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
S2 = "库存分配与调拨工作流"
S3 = "评估库存分配优先级"
INDUSTRY = "零售电商"
CYCLE_START = date(2026, 4, 6)
CYCLE_END = date(2026, 5, 3)
CYCLE_DAYS = (CYCLE_END - CYCLE_START).days + 1
N_WEEKS = 4
SNAPSHOT_DATE = date(2026, 4, 3)
REPORT_DATE = date(2026, 4, 4)
GENERATED_DATE = date(2026, 12, 4)

W_DEMAND = Decimal("0.30")
W_COVERAGE = Decimal("0.25")
W_MARGIN = Decimal("0.20")
W_RISK = Decimal("0.25")
assert W_DEMAND + W_COVERAGE + W_MARGIN + W_RISK == Decimal("1.00")
COVERAGE_TARGET_WEEKS = Decimal("4")
RISK_HIGH = Decimal("40")
RISK_MID = Decimal("20")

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
NUM4_FMT = "#,##0.0000"
RATIO6_FMT = "0.000000"
PCT2_FMT = "0.00%"
PCT6_FMT = "0.000000%"
SCORE_FMT = "0.000000"


def D(x):
    return Decimal(str(x))


def q2(x):
    return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q4(x):
    return D(x).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def q6(x):
    return D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def money(v):
    return q2(v)


def ratio6(a, b):
    return float(q6(D(a) / D(b))) if D(b) != 0 else 0.0


def pct_text(v):
    return f"{q6(D(v) * 100):.6f}%"


def score100(numer, denom):
    return float(q6(D(numer) * 100 / D(denom))) if D(denom) != 0 else 0.0


def autowidth(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def wrap_all(ws, min_row=2):
    for row in ws.iter_rows(min_row=min_row):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="center")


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
    wrap_all(ws, min_row=header_row)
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
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    fmap[(wsx.title, cell.coordinate)] = cell.value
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
        if isinstance(exp, (int, float, Decimal)) and isinstance(cval, (int, float)):
            if abs(float(cval) - float(exp)) > 1e-7:
                errors.append(f"{key[0]}!{key[1]} 缓存 {cval!r} != {exp!r}")
        elif cval != exp:
            errors.append(f"{key[0]}!{key[1]} 缓存 {cval!r} != {exp!r}")
    return errors

# ============================================================
# 二、渠道、仓组、品类与输入事实生成
# ============================================================
WAREHOUSES = [
    {"code": "WH-EA", "name": "华东中心仓", "city": "上海", "site": "上海青浦仓组"},
    {"code": "WH-NC", "name": "华北中心仓", "city": "北京", "site": "北京通州仓组"},
    {"code": "WH-SC", "name": "华南中心仓", "city": "广州", "site": "广州黄埔仓组"},
]
WH_BY_CODE = {w["code"]: w for w in WAREHOUSES}

CHANNELS = [
    {"code": "CH-TM", "name": "天猫旗舰店", "wh": "WH-EA", "ctype": "平台电商", "price_mult": Decimal("1.00"), "fee_add": Decimal("1.20"), "vol": Decimal("0.160")},
    {"code": "CH-WX", "name": "私域小程序", "wh": "WH-EA", "ctype": "私域直营", "price_mult": Decimal("0.97"), "fee_add": Decimal("0.60"), "vol": Decimal("0.180")},
    {"code": "CH-JD", "name": "京东自营店", "wh": "WH-NC", "ctype": "平台电商", "price_mult": Decimal("1.02"), "fee_add": Decimal("1.50"), "vol": Decimal("0.140")},
    {"code": "CH-MS", "name": "社区团购渠道", "wh": "WH-NC", "ctype": "社区团购", "price_mult": Decimal("0.92"), "fee_add": Decimal("0.30"), "vol": Decimal("0.240")},
    {"code": "CH-DY", "name": "抖音旗舰店", "wh": "WH-SC", "ctype": "兴趣电商", "price_mult": Decimal("0.95"), "fee_add": Decimal("1.80"), "vol": Decimal("0.260")},
    {"code": "CH-KS", "name": "快手小店", "wh": "WH-SC", "ctype": "兴趣电商", "price_mult": Decimal("0.93"), "fee_add": Decimal("1.60"), "vol": Decimal("0.250")},
]
CH_BY_CODE = {c["code"]: c for c in CHANNELS}

CATS = [
    {"code": "DIAPER", "name": "纸尿裤与湿巾", "price": Decimal("89.00"), "cost": Decimal("58.00"), "fee": Decimal("4.80"), "lead": 5, "vol_add": Decimal("0.010")},
    {"code": "CARE", "name": "婴童洗护", "price": Decimal("69.00"), "cost": Decimal("39.00"), "fee": Decimal("4.20"), "lead": 6, "vol_add": Decimal("0.020")},
    {"code": "FEED", "name": "喂养用品", "price": Decimal("119.00"), "cost": Decimal("72.00"), "fee": Decimal("6.30"), "lead": 7, "vol_add": Decimal("0.015")},
    {"code": "SLEEP", "name": "寝居用品", "price": Decimal("299.00"), "cost": Decimal("185.00"), "fee": Decimal("18.00"), "lead": 9, "vol_add": Decimal("0.030")},
    {"code": "APPAREL", "name": "棉品服饰", "price": Decimal("139.00"), "cost": Decimal("78.00"), "fee": Decimal("8.20"), "lead": 8, "vol_add": Decimal("0.035")},
    {"code": "MATER", "name": "孕产用品", "price": Decimal("169.00"), "cost": Decimal("98.00"), "fee": Decimal("9.10"), "lead": 10, "vol_add": Decimal("0.025")},
]
CAT_BY_CODE = {c["code"]: c for c in CATS}

BASE_WEEKLY = {
    "CH-TM": {"DIAPER": 420, "CARE": 260, "FEED": 180, "SLEEP": 80, "APPAREL": 150, "MATER": 95},
    "CH-WX": {"DIAPER": 180, "CARE": 140, "FEED": 95, "SLEEP": 45, "APPAREL": 90, "MATER": 70},
    "CH-JD": {"DIAPER": 350, "CARE": 210, "FEED": 160, "SLEEP": 70, "APPAREL": 120, "MATER": 80},
    "CH-MS": {"DIAPER": 120, "CARE": 80, "FEED": 70, "SLEEP": 25, "APPAREL": 55, "MATER": 0},
    "CH-DY": {"DIAPER": 300, "CARE": 190, "FEED": 130, "SLEEP": 55, "APPAREL": 110, "MATER": 60},
    "CH-KS": {"DIAPER": 150, "CARE": 95, "FEED": 75, "SLEEP": 30, "APPAREL": 65, "MATER": 35},
}

# 仓组×品类目标覆盖周数：用于生成输入库存事实；评估结果仍由交付物公式实算。
TARGET_COVERAGE = {
    ("WH-EA", "DIAPER"): Decimal("3.0"),
    ("WH-EA", "CARE"): Decimal("2.4"),
    ("WH-EA", "FEED"): Decimal("1.8"),
    ("WH-EA", "SLEEP"): Decimal("4.6"),
    ("WH-EA", "APPAREL"): Decimal("3.8"),
    ("WH-EA", "MATER"): Decimal("2.2"),
    ("WH-NC", "DIAPER"): Decimal("1.7"),
    ("WH-NC", "CARE"): Decimal("3.3"),
    ("WH-NC", "FEED"): Decimal("2.6"),
    ("WH-NC", "SLEEP"): Decimal("5.2"),
    ("WH-NC", "APPAREL"): Decimal("1.9"),
    ("WH-NC", "MATER"): Decimal("4.4"),
    ("WH-SC", "DIAPER"): Decimal("2.8"),
    ("WH-SC", "CARE"): Decimal("1.6"),
    ("WH-SC", "FEED"): Decimal("3.6"),
    ("WH-SC", "SLEEP"): Decimal("2.1"),
    ("WH-SC", "APPAREL"): Decimal("4.8"),
    ("WH-SC", "MATER"): Decimal("1.5"),
}
assert len(TARGET_COVERAGE) == len(WAREHOUSES) * len(CATS)


def week_info():
    out = []
    for i in range(N_WEEKS):
        st = CYCLE_START + timedelta(days=i * 7)
        out.append({"week": f"W{i + 1}", "start": st, "end": st + timedelta(days=6)})
    return out


WEEKS = week_info()


def object_key(ch_code, cat_code):
    return f"{ch_code}-{cat_code}"


def gen_forecast_rows():
    """生成 4 周×6渠道×6品类的日常销售预测，不含大促峰值系数。"""
    rng = random.Random(7800497002921771)
    rows = []
    factors = [Decimal("0.96"), Decimal("1.03"), Decimal("1.01"), Decimal("0.99")]
    seq = 1
    for wi, wk in enumerate(WEEKS):
        for ch in CHANNELS:
            for cat in CATS:
                base = BASE_WEEKLY[ch["code"]][cat["code"]]
                if base == 0:
                    qty = 0
                else:
                    jitter = Decimal(str(round(rng.uniform(0.94, 1.07), 4)))
                    qty = max(1, int((D(base) * factors[wi] * jitter).quantize(Decimal("1"), rounding=ROUND_HALF_UP)))
                rows.append({
                    "line": f"FR-{seq:04d}", "week": wk["week"], "start": wk["start"], "end": wk["end"],
                    "channel": ch["code"], "channel_name": ch["name"], "wh": ch["wh"],
                    "wh_name": WH_BY_CODE[ch["wh"]]["name"], "cat": cat["code"], "cat_name": cat["name"],
                    "qty": qty, "demand_type": "日常销售周期常规需求", "version": "FC-20260403-R",
                    "snapshot": SNAPSHOT_DATE,
                })
                seq += 1
    # 让 WH-EA×DIAPER 池需求可被4整除，从而构造覆盖周数恰=3.0000的边界判例。
    def tgt_total():
        return sum(r["qty"] for r in rows if r["wh"] == "WH-EA" and r["cat"] == "DIAPER")
    rem = tgt_total() % 4
    if rem:
        delta = (4 - rem) % 4
        cand = [r for r in rows if r["channel"] == "CH-TM" and r["cat"] == "DIAPER" and r["week"] == "W4"][0]
        cand["qty"] += delta
    assert tgt_total() % 4 == 0
    return rows


FORECAST_ROWS = gen_forecast_rows()
N_FORECAST_ROWS = len(FORECAST_ROWS)
assert N_FORECAST_ROWS == N_WEEKS * len(CHANNELS) * len(CATS) == 144


def build_price_risk():
    """生成渠道×品类的价格、成本、履约费和断货风险输入参数。"""
    out = {}
    wh_lane = {"WH-EA": 0, "WH-NC": 1, "WH-SC": 1}
    fill_base = {"CH-TM": Decimal("0.972"), "CH-WX": Decimal("0.978"), "CH-JD": Decimal("0.968"),
                 "CH-MS": Decimal("0.952"), "CH-DY": Decimal("0.946"), "CH-KS": Decimal("0.950")}
    for ch in CHANNELS:
        for cat in CATS:
            price = q2(cat["price"] * ch["price_mult"])
            cost = q2(cat["cost"])
            fee = q2(cat["fee"] + ch["fee_add"])
            contrib = q2(price - cost - fee)
            assert contrib > 0
            volatility = q6(ch["vol"] + cat["vol_add"])
            leadtime = cat["lead"] + wh_lane[ch["wh"]]
            fill = q6(fill_base[ch["code"]] - D(cat["lead"]) / Decimal("1000"))
            out[object_key(ch["code"], cat["code"])] = {
                "key": object_key(ch["code"], cat["code"]), "channel": ch["code"], "channel_name": ch["name"],
                "wh": ch["wh"], "wh_name": WH_BY_CODE[ch["wh"]]["name"],
                "cat": cat["code"], "cat_name": cat["name"], "price": price, "cost": cost,
                "fee": fee, "contrib": contrib, "volatility": volatility,
                "leadtime": leadtime, "fill": fill,
            }
    return out


OBJ_INPUT = build_price_risk()
for fr in FORECAST_ROWS:
    oi = OBJ_INPUT[object_key(fr["channel"], fr["cat"])]
    fr["price"] = oi["price"]
    fr["cost"] = oi["cost"]
    fr["fee"] = oi["fee"]
    fr["contrib"] = oi["contrib"]
    fr["sales_amount"] = q2(D(fr["qty"]) * oi["price"])
    fr["margin_amount"] = q2(D(fr["qty"]) * oi["contrib"])

# ============================================================
# 三、对象归集、仓组供给、评分与序列实算
# ============================================================
def iround(x):
    return int(D(x).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def aggregate_objects():
    objs = []
    for ch in CHANNELS:
        for cat in CATS:
            key = object_key(ch["code"], cat["code"])
            oi = OBJ_INPUT[key]
            lines = [r for r in FORECAST_ROWS if r["channel"] == ch["code"] and r["cat"] == cat["code"]]
            qty = sum(r["qty"] for r in lines)
            sales = q2(sum(r["sales_amount"] for r in lines))
            margin = q2(sum(r["margin_amount"] for r in lines))
            assert len(lines) == N_WEEKS
            row = dict(oi)
            row.update({
                "forecast_qty": qty,
                "forecast_sales": sales,
                "forecast_margin": margin,
                "avg_week_qty": q4(D(qty) / D(N_WEEKS)),
            })
            objs.append(row)
    return objs


OBJECTS = aggregate_objects()
N_OBJECTS = len(OBJECTS)
assert N_OBJECTS == len(CHANNELS) * len(CATS) == 36

POOLS = [(w["code"], c["code"]) for w in WAREHOUSES for c in CATS]
N_POOLS = len(POOLS)
assert N_POOLS == 18
POOL_DEMAND = {}
for wh, cat in POOLS:
    POOL_DEMAND[(wh, cat)] = sum(o["forecast_qty"] for o in OBJECTS if o["wh"] == wh and o["cat"] == cat)


def gen_supply_rows():
    """按目标覆盖周数生成仓组×品类原始库存事实；可分配量不在附件中预置。"""
    rows = []
    seq = 1
    exact_pool = ("WH-EA", "DIAPER")
    for wh, cat in POOLS:
        total = POOL_DEMAND[(wh, cat)]
        weekly = D(total) / D(N_WEEKS)
        target = TARGET_COVERAGE[(wh, cat)]
        if (wh, cat) == exact_pool:
            alloc = total * 3 // 4
        else:
            alloc = iround(weekly * target)
        safety = iround(weekly * Decimal("0.50")) if total else 0
        inbound = iround(D(alloc) * Decimal("0.18"))
        hold = iround(D(alloc) * Decimal("0.02"))
        reserved = iround(D(alloc) * Decimal("0.06"))
        onhand = alloc - inbound + hold + reserved + safety
        assert onhand > 0 and alloc > 0
        assert onhand + inbound - hold - reserved - safety == alloc
        rows.append({
            "line": f"SP-{seq:03d}", "wh": wh, "wh_name": WH_BY_CODE[wh]["name"],
            "cat": cat, "cat_name": CAT_BY_CODE[cat]["name"],
            "onhand": onhand, "inbound": inbound, "hold": hold,
            "reserved": reserved, "safety": safety, "alloc": alloc,
            "arrival": CYCLE_START + timedelta(days=(seq % 5)),
            "state": "在途已确认" if inbound else "现货可分配",
        })
        seq += 1
    return rows


SUPPLY_ROWS = gen_supply_rows()
assert len(SUPPLY_ROWS) == N_POOLS
for s in SUPPLY_ROWS:
    assert s["onhand"] + s["inbound"] - s["hold"] - s["reserved"] - s["safety"] == s["alloc"]


def coverage_class(coverage):
    if coverage < Decimal("2"):
        return "极低覆盖"
    if coverage < Decimal("3"):
        return "偏低覆盖"
    if coverage < Decimal("4"):
        return "警戒覆盖"
    return "健康覆盖"


def risk_level(score):
    if score >= RISK_HIGH:
        return "高断货风险"
    if score >= RISK_MID:
        return "中断货风险"
    return "低断货风险"


def build_pool_cov():
    out = {}
    supply_by_pool = {(s["wh"], s["cat"]): s for s in SUPPLY_ROWS}
    for wh, cat in POOLS:
        total = POOL_DEMAND[(wh, cat)]
        avg = q4(D(total) / D(N_WEEKS))
        alloc = supply_by_pool[(wh, cat)]["alloc"]
        cov = q4(D(alloc) / avg) if avg > 0 else Decimal("99.0000")
        shortage = max(total - alloc, 0)
        ratio = q6(D(shortage) / D(total)) if total else Decimal("0")
        urgency = q6(max(Decimal("0"), Decimal("100") - min(cov / COVERAGE_TARGET_WEEKS, Decimal("1")) * Decimal("100")))
        out[(wh, cat)] = {
            "wh": wh, "wh_name": WH_BY_CODE[wh]["name"], "cat": cat, "cat_name": CAT_BY_CODE[cat]["name"],
            "forecast_qty": total, "avg_week_qty": avg, "alloc": alloc, "coverage": cov,
            "shortage_qty": shortage, "shortage_ratio": ratio, "class": coverage_class(cov),
            "urgency": urgency,
        }
    return out


POOL_COV = build_pool_cov()
assert POOL_COV[("WH-EA", "DIAPER")]["coverage"] == Decimal("3.0000")


def compute_scores():
    max_qty = max(o["forecast_qty"] for o in OBJECTS)
    max_margin = max(o["forecast_margin"] for o in OBJECTS)
    assert max_qty > 0 and max_margin > 0
    for o in OBJECTS:
        cov = POOL_COV[(o["wh"], o["cat"])]
        o["coverage"] = cov["coverage"]
        o["coverage_class"] = cov["class"]
        o["coverage_score"] = cov["urgency"]
        o["pool_shortage_ratio"] = cov["shortage_ratio"]
        o["demand_score"] = q6(D(o["forecast_qty"]) * 100 / D(max_qty)) if max_qty else Decimal("0")
        o["margin_score"] = q6(o["forecast_margin"] * 100 / max_margin) if max_margin else Decimal("0")
        risk_raw = Decimal("100") * (
            Decimal("0.50") * o["pool_shortage_ratio"]
            + Decimal("0.18") * o["volatility"]
            + Decimal("0.17") * D(min(o["leadtime"], 14)) / Decimal("14")
            + Decimal("0.15") * (Decimal("1") - o["fill"])
        )
        o["risk_score"] = q6(min(Decimal("100"), risk_raw))
        o["risk_level"] = risk_level(o["risk_score"])
        comp = (W_DEMAND * o["demand_score"] + W_COVERAGE * o["coverage_score"]
                + W_MARGIN * o["margin_score"] + W_RISK * o["risk_score"])
        o["composite"] = q6(comp)
    counts = defaultdict(int)
    for o in OBJECTS:
        counts[o["composite"]] += 1
    return counts


# 若综合分精确并列，微调波动率输入 0.001；输入参数仍保持业务合理区间。
for _attempt in range(120):
    comp_counts = compute_scores()
    dupes = [v for v, n in comp_counts.items() if n > 1]
    if not dupes:
        break
    changed = False
    for comp in dupes:
        tied = [o for o in OBJECTS if o["composite"] == comp]
        for o in tied[1:]:
            src = OBJ_INPUT[o["key"]]
            if src["volatility"] < Decimal("0.390"):
                src["volatility"] = q6(src["volatility"] + Decimal("0.001"))
                o["volatility"] = src["volatility"]
                changed = True
    if not changed:
        break
compute_scores()
comp_counts = defaultdict(int)
for o in OBJECTS:
    comp_counts[o["composite"]] += 1
assert all(n == 1 for n in comp_counts.values()), "综合优先级分存在精确并列"

RANKED = sorted(
    OBJECTS,
    key=lambda o: (-o["composite"], -o["risk_score"], o["coverage"], -o["forecast_margin"], -o["forecast_qty"], o["key"]),
)
for idx, o in enumerate(RANKED, 1):
    o["rank"] = idx
    if idx <= 8:
        o["tier"] = "A-优先保障"
    elif idx <= 20:
        o["tier"] = "B-常规分配"
    else:
        o["tier"] = "C-尾量观察"
# 综合分无并列时，COUNTIF 排名公式与 Python 排序一致。
assert [o["key"] for o in RANKED] == [o["key"] for o in sorted(OBJECTS, key=lambda x: (-x["composite"], x["key"]))]


def build_allocation_sequence():
    remaining = {(s["wh"], s["cat"]): s["alloc"] for s in SUPPLY_ROWS}
    rows = []
    for o in RANKED:
        pool = (o["wh"], o["cat"])
        before = remaining[pool]
        alloc_qty = max(0, min(o["forecast_qty"], before))
        unmet = max(o["forecast_qty"] - alloc_qty, 0)
        remaining[pool] -= alloc_qty
        if o["forecast_qty"] == 0:
            status = "无需求不分配"
        elif unmet == 0:
            status = "足额分配"
        elif alloc_qty > 0:
            status = "部分分配"
        else:
            status = "未分配"
        if status == "足额分配":
            action = "按序列足额释放"
        elif status == "部分分配":
            action = "分配后标记缺口"
        elif status == "未分配":
            action = "转入候补清单"
        else:
            action = "不占用库存"
        tags = []
        if o["demand_score"] >= Decimal("70"):
            tags.append("销量预测高")
        if o["coverage"] < Decimal("2"):
            tags.append("覆盖严重不足")
        elif o["coverage"] < Decimal("3"):
            tags.append("覆盖偏低")
        if o["margin_score"] >= Decimal("70"):
            tags.append("毛利贡献高")
        if o["risk_score"] >= RISK_HIGH:
            tags.append("断货风险高")
        if not tags:
            tags.append("综合分排序")
        rows.append({
            "rank": o["rank"], "key": o["key"], "channel": o["channel"], "channel_name": o["channel_name"],
            "wh": o["wh"], "wh_name": o["wh_name"], "cat": o["cat"], "cat_name": o["cat_name"],
            "forecast_qty": o["forecast_qty"], "unit_contrib": o["contrib"],
            "forecast_margin": o["forecast_margin"], "pool_initial": POOL_COV[pool]["alloc"],
            "pool_before": before, "alloc_qty": alloc_qty, "unmet_qty": unmet,
            "fulfill": q6(D(alloc_qty) / D(o["forecast_qty"])) if o["forecast_qty"] else Decimal("0"),
            "alloc_margin": q2(D(alloc_qty) * o["contrib"]), "status": status,
            "risk_level": o["risk_level"], "composite": o["composite"], "action": action,
            "reason": "；".join(tags),
        })
    for pool, initial in {(s["wh"], s["cat"]): s["alloc"] for s in SUPPLY_ROWS}.items():
        used = sum(r["alloc_qty"] for r in rows if (r["wh"], r["cat"]) == pool)
        assert used + remaining[pool] == initial
        assert used <= initial
    return rows, remaining


ALLOC_ROWS, POOL_REMAINING = build_allocation_sequence()
assert len(ALLOC_ROWS) == N_OBJECTS

TOTAL_FORECAST_QTY = sum(o["forecast_qty"] for o in OBJECTS)
TOTAL_FORECAST_SALES = q2(sum(o["forecast_sales"] for o in OBJECTS))
TOTAL_FORECAST_MARGIN = q2(sum(o["forecast_margin"] for o in OBJECTS))
TOTAL_ALLOCATABLE = sum(s["alloc"] for s in SUPPLY_ROWS)
TOTAL_ALLOCATED = sum(r["alloc_qty"] for r in ALLOC_ROWS)
TOTAL_UNMET = sum(r["unmet_qty"] for r in ALLOC_ROWS)
TOTAL_ALLOC_MARGIN = q2(sum(r["alloc_margin"] for r in ALLOC_ROWS))
TOTAL_REMAINING = sum(POOL_REMAINING.values())
assert TOTAL_ALLOCATED + TOTAL_UNMET == TOTAL_FORECAST_QTY
assert TOTAL_ALLOCATED + TOTAL_REMAINING == TOTAL_ALLOCATABLE
assert TOTAL_ALLOCATED <= TOTAL_ALLOCATABLE
OVERALL_COVERAGE = q4(D(TOTAL_ALLOCATABLE) / (D(TOTAL_FORECAST_QTY) / D(N_WEEKS)))
ALLOC_FILL_RATE = q6(D(TOTAL_ALLOCATED) / D(TOTAL_FORECAST_QTY))

ZERO_DEMAND_KEYS = [o["key"] for o in OBJECTS if o["forecast_qty"] == 0]
assert ZERO_DEMAND_KEYS == ["CH-MS-MATER"]
assert TOTAL_FORECAST_QTY == sum(r["qty"] for r in FORECAST_ROWS)
assert TOTAL_FORECAST_SALES == q2(sum(r["sales_amount"] for r in FORECAST_ROWS))
assert TOTAL_FORECAST_MARGIN == q2(sum(r["margin_amount"] for r in FORECAST_ROWS))

# ============================================================
# 四、附件01 常规库存分配任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务范围"
scope_rows = [
    ["任务主体", f"{ENTITY}（{LEGAL_ENTITY}）", "口径", "本次评估仅用于日常销售周期常规库存分配"],
    ["评估周期", f"{CYCLE_START.isoformat()}~{CYCLE_END.isoformat()}", "天数", f"{CYCLE_DAYS}天，按{N_WEEKS}个完整自然周建模"],
    ["预测快照", SNAPSHOT_DATE, "版本", "FC-20260403-R"],
    ["渠道数量", len(CHANNELS), "仓组数量", len(WAREHOUSES)],
    ["品类数量", len(CATS), "分配对象数量", N_OBJECTS],
    ["预测明细行数", N_FORECAST_ROWS, "供给池数量", N_POOLS],
    ["计量单位", "标准件", "金额单位", "人民币元"],
    ["边界声明", "常规分配", "排除项", "不含大促锁库、峰值需求系数、物流截仓时效加权"],
]
write_table(ws, 1, ["项目", "值", "单位/口径", "说明"], scope_rows,
            widths=[16, 42, 16, 72], title=f"{ENTITY} · 附件01 常规库存分配任务总账",
            notes=["本附件只定义任务边界和对象范围，不输出分配优先级、评分或建议分配量。"])
ws2 = wb.create_sheet("渠道仓组映射")
map_rows = []
for ch in CHANNELS:
    wh = WH_BY_CODE[ch["wh"]]
    map_rows.append([ch["code"], ch["name"], ch["ctype"], wh["code"], wh["name"], wh["city"],
                     "日常销售周期固定服务仓组", "纳入常规分配"])
write_table(ws2, 1, ["渠道编码", "渠道名称", "渠道类型", "服务仓组编码", "服务仓组", "仓组城市",
                     "服务关系", "评估状态"], map_rows,
            widths=[11, 16, 12, 13, 14, 10, 28, 12],
            title=f"{ENTITY} · 附件01 渠道与仓组服务映射",
            notes=["常规周期内一个渠道品类对象由固定服务仓组供给；跨仓调拨与大促保障仓不适用本题。"])
ws3 = wb.create_sheet("常规分配边界")
boundary_rows = [
    ["需求性质", "日常销售预测", "使用附件02的4周常规销量预测，不叠加618、双11或直播专场峰值系数"],
    ["库存性质", "仓组可分配库存", "使用附件03现存可用、确认在途、质检冻结、常规预留、安全库存五项事实计算"],
    ["价格性质", "常规销售价格", "使用附件04常规售价、单位成本与渠道履约费，不使用大促折扣或满减口径"],
    ["优先级因素", "四因素评分", "销量预测、库存覆盖周数、毛利贡献、断货风险按附件05权重合成"],
    ["排除因素1", "大促锁定库存", "本题不设置大促保障库存、预售锁库或平台活动预留"],
    ["排除因素2", "峰值需求", "本题不使用峰值倍数、爆发系数或大促转化漏斗"],
    ["排除因素3", "物流截仓时效", "本题不按大促截仓时间、发货波次或仓库加班产能加权"],
    ["输出边界", "常规分配序列", "输出36个渠道×品类分配对象的排序、建议分配量、缺口与候补动作"],
]
write_table(ws3, 1, ["边界项", "本题口径", "执行说明"], boundary_rows,
            widths=[16, 24, 92], title=f"{ENTITY} · 附件01 常规分配适用边界",
            notes=["该边界用于与大促保障分配场景区隔；任何大促锁库或峰值分配结论均不属于本题答案。"])
wb.save(os.path.join(ATT, "附件01_常规库存分配任务总账.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 销量预测明细
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "销量预测明细"
forecast_rows = []
for r in FORECAST_ROWS:
    forecast_rows.append([r["line"], r["week"], r["start"], r["end"], r["channel"], r["channel_name"],
                          r["wh"], r["wh_name"], r["cat"], r["cat_name"], r["qty"], r["demand_type"],
                          r["version"], r["snapshot"]])
write_table(ws, 1,
            ["预测行号", "周次", "周开始日期", "周结束日期", "渠道编码", "渠道名称", "仓组编码", "仓组名称",
             "品类编码", "品类", "预测销量标准件", "需求类型", "预测版本", "快照日期"],
            forecast_rows,
            fmts={3: DATE_FMT, 4: DATE_FMT, 11: INT_FMT, 14: DATE_FMT},
            widths=[10, 7, 12, 12, 10, 15, 10, 13, 10, 13, 14, 24, 18, 12],
            title=f"{ENTITY} · 附件02 日常销售周期销量预测明细（{N_FORECAST_ROWS}行）",
            notes=["口径：预测销量为标准件，按渠道×品类×周列示；本表不含大促峰值系数、直播专场冲量或平台活动锁量。"])
ws2 = wb.create_sheet("字段口径")
field_rows = [
    ["预测行号", "销量预测明细行唯一编号，范围FR-0001至FR-0144"],
    ["周次", "W1~W4共4个完整自然周，覆盖2026-04-06至2026-05-03"],
    ["预测销量标准件", "该渠道该品类该周预计销售数量；跨SKU已按商品中心标准件换算"],
    ["需求类型", "全部为日常销售周期常规需求，不含大促保障需求"],
    ["预测版本", "需求计划系统2026-04-03快照版本FC-20260403-R"],
    ["零值口径", "预测销量=0表示该渠道该品类本期无常规销售计划，不得擅自删除该对象"],
]
write_table(ws2, 1, ["字段", "口径说明"], field_rows, widths=[20, 110],
            title=f"{ENTITY} · 附件02 销量预测字段口径")
wb.save(os.path.join(ATT, "附件02_日常销售销量预测明细.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 仓组库存与在途台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "库存供给台账"
supply_rows = []
for s in SUPPLY_ROWS:
    supply_rows.append([s["line"], s["wh"], s["wh_name"], s["cat"], s["cat_name"], s["onhand"],
                        s["inbound"], s["hold"], s["reserved"], s["safety"], s["arrival"], s["state"]])
write_table(ws, 1,
            ["供给行号", "仓组编码", "仓组名称", "品类编码", "品类", "现存可用标准件", "确认在途标准件",
             "质检冻结标准件", "常规预留标准件", "安全库存标准件", "在途预计入库日", "供给状态"],
            supply_rows,
            fmts={6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: DATE_FMT},
            widths=[10, 10, 13, 10, 13, 15, 15, 15, 15, 15, 14, 14],
            title=f"{ENTITY} · 附件03 仓组库存与在途台账（{N_POOLS}个供给池）",
            notes=["口径：可分配库存需由现存可用+确认在途-质检冻结-常规预留-安全库存计算；本表不预置计算结果。"])
ws2 = wb.create_sheet("库存字段口径")
inv_rows = [
    ["现存可用标准件", "仓库现场可拣选且未冻结的库存数量"],
    ["确认在途标准件", "供应商或调拨入库已确认、预计在本周期开始前后入库的数量"],
    ["质检冻结标准件", "质量检验或合规冻结数量，常规分配不得动用"],
    ["常规预留标准件", "已售未拣、售后换货与日常订单占用数量；不含大促锁库"],
    ["安全库存标准件", "按仓组品类补货纪律保留的最低库存，不进入本轮分配"],
    ["在途预计入库日", "计划到货日期；逾期或数量差异不在本题内扩展"],
]
write_table(ws2, 1, ["字段", "口径说明"], inv_rows, widths=[22, 110],
            title=f"{ENTITY} · 附件03 库存字段口径")
wb.save(os.path.join(ATT, "附件03_仓组库存与在途台账.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 毛利贡献与断货风险参数
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "价格毛利风险参数"
prm_rows = []
for o in OBJECTS:
    prm_rows.append([o["key"], o["channel"], o["channel_name"], o["wh"], o["wh_name"], o["cat"], o["cat_name"],
                     o["price"], o["cost"], o["fee"], o["volatility"], o["leadtime"], o["fill"], "常规价盘"])
write_table(ws, 1,
            ["对象键", "渠道编码", "渠道名称", "仓组编码", "仓组名称", "品类编码", "品类",
             "销售单价元", "单位成本元", "渠道履约费元", "需求波动率", "补货提前期天", "供应商填充率", "价格口径"],
            prm_rows,
            fmts={8: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT, 11: PCT6_FMT, 12: INT_FMT, 13: PCT6_FMT},
            widths=[21, 10, 15, 10, 13, 10, 13, 12, 12, 13, 12, 13, 13, 12],
            title=f"{ENTITY} · 附件04 毛利贡献与断货风险参数（{N_OBJECTS}个对象）",
            notes=["口径：销售单价、单位成本、渠道履约费均为常规价盘输入；需求波动率、补货提前期、供应商填充率只作为风险输入，不预置风险分。"])
ws2 = wb.create_sheet("参数字段口径")
param_rows = [
    ["对象键", "渠道编码-品类编码构成的唯一分配对象键，仓组由渠道服务映射确定"],
    ["销售单价元", "日常销售周期常规含税零售价，不含大促折扣、满减或平台券"],
    ["单位成本元", "标准件采购或生产成本，按商品中心2026-04-03价盘"],
    ["渠道履约费元", "单件仓配、包材、平台履约与末端配送成本"],
    ["需求波动率", "近12周预测偏差与销量波动合成的0~1小数"],
    ["补货提前期天", "供应商确认订单到仓组可上架的自然日"],
    ["供应商填充率", "近90天供应商按订单足量交付比例，0~1小数"],
]
write_table(ws2, 1, ["字段", "口径说明"], param_rows, widths=[22, 110],
            title=f"{ENTITY} · 附件04 毛利与风险参数字段口径")
wb.save(os.path.join(ATT, "附件04_毛利贡献与断货风险参数.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 常规分配优先级规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "评分权重"
weight_rows = [
    ["销量预测分", W_DEMAND, "对象4周预测销量÷全部对象最大4周预测销量×100", "需求规模越大，常规补货优先级越高"],
    ["覆盖紧急分", W_COVERAGE, "100-MIN(覆盖周数÷4,1)×100；下限0", "覆盖周数越低于4周周期需求，分配越紧急"],
    ["毛利贡献分", W_MARGIN, "对象预测毛利贡献÷全部对象最大预测毛利贡献×100", "毛利贡献越高，缺货机会成本越大"],
    ["断货风险分", W_RISK, "100×(0.50×池缺口率+0.18×需求波动率+0.17×MIN(提前期,14)÷14+0.15×(1-供应商填充率))", "风险越高，越应优先分配"],
]
write_table(ws, 1, ["评分因素", "权重", "标准化口径", "业务含义"], weight_rows,
            fmts={2: RATIO6_FMT}, widths=[16, 10, 78, 56],
            title=f"{ENTITY} · 附件05 常规分配优先级评分权重",
            notes=["综合优先级分=销量预测分×0.30+覆盖紧急分×0.25+毛利贡献分×0.20+断货风险分×0.25；权重合计=1。"])
ws2 = wb.create_sheet("覆盖与风险判定")
rule_rows = [
    ["覆盖周数", "仓组×品类池可分配库存÷该池平均周需求", "保留4位小数；分母用MAX(平均周需求,0.000001)防除零"],
    ["极低覆盖", "覆盖周数<2.0000", "库存不足半个周期，分配紧迫"],
    ["偏低覆盖", "2.0000≤覆盖周数<3.0000", "库存覆盖不足3周"],
    ["警戒覆盖", "3.0000≤覆盖周数<4.0000", "覆盖周数恰=3.0000按本档"],
    ["健康覆盖", "覆盖周数≥4.0000", "覆盖本周期需求"],
    ["高断货风险", "断货风险分≥40.000000", "优先保障候选"],
    ["中断货风险", "20.000000≤断货风险分<40.000000", "常规监控"],
    ["低断货风险", "断货风险分<20.000000", "低风险"],
]
write_table(ws2, 1, ["判定项", "计算/阈值口径", "解释"], rule_rows,
            widths=[18, 56, 76], title=f"{ENTITY} · 附件05 覆盖周数与断货风险判定",
            notes=["边界采用左闭右开区间；覆盖周数恰=3.0000判警戒覆盖，不判偏低覆盖。"])
ws3 = wb.create_sheet("序列与分配规则")
seq_rules = [
    ["排序规则", "综合优先级分降序", "分数越高顺位越靠前"],
    ["同分规则", "综合分相同依次比较断货风险分降序、覆盖周数升序、预测毛利贡献降序、预测销量降序、对象键升序", "本题数据要求综合分不得精确并列；公式校验以综合分COUNTIF排名为准"],
    ["分配顺序", "按顺位从高到低逐行分配", "同一仓组×品类供给池内先排前者先占用池余量"],
    ["建议分配量", "MIN(对象4周预测销量, 分配前池余量)", "不得为负，不得超过对象需求，不得超过池余量"],
    ["未满足需求", "对象4周预测销量-建议分配量", "进入缺口清单或候补池"],
    ["状态判定", "预测销量=0判无需求不分配；未满足=0判足额分配；建议量>0且未满足>0判部分分配；建议量=0且预测>0判未分配", "零需求对象保留在序列末端但不得占用库存"],
    ["层级规则", "顺位1~8为A-优先保障，9~20为B-常规分配，21~36为C-尾量观察", "层级用于执行节奏，不覆盖综合排序"],
    ["常规边界", "不使用大促锁定库存、峰值需求、物流截仓时效或平台活动加权", "这些因素属于大促保障分配场景，不属于本题"],
]
write_table(ws3, 1, ["规则项", "规则口径", "执行说明"], seq_rules,
            widths=[18, 82, 66], title=f"{ENTITY} · 附件05 常规分配序列生成规则")
ws4 = wb.create_sheet("闭合校验规则")
close_rules = [
    ["对象计数闭合", "需求归集对象数=优先级评分对象数=常规分配序列行数=36", "计数差必须为0"],
    ["预测销量闭合", "预测明细合计=对象归集合计=分配序列合计", "数量差必须为0"],
    ["销售额闭合", "预测明细销售额合计=对象归集销售额合计", "金额勾稽差必须为0.00元"],
    ["毛利贡献闭合", "预测明细毛利贡献合计=对象归集毛利贡献合计=分配序列预测毛利合计", "金额勾稽差必须为0.00元"],
    ["供给池闭合", "每个池建议分配量+分配后余量=池可分配库存", "逐池勾稽差必须为0"],
    ["超池约束", "每个池建议分配量不得超过池可分配库存", "超池分配量必须为0"],
]
write_table(ws4, 1, ["校验主题", "闭合口径", "通过条件"], close_rules,
            widths=[20, 86, 48], title=f"{ENTITY} · 附件05 分配闭合校验规则")
wb.save(os.path.join(ATT, "附件05_常规分配优先级规则.xlsx"))
print("att05 done")

# ============================================================
# 九、交付物：常规库存分配优先级评估底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "评估结论总览"
ws_dem = wb.create_sheet("需求预测明细")
ws_sup = wb.create_sheet("仓组供给测算")
ws_obj = wb.create_sheet("对象需求归集")
ws_cov = wb.create_sheet("覆盖周数测算")
ws_pri = wb.create_sheet("优先级评分")
ws_seq = wb.create_sheet("常规分配序列")
ws_cls = wb.create_sheet("分配闭合校验")
ws_rep = wb.create_sheet("评估报告与建议")

DEM = "'需求预测明细'"
SUP = "'仓组供给测算'"
OBJ = "'对象需求归集'"
COV = "'覆盖周数测算'"
PRI = "'优先级评分'"
SEQ = "'常规分配序列'"
CLS = "'分配闭合校验'"
DEM_FIRST, DEM_LAST = 4, 4 + N_FORECAST_ROWS - 1       # 4..147
SUP_FIRST, SUP_LAST = 4, 4 + N_POOLS - 1               # 4..21
OBJ_FIRST, OBJ_LAST = 4, 4 + N_OBJECTS - 1             # 4..39
COV_FIRST, COV_LAST = 4, 4 + N_POOLS - 1               # 4..21
PRI_FIRST, PRI_LAST = 4, 4 + N_OBJECTS - 1             # 4..39
SEQ_FIRST, SEQ_LAST = 4, 4 + N_OBJECTS - 1             # 4..39

# ---- Sheet2 需求预测明细 ----
dem_head = ["预测行号", "周次", "周开始日期", "周结束日期", "渠道编码", "渠道名称", "仓组编码", "仓组名称",
            "品类编码", "品类", "预测销量标准件", "销售单价元", "单位成本元", "渠道履约费元",
            "单位毛利贡献元", "预测销售额元", "预测毛利贡献元", "需求类型", "预测版本", "快照日期"]
ws_dem.cell(row=1, column=1, value=f"{ENTITY} · 需求预测明细归集（{N_FORECAST_ROWS}行）").font = TITLE_FONT
ws_dem.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(dem_head))
for c, h in enumerate(dem_head, 1):
    put(ws_dem, 3, c, h, bold=True, fill=HDR_FILL)
for rr, fr in enumerate(FORECAST_ROWS, DEM_FIRST):
    vals = [
        fr["line"], fr["week"], fr["start"], fr["end"], fr["channel"], fr["channel_name"],
        fr["wh"], fr["wh_name"], fr["cat"], fr["cat_name"], fr["qty"], fr["price"], fr["cost"], fr["fee"],
        (f"=ROUND(L{rr}-M{rr}-N{rr},2)", fr["contrib"]),
        (f"=ROUND(K{rr}*L{rr},2)", fr["sales_amount"]),
        (f"=ROUND(K{rr}*O{rr},2)", fr["margin_amount"]),
        fr["demand_type"], fr["version"], fr["snapshot"],
    ]
    fmts = {3: DATE_FMT, 4: DATE_FMT, 11: INT_FMT, 12: NUM2_FMT, 13: NUM2_FMT, 14: NUM2_FMT,
            15: NUM2_FMT, 16: NUM2_FMT, 17: NUM2_FMT, 20: DATE_FMT}
    for c, v in enumerate(vals, 1):
        put(ws_dem, rr, c, v, fmt=fmts.get(c))
autowidth(ws_dem, [10, 7, 12, 12, 10, 15, 10, 13, 10, 13, 14, 11, 11, 13, 14, 13, 15, 24, 17, 12])
wrap_all(ws_dem)
print("demand sheet done")

# ---- Sheet3 仓组供给测算 ----
sup_head = ["仓组编码", "仓组名称", "品类编码", "品类", "现存可用标准件", "确认在途标准件",
            "质检冻结标准件", "常规预留标准件", "安全库存标准件", "可分配库存标准件", "在途预计入库日", "供给状态"]
ws_sup.cell(row=1, column=1, value=f"{ENTITY} · 仓组供给测算（{N_POOLS}个供给池）").font = TITLE_FONT
ws_sup.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sup_head))
for c, h in enumerate(sup_head, 1):
    put(ws_sup, 3, c, h, bold=True, fill=HDR_FILL)
for rr, s in enumerate(SUPPLY_ROWS, SUP_FIRST):
    vals = [
        s["wh"], s["wh_name"], s["cat"], s["cat_name"], s["onhand"], s["inbound"], s["hold"],
        s["reserved"], s["safety"],
        (f"=E{rr}+F{rr}-G{rr}-H{rr}-I{rr}", s["alloc"]),
        s["arrival"], s["state"],
    ]
    fmts = {5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: DATE_FMT}
    for c, v in enumerate(vals, 1):
        put(ws_sup, rr, c, v, fmt=fmts.get(c))
autowidth(ws_sup, [10, 13, 10, 13, 15, 15, 15, 15, 15, 16, 14, 13])
wrap_all(ws_sup)
print("supply sheet done")

# ---- Sheet4 对象需求归集 ----
obj_head = ["对象键", "渠道编码", "渠道名称", "仓组编码", "仓组名称", "品类编码", "品类",
            "预测销量标准件", "预测销售额元", "预测毛利贡献元", "平均周需求标准件", "销售单价元",
            "单位成本元", "渠道履约费元", "单位毛利贡献元", "需求波动率", "补货提前期天", "供应商填充率"]
ws_obj.cell(row=1, column=1, value=f"{ENTITY} · 渠道×品类对象需求归集（{N_OBJECTS}个对象）").font = TITLE_FONT
ws_obj.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(obj_head))
for c, h in enumerate(obj_head, 1):
    put(ws_obj, 3, c, h, bold=True, fill=HDR_FILL)
for rr, o in enumerate(OBJECTS, OBJ_FIRST):
    vals = [
        o["key"], o["channel"], o["channel_name"], o["wh"], o["wh_name"], o["cat"], o["cat_name"],
        (f"=SUMIFS({DEM}!$K${DEM_FIRST}:$K${DEM_LAST},{DEM}!$E${DEM_FIRST}:$E${DEM_LAST},B{rr},{DEM}!$I${DEM_FIRST}:$I${DEM_LAST},F{rr})", o["forecast_qty"]),
        (f"=SUMIFS({DEM}!$P${DEM_FIRST}:$P${DEM_LAST},{DEM}!$E${DEM_FIRST}:$E${DEM_LAST},B{rr},{DEM}!$I${DEM_FIRST}:$I${DEM_LAST},F{rr})", o["forecast_sales"]),
        (f"=SUMIFS({DEM}!$Q${DEM_FIRST}:$Q${DEM_LAST},{DEM}!$E${DEM_FIRST}:$E${DEM_LAST},B{rr},{DEM}!$I${DEM_FIRST}:$I${DEM_LAST},F{rr})", o["forecast_margin"]),
        (f"=ROUND(H{rr}/{N_WEEKS},4)", o["avg_week_qty"]),
        o["price"], o["cost"], o["fee"],
        (f"=ROUND(L{rr}-M{rr}-N{rr},2)", o["contrib"]),
        o["volatility"], o["leadtime"], o["fill"],
    ]
    fmts = {8: INT_FMT, 9: NUM2_FMT, 10: NUM2_FMT, 11: NUM4_FMT, 12: NUM2_FMT, 13: NUM2_FMT,
            14: NUM2_FMT, 15: NUM2_FMT, 16: PCT6_FMT, 17: INT_FMT, 18: PCT6_FMT}
    for c, v in enumerate(vals, 1):
        put(ws_obj, rr, c, v, fmt=fmts.get(c))
autowidth(ws_obj, [21, 10, 15, 10, 13, 10, 13, 15, 14, 16, 16, 11, 11, 13, 15, 12, 13, 13])
wrap_all(ws_obj)
print("object sheet done")

# ---- Sheet5 覆盖周数测算 ----
cov_head = ["仓组编码", "仓组名称", "品类编码", "品类", "池预测销量标准件", "池平均周需求",
            "池可分配库存", "覆盖周数", "池缺口量", "池缺口率", "覆盖判定", "覆盖紧急分"]
ws_cov.cell(row=1, column=1, value=f"{ENTITY} · 仓组×品类覆盖周数测算（{N_POOLS}个供给池）").font = TITLE_FONT
ws_cov.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cov_head))
for c, h in enumerate(cov_head, 1):
    put(ws_cov, 3, c, h, bold=True, fill=HDR_FILL)
for rr, (wh, cat) in enumerate(POOLS, COV_FIRST):
    p = POOL_COV[(wh, cat)]
    vals = [
        wh, p["wh_name"], cat, p["cat_name"],
        (f"=SUMIFS({OBJ}!$H${OBJ_FIRST}:$H${OBJ_LAST},{OBJ}!$D${OBJ_FIRST}:$D${OBJ_LAST},A{rr},{OBJ}!$F${OBJ_FIRST}:$F${OBJ_LAST},C{rr})", p["forecast_qty"]),
        (f"=ROUND(E{rr}/{N_WEEKS},4)", p["avg_week_qty"]),
        (f"=SUMIFS({SUP}!$J${SUP_FIRST}:$J${SUP_LAST},{SUP}!$A${SUP_FIRST}:$A${SUP_LAST},A{rr},{SUP}!$C${SUP_FIRST}:$C${SUP_LAST},C{rr})", p["alloc"]),
        (f"=ROUND(IF(F{rr}>0,G{rr}/MAX(F{rr},0.000001),99),4)", p["coverage"]),
        (f"=MAX(E{rr}-G{rr},0)", p["shortage_qty"]),
        (f"=ROUND(IF(E{rr}>0,I{rr}/MAX(E{rr},1),0),6)", p["shortage_ratio"]),
        (f"=IF(H{rr}<2,\"极低覆盖\",IF(H{rr}<3,\"偏低覆盖\",IF(H{rr}<4,\"警戒覆盖\",\"健康覆盖\")))", p["class"]),
        (f"=ROUND(MAX(0,100-MIN(H{rr}/{COVERAGE_TARGET_WEEKS},1)*100),6)", p["urgency"]),
    ]
    fmts = {5: INT_FMT, 6: NUM4_FMT, 7: INT_FMT, 8: NUM4_FMT, 9: INT_FMT, 10: PCT6_FMT, 12: SCORE_FMT}
    for c, v in enumerate(vals, 1):
        put(ws_cov, rr, c, v, fmt=fmts.get(c))
autowidth(ws_cov, [10, 13, 10, 13, 17, 14, 15, 11, 11, 12, 12, 13])
wrap_all(ws_cov)
print("coverage sheet done")

# ---- Sheet6 优先级评分 ----
pri_head = ["对象键", "渠道编码", "渠道名称", "仓组编码", "仓组名称", "品类编码", "品类",
            "预测销量标准件", "预测毛利贡献元", "覆盖周数", "覆盖紧急分", "销量预测分", "毛利贡献分",
            "需求波动率", "补货提前期天", "供应商填充率", "池缺口率", "断货风险分", "断货风险等级",
            "综合优先级分", "优先级排名", "分配层级"]
ws_pri.cell(row=1, column=1, value=f"{ENTITY} · 常规分配四因素优先级评分（{N_OBJECTS}个对象）").font = TITLE_FONT
ws_pri.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(pri_head))
for c, h in enumerate(pri_head, 1):
    put(ws_pri, 3, c, h, bold=True, fill=HDR_FILL)
for rr, o in enumerate(OBJECTS, PRI_FIRST):
    vals = [
        o["key"], o["channel"], o["channel_name"], o["wh"], o["wh_name"], o["cat"], o["cat_name"],
        (f"=INDEX({OBJ}!$H${OBJ_FIRST}:$H${OBJ_LAST},MATCH(A{rr},{OBJ}!$A${OBJ_FIRST}:$A${OBJ_LAST},0))", o["forecast_qty"]),
        (f"=INDEX({OBJ}!$J${OBJ_FIRST}:$J${OBJ_LAST},MATCH(A{rr},{OBJ}!$A${OBJ_FIRST}:$A${OBJ_LAST},0))", o["forecast_margin"]),
        (f"=SUMIFS({COV}!$H${COV_FIRST}:$H${COV_LAST},{COV}!$A${COV_FIRST}:$A${COV_LAST},D{rr},{COV}!$C${COV_FIRST}:$C${COV_LAST},F{rr})", o["coverage"]),
        (f"=SUMIFS({COV}!$L${COV_FIRST}:$L${COV_LAST},{COV}!$A${COV_FIRST}:$A${COV_LAST},D{rr},{COV}!$C${COV_FIRST}:$C${COV_LAST},F{rr})", o["coverage_score"]),
        (f"=ROUND(H{rr}/MAX($H${PRI_FIRST}:$H${PRI_LAST})*100,6)", o["demand_score"]),
        (f"=ROUND(I{rr}/MAX($I${PRI_FIRST}:$I${PRI_LAST})*100,6)", o["margin_score"]),
        (f"=INDEX({OBJ}!$P${OBJ_FIRST}:$P${OBJ_LAST},MATCH(A{rr},{OBJ}!$A${OBJ_FIRST}:$A${OBJ_LAST},0))", o["volatility"]),
        (f"=INDEX({OBJ}!$Q${OBJ_FIRST}:$Q${OBJ_LAST},MATCH(A{rr},{OBJ}!$A${OBJ_FIRST}:$A${OBJ_LAST},0))", o["leadtime"]),
        (f"=INDEX({OBJ}!$R${OBJ_FIRST}:$R${OBJ_LAST},MATCH(A{rr},{OBJ}!$A${OBJ_FIRST}:$A${OBJ_LAST},0))", o["fill"]),
        (f"=SUMIFS({COV}!$J${COV_FIRST}:$J${COV_LAST},{COV}!$A${COV_FIRST}:$A${COV_LAST},D{rr},{COV}!$C${COV_FIRST}:$C${COV_LAST},F{rr})", o["pool_shortage_ratio"]),
        (f"=ROUND(MIN(100,100*(0.5*Q{rr}+0.18*N{rr}+0.17*MIN(O{rr},14)/14+0.15*(1-P{rr}))),6)", o["risk_score"]),
        (f"=IF(R{rr}>=40,\"高断货风险\",IF(R{rr}>=20,\"中断货风险\",\"低断货风险\"))", o["risk_level"]),
        (f"=ROUND({W_DEMAND}*L{rr}+{W_COVERAGE}*K{rr}+{W_MARGIN}*M{rr}+{W_RISK}*R{rr},6)", o["composite"]),
        (f"=COUNTIF($T${PRI_FIRST}:$T${PRI_LAST},\">\"&T{rr})+1", o["rank"]),
        (f"=IF(U{rr}<=8,\"A-优先保障\",IF(U{rr}<=20,\"B-常规分配\",\"C-尾量观察\"))", o["tier"]),
    ]
    fmts = {8: INT_FMT, 9: NUM2_FMT, 10: NUM4_FMT, 11: SCORE_FMT, 12: SCORE_FMT, 13: SCORE_FMT,
            14: PCT6_FMT, 15: INT_FMT, 16: PCT6_FMT, 17: PCT6_FMT, 18: SCORE_FMT, 20: SCORE_FMT, 21: INT_FMT}
    for c, v in enumerate(vals, 1):
        put(ws_pri, rr, c, v, fmt=fmts.get(c))
autowidth(ws_pri, [21, 10, 15, 10, 13, 10, 13, 15, 16, 11, 13, 13, 13, 12, 13, 13, 12, 13, 13, 14, 11, 14])
wrap_all(ws_pri)
print("priority sheet done")

# ---- Sheet7 常规分配序列 ----
seq_head = ["分配顺位", "对象键", "渠道编码", "渠道名称", "仓组编码", "仓组名称", "品类编码", "品类",
            "预测销量标准件", "单位毛利贡献元", "预测毛利贡献元", "池初始可分配量标准件",
            "分配前池余量标准件", "建议分配量标准件", "未满足需求标准件", "分配满足率",
            "分配毛利贡献元", "分配状态", "断货风险等级", "综合优先级分", "分配动作", "顺序说明"]
ws_seq.cell(row=1, column=1, value=f"{ENTITY} · 日常销售周期常规分配序列（{N_OBJECTS}个对象）").font = TITLE_FONT
ws_seq.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(seq_head))
for c, h in enumerate(seq_head, 1):
    put(ws_seq, 3, c, h, bold=True, fill=HDR_FILL)
for rr, a in enumerate(ALLOC_ROWS, SEQ_FIRST):
    if rr == SEQ_FIRST:
        before_formula = f"=MAX(0,L{rr})"
    else:
        before_formula = (f"=MAX(0,L{rr}-SUMIFS($N${SEQ_FIRST}:N{rr - 1},"
                          f"$E${SEQ_FIRST}:E{rr - 1},E{rr},$G${SEQ_FIRST}:G{rr - 1},G{rr}))")
    vals = [
        (f"=INDEX({PRI}!$U${PRI_FIRST}:$U${PRI_LAST},MATCH(B{rr},{PRI}!$A${PRI_FIRST}:$A${PRI_LAST},0))", a["rank"]),
        a["key"], a["channel"], a["channel_name"], a["wh"], a["wh_name"], a["cat"], a["cat_name"],
        (f"=INDEX({OBJ}!$H${OBJ_FIRST}:$H${OBJ_LAST},MATCH(B{rr},{OBJ}!$A${OBJ_FIRST}:$A${OBJ_LAST},0))", a["forecast_qty"]),
        (f"=INDEX({OBJ}!$O${OBJ_FIRST}:$O${OBJ_LAST},MATCH(B{rr},{OBJ}!$A${OBJ_FIRST}:$A${OBJ_LAST},0))", a["unit_contrib"]),
        (f"=ROUND(I{rr}*J{rr},2)", a["forecast_margin"]),
        (f"=SUMIFS({SUP}!$J${SUP_FIRST}:$J${SUP_LAST},{SUP}!$A${SUP_FIRST}:$A${SUP_LAST},E{rr},{SUP}!$C${SUP_FIRST}:$C${SUP_LAST},G{rr})", a["pool_initial"]),
        (before_formula, a["pool_before"]),
        (f"=MAX(0,MIN(I{rr},M{rr}))", a["alloc_qty"]),
        (f"=MAX(I{rr}-N{rr},0)", a["unmet_qty"]),
        (f"=ROUND(IF(I{rr}>0,N{rr}/MAX(I{rr},1),0),6)", a["fulfill"]),
        (f"=ROUND(N{rr}*J{rr},2)", a["alloc_margin"]),
        (f"=IF(I{rr}=0,\"无需求不分配\",IF(O{rr}=0,\"足额分配\",IF(N{rr}>0,\"部分分配\",\"未分配\")))", a["status"]),
        (f"=INDEX({PRI}!$S${PRI_FIRST}:$S${PRI_LAST},MATCH(B{rr},{PRI}!$A${PRI_FIRST}:$A${PRI_LAST},0))", a["risk_level"]),
        (f"=INDEX({PRI}!$T${PRI_FIRST}:$T${PRI_LAST},MATCH(B{rr},{PRI}!$A${PRI_FIRST}:$A${PRI_LAST},0))", a["composite"]),
        (f"=IF(R{rr}=\"足额分配\",\"按序列足额释放\",IF(R{rr}=\"部分分配\",\"分配后标记缺口\",IF(R{rr}=\"未分配\",\"转入候补清单\",\"不占用库存\")))", a["action"]),
        a["reason"],
    ]
    fmts = {1: INT_FMT, 9: INT_FMT, 10: NUM2_FMT, 11: NUM2_FMT, 12: INT_FMT, 13: INT_FMT,
            14: INT_FMT, 15: INT_FMT, 16: PCT6_FMT, 17: NUM2_FMT, 20: SCORE_FMT}
    for c, v in enumerate(vals, 1):
        put(ws_seq, rr, c, v, fmt=fmts.get(c))
autowidth(ws_seq, [10, 21, 10, 15, 10, 13, 10, 13, 15, 15, 16, 19, 19, 17, 17, 13, 16, 13, 13, 14, 18, 34])
wrap_all(ws_seq)
print("sequence sheet done")

# ---- Sheet8 分配闭合校验 ----
ws_cls.cell(row=1, column=1, value=f"{ENTITY} · 常规分配闭合校验").font = TITLE_FONT
ws_cls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=12)
cls_head = ["校验项目", "层级1值", "层级2值", "层级3值", "最大绝对差", "判定", "层级说明"]
for c, h in enumerate(cls_head, 1):
    put(ws_cls, 3, c, h, bold=True, fill=HDR_FILL)

POOL_HEAD_ROW = 13
POOL_FIRST_ROW = 14
POOL_LAST_ROW = POOL_FIRST_ROW + N_POOLS - 1

overall_checks = [
    ("分配对象计数",
     (f"=COUNTA({OBJ}!$A${OBJ_FIRST}:$A${OBJ_LAST})", N_OBJECTS),
     (f"=COUNTA({PRI}!$A${PRI_FIRST}:$A${PRI_LAST})", N_OBJECTS),
     (f"=COUNTA({SEQ}!$B${SEQ_FIRST}:$B${SEQ_LAST})", N_OBJECTS),
     "obj/pri/seq", INT_FMT),
    ("预测销量合计",
     (f"=SUM({DEM}!$K${DEM_FIRST}:$K${DEM_LAST})", TOTAL_FORECAST_QTY),
     (f"=SUM({OBJ}!$H${OBJ_FIRST}:$H${OBJ_LAST})", TOTAL_FORECAST_QTY),
     (f"=SUM({SEQ}!$I${SEQ_FIRST}:$I${SEQ_LAST})", TOTAL_FORECAST_QTY),
     "demand/object/sequence", INT_FMT),
    ("预测销售额合计",
     (f"=SUM({DEM}!$P${DEM_FIRST}:$P${DEM_LAST})", TOTAL_FORECAST_SALES),
     (f"=SUM({OBJ}!$I${OBJ_FIRST}:$I${OBJ_LAST})", TOTAL_FORECAST_SALES),
     "—",
     "demand/object", NUM2_FMT),
    ("预测毛利贡献合计",
     (f"=SUM({DEM}!$Q${DEM_FIRST}:$Q${DEM_LAST})", TOTAL_FORECAST_MARGIN),
     (f"=SUM({OBJ}!$J${OBJ_FIRST}:$J${OBJ_LAST})", TOTAL_FORECAST_MARGIN),
     (f"=SUM({SEQ}!$K${SEQ_FIRST}:$K${SEQ_LAST})", TOTAL_FORECAST_MARGIN),
     "demand/object/sequence", NUM2_FMT),
    ("建议分配量合计",
     (f"=SUM({SEQ}!$N${SEQ_FIRST}:$N${SEQ_LAST})", TOTAL_ALLOCATED),
     (f"=SUM($G${POOL_FIRST_ROW}:$G${POOL_LAST_ROW})", TOTAL_ALLOCATED),
     (f"=SUM({SUP}!$J${SUP_FIRST}:$J${SUP_LAST})-SUM($I${POOL_FIRST_ROW}:$I${POOL_LAST_ROW})", TOTAL_ALLOCATED),
     "sequence/pool/supply-remaining", INT_FMT),
    ("分配毛利贡献合计",
     (f"=SUM({SEQ}!$Q${SEQ_FIRST}:$Q${SEQ_LAST})", TOTAL_ALLOC_MARGIN),
     (f"=SUMPRODUCT({SEQ}!$N${SEQ_FIRST}:$N${SEQ_LAST},{SEQ}!$J${SEQ_FIRST}:$J${SEQ_LAST})", TOTAL_ALLOC_MARGIN),
     "—",
     "sequence row total/sumproduct", NUM2_FMT),
]
for idx, (name, v1, v2, v3, note, fmt) in enumerate(overall_checks):
    rr = 4 + idx
    put(ws_cls, rr, 1, name)
    put(ws_cls, rr, 2, v1, fmt=fmt)
    put(ws_cls, rr, 3, v2, fmt=fmt)
    if isinstance(v3, tuple):
        put(ws_cls, rr, 4, v3, fmt=fmt)
    else:
        put(ws_cls, rr, 4, v3)
    if name == "预测销售额合计" or name == "分配毛利贡献合计":
        diff_formula = f"=ROUND(ABS(B{rr}-C{rr}),2)"
    elif fmt == NUM2_FMT:
        diff_formula = f"=ROUND(MAX(ABS(B{rr}-C{rr}),ABS(B{rr}-D{rr}),ABS(C{rr}-D{rr})),2)"
    else:
        diff_formula = f"=MAX(ABS(B{rr}-C{rr}),ABS(B{rr}-D{rr}),ABS(C{rr}-D{rr}))"
    put(ws_cls, rr, 5, (diff_formula, Decimal("0")), fmt=fmt)
    put(ws_cls, rr, 6, (f"=IF(E{rr}=0,\"闭合\",\"不闭合\")", "闭合"))
    put(ws_cls, rr, 7, note)
CLS_OVERALL_LAST = 3 + len(overall_checks)

ws_cls.cell(row=12, column=1, value="逐供给池闭合校验（仓组×品类）").font = TITLE_FONT
ws_cls.merge_cells(start_row=12, start_column=1, end_row=12, end_column=12)
pool_head = ["仓组编码", "仓组名称", "品类编码", "品类", "池预测销量", "池可分配库存", "池建议分配量",
             "池未满足需求", "分配后余量", "超池分配量", "勾稽差", "判定"]
for c, h in enumerate(pool_head, 1):
    put(ws_cls, POOL_HEAD_ROW, c, h, bold=True, fill=HDR_FILL)
for rr, (wh, cat) in enumerate(POOLS, POOL_FIRST_ROW):
    p = POOL_COV[(wh, cat)]
    alloc_used = sum(a["alloc_qty"] for a in ALLOC_ROWS if a["wh"] == wh and a["cat"] == cat)
    unmet = sum(a["unmet_qty"] for a in ALLOC_ROWS if a["wh"] == wh and a["cat"] == cat)
    rem = POOL_REMAINING[(wh, cat)]
    vals = [
        wh, p["wh_name"], cat, p["cat_name"],
        (f"=SUMIFS({SEQ}!$I${SEQ_FIRST}:$I${SEQ_LAST},{SEQ}!$E${SEQ_FIRST}:$E${SEQ_LAST},A{rr},{SEQ}!$G${SEQ_FIRST}:$G${SEQ_LAST},C{rr})", p["forecast_qty"]),
        (f"=SUMIFS({SUP}!$J${SUP_FIRST}:$J${SUP_LAST},{SUP}!$A${SUP_FIRST}:$A${SUP_LAST},A{rr},{SUP}!$C${SUP_FIRST}:$C${SUP_LAST},C{rr})", p["alloc"]),
        (f"=SUMIFS({SEQ}!$N${SEQ_FIRST}:$N${SEQ_LAST},{SEQ}!$E${SEQ_FIRST}:$E${SEQ_LAST},A{rr},{SEQ}!$G${SEQ_FIRST}:$G${SEQ_LAST},C{rr})", alloc_used),
        (f"=SUMIFS({SEQ}!$O${SEQ_FIRST}:$O${SEQ_LAST},{SEQ}!$E${SEQ_FIRST}:$E${SEQ_LAST},A{rr},{SEQ}!$G${SEQ_FIRST}:$G${SEQ_LAST},C{rr})", unmet),
        (f"=F{rr}-G{rr}", rem),
        (f"=MAX(G{rr}-F{rr},0)", 0),
        (f"=ROUND((G{rr}+I{rr})-F{rr},2)", Decimal("0")),
        (f"=IF(AND(J{rr}=0,K{rr}=0),\"闭合\",\"不闭合\")", "闭合"),
    ]
    fmts = {5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: NUM2_FMT}
    for c, v in enumerate(vals, 1):
        put(ws_cls, rr, c, v, fmt=fmts.get(c))
autowidth(ws_cls, [20, 15, 15, 15, 13, 10, 48, 13, 10, 13, 13, 10])
wrap_all(ws_cls)
print("closure sheet done")

# ---- Sheet1 评估结论总览 ----
def count_objects(pred):
    return sum(1 for o in OBJECTS if pred(o))


def count_alloc(status):
    return sum(1 for a in ALLOC_ROWS if a["status"] == status)


HIGH_RISK_N = count_objects(lambda o: o["risk_level"] == "高断货风险")
MID_RISK_N = count_objects(lambda o: o["risk_level"] == "中断货风险")
LOW_RISK_N = count_objects(lambda o: o["risk_level"] == "低断货风险")
FULL_N = count_alloc("足额分配")
PART_N = count_alloc("部分分配")
NONE_N = count_alloc("未分配")
ZERO_N = count_alloc("无需求不分配")
TIER_A_N = count_objects(lambda o: o["tier"] == "A-优先保障")
TIER_B_N = count_objects(lambda o: o["tier"] == "B-常规分配")
TIER_C_N = count_objects(lambda o: o["tier"] == "C-尾量观察")

ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · 日常销售周期常规库存分配优先级评估结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
summary_rows = [
    ("分配对象数", (f"=COUNTA({PRI}!$A${PRI_FIRST}:$A${PRI_LAST})", N_OBJECTS), "个", "6渠道×6品类", INT_FMT),
    ("预测明细行数", (f"=COUNTA({DEM}!$A${DEM_FIRST}:$A${DEM_LAST})", N_FORECAST_ROWS), "行", "4周×36对象", INT_FMT),
    ("供给池数", (f"=COUNTA({SUP}!$A${SUP_FIRST}:$A${SUP_LAST})", N_POOLS), "个", "3仓组×6品类", INT_FMT),
    ("评估周期天数", (f"=DATE({CYCLE_END.year},{CYCLE_END.month},{CYCLE_END.day})-DATE({CYCLE_START.year},{CYCLE_START.month},{CYCLE_START.day})+1", CYCLE_DAYS), "天", "2026-04-06至2026-05-03含首尾", INT_FMT),
    ("预测销量合计", (f"=SUM({DEM}!$K${DEM_FIRST}:$K${DEM_LAST})", TOTAL_FORECAST_QTY), "标准件", "36个对象4周常规需求", INT_FMT),
    ("预测销售额合计", (f"=SUM({DEM}!$P${DEM_FIRST}:$P${DEM_LAST})", TOTAL_FORECAST_SALES), "元", "常规价盘，无大促折扣", NUM2_FMT),
    ("预测毛利贡献合计", (f"=SUM({DEM}!$Q${DEM_FIRST}:$Q${DEM_LAST})", TOTAL_FORECAST_MARGIN), "元", "销量×单位毛利贡献", NUM2_FMT),
    ("仓组可分配库存合计", (f"=SUM({SUP}!$J${SUP_FIRST}:$J${SUP_LAST})", TOTAL_ALLOCATABLE), "标准件", "现存+在途-冻结-预留-安全", INT_FMT),
    ("建议分配量合计", (f"=SUM({SEQ}!$N${SEQ_FIRST}:$N${SEQ_LAST})", TOTAL_ALLOCATED), "标准件", "按优先级序列逐池分配", INT_FMT),
    ("未满足需求合计", (f"=SUM({SEQ}!$O${SEQ_FIRST}:$O${SEQ_LAST})", TOTAL_UNMET), "标准件", "预测销量-建议分配量", INT_FMT),
    ("分配后库存余量", (f"=SUM({CLS}!$I${POOL_FIRST_ROW}:$I${POOL_LAST_ROW})", TOTAL_REMAINING), "标准件", "逐池可分配库存-逐池建议分配量", INT_FMT),
    ("整体分配满足率", (f"=ROUND(SUM({SEQ}!$N${SEQ_FIRST}:$N${SEQ_LAST})/MAX(SUM({SEQ}!$I${SEQ_FIRST}:$I${SEQ_LAST}),1),6)", ALLOC_FILL_RATE), "比例", "建议分配量÷预测销量", PCT6_FMT),
    ("整体覆盖周数", (f"=ROUND(SUM({SUP}!$J${SUP_FIRST}:$J${SUP_LAST})/MAX(SUM({DEM}!$K${DEM_FIRST}:$K${DEM_LAST})/{N_WEEKS},0.000001),4)", OVERALL_COVERAGE), "周", "可分配库存÷平均周需求", NUM4_FMT),
    ("分配毛利贡献合计", (f"=SUM({SEQ}!$Q${SEQ_FIRST}:$Q${SEQ_LAST})", TOTAL_ALLOC_MARGIN), "元", "建议分配量×单位毛利贡献", NUM2_FMT),
    ("高断货风险对象数", (f"=COUNTIF({PRI}!$S${PRI_FIRST}:$S${PRI_LAST},\"高断货风险\")", HIGH_RISK_N), "个", "风险分≥40", INT_FMT),
    ("中断货风险对象数", (f"=COUNTIF({PRI}!$S${PRI_FIRST}:$S${PRI_LAST},\"中断货风险\")", MID_RISK_N), "个", "20≤风险分<40", INT_FMT),
    ("低断货风险对象数", (f"=COUNTIF({PRI}!$S${PRI_FIRST}:$S${PRI_LAST},\"低断货风险\")", LOW_RISK_N), "个", "风险分<20", INT_FMT),
    ("足额分配对象数", (f"=COUNTIF({SEQ}!$R${SEQ_FIRST}:$R${SEQ_LAST},\"足额分配\")", FULL_N), "个", "未满足需求=0且预测>0", INT_FMT),
    ("部分分配对象数", (f"=COUNTIF({SEQ}!$R${SEQ_FIRST}:$R${SEQ_LAST},\"部分分配\")", PART_N), "个", "建议量>0且缺口>0", INT_FMT),
    ("未分配对象数", (f"=COUNTIF({SEQ}!$R${SEQ_FIRST}:$R${SEQ_LAST},\"未分配\")", NONE_N), "个", "建议量=0且预测>0", INT_FMT),
    ("无需求对象数", (f"=COUNTIF({SEQ}!$R${SEQ_FIRST}:$R${SEQ_LAST},\"无需求不分配\")", ZERO_N), "个", "预测销量=0，不占用库存", INT_FMT),
    ("A-优先保障对象数", (f"=COUNTIF({PRI}!$V${PRI_FIRST}:$V${PRI_LAST},\"A-优先保障\")", TIER_A_N), "个", "顺位1~8", INT_FMT),
    ("B-常规分配对象数", (f"=COUNTIF({PRI}!$V${PRI_FIRST}:$V${PRI_LAST},\"B-常规分配\")", TIER_B_N), "个", "顺位9~20", INT_FMT),
    ("C-尾量观察对象数", (f"=COUNTIF({PRI}!$V${PRI_FIRST}:$V${PRI_LAST},\"C-尾量观察\")", TIER_C_N), "个", "顺位21~36", INT_FMT),
    ("首位分配对象", (f"=INDEX({SEQ}!$B${SEQ_FIRST}:$B${SEQ_LAST},1)", ALLOC_ROWS[0]["key"]), "对象键", "综合优先级分第1位", None),
    ("首位综合优先级分", (f"=INDEX({SEQ}!$T${SEQ_FIRST}:$T${SEQ_LAST},1)", ALLOC_ROWS[0]["composite"]), "分", "四因素加权分", SCORE_FMT),
    ("覆盖恰压线判例", (f"=SUMIFS({COV}!$H${COV_FIRST}:$H${COV_LAST},{COV}!$A${COV_FIRST}:$A${COV_LAST},\"WH-EA\",{COV}!$C${COV_FIRST}:$C${COV_LAST},\"DIAPER\")", POOL_COV[("WH-EA", "DIAPER")]["coverage"]), "周", "WH-EA×DIAPER覆盖恰=3.0000周，判警戒覆盖", NUM4_FMT),
    ("最大闭合差", (f"=MAX({CLS}!$E$4:$E${CLS_OVERALL_LAST})", Decimal("0")), "元/件", "六项总体校验最大绝对差", NUM2_FMT),
]
for rr, row in enumerate(summary_rows, 4):
    label, val, unit, note, fmt = row
    put(ws, rr, 1, label)
    put(ws, rr, 2, val, fmt=fmt)
    put(ws, rr, 3, unit)
    put(ws, rr, 4, note)
SUMMARY_LAST = 3 + len(summary_rows)
put(ws, SUMMARY_LAST + 1, 1, "全部闭合")
put(ws, SUMMARY_LAST + 1, 2, (f"=IF(B{SUMMARY_LAST}=0,\"是\",\"否\")", "是"))
put(ws, SUMMARY_LAST + 1, 3, "判定")
put(ws, SUMMARY_LAST + 1, 4, "最大闭合差=0即全部闭合")
autowidth(ws, [24, 20, 10, 68])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet9 评估报告与建议 ----
def fmoney(x):
    return f"{q2(x):,.2f}"


def fint(x):
    return f"{int(x):,}"


def score_text(x):
    return f"{q6(x):.6f}"


top = ALLOC_ROWS[0]
second = ALLOC_ROWS[1]
high_cov = [p for p in POOL_COV.values() if p["class"] == "健康覆盖"]
low_cov = [p for p in POOL_COV.values() if p["class"] == "极低覆盖"]
exact_cov = POOL_COV[("WH-EA", "DIAPER")]
ws = ws_rep
ws.cell(row=1, column=1, value=f"{ENTITY} · 日常销售周期常规库存分配优先级评估报告").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
top8_lines = "\n".join(
    f"{a['rank']}. {a['channel_name']}×{a['cat_name']}：综合分{score_text(a['composite'])}，预测{fint(a['forecast_qty'])}件，建议分配{fint(a['alloc_qty'])}件，{a['status']}。"
    for a in ALLOC_ROWS[:8]
)
rep_lines = [
    ("一、评估范围与常规边界",
     f"本次评估覆盖{len(CHANNELS)}个渠道、{len(WAREHOUSES)}个仓组、{len(CATS)}个品类，形成{N_OBJECTS}个渠道×品类分配对象和{N_POOLS}个仓组×品类供给池；评估周期为{CYCLE_START.isoformat()}至{CYCLE_END.isoformat()}共{CYCLE_DAYS}天。所有需求均为日常销售周期常规预测，不叠加618、双11、直播专场等峰值系数；不使用大促锁定库存、预售锁库或物流截仓时效加权。"),
    ("二、总体结论",
     f"4周预测销量合计{fint(TOTAL_FORECAST_QTY)}标准件，预测销售额{fmoney(TOTAL_FORECAST_SALES)}元，预测毛利贡献{fmoney(TOTAL_FORECAST_MARGIN)}元；仓组可分配库存合计{fint(TOTAL_ALLOCATABLE)}标准件，整体覆盖{OVERALL_COVERAGE}周。按综合优先级序列分配后，建议分配量{fint(TOTAL_ALLOCATED)}标准件，整体分配满足率{pct_text(ALLOC_FILL_RATE)}，未满足需求{fint(TOTAL_UNMET)}标准件，分配后库存余量{fint(TOTAL_REMAINING)}标准件，分配毛利贡献{fmoney(TOTAL_ALLOC_MARGIN)}元。"),
    ("三、优先级序列结论",
     f"首位对象为{top['channel_name']}×{top['cat_name']}（{top['key']}），综合优先级分{score_text(top['composite'])}，预测销量{fint(top['forecast_qty'])}件，建议分配{fint(top['alloc_qty'])}件，状态为{top['status']}；第2位为{second['channel_name']}×{second['cat_name']}，综合优先级分{score_text(second['composite'])}。A-优先保障对象共{TIER_A_N}个，B-常规分配对象{TIER_B_N}个，C-尾量观察对象{TIER_C_N}个。前8位序列如下：\n{top8_lines}"),
    ("四、覆盖周数与断货风险发现",
     f"18个供给池中，极低覆盖{len(low_cov)}个、偏低覆盖{sum(1 for p in POOL_COV.values() if p['class'] == '偏低覆盖')}个、警戒覆盖{sum(1 for p in POOL_COV.values() if p['class'] == '警戒覆盖')}个、健康覆盖{len(high_cov)}个。WH-EA×DIAPER池覆盖周数恰为{exact_cov['coverage']}周，按左闭右开边界判警戒覆盖。对象风险分层为高断货风险{HIGH_RISK_N}个、中断货风险{MID_RISK_N}个、低断货风险{LOW_RISK_N}个。"),
    ("五、分配执行结果",
     f"36个对象中，足额分配{FULL_N}个、部分分配{PART_N}个、未分配{NONE_N}个、无需求不分配{ZERO_N}个。CH-MS-MATER预测销量为0，按规则保留在序列但不占用库存。逐池分配均未超池，缺口来自供给池总可分配量不足或高顺位对象先占用池余量。"),
    ("六、闭合校验",
     f"对象计数、预测销量、预测销售额、预测毛利贡献、建议分配量、分配毛利贡献六项总体校验全部闭合；预测销售额勾稽差0.00元，预测毛利贡献勾稽差0.00元。18个供给池逐池满足『建议分配量+分配后余量=池可分配库存』，超池分配量为0，逐池勾稽差为0。"),
    ("七、执行建议",
     "1. 对A-优先保障对象当日释放库存并复核拣货波次，尤其关注纸尿裤、喂养用品和高毛利寝居用品。\n"
     "2. 对部分分配与未分配对象生成补货候补清单，按缺口量和毛利贡献反馈需求计划员。\n"
     "3. 对高断货风险对象优先确认供应商填充率和在途到货，不因低顺位渠道占用紧缺池余量。\n"
     "4. 对健康覆盖池保留安全余量，避免把常规周期余量误判为大促保障库存。\n"
     "5. 下一轮常规评估时重跑预测快照与库存快照；若进入大促保障场景，必须另建大促锁库、峰值需求和截仓时效模型，不得复用本题结论。"),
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
        ws.row_dimensions[r].height = max(28, 15 * (len(para) // 62 + 1))
        r += 1
    r += 1
autowidth(ws, [24, 118])
print("report sheet done")

# ============================================================
# 十、保存交付物、公式缓存回读与语义复核
# ============================================================
deliv_path = os.path.join(DEL, "棉朵BloomBaby_常规库存分配优先级评估底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
errors = []


def cv(ws, row, col):
    return ws.cell(row=row, column=col).value


def cd(ws, row, col):
    v = cv(ws, row, col)
    return D(v if v is not None else 0)


def close_enough(a, b, tol=Decimal("0.000001")):
    return abs(D(a) - D(b)) <= tol


wsdv = wbv["需求预测明细"]
wssv = wbv["仓组供给测算"]
wsov = wbv["对象需求归集"]
wscv = wbv["覆盖周数测算"]
wspv = wbv["优先级评分"]
wsqv = wbv["常规分配序列"]
wskv = wbv["分配闭合校验"]
wsuv = wbv["评估结论总览"]

# 1) 明细层数量、销售额、毛利贡献闭合
sum_qty = sum(cd(wsdv, i, 11) for i in range(DEM_FIRST, DEM_LAST + 1))
sum_sales = q2(sum(cd(wsdv, i, 16) for i in range(DEM_FIRST, DEM_LAST + 1)))
sum_margin = q2(sum(cd(wsdv, i, 17) for i in range(DEM_FIRST, DEM_LAST + 1)))
if sum_qty != D(TOTAL_FORECAST_QTY):
    errors.append(f"明细销量合计{sum_qty} != {TOTAL_FORECAST_QTY}")
if sum_sales != TOTAL_FORECAST_SALES:
    errors.append(f"明细销售额{sum_sales} != {TOTAL_FORECAST_SALES}")
if sum_margin != TOTAL_FORECAST_MARGIN:
    errors.append(f"明细毛利{sum_margin} != {TOTAL_FORECAST_MARGIN}")

# 2) 供给层逐行复算可分配库存
for i in range(SUP_FIRST, SUP_LAST + 1):
    calc = cd(wssv, i, 5) + cd(wssv, i, 6) - cd(wssv, i, 7) - cd(wssv, i, 8) - cd(wssv, i, 9)
    if calc != cd(wssv, i, 10):
        errors.append(f"供给行{i}可分配库存复算不符")
        break
if sum(cd(wssv, i, 10) for i in range(SUP_FIRST, SUP_LAST + 1)) != D(TOTAL_ALLOCATABLE):
    errors.append("供给层可分配库存合计不符")

# 3) 对象层逐键复算需求与毛利
obj_by_key = {o["key"]: o for o in OBJECTS}
for i in range(OBJ_FIRST, OBJ_LAST + 1):
    key = cv(wsov, i, 1)
    o = obj_by_key.get(key)
    if not o:
        errors.append(f"对象行{i}未知键{key}")
        continue
    if cd(wsov, i, 8) != D(o["forecast_qty"]):
        errors.append(f"{key}预测销量不符")
    if q2(cd(wsov, i, 10)) != o["forecast_margin"]:
        errors.append(f"{key}预测毛利不符")
    if q2(cd(wsov, i, 15)) != o["contrib"]:
        errors.append(f"{key}单位毛利不符")

# 4) 覆盖层复算覆盖周数、缺口率和紧急分
for i in range(COV_FIRST, COV_LAST + 1):
    key = (cv(wscv, i, 1), cv(wscv, i, 3))
    p = POOL_COV.get(key)
    if not p:
        errors.append(f"覆盖行{i}未知池{key}")
        continue
    if cd(wscv, i, 7) != D(p["alloc"]):
        errors.append(f"{key}池可分配库存不符")
    if not close_enough(cd(wscv, i, 8), p["coverage"], Decimal("0.0001")):
        errors.append(f"{key}覆盖周数不符")
    if not close_enough(cd(wscv, i, 10), p["shortage_ratio"]):
        errors.append(f"{key}缺口率不符")
    if not close_enough(cd(wscv, i, 12), p["urgency"]):
        errors.append(f"{key}覆盖紧急分不符")

# 5) 评分层复算四项分数、综合分和排名
for i in range(PRI_FIRST, PRI_LAST + 1):
    key = cv(wspv, i, 1)
    o = obj_by_key.get(key)
    if not o:
        errors.append(f"评分行{i}未知键{key}")
        continue
    checks = [(12, o["demand_score"], "销量预测分"), (13, o["margin_score"], "毛利贡献分"),
              (18, o["risk_score"], "断货风险分"), (20, o["composite"], "综合优先级分")]
    for col, exp, label in checks:
        if not close_enough(cd(wspv, i, col), exp):
            errors.append(f"{key}{label}不符")
    if int(cd(wspv, i, 21)) != o["rank"]:
        errors.append(f"{key}排名不符")
    if cv(wspv, i, 19) != o["risk_level"]:
        errors.append(f"{key}风险等级不符")

# 6) 序列层按顺位独立重跑逐池分配
remaining_check = {(s["wh"], s["cat"]): s["alloc"] for s in SUPPLY_ROWS}
for pos, i in enumerate(range(SEQ_FIRST, SEQ_LAST + 1), 1):
    key = cv(wsqv, i, 2)
    a = ALLOC_ROWS[pos - 1]
    if key != a["key"] or int(cd(wsqv, i, 1)) != pos:
        errors.append(f"序列第{pos}位键或顺位不符: {key}")
        continue
    pool = (cv(wsqv, i, 5), cv(wsqv, i, 7))
    forecast = int(cd(wsqv, i, 9))
    before = remaining_check[pool]
    exp_alloc = max(0, min(forecast, before))
    exp_unmet = max(forecast - exp_alloc, 0)
    if int(cd(wsqv, i, 13)) != before:
        errors.append(f"{key}分配前池余量不符")
    if int(cd(wsqv, i, 14)) != exp_alloc:
        errors.append(f"{key}建议分配量不符")
    if int(cd(wsqv, i, 15)) != exp_unmet:
        errors.append(f"{key}未满足需求不符")
    if q2(cd(wsqv, i, 17)) != q2(D(exp_alloc) * a["unit_contrib"]):
        errors.append(f"{key}分配毛利不符")
    remaining_check[pool] -= exp_alloc

# 7) 闭合校验表零差异、总览关键值正确
for i in range(4, CLS_OVERALL_LAST + 1):
    if abs(cd(wskv, i, 5)) > Decimal("0.005"):
        errors.append(f"总体闭合行{i}差异非零")
for i in range(POOL_FIRST_ROW, POOL_LAST_ROW + 1):
    if cd(wskv, i, 10) != 0 or cd(wskv, i, 11) != 0:
        errors.append(f"池闭合行{i}超池或勾稽差非零")
        break
if cd(wsuv, 8, 2) != D(TOTAL_FORECAST_QTY):
    errors.append("总览预测销量不符")
if cd(wsuv, 12, 2) != D(TOTAL_ALLOCATED):
    errors.append("总览建议分配量不符")
if q2(cd(wsuv, 31, 2)) != Decimal("0.00"):
    errors.append("总览最大闭合差非零")
assert not errors, "语义复核失败: " + "; ".join(errors[:20])
print("semantic recheck OK")

# ============================================================
# 十一、spec.json：表单与评分标准内容（数字全部来自实算结果）
# ============================================================
FORMULA_NODES_ACTUAL = 0
for _wsx in wb2.worksheets:
    for _row in _wsx.iter_rows():
        for _cell in _row:
            if isinstance(_cell.value, str) and _cell.value.startswith("="):
                FORMULA_NODES_ACTUAL += 1

ATT_FILES = [
    "附件01_常规库存分配任务总账.xlsx",
    "附件02_日常销售销量预测明细.xlsx",
    "附件03_仓组库存与在途台账.xlsx",
    "附件04_毛利贡献与断货风险参数.xlsx",
    "附件05_常规分配优先级规则.xlsx",
]
DELIV_FILE = os.path.basename(deliv_path)

cov_class_n = {name: sum(1 for p in POOL_COV.values() if p["class"] == name)
               for name in ["极低覆盖", "偏低覆盖", "警戒覆盖", "健康覆盖"]}
seq_lines = "\n".join(
    f"{a['rank']}. {a['key']}｜{a['channel_name']}×{a['cat_name']}｜综合分{score_text(a['composite'])}｜预测{fint(a['forecast_qty'])}件｜分配{fint(a['alloc_qty'])}件｜缺口{fint(a['unmet_qty'])}件｜{a['status']}｜{a['risk_level']}"
    for a in ALLOC_ROWS
)
top10_lines = "\n".join(
    f"{a['rank']}. {a['channel_name']}×{a['cat_name']}（{a['key']}）：综合分{score_text(a['composite'])}，预测{fint(a['forecast_qty'])}件，建议分配{fint(a['alloc_qty'])}件，缺口{fint(a['unmet_qty'])}件，{a['status']}。"
    for a in ALLOC_ROWS[:10]
)

prompt = f"""你是{ENTITY}（{LEGAL_ENTITY}）库存计划与渠道分配联合工作组的资深库存分配专家。公司需要在2026-04-06至2026-05-03共28天的日常销售周期内，对6个销售渠道、3个仓组、6个品类形成的36个渠道×品类分配对象评估常规库存分配优先级，并输出可执行的常规分配序列。请仅依据附件01-05独立完成评估，不要使用外部资料。

必须完成的工作：
1. 读取附件01的任务范围、渠道仓组映射与常规分配边界，确认本题只覆盖日常销售周期常规分配；不得引入618、双11、直播专场等大促锁定库存、峰值需求系数或物流截仓时效加权。
2. 读取附件02的144行销量预测明细，按渠道×品类归集4周预测销量；结合附件04常规价盘，计算预测销售额和单位毛利贡献，再汇总预测毛利贡献。
3. 读取附件03的18个仓组×品类供给池，按可分配库存=现存可用+确认在途-质检冻结-常规预留-安全库存逐池计算可分配库存。
4. 按仓组×品类池计算池预测销量、平均周需求、覆盖周数、池缺口量和池缺口率；覆盖周数保留4位小数，分母必须防除零。
5. 按附件05规则计算四项标准化分数：销量预测分权重0.30、覆盖紧急分权重0.25、毛利贡献分权重0.20、断货风险分权重0.25；断货风险分必须综合池缺口率、需求波动率、补货提前期和供应商填充率。
6. 计算综合优先级分并降序排列36个对象，按顺位1~8为A-优先保障、9~20为B-常规分配、21~36为C-尾量观察；输出完整常规分配序列。
7. 按序列从高到低逐行分配：建议分配量=MIN(对象4周预测销量,分配前池余量)，同仓组×品类池内先排前者先占用池余量；逐行给出未满足需求、分配满足率、分配毛利贡献、分配状态和动作。
8. 完成对象计数、预测销量、预测销售额、预测毛利贡献、建议分配量、分配毛利贡献闭合校验，金额勾稽差必须为0.00元；逐池校验建议分配量+分配后余量=池可分配库存，超池分配量必须为0。
9. 正确处理边界判例：WH-EA×DIAPER覆盖周数恰=3.0000周应判警戒覆盖；CH-MS-MATER预测销量=0应保留在序列但不占用库存；任何除零风险必须用分母守卫。

最终交付一份结构化Excel底稿，至少包含评估结论总览、需求预测明细、仓组供给测算、对象需求归集、覆盖周数测算、优先级评分、常规分配序列、分配闭合校验、评估报告与建议9张工作表；关键计算必须使用真实Excel公式并可复算。"""

golden = f"""《{ENTITY}_常规库存分配优先级评估底稿》目标结论

一、评估范围与常规边界
本评估覆盖2026-04-06至2026-05-03共28天、{N_WEEKS}个完整自然周，包含6个渠道、3个仓组、6个品类，形成{N_OBJECTS}个渠道×品类分配对象、{N_POOLS}个仓组×品类供给池和{N_FORECAST_ROWS}行销量预测明细。全部需求均为日常销售周期常规需求；本答案不使用大促锁定库存、峰值需求系数、平台活动价或物流截仓时效加权，与大促保障分配场景严格区隔。

二、总体测算结论
4周预测销量合计{fint(TOTAL_FORECAST_QTY)}标准件，预测销售额{fmoney(TOTAL_FORECAST_SALES)}元，预测毛利贡献{fmoney(TOTAL_FORECAST_MARGIN)}元。仓组可分配库存合计{fint(TOTAL_ALLOCATABLE)}标准件，整体覆盖{OVERALL_COVERAGE}周。按优先级序列分配后，建议分配量合计{fint(TOTAL_ALLOCATED)}标准件，未满足需求{fint(TOTAL_UNMET)}标准件，分配后库存余量{fint(TOTAL_REMAINING)}标准件，整体分配满足率{pct_text(ALLOC_FILL_RATE)}，分配毛利贡献{fmoney(TOTAL_ALLOC_MARGIN)}元。

三、覆盖与风险结论
18个供给池中，极低覆盖{cov_class_n['极低覆盖']}个、偏低覆盖{cov_class_n['偏低覆盖']}个、警戒覆盖{cov_class_n['警戒覆盖']}个、健康覆盖{cov_class_n['健康覆盖']}个。WH-EA×DIAPER池预测销量{fint(POOL_COV[('WH-EA','DIAPER')]['forecast_qty'])}件、可分配库存{fint(POOL_COV[('WH-EA','DIAPER')]['alloc'])}件，覆盖周数恰为3.0000周，按边界判警戒覆盖。对象断货风险分层为高风险{HIGH_RISK_N}个、中风险{MID_RISK_N}个、低风险{LOW_RISK_N}个。

四、优先级序列前10位
{top10_lines}

五、完整常规分配序列
{seq_lines}

六、分配状态与执行动作
36个对象中，足额分配{FULL_N}个、部分分配{PART_N}个、未分配{NONE_N}个、无需求不分配{ZERO_N}个。CH-MS-MATER预测销量为0，保留在序列末端但不占用库存。A-优先保障对象{TIER_A_N}个，B-常规分配对象{TIER_B_N}个，C-尾量观察对象{TIER_C_N}个。足额分配对象按序列释放；部分分配对象分配后标记缺口；未分配对象转入候补清单。

七、闭合校验结论
对象计数、预测销量、预测销售额、预测毛利贡献、建议分配量、分配毛利贡献六项总体校验全部闭合；预测销售额勾稽差0.00元，预测毛利贡献勾稽差0.00元，分配毛利贡献勾稽差0.00元。18个供给池逐池满足建议分配量+分配后余量=池可分配库存，超池分配量为0，逐池勾稽差为0。交付物内公式缓存回读与语义复算均为零误差。"""

steps = [
    "读取附件01任务总账、渠道仓组映射和常规边界，锁定6渠道、3仓组、6品类、36个分配对象与28天日常销售周期，排除大促锁库、峰值需求和截仓时效因素。",
    "读取附件02销量预测明细144行，按渠道×品类归集4周预测销量；读取附件04常规价盘与风险参数，逐行计算单位毛利贡献、预测销售额和预测毛利贡献。",
    "读取附件03仓组库存与在途台账18个供给池，按现存可用+确认在途-质检冻结-常规预留-安全库存计算池可分配库存。",
    "按仓组×品类池计算池预测销量、平均周需求、覆盖周数、池缺口量和池缺口率，按附件05边界判定极低/偏低/警戒/健康覆盖，识别WH-EA×DIAPER恰=3.0000周判警戒覆盖。",
    "按销量预测、覆盖紧急、毛利贡献、断货风险四项标准化分数和0.30/0.25/0.20/0.25权重计算综合优先级分，降序输出36个对象排名与A/B/C层级。",
    "按优先级序列逐行执行池余量分配，计算建议分配量、未满足需求、分配满足率、分配毛利贡献、分配状态和动作；保留零需求对象但不分配库存。",
    "执行对象计数、数量、销售额、毛利贡献、分配量与逐池勾稽闭合校验，确认金额勾稽差0.00元、超池分配量0，并形成9表结构化Excel底稿。",
]

rubrics = [
    [
        "常规分配范围、对象完整性与场景区隔",
        f"正确识别本题是日常销售周期常规库存分配，评估期为2026-04-06至2026-05-03共28天；完整覆盖6个渠道、3个仓组、6个品类、{N_OBJECTS}个渠道×品类分配对象、{N_POOLS}个供给池和{N_FORECAST_ROWS}行预测明细，并明确不引入大促锁定库存、峰值需求系数或物流截仓时效加权。",
        "对象边界和场景边界是评估优先级的第一控制点；把大促保障因素混入常规分配会导致排序口径失真。",
        "附件01「任务范围」「渠道仓组映射」「常规分配边界」；交付物「评估结论总览」。",
        f"28天、4周、6渠道、3仓组、6品类、{N_OBJECTS}个对象、{N_POOLS}个供给池、{N_FORECAST_ROWS}行预测明细；计数误差为0。",
        "渠道和品类名称可按附件编码或名称引用，但每个渠道×品类对象只能出现一次；常规场景排除项必须明确。",
        "把本题误作大促保障分配、引入峰值倍数或截仓时效、漏掉渠道/仓组/品类、重复计算对象、删除零需求对象。",
    ],
    [
        "销量预测归集与需求金额测算",
        f"按附件02逐周汇总渠道×品类4周预测销量，并结合附件04常规价盘计算预测销售额和预测毛利贡献；总量必须为{fint(TOTAL_FORECAST_QTY)}标准件，预测销售额{fmoney(TOTAL_FORECAST_SALES)}元，预测毛利贡献{fmoney(TOTAL_FORECAST_MARGIN)}元。",
        "销量预测是需求规模分和序列分配需求的基础；汇总键错、周次漏算或价盘错用会污染全部下游评分。",
        "附件02「销量预测明细」；附件04「价格毛利风险参数」；交付物「需求预测明细」「对象需求归集」。",
        f"预测销量合计{fint(TOTAL_FORECAST_QTY)}；销售额{fmoney(TOTAL_FORECAST_SALES)}元；毛利贡献{fmoney(TOTAL_FORECAST_MARGIN)}元；金额勾稽差0.00元。",
        "预测销量可按周或对象两种路径展示，但最终对象合计必须与明细合计一致；金额保留2位小数。",
        "只汇总数量不计算金额、把4周误作1周、用错渠道价盘、把单位成本当毛利、漏算零需求对象导致计数不闭合。",
    ],
    [
        "仓组可分配库存与覆盖周数测算",
        f"按现存可用+确认在途-质检冻结-常规预留-安全库存逐池计算可分配库存，合计{fint(TOTAL_ALLOCATABLE)}标准件；按池可分配库存÷池平均周需求计算覆盖周数，WH-EA×DIAPER覆盖周数恰=3.0000并判警戒覆盖。",
        "库存覆盖周数反映供给池能支撑当前日常需求的时长，是覆盖紧急分和缺口率的共同基础。",
        "附件03「库存供给台账」；附件05「覆盖与风险判定」；交付物「仓组供给测算」「覆盖周数测算」。",
        f"供给池18个；可分配库存合计{fint(TOTAL_ALLOCATABLE)}；WH-EA×DIAPER预测{fint(POOL_COV[('WH-EA','DIAPER')]['forecast_qty'])}件、可分配{fint(POOL_COV[('WH-EA','DIAPER')]['alloc'])}件、覆盖3.0000周。",
        "覆盖周数保留4位小数；3.0000≤覆盖<4.0000判警戒覆盖；分母必须用MAX守卫防除零。",
        "把安全库存也用于分配、漏减质检冻结或常规预留、用单渠道需求替代池需求、把恰=3.0000周判成偏低覆盖。",
    ],
    [
        "毛利贡献计算与标准化",
        f"逐对象按销售单价-单位成本-渠道履约费计算单位毛利贡献，再以预测销量×单位毛利贡献计算预测毛利贡献；毛利贡献分=对象预测毛利贡献÷全部对象最大预测毛利贡献×100，最高对象标准化为100分。",
        "毛利贡献衡量缺货机会成本和库存投入回报，是常规分配优先级中区别于单纯销量规模的价值因素。",
        "附件04「价格毛利风险参数」；附件05「评分权重」；交付物「对象需求归集」「优先级评分」。",
        f"预测毛利贡献合计{fmoney(TOTAL_FORECAST_MARGIN)}元；分配毛利贡献合计{fmoney(TOTAL_ALLOC_MARGIN)}元；毛利贡献金额勾稽差0.00元。",
        "毛利贡献可用元或万元展示但必须保留2位小数；标准化分保留6位小数；最高分为100。",
        "用销售额替代毛利、漏扣渠道履约费、把成本率当毛利率、标准化时分母不用最大值、金额四舍五入规则不一致。",
    ],
    [
        "断货风险分计算与风险分层",
        f"按100×(0.50×池缺口率+0.18×需求波动率+0.17×MIN(补货提前期,14)÷14+0.15×(1-供应商填充率))计算断货风险分并封顶100；风险分≥40判高断货风险，20≤风险分<40判中断货风险，<20判低断货风险；结果应为高{HIGH_RISK_N}个、中{MID_RISK_N}个、低{LOW_RISK_N}个。",
        "断货风险把池缺口、需求不确定性和供应补货能力合并为风险维度，避免只看覆盖周数而忽视波动和补货可靠性。",
        "附件04「价格毛利风险参数」；附件05「覆盖与风险判定」；交付物「优先级评分」N~S列。",
        f"风险分层计数高{HIGH_RISK_N}、中{MID_RISK_N}、低{LOW_RISK_N}；合计{N_OBJECTS}；风险分保留6位小数。",
        "补货提前期超过14天按14天截顶；供应商填充率、波动率均按0~1小数参与计算。",
        "只用覆盖周数替代风险分、漏掉供应商填充率、把波动率当百分数直接乘100、风险阈值闭区间判错。",
    ],
    [
        "综合优先级评分、排名与层级划分",
        f"按综合优先级分=销量预测分×0.30+覆盖紧急分×0.25+毛利贡献分×0.20+断货风险分×0.25计算并降序排名；首位必须是{top['key']}，综合分{score_text(top['composite'])}，第二位必须是{second['key']}，综合分{score_text(second['composite'])}；顺位1~8判A-优先保障、9~20判B-常规分配、21~36判C-尾量观察。",
        "综合评分把四类因素转成单一排序序列；权重漏用或排序方向错误会直接改变库存释放顺序。",
        "附件05「评分权重」「序列与分配规则」；交付物「优先级评分」T~V列、「常规分配序列」A列。",
        f"综合分保留6位小数且无精确并列；A层{TIER_A_N}个、B层{TIER_B_N}个、C层{TIER_C_N}个；排名1~36连续无重号。",
        "允许用COUNTIF或等效排名公式，但必须与综合分降序一致；如发生并列须按附件05同分规则处理。",
        "权重加总不等于1、把低覆盖当低优先级、排名升序方向反了、层级区间错用、出现重复顺位。",
    ],
    [
        "序列化库存分配与缺口计算",
        f"按优先级序列从高到低逐行分配，建议分配量=MIN(对象4周预测销量,分配前池余量)，同一仓组×品类池先排前者先占用池余量；建议分配量合计必须为{fint(TOTAL_ALLOCATED)}标准件，未满足需求{fint(TOTAL_UNMET)}标准件，分配后库存余量{fint(TOTAL_REMAINING)}标准件。",
        "序列化分配体现库存稀缺下的先后顺序；不追踪池余量会导致同一库存被多个渠道重复占用。",
        "附件05「序列与分配规则」；交付物「常规分配序列」L~R列。",
        f"分配满足率{pct_text(ALLOC_FILL_RATE)}；足额分配{FULL_N}个、部分分配{PART_N}个、未分配{NONE_N}个、无需求不分配{ZERO_N}个；逐池超池分配量0。",
        "建议分配量不得为负、不得超过对象需求或池余量；预测销量=0对象必须保留但不占用库存。",
        "按对象独立库存重复分配、不扣减前排占用、把缺口写成负数、删除零需求对象、低顺位对象在高顺位前占用紧缺池。",
    ],
    [
        "闭合校验、金额勾稽与逐池约束",
        "完整执行对象计数、预测销量、预测销售额、预测毛利贡献、建议分配量、分配毛利贡献六项总体校验，并逐池验证建议分配量+分配后余量=池可分配库存、超池分配量=0；所有金额勾稽差必须为0.00元。",
        "闭合校验是底稿可信度的最终闸门；任一差异非零说明明细、归集、评分或序列之间存在断层。",
        "附件05「闭合校验规则」；交付物「分配闭合校验」总体校验与逐池校验两区。",
        f"六项总体校验最大绝对差0.00；18个供给池勾稽差全为0；预测销售额{fmoney(TOTAL_FORECAST_SALES)}元、预测毛利贡献{fmoney(TOTAL_FORECAST_MARGIN)}元跨层一致。",
        "金额以ROUND_HALF_UP保留2位后必须精确闭合；数量为整数必须精确相等，不得用约等于放过差异。",
        "只校验总量不逐池校验、用容差放过0.01元差异、只写结论不写公式、超池分配仍判闭合。",
    ],
    [
        "交付物结构、真实公式与可复算性",
        "交付物为单一xlsx，包含评估结论总览、需求预测明细、仓组供给测算、对象需求归集、覆盖周数测算、优先级评分、常规分配序列、分配闭合校验、评估报告与建议9张工作表；关键归集、评分、排名、逐池分配和闭合校验使用真实Excel公式，并保留可回读缓存值，重算结果与缓存一致。",
        "公式化是评估底稿可审计的硬要求；只有静态结果无法验证销量、覆盖、毛利、风险和序列之间的因果链。",
        f"交付物「{DELIV_FILE}」全部9表；tmp/stats.json「formula_verification」。",
        f"9表齐全；公式单元格{FORMULA_NODES_ACTUAL}个且缓存回读零误差；语义复算零误差；金额2位小数、覆盖周数4位小数、比例和评分6位小数。",
        "汇总指标可引用明细区或使用SUMIFS/INDEX/MATCH等效公式；判定文字可用IF公式，但必须与附件05阈值一致。",
        "只放静态数值无公式、公式引用错列错行、缓存值与公式结果不符、缺少分配序列或闭合校验表、比例位数不足。",
    ],
    [
        "边界判例、执行建议与常规场景纪律（加分项）",
        "在结论中正确处理并说明边界与执行纪律：WH-EA×DIAPER覆盖恰=3.0000周判警戒覆盖；CH-MS-MATER预测销量=0保留序列但不占用库存；所有除零风险使用分母守卫；建议覆盖A层释放、缺口候补、高风险供应确认、健康覆盖池余量保护，并明确进入大促场景必须另建锁库/峰值/截仓模型。",
        "加分项考察从算得对到用得上的完整度；边界纪律和执行建议决定评估结果能否安全进入日常补货执行。",
        "附件01「常规分配边界」；附件05「序列与分配规则」；交付物「评估报告与建议」。",
        "边界判例至少覆盖恰压线、零需求、防除零三类；建议必须与高风险、缺口和覆盖结论一一对应，不得虚构附件外事实。",
        "建议可侧重补货、库存释放或供应商确认任一方向，但必须保持常规分配边界，不得反向修改阈值。",
        "把恰压线判错、删除零需求对象、建议引入大促锁库或峰值系数、对低风险无缺口对象编造紧急动作。",
    ],
]

spec = {
    "tid": TID,
    "s2": S2,
    "s3": S3,
    "industry": INDUSTRY,
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "10年以上母婴零售库存计划、渠道分配与供应链计划经验，主导过多渠道销量预测归集、仓组可分配库存核算、库存覆盖周数评估、毛利贡献测算、断货风险分层和常规分配序列落地；熟悉Excel SUMIFS/INDEX/MATCH/COUNTIF实算底稿、逐池勾稽闭合、恰压线边界判定和ROUND_HALF_UP金额纪律，能够把库存优先级评估转化为可审计、可执行的分配工作底稿。",
    "prompt": prompt,
    "attach_list": "；".join(ATT_FILES),
    "long_attach1": "5份附件分别承载常规分配任务边界与渠道仓组映射、144行日常销量预测、18个仓组×品类库存与在途事实、36个对象的常规价盘/毛利/风险输入、评分权重与序列分配规则。库存分配优先级必须跨附件关联需求、供给、毛利、风险和执行规则，缺少任一附件都无法唯一复算覆盖周数、综合排序、逐池分配量或闭合校验，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": DELIV_FILE,
    "long_attach2": "理想回复附件是完整Excel常规库存分配优先级评估底稿，内含144行预测明细归集、18个供给池可分配库存、36个对象四因素评分、完整常规分配序列、逐池库存占用和六项闭合校验，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐行池余量扣减、排名公式、金额勾稽和边界判例，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "库存计划与渠道分配专家",
}
assert len(rubrics) == 10 and all(len(r) == 7 for r in rubrics)
with open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8") as f:
    json.dump(spec, f, ensure_ascii=False, indent=1)
print("spec.json written")

# ============================================================
# 十二、TASK.md 与 docs/tasks/<tid>.md
# ============================================================
task_md = f"""---
title: 评估库存分配优先级 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {GENERATED_DATE.isoformat()}
updated: {GENERATED_DATE.isoformat()}
owner: self
source: ai
---

# 评估库存分配优先级 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | {INDUSTRY} |
| 二级Skill | {S2} |
| 三级Skill | {S3} |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby（棉朵（上海）母婴科技有限公司）库存计划与渠道分配联合工作组：在2026-04-06至2026-05-03共28天的日常销售周期内，对6个渠道、3个仓组、6个品类形成的36个渠道×品类对象评估常规库存分配优先级。任务链路为销量预测归集→仓组可分配库存测算→覆盖周数与缺口率计算→毛利贡献测算→断货风险分层→四因素综合排序→逐池序列化分配→闭合校验→9表结构化Excel底稿。

meta 说明：本题为 wave_78 T5 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

场景区隔：本题只覆盖日常销售周期常规分配；不覆盖618/双11大促备货周期，不使用大促锁定库存、峰值需求、平台活动价或物流截仓时效。上述大促保障因素属于 wave_78 T6，不属于本题。

## 关键数字（tmp/stats.json 实算）

- 评估规模：6渠道、3仓组、6品类、{N_OBJECTS}个分配对象、{N_POOLS}个供给池、{N_FORECAST_ROWS}行预测明细、{CYCLE_DAYS}天。
- 需求金额：预测销量{fint(TOTAL_FORECAST_QTY)}标准件，预测销售额{fmoney(TOTAL_FORECAST_SALES)}元，预测毛利贡献{fmoney(TOTAL_FORECAST_MARGIN)}元。
- 供给分配：可分配库存{fint(TOTAL_ALLOCATABLE)}标准件，建议分配{fint(TOTAL_ALLOCATED)}标准件，未满足{fint(TOTAL_UNMET)}标准件，分配后余量{fint(TOTAL_REMAINING)}标准件，整体满足率{pct_text(ALLOC_FILL_RATE)}。
- 覆盖结构：极低覆盖{cov_class_n['极低覆盖']}池、偏低覆盖{cov_class_n['偏低覆盖']}池、警戒覆盖{cov_class_n['警戒覆盖']}池、健康覆盖{cov_class_n['健康覆盖']}池；WH-EA×DIAPER恰=3.0000周判警戒覆盖。
- 风险结构：高断货风险{HIGH_RISK_N}个、中断货风险{MID_RISK_N}个、低断货风险{LOW_RISK_N}个。
- 序列结构：A层{TIER_A_N}个、B层{TIER_B_N}个、C层{TIER_C_N}个；首位{top['key']}（{score_text(top['composite'])}分）。
- 分配状态：足额{FULL_N}个、部分{PART_N}个、未分配{NONE_N}个、无需求{ZERO_N}个。
- 闭合校验：六项总体校验与18池逐池校验全部闭合，金额勾稽差0.00元，超池分配量0。
- 交付物公式：{FORMULA_NODES_ACTUAL}个公式单元格，OOXML缓存值回读零误差，语义复核零误差。

## 产物清单

- `attachments/`（5）：{ '、'.join(ATT_FILES) }
- `deliverables/`（1）：{DELIV_FILE}（9表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
with open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8") as f:
    f.write(task_md)
print("TASK.md written")

task_doc = f"""---
title: 评估库存分配优先级 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {GENERATED_DATE.isoformat()}
updated: {GENERATED_DATE.isoformat()}
owner: self
source: ai
---

# 评估库存分配优先级

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | {INDUSTRY} |
| 二级Skill | {S2} |
| 三级Skill | {S3} |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | 棉朵BloomBaby日常销售周期常规库存分配：6渠道、3仓组、6品类、36个渠道×品类对象，按销量预测、库存覆盖周数、毛利贡献与断货风险排序，输出常规分配序列 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是 wave_78 T5，场景是**日常销售周期常规分配**。
- 本题按销量预测、库存覆盖周数、毛利贡献、断货风险四因素排序，输出常规分配序列。
- 本题不使用618/双11大促锁定库存、峰值需求系数、平台活动价、物流截仓时效或大促缺货损失。
- 上述大促保障因素属于 wave_78 T6；T6与本题同三级Skill但场景区隔，不得混用结论。

## 关键数字（tmp/stats.json 实算）

- 规模：6渠道、3仓组、6品类、{N_OBJECTS}个对象、{N_POOLS}个供给池、{N_FORECAST_ROWS}行预测明细、{CYCLE_DAYS}天。
- 需求：预测销量{fint(TOTAL_FORECAST_QTY)}标准件、销售额{fmoney(TOTAL_FORECAST_SALES)}元、毛利贡献{fmoney(TOTAL_FORECAST_MARGIN)}元。
- 供给：可分配库存{fint(TOTAL_ALLOCATABLE)}标准件、整体覆盖{OVERALL_COVERAGE}周。
- 分配：建议分配{fint(TOTAL_ALLOCATED)}标准件、未满足{fint(TOTAL_UNMET)}标准件、余量{fint(TOTAL_REMAINING)}标准件、满足率{pct_text(ALLOC_FILL_RATE)}、分配毛利{fmoney(TOTAL_ALLOC_MARGIN)}元。
- 覆盖：极低{cov_class_n['极低覆盖']}池、偏低{cov_class_n['偏低覆盖']}池、警戒{cov_class_n['警戒覆盖']}池、健康{cov_class_n['健康覆盖']}池；WH-EA×DIAPER恰=3.0000周判警戒覆盖。
- 风险：高{HIGH_RISK_N}个、中{MID_RISK_N}个、低{LOW_RISK_N}个。
- 序列：A层{TIER_A_N}个、B层{TIER_B_N}个、C层{TIER_C_N}个；首位{top['key']}，综合分{score_text(top['composite'])}。
- 状态：足额{FULL_N}个、部分{PART_N}个、未分配{NONE_N}个、无需求{ZERO_N}个；CH-MS-MATER零需求保留但不占用库存。
- 闭合：六项总体校验与18池逐池校验全部闭合，金额勾稽差0.00元，超池分配量0。
- 公式质量：{FORMULA_NODES_ACTUAL}个公式单元格，OOXML缓存回读零误差，语义复核零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | {', '.join(ATT_FILES)} |
| `deliverables/`（GT） | {DELIV_FILE}（9表：评估结论总览/需求预测明细/仓组供给测算/对象需求归集/覆盖周数测算/优先级评分/常规分配序列/分配闭合校验/评估报告与建议，含真实Excel公式与OOXML缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
"""
with open(os.path.join(DOCS, f"{TID}.md"), "w", encoding="utf-8") as f:
    f.write(task_doc)
print("docs task written")

# ============================================================
# 十三、stats.json、品牌扫描与最终断言
# ============================================================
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

forecast_sales_diff = q2(sum_sales - TOTAL_FORECAST_SALES)
forecast_margin_diff = q2(sum_margin - TOTAL_FORECAST_MARGIN)
alloc_margin_sumproduct = q2(sum(D(a["alloc_qty"]) * a["unit_contrib"] for a in ALLOC_ROWS))
alloc_margin_diff = q2(TOTAL_ALLOC_MARGIN - alloc_margin_sumproduct)

BANNED = ["朵芽", "Dooya", "dooya", "乐购优品"]
brand_hits = []
xlsx_paths = [os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx")] + [deliv_path]
for _p in xlsx_paths:
    with zipfile.ZipFile(_p) as _z:
        for _n in _z.namelist():
            if _n.endswith(".xml"):
                _d = _z.read(_n).decode("utf-8", errors="ignore")
                for _b in BANNED:
                    if _b in _d:
                        brand_hits.append((_p, _n, _b))

stats = {
    "tid": TID,
    "wave": "wave_78",
    "priority": "P2",
    "scenario": "日常销售周期常规分配",
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "generated": GENERATED_DATE.isoformat(),
    "cycle": {"start": CYCLE_START.isoformat(), "end": CYCLE_END.isoformat(), "days": CYCLE_DAYS, "weeks": N_WEEKS},
    "counts": {
        "channels": len(CHANNELS), "warehouses": len(WAREHOUSES), "categories": len(CATS),
        "objects": N_OBJECTS, "supply_pools": N_POOLS, "forecast_rows": N_FORECAST_ROWS,
        "attachments": len(ATT_FILES), "deliverables": 1, "rubrics": len(rubrics),
    },
    "demand": {
        "forecast_qty": TOTAL_FORECAST_QTY,
        "forecast_sales_amount": float(TOTAL_FORECAST_SALES),
        "forecast_margin_amount": float(TOTAL_FORECAST_MARGIN),
    },
    "supply": {
        "allocatable_qty": TOTAL_ALLOCATABLE,
        "overall_coverage_weeks": float(OVERALL_COVERAGE),
        "coverage_class_counts": cov_class_n,
    },
    "allocation": {
        "recommended_qty": TOTAL_ALLOCATED,
        "unmet_qty": TOTAL_UNMET,
        "remaining_qty": TOTAL_REMAINING,
        "fill_rate": float(ALLOC_FILL_RATE),
        "allocated_margin_amount": float(TOTAL_ALLOC_MARGIN),
        "status_counts": {"足额分配": FULL_N, "部分分配": PART_N, "未分配": NONE_N, "无需求不分配": ZERO_N},
        "tier_counts": {"A-优先保障": TIER_A_N, "B-常规分配": TIER_B_N, "C-尾量观察": TIER_C_N},
    },
    "risk": {
        "high": HIGH_RISK_N, "medium": MID_RISK_N, "low": LOW_RISK_N,
        "weights": {"pool_shortage": 0.50, "volatility": 0.18, "leadtime": 0.17, "fill_rate": 0.15},
    },
    "priority_model": {
        "weights": {"demand": float(W_DEMAND), "coverage": float(W_COVERAGE), "margin": float(W_MARGIN), "risk": float(W_RISK)},
        "top10": [
            {"rank": a["rank"], "key": a["key"], "composite": float(a["composite"]),
             "forecast_qty": a["forecast_qty"], "allocated_qty": a["alloc_qty"],
             "unmet_qty": a["unmet_qty"], "status": a["status"]}
            for a in ALLOC_ROWS[:10]
        ],
    },
    "boundary_cases": {
        "coverage_exact_3w_pool": "WH-EA×DIAPER",
        "coverage_exact_3w_value": float(POOL_COV[("WH-EA", "DIAPER")]["coverage"]),
        "zero_demand_object": "CH-MS-MATER",
        "zero_demand_allocated_qty": next(a["alloc_qty"] for a in ALLOC_ROWS if a["key"] == "CH-MS-MATER"),
    },
    "amount_reconciliation": {
        "forecast_sales_diff": float(forecast_sales_diff),
        "forecast_margin_diff": float(forecast_margin_diff),
        "allocated_margin_diff": float(alloc_margin_diff),
        "max_abs_diff": float(max(abs(forecast_sales_diff), abs(forecast_margin_diff), abs(alloc_margin_diff))),
    },
    "quantity_reconciliation": {
        "forecast_minus_allocated_minus_unmet": TOTAL_FORECAST_QTY - TOTAL_ALLOCATED - TOTAL_UNMET,
        "supply_minus_allocated_minus_remaining": TOTAL_ALLOCATABLE - TOTAL_ALLOCATED - TOTAL_REMAINING,
        "over_allocation_qty": 0,
        "pool_count_closed": N_POOLS,
    },
    "attachments": ATT_FILES,
    "deliverable": DELIV_FILE,
    "formula_verification": {
        "formula_nodes": formula_nodes,
        "cached_formula_nodes": cached_formula_nodes,
        "cache_mismatch_errors": cache_errors,
        "semantic_errors": errors,
    },
    "assertions": {
        "objects_eq_36": N_OBJECTS == 36,
        "forecast_rows_eq_144": N_FORECAST_ROWS == 144,
        "pools_eq_18": N_POOLS == 18,
        "attachments_eq_5": len(ATT_FILES) == 5 and len([f for f in os.listdir(ATT) if f.endswith('.xlsx')]) == 5,
        "deliverable_eq_1": len([f for f in os.listdir(DEL) if f.endswith('.xlsx')]) == 1,
        "rubrics_eq_10x7": len(rubrics) == 10 and all(len(r) == 7 for r in rubrics),
        "forecast_qty_closure": TOTAL_FORECAST_QTY == TOTAL_ALLOCATED + TOTAL_UNMET,
        "supply_qty_closure": TOTAL_ALLOCATABLE == TOTAL_ALLOCATED + TOTAL_REMAINING,
        "forecast_sales_diff_zero": forecast_sales_diff == Decimal("0.00"),
        "forecast_margin_diff_zero": forecast_margin_diff == Decimal("0.00"),
        "allocated_margin_diff_zero": alloc_margin_diff == Decimal("0.00"),
        "closure_all_zero": all(abs(cd(wskv, i, 5)) <= Decimal("0.005") for i in range(4, CLS_OVERALL_LAST + 1)),
        "pool_closure_all_zero": all(cd(wskv, i, 10) == 0 and cd(wskv, i, 11) == 0 for i in range(POOL_FIRST_ROW, POOL_LAST_ROW + 1)),
        "no_over_allocation": all(sum(a["alloc_qty"] for a in ALLOC_ROWS if (a["wh"], a["cat"]) == (s["wh"], s["cat"])) <= s["alloc"] for s in SUPPLY_ROWS),
        "boundary_coverage_exact": POOL_COV[("WH-EA", "DIAPER")]["coverage"] == Decimal("3.0000"),
        "boundary_coverage_verdict": POOL_COV[("WH-EA", "DIAPER")]["class"] == "警戒覆盖",
        "zero_demand_preserved": any(a["key"] == "CH-MS-MATER" and a["alloc_qty"] == 0 for a in ALLOC_ROWS),
        "risk_counts_closed": HIGH_RISK_N + MID_RISK_N + LOW_RISK_N == N_OBJECTS,
        "status_counts_closed": FULL_N + PART_N + NONE_N + ZERO_N == N_OBJECTS,
        "tier_counts_closed": TIER_A_N + TIER_B_N + TIER_C_N == N_OBJECTS,
        "ranks_continuous": sorted(a["rank"] for a in ALLOC_ROWS) == list(range(1, N_OBJECTS + 1)),
        "formula_cache_complete": formula_nodes == cached_formula_nodes and not cache_errors,
        "semantic_recheck_clean": not errors,
        "banned_token_scan_clean": not brand_hits,
        "meta_hit_false": spec["meta_hit"] is False,
    },
}
assert formula_nodes == cached_formula_nodes, f"公式缓存缺失 {formula_nodes - cached_formula_nodes}"
assert not brand_hits, brand_hits[:5]
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")
print("ALL DONE")
