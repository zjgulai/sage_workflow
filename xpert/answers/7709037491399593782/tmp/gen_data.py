#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037491399593782 国内电商平台竞品价格常规采集（天猫/京东/抖音+币种折算+价格带+定位+异常剔除）。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from statistics import median
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037491399593782"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
ASOF = date(2026, 11, 30)
COLLECT_DATES = [date(2026, 11, 25), date(2026, 11, 27), date(2026, 11, 29)]
PLATFORMS = ["天猫", "京东", "抖音"]
DOMESTIC_SCOPE = "国内平台常规"
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(D(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))
def f2(x): return float(money(x))
def pct6(x): return f"{float(x)*100:.6f}%"

# ---------- 输入主数据 ----------
FX = {"CNY": D("1.00"), "USD": D("7.12"), "HKD": D("0.92")}
FX_SOURCE = {
    "CNY": "人民币基准币种",
    "USD": "2026-11-25 采集窗口央行中间价口径 1 USD = 7.12 CNY",
    "HKD": "2026-11-25 采集窗口央行中间价口径 1 HKD = 0.92 CNY",
}
# category: (低价带上限, 主流带上限, 中高带上限, 异常低价硬下限, 异常高价硬上限, 单位缩放, 规格单位)
BANDS = {
    "婴幼儿奶粉": (D("24"), D("32"), D("40"), D("15"), D("55"), D("100"), "g"),
    "纸尿裤": (D("1.2"), D("1.8"), D("2.5"), D("0.6"), D("4.0"), D("1"), "片"),
    "婴儿洗护": (D("25"), D("40"), D("55"), D("12"), D("80"), D("100"), "ml"),
    "婴童服饰": (D("80"), D("120"), D("160"), D("35"), D("240"), D("1"), "件"),
}
BAND_NAMES = ["低价带", "主流带", "中高带", "高端带"]
POS_NAMES = ["低价切入", "性价比贴近", "同带竞争", "略高溢价", "高端溢价"]
# own_id: (商品, 品类, 规格数, 单位, CNY售价)
OWN_ROWS = {
    "O01": ("棉朵云朵羊奶粉3段·800g", "婴幼儿奶粉", D("800"), "g", D("229.00")),
    "O02": ("棉朵柔薄纸尿裤L54", "纸尿裤", D("54"), "片", D("118.80")),
    "O03": ("棉朵婴儿润肤乳·200ml", "婴儿洗护", D("200"), "ml", D("79.00")),
    "O04": ("棉朵纯棉连体衣·0-3月", "婴童服饰", D("1"), "件", D("99.00")),
}
OWN = {}
for oid, (name, cat, qty, unit, price) in OWN_ROWS.items():
    scale = BANDS[cat][5]
    OWN[oid] = dict(id=oid, name=name, cat=cat, qty=qty, unit=unit, price=price,
                    scale=scale, unit_price=float(price / qty * scale))
# cid, brand, product, cat, qty, unit, own_id, target_unit_price, msrp, msrp_currency
COMP_ROWS = [
    ("C01", "安婴乐", "卓护婴幼儿奶粉3段·800g", "婴幼儿奶粉", D("800"), "g", "O01", D("23.8"), D("219.00"), "CNY"),
    ("C02", "贝优然", "亲舒婴幼儿奶粉3段·850g", "婴幼儿奶粉", D("850"), "g", "O01", D("26.9"), D("238.00"), "CNY"),
    ("C03", "星贝乐", "智护婴幼儿奶粉2段·800g", "婴幼儿奶粉", D("800"), "g", "O01", D("29.4"), D("259.00"), "USD"),
    ("C04", "初棉营养", "臻选婴幼儿奶粉3段·900g", "婴幼儿奶粉", D("900"), "g", "O01", D("35.5"), D("338.00"), "CNY"),
    ("C05", "柔安", "云感纸尿裤L54", "纸尿裤", D("54"), "片", "O02", D("1.68"), D("99.00"), "CNY"),
    ("C06", "小鹿棉棉", "轻氧纸尿裤L52", "纸尿裤", D("52"), "片", "O02", D("1.97"), D("109.00"), "HKD"),
    ("C07", "禾苗宝贝", "舒薄纸尿裤L56", "纸尿裤", D("56"), "片", "O02", D("2.18"), D("129.00"), "CNY"),
    ("C08", "幼安适", "奢柔纸尿裤L48", "纸尿裤", D("48"), "片", "O02", D("2.75"), D("139.00"), "CNY"),
    ("C09", "安婴乐", "温和润肤乳·200ml", "婴儿洗护", D("200"), "ml", "O03", D("30.2"), D("69.00"), "CNY"),
    ("C10", "贝优然", "植萃润肤乳·180ml", "婴儿洗护", D("180"), "ml", "O03", D("36.7"), D("75.00"), "CNY"),
    ("C11", "星贝乐", "舒缓洗护乳·220ml", "婴儿洗护", D("220"), "ml", "O03", D("41.2"), D("89.00"), "USD"),
    ("C12", "初棉护理", "臻护润肤乳·200ml", "婴儿洗护", D("200"), "ml", "O03", D("46.0"), D("99.00"), "CNY"),
    ("C13", "柔安", "纯棉连体衣·0-3月", "婴童服饰", D("1"), "件", "O04", D("75.5"), D("89.00"), "CNY"),
    ("C14", "小鹿棉棉", "云棉连体衣·0-3月", "婴童服饰", D("1"), "件", "O04", D("90.5"), D("99.00"), "HKD"),
    ("C15", "禾苗宝贝", "柔棉爬服·0-3月", "婴童服饰", D("1"), "件", "O04", D("100.5"), D("109.00"), "CNY"),
    ("C16", "幼安适", "高密棉连体衣·0-3月", "婴童服饰", D("1"), "件", "O04", D("113.5"), D("129.00"), "CNY"),
]
COMPS = {}
for cid, brand, product, cat, qty, unit, own_id, target, msrp, cur in COMP_ROWS:
    scale = BANDS[cat][5]
    COMPS[cid] = dict(id=cid, brand=brand, product=product, cat=cat, qty=qty, unit=unit,
                      scale=scale, own_id=own_id, target_unit=target, msrp=msrp, msrp_currency=cur,
                      target_pack=target * qty / scale)
COMP_ORDER = [r[0] for r in COMP_ROWS]
CAT_ORDER = ["婴幼儿奶粉", "纸尿裤", "婴儿洗护", "婴童服饰"]
assert len(COMPS) == 16 and len(OWN) == 4

# ---------- 原始采集记录生成（144条基础有效记录+16条异常记录） ----------
PLATFORM_FACTOR = {"天猫": D("0.99"), "京东": D("1.00"), "抖音": D("1.01")}
DAY_FACTOR = {COLLECT_DATES[0]: D("0.992"), COLLECT_DATES[1]: D("1.000"), COLLECT_DATES[2]: D("1.008")}
PLATFORM_COUPON = {"天猫": D("8.00"), "京东": D("6.00"), "抖音": D("10.00")}
SHOP_COUPON = {"天猫": D("5.00"), "京东": D("4.00"), "抖音": D("3.00")}
NONCNY = {
    ("C02", "天猫", COLLECT_DATES[1]): "USD",
    ("C03", "京东", COLLECT_DATES[1]): "USD",
    ("C06", "抖音", COLLECT_DATES[1]): "HKD",
    ("C10", "天猫", COLLECT_DATES[1]): "USD",
    ("C14", "京东", COLLECT_DATES[1]): "HKD",
    ("C15", "抖音", COLLECT_DATES[1]): "USD",
}
def shop_name(brand, platform):
    if platform == "天猫": return f"{brand}天猫官方旗舰店"
    if platform == "京东": return f"{brand}京东自营旗舰店"
    return f"{brand}抖音旗舰店"
def new_record(seq, cid, platform, day, list_price, platform_coupon, shop_coupon, shipping,
               currency, spec_qty, spec_unit, shop, occurrence=1, channel=DOMESTIC_SCOPE):
    return dict(id=f"CP-{seq:04d}", cid=cid, platform=platform, channel=channel, day=day,
                shop=shop, occurrence=occurrence, list_price=money(list_price),
                platform_coupon=money(platform_coupon), shop_coupon=money(shop_coupon),
                shipping=money(shipping), currency=currency, spec_qty=D(spec_qty), spec_unit=spec_unit)
RAW = []
seq = 0
for cid in COMP_ORDER:
    comp = COMPS[cid]
    for platform in PLATFORMS:
        for day in COLLECT_DATES:
            seq += 1
            factor = PLATFORM_FACTOR[platform] * DAY_FACTOR[day]
            desired_cny = money(comp["target_pack"] * factor)
            cur = NONCNY.get((cid, platform, day), "CNY")
            if cur == "CNY":
                effective = desired_cny
                pc, sc, ship = PLATFORM_COUPON[platform], SHOP_COUPON[platform], D("0.00")
                lp = money(effective + pc + sc - ship)
            else:
                effective = money(desired_cny / FX[cur])
                pc = sc = ship = D("0.00")
                lp = effective
            RAW.append(new_record(seq, cid, platform, day, lp, pc, sc, ship, cur,
                                  comp["qty"], comp["unit"], shop_name(comp["brand"], platform)))
BASE_COUNT = len(RAW)
# 4条重复记录：复制既有自然键，采集器保留同键序号=2。
DUP_KEYS = [("C01", "天猫", COLLECT_DATES[0]), ("C05", "京东", COLLECT_DATES[1]),
            ("C09", "抖音", COLLECT_DATES[2]), ("C13", "天猫", COLLECT_DATES[1])]
for cid, platform, day in DUP_KEYS:
    src = next(r for r in RAW if r["cid"] == cid and r["platform"] == platform and r["day"] == day)
    seq += 1
    dup = dict(src)
    dup["id"] = f"CP-{seq:04d}"
    dup["occurrence"] = 2
    RAW.append(dup)
# 其余12条异常记录：价格非正、规格不一致、异常低/高价、非国内常规渠道、店铺缺失。
def add_anomaly(cid, platform, day, price, spec_qty=None, spec_unit=None, shop="__AUTO__", channel=DOMESTIC_SCOPE):
    global seq
    seq += 1
    comp = COMPS[cid]
    sq = comp["qty"] if spec_qty is None else D(spec_qty)
    su = comp["unit"] if spec_unit is None else spec_unit
    sh = shop_name(comp["brand"], platform) if shop == "__AUTO__" else shop
    RAW.append(new_record(seq, cid, platform, day, price, 0, 0, 0, "CNY", sq, su, sh, 1, channel))
add_anomaly("C02", "京东", COLLECT_DATES[0], 0)
add_anomaly("C06", "天猫", COLLECT_DATES[2], 0)
add_anomaly("C10", "抖音", COLLECT_DATES[0], 0)
add_anomaly("C03", "天猫", COLLECT_DATES[2], 220.00, spec_qty=750)
add_anomaly("C07", "京东", COLLECT_DATES[0], 118.00, spec_qty=60)
add_anomaly("C01", "抖音", COLLECT_DATES[1], 20.00)
add_anomaly("C05", "天猫", COLLECT_DATES[0], 10.00)
add_anomaly("C12", "京东", COLLECT_DATES[2], 300.00)
add_anomaly("C16", "抖音", COLLECT_DATES[0], 500.00)
add_anomaly("C04", "天猫", COLLECT_DATES[1], 310.00, channel="跨境渠道")
add_anomaly("C08", "京东", COLLECT_DATES[2], 126.00, channel="免税渠道")
add_anomaly("C15", "抖音", COLLECT_DATES[2], 100.50, shop="")
assert len(RAW) == 160 and BASE_COUNT == 144
assert sum(1 for r in RAW if r["currency"] != "CNY" and r["occurrence"] == 1 and r["channel"] == DOMESTIC_SCOPE) == 6

# ---------- 清洗、统计与定位实算 ----------
def band_of(price, cat):
    low, main, mid, floor, cap, scale, unit = BANDS[cat]
    p = D(str(price))
    if p < low: return "低价带"
    if p < main: return "主流带"
    if p < mid: return "中高带"
    return "高端带"
def position_of(ratio):
    if ratio < 0.85: return "低价切入"
    if ratio < 0.95: return "性价比贴近"
    if ratio <= 1.05: return "同带竞争"
    if ratio <= 1.20: return "略高溢价"
    return "高端溢价"
def clean_row(r):
    comp = COMPS[r["cid"]]
    eff = float(r["list_price"]) - float(r["platform_coupon"]) - float(r["shop_coupon"]) + float(r["shipping"])
    eff = max(eff, 0.0)
    rate = float(FX[r["currency"]])
    cny = xl_round(eff * rate, 2)
    master_qty = float(comp["qty"])
    scale = float(comp["scale"])
    std = cny / max(master_qty, 1.0) * scale
    cat = comp["cat"]
    low, main, mid, floor, cap, _, _ = BANDS[cat]
    if r["occurrence"] > 1:
        reason = "重复记录"
    elif r["channel"] != DOMESTIC_SCOPE:
        reason = "非国内常规渠道"
    elif eff <= 0:
        reason = "价格缺失或非正"
    elif r["spec_qty"] != comp["qty"] or r["spec_unit"] != comp["unit"]:
        reason = "规格不一致"
    elif std < float(floor):
        reason = "异常低价"
    elif std > float(cap):
        reason = "异常高价"
    elif r["shop"] == "":
        reason = "店铺缺失"
    else:
        reason = "有效"
    keep = reason == "有效"
    r.update(effective=eff, rate=rate, cny=cny, master_qty=master_qty, master_unit=comp["unit"],
             scale=scale, cat=cat, hard_floor=float(floor), hard_cap=float(cap),
             std_price=std, reason=reason, decision="保留" if keep else "剔除",
             valid_std=std if keep else "")
    return r
for r in RAW:
    clean_row(r)
VALID = [r for r in RAW if r["decision"] == "保留"]
EXCLUDED = [r for r in RAW if r["decision"] == "剔除"]
REASON_CNT = Counter(r["reason"] for r in RAW if r["reason"] != "有效")
assert len(VALID) == 144 and len(EXCLUDED) == 16
assert REASON_CNT == Counter({"重复记录": 4, "价格缺失或非正": 3, "规格不一致": 2,
                              "异常低价": 2, "异常高价": 2, "非国内常规渠道": 2, "店铺缺失": 1})
# 竞品×平台三日出价统计；基础记录按竞品/平台/日期连续排列，异常记录追加在后。
CELL_STATS = {}
for cid in COMP_ORDER:
    for platform in PLATFORMS:
        vals = [r["std_price"] for r in VALID if r["cid"] == cid and r["platform"] == platform]
        assert len(vals) == 3
        comp = COMPS[cid]
        med = float(median(vals))
        CELL_STATS[(cid, platform)] = dict(count=len(vals), median=med, min=min(vals), max=max(vals),
            band=band_of(med, comp["cat"]), vals=vals)
COMP_STATS = {}
for cid in COMP_ORDER:
    vals = [r["std_price"] for r in VALID if r["cid"] == cid]
    assert len(vals) == 9
    comp = COMPS[cid]
    med = float(median(vals))
    bench = OWN[comp["own_id"]]["unit_price"]
    ratio = med / max(bench, 0.000001)
    pos = position_of(ratio)
    COMP_STATS[cid] = dict(count=len(vals), median=med, min=min(vals), max=max(vals), bench=bench,
        ratio=ratio, position=pos, band=band_of(med, comp["cat"]), stability=(max(vals)-med)/max(med,0.000001))
CNT_POS = Counter(v["position"] for v in COMP_STATS.values())
CNT_CELL_BAND = Counter(v["band"] for v in CELL_STATS.values())
CNT_COMP_BAND = Counter(v["band"] for v in COMP_STATS.values())
CNT_CAT = Counter(COMPS[c]["cat"] for c in COMP_ORDER)
for n in POS_NAMES: CNT_POS[n] += 0
for n in BAND_NAMES:
    CNT_CELL_BAND[n] += 0; CNT_COMP_BAND[n] += 0
assert sum(CNT_POS.values()) == 16 and sum(CNT_CELL_BAND.values()) == 48 and sum(CNT_CAT.values()) == 16
RAW_AMOUNT = xl_round(sum((r["cny"] for r in RAW), 0.0), 2)
VALID_AMOUNT = xl_round(sum((r["cny"] for r in VALID), 0.0), 2)
EXCLUDED_AMOUNT = xl_round(sum((r["cny"] for r in EXCLUDED), 0.0), 2)
ALL_VALID_PRICES = [r["std_price"] for r in VALID]
OVERALL_MEDIAN = float(median(ALL_VALID_PRICES))
NONCNY_COUNT = sum(1 for r in VALID if r["currency"] != "CNY")
NONCNY_AMOUNT = xl_round(sum((r["cny"] for r in VALID if r["currency"] == "USD"), 0.0)
                         + sum((r["cny"] for r in VALID if r["currency"] == "HKD"), 0.0), 2)
CLOSURE_DIFFS = {
    "raw_row_partition": len(RAW) - len(VALID) - len(EXCLUDED),
    "valid_sample_sum": sum(v["count"] for v in COMP_STATS.values()) - len(VALID),
    "cell_sample_sum": sum(v["count"] for v in CELL_STATS.values()) - len(VALID),
    "position_count": sum(CNT_POS.values()) - len(COMP_ORDER),
    "cell_band_count": sum(CNT_CELL_BAND.values()) - (len(COMP_ORDER) * len(PLATFORMS)),
    "anomaly_reason_count": sum(REASON_CNT.values()) - len(EXCLUDED),
    "amount_partition": round(RAW_AMOUNT - VALID_AMOUNT - EXCLUDED_AMOUNT, 2),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS
print("raw/valid/excluded=", len(RAW), len(VALID), len(EXCLUDED),
      "positions=", dict(CNT_POS), "cell_bands=", dict(CNT_CELL_BAND))
print("noncny=", NONCNY_COUNT, "valid_amount=", round(VALID_AMOUNT, 2), "overall_median=", round(OVERALL_MEDIAN, 6))

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, NUM4, NUM6, PCT6, INT = '0.00', '0.0000', '0.000000', '0.000000%', '#,##0'

def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    c = ws.cell(row, col)
    if isinstance(val, tuple) and isinstance(val[0], str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title, f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return c

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None, start=4):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, start):
        for j, v in enumerate(row, 1): put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths: autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, start + len(rows)):
            ws.cell(k, 1, n).font = NF
            ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=len(headers))
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb, path):
    wb.save(path)
    if not CACHE: return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/" + raw
    sm = {e.attrib["name"]: targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (s, coord), v in CACHE.items(): byfile.setdefault(sm[s], {})[coord] = v
    for fn, vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals: continue
            v = vals[c.attrib["r"]]
            if isinstance(v, str): c.attrib["t"] = "str"
            else: c.attrib.pop("t", None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None: ve = ET.SubElement(c, f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v, str) else repr(float(v))
        files[fn] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, v in files.items(): z.writestr(n, v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self, rows): self.rows = rows; self.flat = [v for row in rows for v in row]
def flatten(value):
    if isinstance(value, XRange): return list(value.flat)
    if isinstance(value, (list, tuple)):
        out = []
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xcountif(rng, criteria): return sum(1 for value in flatten(rng) if value == criteria)
def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]; criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values, criterion in zip(ranges, criteria)))
def xsumif(rng, criteria, sumrng):
    values = flatten(rng); sums = flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if value == criteria), 0)
def xsumifs(*args):
    sumrng = flatten(args[0]); ranges = [flatten(x) for x in args[1::2]]; criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values, criterion in zip(ranges, criteria))), 0)
def xvlookup(key, table, col_index, exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index) - 1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def xcount(*args): return sum(1 for v in flatten(args) if isinstance(v, (int, float)) and not isinstance(v, bool))
def xmedian(*args):
    vals = sorted(float(v) for v in flatten(args) if isinstance(v, (int, float)) and not isinstance(v, bool))
    if not vals: raise ValueError("MEDIAN empty range")
    n = len(vals); mid = n // 2
    return vals[mid] if n % 2 else (vals[mid - 1] + vals[mid]) / 2
def xsum_numeric(*args): return sum((float(v) for v in flatten(args) if isinstance(v, (int, float)) and not isinstance(v, bool)), 0.0)
def excel_text(value):
    if value is None: return ""
    if isinstance(value, bool): return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)) and float(value).is_integer(): return str(int(value))
    return str(value)
def split_concat(expr):
    parts = []; depth = 0; in_string = False; start = 0; i = 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_string and i + 1 < len(expr) and expr[i + 1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0: parts.append(expr[start:i]); start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip(); parts = split_concat(expr)
    if len(parts) > 1: return ''.join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)
def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1); first = (match.group(2) or match.group(4)).replace('$', ''); last = match.group(3) or match.group(5)
        if last: return f'CELL({sheet!r},{first!r},{last.replace("$", "")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace('<>', '!=')
    expr = re.sub(r'(?<![<>!])=(?!=)', '==', expr)
    expr = re.sub(r'\bFALSE\b', 'False', expr); expr = re.sub(r'\bTRUE\b', 'True', expr)
    for i, literal in enumerate(literals): expr = expr.replace(f'__L{i}__', literal)
    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title; key = (sheet, address)
        if key in cache: return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith('='):
            if key in stack: raise ValueError('circular formula ' + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet); cache[key] = value; return value
        if isinstance(raw, (date, datetime)): return float(to_excel(raw))
        if raw is None: return ""
        return raw
    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet, address)
    env = {'CELL': cell, 'IF': lambda condition, yes, no: yes if condition else no,
           'AND': lambda *args: all(flatten(args)), 'OR': lambda *args: any(flatten(args)), 'ROUND': xl_round,
           'SUM': xsum_numeric, 'COUNTIF': xcountif, 'COUNTIFS': xcountifs, 'SUMIF': xsumif, 'SUMIFS': xsumifs,
           'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')), 'COUNT': xcount,
           'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
           'MIN': lambda *args: min(v for v in flatten(args) if isinstance(v, (int, float)) and not isinstance(v, bool)),
           'MAX': lambda *args: max(flatten(args)), 'MEDIAN': xmedian,
           'ABS': abs, 'VLOOKUP': xvlookup, 'LEN': lambda value: len(excel_text(value))}
    return eval(expr, {'__builtins__': {}}, env)
def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}; actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache = {}; errors = []; max_error = 0.0
    for sheet, coord, formula in formulas:
        try:
            got = eval_excel_formula(formula, wb, cache, current_sheet=sheet)
        except Exception as e:
            raise RuntimeError(f"formula eval failed {sheet}!{coord} {formula}: {e}")
        expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected: errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected)); max_error = max(max_error, diff)
        if diff > 1e-7: errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error

# ---------- attachments（只含输入、规则与口径，不含统计结果） ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "采集任务书", f"{ENTITY} · 国内电商平台竞品价格常规采集任务书", ["项目", "内容"], [
    ["采集主体", f"{COMPANY}（品牌：{ENTITY}）零售定价管理工作流"],
    ["采集场景", "国内电商平台竞品价格常规采集；仅覆盖天猫、京东、抖音的国内平台常规店铺"],
    ["采集窗口", f"{COLLECT_DATES[0].isoformat()}至{COLLECT_DATES[-1].isoformat()}；报告基准日{ASOF.isoformat()}"],
    ["排除边界", "跨境渠道、免税渠道、保税仓税费与进口链路不属于本题常规采集范围；相关记录只作为剔除核验样例"],
    ["输出", "国内电商平台竞品价格常规采集报告.xlsx"],
    ["任务链路", "竞品价格采集整理→币种折算与口径统一→价格带统计与中位数计算→市场定位判定→异常数据识别剔除→勾稽闭合"],
    ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"]], [26, 112])
sheet_table(wb, "清洗折算口径", f"{ENTITY} · 清洗、折算与统一口径", ["口径项", "规则", "说明"], [
    ["实付原币", "标价原币-平台券原币-店铺券原币+运费原币；下限为0", "所有金额字段必须先保持同币种"],
    ["币种折算", "实付金额CNY=实付原币×采集窗口汇率，ROUND_HALF_UP保留2位", "非CNY记录只折算币种，不扩展跨境税费口径"],
    ["标准单价", "实付金额CNY/标准规格数×品类单位缩放", "奶粉元/100g、纸尿裤元/片、洗护元/100ml、服饰元/件"],
    ["重复记录", "同一竞品+平台+日期+店铺自然键仅保留同键序号=1", "同键序号>1剔除"],
    ["渠道范围", "仅保留国内平台常规记录", "跨境渠道、免税渠道记录剔除"],
    ["规格一致性", "页面规格数与规格单位必须等于竞品主数据", "不一致记录剔除"],
    ["店铺完整性", "店铺名称不得为空", "空店铺记录剔除"],
    ["精度", "金额Decimal+ROUND_HALF_UP保留2位；百分比保留6位", "统计复算不得用硬编码结果"]], [20, 72, 70])
sheet_table(wb, "统计判定口径", f"{ENTITY} · 统计与判定口径", ["项目", "口径", "说明"], [
    ["有效样本", "清洗结论=保留的记录进入统计", "剔除记录不参与中位数、价格带与定位"],
    ["竞品平台中位数", "同一竞品+平台下三日有效标准单价的中位数", "每个竞品平台单元基础设计样本为3条"],
    ["竞品总体中位数", "同一竞品三平台九日有效标准单价的中位数", "每个竞品基础设计样本为9条"],
    ["价格带", "按品类低价/主流/中高/高端四带阈值判定", "阈值见附件05"],
    ["市场定位", "竞品总体中位数/棉朵同类基准标准价比值", "阈值见附件05"],
    ["勾稽", "原始=保留+剔除；样本、计数、金额分层闭合", "所有勾稽差必须为0"]], [20, 72, 70])
wb.save(os.path.join(ATT, "附件01_竞品价格采集任务书与口径.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
comp_rows = []
for cid in COMP_ORDER:
    c = COMPS[cid]
    comp_rows.append([cid, c["brand"], c["product"], c["cat"], float(c["qty"]), c["unit"], float(c["scale"]),
                      c["own_id"], float(c["msrp"]), c["msrp_currency"]])
sheet_table(wb, "竞品主数据", f"{ENTITY} · 竞品主数据（16个竞品）",
    ["竞品ID", "品牌", "商品名称", "品类", "标准规格数", "规格单位", "单位缩放", "自有对标ID", "官方指导价原币", "指导价币种"],
    comp_rows, [10, 14, 30, 14, 12, 10, 10, 12, 14, 10], {5: NUM2, 7: NUM2, 9: NUM2},
    ["官方指导价仅作为商品主数据背景，不直接进入市场定位比值；采集价以附件03页面记录为准。"])
own_rows = []
for oid in ["O01", "O02", "O03", "O04"]:
    o = OWN[oid]
    own_rows.append([oid, o["name"], o["cat"], float(o["qty"]), o["unit"], float(o["scale"]), float(o["price"]), "CNY"])
sheet_table(wb, "自有基准价", f"{ENTITY} · 棉朵自有对标商品与基准价",
    ["自有对标ID", "商品名称", "品类", "规格数", "规格单位", "单位缩放", "基准售价", "币种"],
    own_rows, [12, 30, 14, 10, 10, 10, 12, 8], {4: NUM2, 6: NUM2, 7: NUM2},
    ["基准售价为国内常规价盘，不含跨境税费、免税补贴或海外运费。"])
sheet_table(wb, "字段口径", f"{ENTITY} · 主数据字段口径", ["字段", "说明"], [
    ["标准规格数", "竞品页面应展示的商品规格数量；清洗时用于一致性核验"],
    ["单位缩放", "标准单价换算倍率；奶粉/洗护为100，纸尿裤/服饰为1"],
    ["自有对标ID", "与该竞品对标的棉朵BloomBaby商品"],
    ["指导价币种", "品牌官方指导价原始币种；涉及非CNY时按附件04汇率折算理解"]], [20, 110])
wb.save(os.path.join(ATT, "附件02_竞品主数据与自有基准价.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
raw_rows = []
for r in RAW:
    raw_rows.append([r["id"], r["cid"], r["platform"], r["channel"], r["day"], r["shop"] if r["shop"] != "" else None, r["occurrence"],
                     float(r["list_price"]), float(r["platform_coupon"]), float(r["shop_coupon"]), float(r["shipping"]),
                     r["currency"], float(r["spec_qty"]), r["spec_unit"]])
sheet_table(wb, "平台采集明细", f"{ENTITY} · 天猫/京东/抖音竞品价格采集明细（原始记录）",
    ["记录ID", "竞品ID", "平台", "渠道类型", "采集日期", "店铺名称", "同键序号", "标价原币", "平台券原币", "店铺券原币", "运费原币", "币种", "页面规格数", "页面规格单位"],
    raw_rows, [12, 10, 10, 14, 12, 26, 10, 12, 12, 12, 10, 8, 12, 12],
    {5: "yyyy-mm-dd", 7: INT, 8: NUM2, 9: NUM2, 10: NUM2, 11: NUM2, 13: NUM2},
    ["原始记录含采集器保留的同键序号；清洗规则、剔除优先级与统计口径见附件01/附件05。"])
sheet_table(wb, "字段口径", f"{ENTITY} · 采集明细字段口径", ["字段", "说明"], [
    ["记录ID", "采集器唯一流水号；重复记录也有独立流水号"],
    ["渠道类型", "国内平台常规/跨境渠道/免税渠道；本题只保留国内平台常规"],
    ["同键序号", "同一竞品+平台+日期+店铺自然键的采集顺序；序号>1为重复候选"],
    ["标价/券/运费", "均为页面展示币种口径，不在附件内预先折算"],
    ["页面规格数", "采集页面展示规格；须与附件02标准规格数一致"]], [20, 110])
wb.save(os.path.join(ATT, "附件03_国内平台价格采集明细.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "采集窗口汇率", f"{ENTITY} · 采集窗口币种折算汇率", ["币种", "折CNY汇率", "来源口径"],
    [[cur, float(rate), FX_SOURCE[cur]] for cur, rate in FX.items()], [10, 12, 80], {2: NUM4},
    ["汇率仅用于把页面原币价格折算成CNY；不引入跨境税费、关税、保税仓或免税价差口径。"])
sheet_table(wb, "采集日历", f"{ENTITY} · 采集日历与平台覆盖", ["采集日期", "平台", "采集窗口", "执行状态", "责任岗位"],
    [[day, p, "09:00-11:00", "已完成", "竞争情报专员"] for day in COLLECT_DATES for p in PLATFORMS],
    [12, 10, 18, 12, 18], {1: "yyyy-mm-dd"},
    ["三日采集用于平滑单日促销波动；所有日期均为国内平台常规采集。"])
sheet_table(wb, "币种折算说明", f"{ENTITY} · 币种折算说明", ["项目", "规则"], [
    ["折算顺序", "先按同币种计算实付原币，再乘以折CNY汇率"],
    ["舍入", "折CNY金额按Decimal+ROUND_HALF_UP保留2位"],
    ["口径边界", "非CNY只代表页面原币展示或参考价保留，不代表跨境渠道或免税渠道"],
    ["缺失汇率", "无汇率的币种不得进入统计；本采集窗口仅使用CNY/USD/HKD"]], [20, 110])
wb.save(os.path.join(ATT, "附件04_汇率与采集日历.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
band_rows = []
for cat in CAT_ORDER:
    low, main, mid, floor, cap, scale, unit = BANDS[cat]
    band_rows.append([cat, unit, float(scale), float(low), float(main), float(mid), float(floor), float(cap),
                      f"元/{'100' if float(scale) == 100.0 else ''}{unit}" if float(scale) == 100.0 else f"元/{unit}"])
sheet_table(wb, "价格带规则", f"{ENTITY} · 分品类价格带与异常价阈值",
    ["品类", "规格单位", "单位缩放", "低价带上限", "主流带上限", "中高带上限", "异常低价硬下限", "异常高价硬上限", "标准单价口径"],
    band_rows, [14, 10, 10, 12, 12, 12, 14, 14, 16], {3: NUM2, 4: NUM2, 5: NUM2, 6: NUM2, 7: NUM2, 8: NUM2},
    ["低于低价带上限为低价带；达到或超过上一档上限且低于下一档上限为主流/中高带；达到或超过中高带上限为高端带。"])
sheet_table(wb, "市场定位规则", f"{ENTITY} · 市场定位判定规则", ["定位", "比值规则", "含义"], [
    ["低价切入", "竞品中位标准单价/棉朵基准标准价 < 0.85", "明显低价竞争"],
    ["性价比贴近", "0.85 ≤ 比值 < 0.95", "价格略低但仍在可比区间"],
    ["同带竞争", "0.95 ≤ 比值 ≤ 1.05", "与棉朵同价格带直接竞争"],
    ["略高溢价", "1.05 < 比值 ≤ 1.20", "高于棉朵但溢价可控"],
    ["高端溢价", "比值 > 1.20", "明显高端溢价"]], [14, 42, 70])
sheet_table(wb, "异常剔除规则", f"{ENTITY} · 异常数据识别剔除优先级", ["优先级", "异常类型", "剔除规则", "处理说明"], [
    [1, "重复记录", "同键序号>1", "保留同键序号=1的首条记录"],
    [2, "非国内常规渠道", "渠道类型不等于国内平台常规", "跨境/免税专项不属于本题范围"],
    [3, "价格缺失或非正", "实付原币≤0", "不进入任何统计"],
    [4, "规格不一致", "页面规格数或单位不等于竞品主数据", "避免不同规格混比"],
    [5, "异常低价", "标准单价低于品类硬下限", "疑似错价、刷单或残缺套装"],
    [6, "异常高价", "标准单价高于品类硬上限", "疑似挂价、组合装或非可比商品"],
    [7, "店铺缺失", "店铺名称为空", "无法追溯来源"]], [10, 18, 48, 60], {1: INT})
sheet_table(wb, "勾稽口径", f"{ENTITY} · 统计勾稽口径", ["项目", "闭合要求"], [
    ["行数闭合", "原始记录数=保留记录数+剔除记录数"],
    ["样本闭合", "竞品总体有效样本合计=竞品平台有效样本合计=保留记录数"],
    ["计数闭合", "市场定位分档合计=竞品数；价格带分档合计=竞品×平台单元数；异常原因合计=剔除记录数"],
    ["金额闭合", "原始实付CNY合计=保留实付CNY合计+剔除实付CNY合计，勾稽差=0"],
    ["精度闭合", "金额2位；百分比6位；中位数由有效样本独立复算"]], [20, 110])
wb.save(os.path.join(ATT, "附件05_价格带定位与剔除规则.xlsx"))

# ---------- deliverable ----------
# 计算底稿固定行位：汇率7-9、竞品14-29、自有基准34-37、价格带42-45、原始采集50-209。
CLEAN_START, CLEAN_END = 4, 163
RAW_START = 50
FX_RANGE = "'计算底稿'!$A$7:$B$9"
MASTER_RANGE = "'计算底稿'!$A$14:$J$29"
OWN_RANGE = "'计算底稿'!$A$34:$G$37"
BAND_RANGE = "'计算底稿'!$A$42:$G$45"
Q_RANGE = "'采集清洗明细'!$Q$4:$Q$163"
Z_RANGE = "'采集清洗明细'!$Z$4:$Z$163"
AA_RANGE = "'采集清洗明细'!$AA$4:$AA$163"
DELIVERABLE = "国内电商平台竞品价格常规采集报告.xlsx"
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "采集结论总览"
ws.cell(1, 1, f"{ENTITY} · 国内电商平台竞品价格常规采集报告").font = TF; ws.merge_cells("A1:E1")
for row, label, val, fmt in [
    (3, "报告基准日", ASOF, "yyyy-mm-dd"), (4, "采集窗口", f"{COLLECT_DATES[0].isoformat()}至{COLLECT_DATES[-1].isoformat()}", None),
    (5, "覆盖平台", "天猫/京东/抖音（仅国内平台常规）", None), (6, "口径边界", "跨境渠道、免税渠道只作剔除核验，不进入统计", None)]:
    put(ws, row, 1, label, bold=True); put(ws, row, 2, val, fmt=fmt)
for j, h in enumerate(["指标", "结果", "单位/格式", "说明"], 1): put(ws, 8, j, h, bold=True, fill=HDR)
metrics = [
    ("原始采集记录", "=COUNTA('采集清洗明细'!$A$4:$A$163)", float(len(RAW)), INT, "附件03原始记录全集"),
    ("保留有效记录", '=COUNTIF(' + Z_RANGE + ',"保留")', float(len(VALID)), INT, "进入中位数、价格带与定位"),
    ("剔除异常记录", '=COUNTIF(' + Z_RANGE + ',"剔除")', float(len(EXCLUDED)), INT, "异常识别剔除"),
    ("竞品覆盖数", "=COUNTA('市场定位判定'!$A$4:$A$19)", float(len(COMP_ORDER)), INT, "4品类×4竞品"),
    ("竞品×平台单元", "=COUNTA('价格带统计'!$A$4:$A$51)", float(len(COMP_ORDER) * len(PLATFORMS)), INT, "16竞品×3平台"),
    ("非CNY折算记录", '=COUNTIF(\'采集清洗明细\'!$L$4:$L$163,"USD")+COUNTIF(\'采集清洗明细\'!$L$4:$L$163,"HKD")', float(NONCNY_COUNT), INT, "USD/HKD页面原币折算为CNY"),
    ("非CNY折CNY金额", '=ROUND(SUMIF(\'采集清洗明细\'!$L$4:$L$163,"USD",\'采集清洗明细\'!$Q$4:$Q$163)+SUMIF(\'采集清洗明细\'!$L$4:$L$163,"HKD",\'采集清洗明细\'!$Q$4:$Q$163),2)', NONCNY_AMOUNT, NUM2, "折算后金额，元"),
    ("原始实付CNY合计", "=ROUND(SUM(" + Q_RANGE + "),2)", RAW_AMOUNT, NUM2, "保留+剔除全集"),
    ("保留实付CNY合计", '=ROUND(SUMIF(' + Z_RANGE + ',"保留",' + Q_RANGE + "),2)", VALID_AMOUNT, NUM2, "有效样本金额"),
    ("剔除实付CNY合计", '=ROUND(SUMIF(' + Z_RANGE + ',"剔除",' + Q_RANGE + "),2)", EXCLUDED_AMOUNT, NUM2, "剔除样本金额"),
    ("金额勾稽差", "=ROUND(B16-B17-B18,2)", 0.0, NUM2, "原始-保留-剔除=0"),
    ("有效标准单价总中位数", "=MEDIAN(" + AA_RANGE + ")", OVERALL_MEDIAN, NUM6, "全部有效记录的标准单价"),
    ("竞品中位价最低", "=MIN('市场定位判定'!$G$4:$G$19)", min(v["median"] for v in COMP_STATS.values()), NUM6, "按竞品总体中位数"),
    ("竞品中位价最高", "=MAX('市场定位判定'!$G$4:$G$19)", max(v["median"] for v in COMP_STATS.values()), NUM6, "按竞品总体中位数"),
]
for pos in POS_NAMES:
    metrics.append((f"市场定位·{pos}", f'=COUNTIF(\'市场定位判定\'!$L$4:$L$19,"{pos}")', float(CNT_POS[pos]), INT, "竞品数"))
for band in BAND_NAMES:
    metrics.append((f"价格带·{band}", f'=COUNTIF(\'价格带统计\'!$I$4:$I$51,"{band}")', float(CNT_CELL_BAND[band]), INT, "竞品×平台单元数"))
for i, (name, formula, exp, fmt, note) in enumerate(metrics, 9):
    put(ws, i, 1, name); put(ws, i, 2, (formula, exp), fmt=fmt); put(ws, i, 3, "元" if fmt in (NUM2, NUM6) else "条/个"); put(ws, i, 4, note)
autowidth(ws, [28, 20, 12, 58]); wrap_all(ws, 1); ws.freeze_panes = "A9"

# 采集清洗明细：160行，公式从计算底稿原始记录逐行复算。
ws = wb.create_sheet("采集清洗明细")
ch = ["记录ID", "竞品ID", "平台", "渠道类型", "采集日期", "店铺名称", "同键序号", "标价原币", "平台券原币", "店铺券原币", "运费原币", "币种", "页面规格数", "页面规格单位", "实付原币", "折CNY汇率", "实付CNY", "标准规格数", "标准规格单位", "单位缩放", "品类", "异常低价硬下限", "异常高价硬上限", "标准单价CNY", "异常原因", "清洗结论", "有效标准单价"]
ws.cell(1, 1, f"{ENTITY} · 竞品价格清洗与币种口径统一（160条原始记录）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ch))
for j, h in enumerate(ch, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 42
for idx, r in enumerate(RAW):
    row = CLEAN_START + idx; rr = RAW_START + idx
    vals = [
        (f"='计算底稿'!A{rr}", r["id"]), (f"='计算底稿'!B{rr}", r["cid"]), (f"='计算底稿'!C{rr}", r["platform"]),
        (f"='计算底稿'!D{rr}", r["channel"]), (f"='计算底稿'!E{rr}", float(to_excel(r["day"]))), (f'=IF(LEN(\'计算底稿\'!F{rr})=0,"",\'计算底稿\'!F{rr})', r["shop"]),
        (f"='计算底稿'!G{rr}", float(r["occurrence"])), (f"='计算底稿'!H{rr}", float(r["list_price"])),
        (f"='计算底稿'!I{rr}", float(r["platform_coupon"])), (f"='计算底稿'!J{rr}", float(r["shop_coupon"])),
        (f"='计算底稿'!K{rr}", float(r["shipping"])), (f"='计算底稿'!L{rr}", r["currency"]),
        (f"='计算底稿'!M{rr}", float(r["spec_qty"])), (f"='计算底稿'!N{rr}", r["spec_unit"]),
        (f"=MAX(H{row}-I{row}-J{row}+K{row},0)", r["effective"]),
        (f"=VLOOKUP(L{row},{FX_RANGE},2,FALSE)", r["rate"]),
        (f"=ROUND(O{row}*P{row},2)", r["cny"]),
        (f"=VLOOKUP(B{row},{MASTER_RANGE},5,FALSE)", float(COMPS[r["cid"]]["qty"])),
        (f"=VLOOKUP(B{row},{MASTER_RANGE},6,FALSE)", COMPS[r["cid"]]["unit"]),
        (f"=VLOOKUP(B{row},{MASTER_RANGE},7,FALSE)", float(COMPS[r["cid"]]["scale"])),
        (f"=VLOOKUP(B{row},{MASTER_RANGE},4,FALSE)", r["cat"]),
        (f"=VLOOKUP(U{row},{BAND_RANGE},6,FALSE)", r["hard_floor"]),
        (f"=VLOOKUP(U{row},{BAND_RANGE},7,FALSE)", r["hard_cap"]),
        (f"=Q{row}/MAX(R{row},1)*T{row}", r["std_price"]),
        (f'=IF(G{row}>1,"重复记录",IF(D{row}<>"国内平台常规","非国内常规渠道",IF(O{row}<=0,"价格缺失或非正",IF(OR(M{row}<>R{row},N{row}<>S{row}),"规格不一致",IF(X{row}<V{row},"异常低价",IF(X{row}>W{row},"异常高价",IF(F{row}="","店铺缺失","有效")))))))', r["reason"]),
        (f'=IF(Y{row}="有效","保留","剔除")', r["decision"]),
        (f'=IF(Z{row}="保留",X{row},"")', r["valid_std"]),
    ]
    fmts = {5: "yyyy-mm-dd", 7: INT, 8: NUM2, 9: NUM2, 10: NUM2, 11: NUM2, 13: NUM2, 15: NUM2, 16: NUM4,
            17: NUM2, 18: NUM2, 20: NUM2, 22: NUM2, 23: NUM2, 24: NUM6, 27: NUM6}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
autowidth(ws, [12, 10, 10, 14, 12, 26, 10, 12, 12, 12, 10, 8, 12, 12, 12, 10, 12, 12, 12, 10, 14, 14, 14, 14, 16, 10, 14])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# 价格带统计：48个竞品×平台单元，每单元3条基础有效记录。
ws = wb.create_sheet("价格带统计")
ph = ["竞品ID", "品牌", "品类", "平台", "有效样本数", "中位标准单价", "最低标准单价", "最高标准单价", "价格带", "低价带上限", "主流带上限", "中高带上限", "较竞品总体中位数偏离", "样本结论"]
ws.cell(1, 1, f"{ENTITY} · 竞品×平台价格带统计（三日中位数）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ph))
for j, h in enumerate(ph, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 36
for ci, cid in enumerate(COMP_ORDER):
    comp = COMPS[cid]
    for pi, platform in enumerate(PLATFORMS):
        row = 4 + ci * 3 + pi
        st = CELL_STATS[(cid, platform)]
        start = CLEAN_START + ci * 9 + pi * 3; end = start + 2
        rng = f"'采集清洗明细'!$AA${start}:$AA${end}"
        overall = COMP_STATS[cid]["median"]
        vals = [cid, comp["brand"], comp["cat"], platform,
            (f"=COUNT({rng})", float(st["count"])),
            (f"=MEDIAN({rng})", st["median"]),
            (f"=MIN({rng})", st["min"]),
            (f"=MAX({rng})", st["max"]),
            (f'=IF(F{row}<J{row},"低价带",IF(F{row}<K{row},"主流带",IF(F{row}<L{row},"中高带","高端带")))', st["band"]),
            (f"=VLOOKUP(C{row},{BAND_RANGE},3,FALSE)", float(BANDS[comp["cat"]][0])),
            (f"=VLOOKUP(C{row},{BAND_RANGE},4,FALSE)", float(BANDS[comp["cat"]][1])),
            (f"=VLOOKUP(C{row},{BAND_RANGE},5,FALSE)", float(BANDS[comp["cat"]][2])),
            (f"=F{row}/MAX(VLOOKUP(A{row},'市场定位判定'!$A$4:$G$19,7,FALSE),0.000001)-1", st["median"] / max(overall, 0.000001) - 1),
            (f'=IF(E{row}=3,"覆盖完整","样本不足")', "覆盖完整")]
        fmts = {5: INT, 6: NUM6, 7: NUM6, 8: NUM6, 10: NUM2, 11: NUM2, 12: NUM2, 13: PCT6}
        for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 54, 1, "价格带分布", bold=True); ws.merge_cells("A54:D54")
for j, h in enumerate(["价格带", "单元数", "占比", "闭合说明"], 1): put(ws, 55, j, h, bold=True, fill=HDR)
for i, band in enumerate(BAND_NAMES, 56):
    put(ws, i, 1, band); put(ws, i, 2, (f'=COUNTIF($I$4:$I$51,"{band}")', float(CNT_CELL_BAND[band])), fmt=INT)
    put(ws, i, 3, (f"=B{i}/48", CNT_CELL_BAND[band] / 48), fmt=PCT6); put(ws, i, 4, "竞品×平台单元中位价分档")
put(ws, 60, 1, "合计"); put(ws, 60, 2, ("=SUM(B56:B59)", 48.0), fmt=INT, bold=True); put(ws, 60, 3, ("=B60/48", 1.0), fmt=PCT6, bold=True)
autowidth(ws, [10, 14, 14, 10, 12, 14, 14, 14, 12, 12, 12, 12, 18, 12]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 市场定位判定：16个竞品，每竞品9条基础有效记录。
ws = wb.create_sheet("市场定位判定")
mh = ["竞品ID", "品牌", "商品名称", "品类", "自有对标ID", "有效样本数", "中位标准单价", "最低标准单价", "最高标准单价", "棉朵基准标准价", "相对基准价比", "市场定位", "价格带", "低价带上限", "主流带上限", "中高带上限", "价格波动幅度", "运营建议"]
ws.cell(1, 1, f"{ENTITY} · 竞品市场定位判定（三平台九日中位数）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(mh))
for j, h in enumerate(mh, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 42
def advice_for(pos, cat):
    if pos == "低价切入": return f"监控{cat}低价促销节奏，评估棉朵是否需要用赠品或券后价防御。"
    if pos == "性价比贴近": return f"保持{cat}价格监测频次，重点比较券后价与规格价值感。"
    if pos == "同带竞争": return f"{cat}同带直接竞争，建议用内容卖点和会员权益差异化。"
    if pos == "略高溢价": return f"跟踪{cat}溢价竞品销量评价，判断棉朵是否保留价格上探空间。"
    return f"{cat}高端溢价明显，建议拆分规格与品牌溢价因素，不作为直接降价锚。"
for ci, cid in enumerate(COMP_ORDER):
    row = 4 + ci; comp = COMPS[cid]; st = COMP_STATS[cid]
    start = CLEAN_START + ci * 9; end = start + 8
    rng = f"'采集清洗明细'!$AA${start}:$AA${end}"
    vals = [cid, comp["brand"], comp["product"], comp["cat"], comp["own_id"],
        (f"=COUNT({rng})", float(st["count"])),
        (f"=MEDIAN({rng})", st["median"]),
        (f"=MIN({rng})", st["min"]),
        (f"=MAX({rng})", st["max"]),
        (f"=VLOOKUP(E{row},{OWN_RANGE},7,FALSE)", st["bench"]),
        (f"=G{row}/MAX(J{row},0.000001)", st["ratio"]),
        (f'=IF(K{row}<0.85,"低价切入",IF(K{row}<0.95,"性价比贴近",IF(K{row}<=1.05,"同带竞争",IF(K{row}<=1.2,"略高溢价","高端溢价"))))', st["position"]),
        (f'=IF(G{row}<N{row},"低价带",IF(G{row}<O{row},"主流带",IF(G{row}<P{row},"中高带","高端带")))', st["band"]),
        (f"=VLOOKUP(D{row},{BAND_RANGE},3,FALSE)", float(BANDS[comp["cat"]][0])),
        (f"=VLOOKUP(D{row},{BAND_RANGE},4,FALSE)", float(BANDS[comp["cat"]][1])),
        (f"=VLOOKUP(D{row},{BAND_RANGE},5,FALSE)", float(BANDS[comp["cat"]][2])),
        (f"=(I{row}-G{row})/MAX(G{row},0.000001)", st["stability"]),
        advice_for(st["position"], comp["cat"])]
    fmts = {6: INT, 7: NUM6, 8: NUM6, 9: NUM6, 10: NUM6, 11: PCT6, 14: NUM2, 15: NUM2, 16: NUM2, 17: PCT6}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 22, 1, "定位分布", bold=True); ws.merge_cells("A22:D22")
for j, h in enumerate(["市场定位", "竞品数", "占比", "说明"], 1): put(ws, 23, j, h, bold=True, fill=HDR)
for i, pos in enumerate(POS_NAMES, 24):
    put(ws, i, 1, pos); put(ws, i, 2, (f'=COUNTIF($L$4:$L$19,"{pos}")', float(CNT_POS[pos])), fmt=INT)
    put(ws, i, 3, (f"=B{i}/16", CNT_POS[pos] / 16), fmt=PCT6); put(ws, i, 4, "按竞品总体中位标准单价/棉朵基准标准价比值")
put(ws, 29, 1, "合计"); put(ws, 29, 2, ("=SUM(B24:B28)", 16.0), fmt=INT, bold=True); put(ws, 29, 3, ("=B29/16", 1.0), fmt=PCT6, bold=True)
put(ws, 31, 1, "品类覆盖", bold=True); ws.merge_cells("A31:D31")
for j, h in enumerate(["品类", "竞品数", "占比", "说明"], 1): put(ws, 32, j, h, bold=True, fill=HDR)
for i, cat in enumerate(CAT_ORDER, 33):
    put(ws, i, 1, cat); put(ws, i, 2, (f'=COUNTIF($D$4:$D$19,"{cat}")', float(CNT_CAT[cat])), fmt=INT)
    put(ws, i, 3, (f"=B{i}/16", CNT_CAT[cat] / 16), fmt=PCT6); put(ws, i, 4, "每品类4个竞品")
put(ws, 37, 1, "合计"); put(ws, 37, 2, ("=SUM(B33:B36)", 16.0), fmt=INT, bold=True); put(ws, 37, 3, ("=B37/16", 1.0), fmt=PCT6, bold=True)
autowidth(ws, [10, 14, 30, 14, 12, 12, 14, 14, 14, 14, 14, 12, 12, 12, 12, 12, 14, 70])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# 异常数据剔除：16条剔除记录逐条追溯。
ws = wb.create_sheet("异常数据剔除")
ah = ["记录ID", "竞品ID", "平台", "渠道类型", "采集日期", "店铺名称", "实付CNY", "标准单价CNY", "异常原因", "清洗结论", "处置说明"]
ws.cell(1, 1, f"{ENTITY} · 异常数据识别剔除清单").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ah))
for j, h in enumerate(ah, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 34
def action_for(reason):
    return {
        "重复记录": "保留同键序号=1首条记录，本记录仅作审计追溯",
        "非国内常规渠道": "转入跨境/免税专项边界外，不进入国内常规统计",
        "价格缺失或非正": "回查采集器价格解析与页面快照",
        "规格不一致": "回查商品链接是否指向其他规格或组合装",
        "异常低价": "按疑似错价/刷单低价剔除并保留复核线索",
        "异常高价": "按疑似挂价/组合装高价剔除并保留复核线索",
        "店铺缺失": "补充店铺来源后才可重新入库",
    }[reason]
for i, r in enumerate(EXCLUDED):
    row = 4 + i; cr = CLEAN_START + len(VALID) + i
    vals = [(f"='采集清洗明细'!A{cr}", r["id"]), (f"='采集清洗明细'!B{cr}", r["cid"]),
        (f"='采集清洗明细'!C{cr}", r["platform"]), (f"='采集清洗明细'!D{cr}", r["channel"]),
        (f"='采集清洗明细'!E{cr}", float(to_excel(r["day"]))), (f"='采集清洗明细'!F{cr}", r["shop"]),
        (f"='采集清洗明细'!Q{cr}", r["cny"]), (f"='采集清洗明细'!X{cr}", r["std_price"]),
        (f"='采集清洗明细'!Y{cr}", r["reason"]), (f"='采集清洗明细'!Z{cr}", r["decision"]), action_for(r["reason"])]
    fmts = {5: "yyyy-mm-dd", 7: NUM2, 8: NUM6}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
put(ws, 22, 1, "异常原因分布", bold=True); ws.merge_cells("A22:D22")
for j, h in enumerate(["异常原因", "剔除条数", "占剔除记录比", "规则优先级"], 1): put(ws, 23, j, h, bold=True, fill=HDR)
REASON_ORDER = ["重复记录", "非国内常规渠道", "价格缺失或非正", "规格不一致", "异常低价", "异常高价", "店铺缺失"]
for i, reason in enumerate(REASON_ORDER, 24):
    put(ws, i, 1, reason); put(ws, i, 2, (f'=COUNTIF(\'采集清洗明细\'!$Y$4:$Y$163,"{reason}")', float(REASON_CNT[reason])), fmt=INT)
    put(ws, i, 3, (f"=B{i}/16", REASON_CNT[reason] / 16), fmt=PCT6); put(ws, i, 4, REASON_ORDER.index(reason) + 1, fmt=INT)
put(ws, 31, 1, "合计"); put(ws, 31, 2, ("=SUM(B24:B30)", 16.0), fmt=INT, bold=True); put(ws, 31, 3, ("=B31/16", 1.0), fmt=PCT6, bold=True)
autowidth(ws, [12, 10, 10, 14, 12, 26, 12, 14, 16, 10, 66]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 勾稽校验。
ws = wb.create_sheet("勾稽校验")
ws.cell(1, 1, f"{ENTITY} · 采集统计勾稽校验").font = TF; ws.merge_cells("A1:F1")
for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "口径说明"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
POS_COUNT_FORMULA = "+".join([f'COUNTIF(\'市场定位判定\'!$L$4:$L$19,"{p}")' for p in POS_NAMES])
BAND_COUNT_FORMULA = "+".join([f'COUNTIF(\'价格带统计\'!$I$4:$I$51,"{b}")' for b in BAND_NAMES])
REASON_COUNT_FORMULA = "+".join([f'COUNTIF(\'采集清洗明细\'!$Y$4:$Y$163,"{r}")' for r in REASON_ORDER])
CAT_COUNT_FORMULA = "+".join([f'COUNTIF(\'市场定位判定\'!$D$4:$D$19,"{c}")' for c in CAT_ORDER])
checks = [
    ("原始记录行数", "=COUNTA('采集清洗明细'!$A$4:$A$163)", float(len(RAW)), "=COUNTA('计算底稿'!$A$50:$A$209)", float(len(RAW)), "清洗明细=计算底稿原始快照"),
    ("保留+剔除行数", '=COUNTIF(' + Z_RANGE + ',"保留")+COUNTIF(' + Z_RANGE + ',"剔除")', float(len(RAW)), "=COUNTA('采集清洗明细'!$A$4:$A$163)", float(len(RAW)), "原始=保留+剔除"),
    ("竞品样本合计", "=SUM('市场定位判定'!$F$4:$F$19)", float(len(VALID)), '=COUNTIF(' + Z_RANGE + ',"保留")', float(len(VALID)), "16竞品样本合计=保留记录数"),
    ("平台单元样本合计", "=SUM('价格带统计'!$E$4:$E$51)", float(len(VALID)), '=COUNTIF(' + Z_RANGE + ',"保留")', float(len(VALID)), "48单元样本合计=保留记录数"),
    ("定位分档计数", "=" + POS_COUNT_FORMULA, float(len(COMP_ORDER)), "=COUNTA('市场定位判定'!$A$4:$A$19)", float(len(COMP_ORDER)), "五类定位合计=竞品数"),
    ("价格带分档计数", "=" + BAND_COUNT_FORMULA, float(len(COMP_ORDER) * len(PLATFORMS)), "=COUNTA('价格带统计'!$A$4:$A$51)", float(len(COMP_ORDER) * len(PLATFORMS)), "四档价格带合计=竞品×平台单元数"),
    ("异常原因计数", "=" + REASON_COUNT_FORMULA, float(len(EXCLUDED)), '=COUNTIF(' + Z_RANGE + ',"剔除")', float(len(EXCLUDED)), "七类异常合计=剔除记录数"),
    ("金额分层勾稽", "=ROUND(SUM(" + Q_RANGE + "),2)", RAW_AMOUNT, '=ROUND(SUMIF(' + Z_RANGE + ',"保留",' + Q_RANGE + ')+SUMIF(' + Z_RANGE + ',"剔除",' + Q_RANGE + "),2)", RAW_AMOUNT, "原始实付CNY=保留+剔除"),
    ("非CNY折算记录", '=COUNTIF(\'采集清洗明细\'!$L$4:$L$163,"USD")+COUNTIF(\'采集清洗明细\'!$L$4:$L$163,"HKD")', float(NONCNY_COUNT), '=COUNTIF(\'采集清洗明细\'!$P$4:$P$163,7.12)+COUNTIF(\'采集清洗明细\'!$P$4:$P$163,0.92)', float(NONCNY_COUNT), "币种计数=非1汇率计数"),
    ("品类覆盖计数", "=" + CAT_COUNT_FORMULA, float(len(COMP_ORDER)), "=COUNTA('市场定位判定'!$A$4:$A$19)", float(len(COMP_ORDER)), "四品类合计=竞品数"),
]
for i, (name, lf, lv, rf, rv, note) in enumerate(checks, 4):
    put(ws, i, 1, name); put(ws, i, 2, (lf, lv), fmt=NUM2); put(ws, i, 3, (rf, rv), fmt=NUM2)
    put(ws, i, 4, (f"=ROUND(B{i}-C{i},2)", 0.0), fmt=NUM2)
    put(ws, i, 5, (f'=IF(ABS(D{i})<0.005,"通过","失败")', "通过")); put(ws, i, 6, note)
put(ws, 16, 1, "所有勾稽差必须为0；金额采用Decimal+ROUND_HALF_UP两位；百分比保留6位。")
ws.merge_cells("A16:F16")
autowidth(ws, [24, 20, 20, 12, 10, 68]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 计算底稿：输入快照。所有公式引用此表，保证交付物可独立复算。
ws = wb.create_sheet("计算底稿")
ws.cell(1, 1, f"{ENTITY} · 竞品价格采集计算底稿快照").font = TF; ws.merge_cells("A1:N1")
ws.cell(3, 1, "本表为交付物公式唯一数据源：汇率行7-9、竞品主数据行14-29、自有基准行34-37、价格带规则行42-45、原始采集记录行50-209。").font = NF
ws.merge_cells("A3:N3")
ws.cell(5, 1, "币种汇率快照").font = TF
for j, h in enumerate(["币种", "折CNY汇率", "来源口径"], 1): put(ws, 6, j, h, bold=True, fill=HDR)
for row, (cur, rate) in enumerate(FX.items(), 7):
    put(ws, row, 1, cur); put(ws, row, 2, float(rate), fmt=NUM4); put(ws, row, 3, FX_SOURCE[cur])
ws.cell(12, 1, "竞品主数据快照").font = TF
master_h = ["竞品ID", "品牌", "商品名称", "品类", "标准规格数", "规格单位", "单位缩放", "自有对标ID", "官方指导价原币", "指导价币种"]
for j, h in enumerate(master_h, 1): put(ws, 13, j, h, bold=True, fill=HDR)
for row, cid in enumerate(COMP_ORDER, 14):
    c = COMPS[cid]
    vals = [cid, c["brand"], c["product"], c["cat"], float(c["qty"]), c["unit"], float(c["scale"]), c["own_id"], float(c["msrp"]), c["msrp_currency"]]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=NUM2 if j in (5, 7, 9) else None)
ws.cell(32, 1, "棉朵自有基准价快照").font = TF
own_h = ["自有对标ID", "商品名称", "品类", "规格数", "单位缩放", "基准售价CNY", "基准标准价CNY"]
for j, h in enumerate(own_h, 1): put(ws, 33, j, h, bold=True, fill=HDR)
for row, oid in enumerate(["O01", "O02", "O03", "O04"], 34):
    o = OWN[oid]
    vals = [oid, o["name"], o["cat"], float(o["qty"]), float(o["scale"]), float(o["price"]), o["unit_price"]]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=NUM2 if j in (4, 5, 6) else NUM6 if j == 7 else None)
ws.cell(40, 1, "价格带规则快照").font = TF
band_h = ["品类", "单位缩放", "低价带上限", "主流带上限", "中高带上限", "异常低价硬下限", "异常高价硬上限", "规格单位"]
for j, h in enumerate(band_h, 1): put(ws, 41, j, h, bold=True, fill=HDR)
for row, cat in enumerate(CAT_ORDER, 42):
    low, main, mid, floor, cap, scale, unit = BANDS[cat]
    vals = [cat, float(scale), float(low), float(main), float(mid), float(floor), float(cap), unit]
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=NUM2 if j in range(2, 8) else None)
ws.cell(48, 1, "原始采集记录快照").font = TF
raw_h = ["记录ID", "竞品ID", "平台", "渠道类型", "采集日期", "店铺名称", "同键序号", "标价原币", "平台券原币", "店铺券原币", "运费原币", "币种", "页面规格数", "页面规格单位"]
for j, h in enumerate(raw_h, 1): put(ws, 49, j, h, bold=True, fill=HDR)
for i, r in enumerate(RAW):
    row = RAW_START + i
    vals = [r["id"], r["cid"], r["platform"], r["channel"], r["day"], r["shop"] if r["shop"] != "" else None, r["occurrence"],
            float(r["list_price"]), float(r["platform_coupon"]), float(r["shop_coupon"]), float(r["shipping"]),
            r["currency"], float(r["spec_qty"]), r["spec_unit"]]
    fmts = {5: "yyyy-mm-dd", 7: INT, 8: NUM2, 9: NUM2, 10: NUM2, 11: NUM2, 13: NUM2}
    for j, v in enumerate(vals, 1): put(ws, row, j, v, fmt=fmts.get(j))
autowidth(ws, [12, 14, 30, 14, 12, 12, 10, 12, 14, 12, 10, 8, 12, 12]); wrap_all(ws, 1); ws.freeze_panes = "A49"

# Save and independent readback validation.
path = os.path.join(DEL, DELIVERABLE)
formula_count = len(EXPECT)
formula_semantics_max_error = validate_formula_semantics(wb)
save_cached(wb, path)
wv = openpyxl.load_workbook(path, data_only=True)
wf = openpyxl.load_workbook(path, data_only=False)
actual_formulas = sum(1 for s in wf for row in s for c in row if c.data_type == "f")
assert actual_formulas == formula_count, (actual_formulas, formula_count)
readback_errors = []
for (s, coord), exp in EXPECT.items():
    got = wv[s][coord].value
    if isinstance(got, datetime): got = float(to_excel(got.date()))
    elif isinstance(got, date): got = float(to_excel(got))
    if exp == "" and got is None:
        ok = True
    elif isinstance(exp, str):
        ok = (got == exp)
    else:
        ok = (got is not None and abs(float(got) - float(exp)) < 1e-8)
    if not ok: readback_errors.append((s, coord, exp, got))
assert not readback_errors, readback_errors[:10]
# Independent semantic spot checks from read-back values.
assert wv["勾稽校验"].cell(11, 4).value == 0
assert wv["勾稽校验"].cell(12, 4).value == 0
assert wv["采集结论总览"].cell(19, 2).value == 0
for ci, cid in enumerate(COMP_ORDER, 4):
    assert wv["市场定位判定"].cell(ci, 12).value == COMP_STATS[cid]["position"]
    assert abs(wv["市场定位判定"].cell(ci, 7).value - COMP_STATS[cid]["median"]) < 1e-8
# XML cache presence.
ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached = 0
with zipfile.ZipFile(path) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root = ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None, (fn, c.attrib)
                    cached += 1
assert cached == formula_count, (cached, formula_count)
print("formulas=", formula_count, "cached=", cached, "readback_errors=0 semantic_error=", formula_semantics_max_error)

# ---------- stats, spec, docs and forbidden-brand scan ----------
TODAY = date.today().isoformat()
def amt(x): return f"{float(x):,.2f}"
def ids_by_position(pos): return "、".join(cid for cid in COMP_ORDER if COMP_STATS[cid]["position"] == pos)
POS_SUMMARY = "、".join(f"{p}{CNT_POS[p]}个" for p in POS_NAMES)
CELL_BAND_SUMMARY = "、".join(f"{b}{CNT_CELL_BAND[b]}个" for b in BAND_NAMES)
COMP_BAND_SUMMARY = "、".join(f"{b}{CNT_COMP_BAND[b]}个" for b in BAND_NAMES)
REASON_SUMMARY = "、".join(f"{r}{REASON_CNT[r]}条" for r in REASON_ORDER)
MIN_COMP = min(COMP_STATS, key=lambda c: COMP_STATS[c]["median"])
MAX_COMP = max(COMP_STATS, key=lambda c: COMP_STATS[c]["median"])
HIGH_IDS = ids_by_position("高端溢价")
LOW_IDS = ids_by_position("低价切入")
SAME_IDS = ids_by_position("同带竞争")
MEDIAN_MIN = COMP_STATS[MIN_COMP]["median"]; MEDIAN_MAX = COMP_STATS[MAX_COMP]["median"]
NONCNY_DETAIL = "、".join(f'{r["id"]}({r["currency"]})' for r in VALID if r["currency"] != "CNY")

skill_desc = "零售定价管理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖竞争商品价格采集、价格带比对、市场定位判定与定价策略输入的全链路管理。"
roles = "定价分析专员、竞争情报专员、商品运营专员、零售定价专员、跨境电商运营、数据分析专员"
ability_options = "竞品价格采集整理 ||| 币种折算与口径统一 ||| 价格带统计与中位数计算 ||| 市场定位判定 ||| 异常数据识别剔除"

prompt = f"""你是{ENTITY}零售定价分析专家。公司需要完成国内电商平台竞品价格常规采集复盘，范围仅限天猫、京东、抖音的国内平台常规店铺，采集窗口为{COLLECT_DATES[0].isoformat()}至{COLLECT_DATES[-1].isoformat()}，报告基准日{ASOF.isoformat()}。请基于附件输出《{DELIVERABLE}》，供定价分析专员、竞争情报专员与商品运营专员复盘价格竞争格局。

现提供：附件01竞品价格采集任务书与口径；附件02竞品主数据与自有基准价；附件03国内平台价格采集明细；附件04汇率与采集日历；附件05价格带定位与剔除规则。附件03含{len(RAW)}条原始采集记录，其中保留了重复、非国内常规渠道、非正价格、规格不一致、异常高低价与店铺缺失等待识别记录；跨境渠道、免税渠道仅作为边界剔除样例，不做跨境/免税专项分析。

请完成：①整理16个竞品在天猫/京东/抖音三日采集记录，统一店铺、日期、渠道类型、规格与金额字段口径；②先按同币种计算实付原币，再按附件04汇率把USD/HKD等页面原币折算为CNY，ROUND_HALF_UP保留2位，并统一为奶粉元/100g、纸尿裤元/片、洗护元/100ml、服饰元/件；③按附件05优先级识别并剔除异常数据，保留与剔除必须互斥闭合；④按竞品×平台三日有效样本计算中位标准单价、最低/最高标准单价与价格带；⑤按竞品三平台九日有效样本计算总体中位标准单价，除以棉朵同类基准标准价，判定低价切入、性价比贴近、同带竞争、略高溢价、高端溢价；⑥输出异常剔除清单、逐层勾稽校验和可复算公式底稿。

注意：本题是国内电商平台常规采集，不分析跨境税费、免税价差、保税仓或进口链路。所有数字须可由附件01~05独立复算；金额Decimal+ROUND_HALF_UP保留2位，百分比保留6位；原始=保留+剔除、竞品样本合计=保留记录数、价格带分档合计=48、异常原因合计=16、金额勾稽差=0。"""

golden = f"""《国内电商平台竞品价格常规采集报告》核心结论
（{ENTITY} · 天猫/京东/抖音 · 报告基准日{ASOF.isoformat()}）

一、采集整理与异常剔除
本轮共整理原始采集记录{len(RAW)}条，覆盖{len(COMP_ORDER)}个竞品、{len(PLATFORMS)}个国内电商平台、{len(CAT_ORDER)}个母婴品类。清洗后保留有效记录{len(VALID)}条、剔除异常记录{len(EXCLUDED)}条。剔除原因为{REASON_SUMMARY}。跨境渠道与免税渠道记录只用于边界核验，未进入国内常规统计。

二、币种折算与口径统一
按“同币种实付→折CNY→标准单价”的顺序统一口径。非CNY有效记录{NONCNY_COUNT}条（{NONCNY_DETAIL}），折CNY金额合计{amt(NONCNY_AMOUNT)}元。奶粉统一为元/100g、纸尿裤为元/片、婴儿洗护为元/100ml、婴童服饰为元/件。全部有效样本的标准单价总中位数为{OVERALL_MEDIAN:.6f}元。

三、价格带统计与中位数
48个竞品×平台单元均完成三日中位数计算，价格带分布为{CELL_BAND_SUMMARY}。竞品总体中位价口径下分布为{COMP_BAND_SUMMARY}。中位标准单价最低为{MIN_COMP}的{MEDIAN_MIN:.6f}元，最高为{MAX_COMP}的{MEDIAN_MAX:.6f}元；该比较必须放在各自品类标准单位下解读，不跨品类直接比较绝对值。

四、市场定位
以棉朵同类商品基准标准价为锚，16个竞品定位为{POS_SUMMARY}。低价切入竞品为{LOW_IDS}；同带竞争竞品为{SAME_IDS}；高端溢价竞品为{HIGH_IDS}。棉朵应优先监控同带竞争竞品的券后价波动，同时对低价切入竞品区分规格差异与真实价格攻势。

五、勾稽闭合
原始实付CNY合计{amt(RAW_AMOUNT)}元=保留{amt(VALID_AMOUNT)}元+剔除{amt(EXCLUDED_AMOUNT)}元，金额勾稽差0.00元。行数闭合：{len(RAW)}={len(VALID)}+{len(EXCLUDED)}；样本闭合：16个竞品合计{len(VALID)}条、48个竞品×平台单元合计{len(VALID)}条；计数闭合：定位分档合计16、价格带分档合计48、异常原因合计16。交付物含真实Excel公式与OOXML缓存，回读与独立语义复算零误差。"""

steps = [
    "锁定采集边界：确认仅覆盖天猫、京东、抖音国内平台常规店铺，采集窗口为三日，跨境渠道与免税渠道只作为剔除样例。",
    "整理原始记录：核对记录ID、竞品、平台、店铺、日期、同键序号、页面规格、币种、标价、券与运费字段，建立160条原始记录底稿。",
    "统一币种与单位：先计算同币种实付原币，再按采集窗口汇率折算CNY并保留2位，按品类规格换算为元/100g、元/片、元/100ml或元/件。",
    "识别剔除异常：按重复记录、非国内常规渠道、价格缺失或非正、规格不一致、异常低价、异常高价、店铺缺失的优先级逐条判定，保留与剔除互斥。",
    "计算价格带：对有效记录按竞品×平台三日样本计算中位、最低、最高标准单价，并按品类阈值划分低价带、主流带、中高带、高端带。",
    "判定市场定位：按竞品三平台九日样本计算总体中位标准单价，除以棉朵同类基准标准价，按0.85/0.95/1.05/1.20阈值判定定位并输出运营建议。",
    "复核勾稽闭合：核验原始=保留+剔除、竞品样本合计=平台单元样本合计=保留记录数、定位/价格带/异常原因计数闭合、金额勾稽差为0。",
]

rubrics = [
    ["采集范围与原始记录整理完整", "覆盖天猫、京东、抖音3个国内平台、4个品类、16个竞品；原始记录160条全部入底稿；记录ID、平台、店铺、日期、同键序号、币种、规格与金额字段完整", "采集整理是后续口径统一和统计的入口，漏行或漏字段会使全部复算失真", "附件01采集任务书、附件03平台采集明细、交付物采集清洗明细/计算底稿", "原始记录160条；竞品16个；平台3个；品类4个；容差±0", "允许调整列顺序或增加审计字段，但不得减少关键字段或改变国内常规采集边界", "只统计部分平台或部分日期、遗漏原始异常记录、把跨境/免税样例当作有效国内样本——采集整理失败"],
    ["币种折算与金额口径统一正确", "先按同币种计算实付原币=标价-平台券-店铺券+运费，再按附件04汇率折算CNY并ROUND_HALF_UP保留2位；非CNY有效记录6条全部折算", "折算顺序错误会把优惠券和运费混入错误币种，直接影响价格带和定位", "附件01清洗折算口径、附件04汇率、交付物采集清洗明细O-Q列", "非CNY有效记录6条；折CNY金额合计822.43元；金额容差±0.01", "允许增加折算中间列，但不得先跨币种加减或省略汇率来源", "直接把外币当CNY、先加总再折算、汇率用错日期或少算非CNY记录——币种折算失败"],
    ["规格与标准单位口径统一正确", "奶粉元/100g、纸尿裤元/片、洗护元/100ml、服饰元/件；标准单价=实付CNY/标准规格数×单位缩放；规格不一致记录不得进入有效样本", "不同品类和规格必须转成可比单位，否则中位数和定位没有业务意义", "附件02竞品主数据、附件05价格带规则、交付物采集清洗明细R-X列", "规格不一致剔除2条；四类单位口径全部正确；容差±0", "允许增加单位说明列，但不得改变品类单位缩放或混用页面规格与标准规格", "用页面标价直接比较、把800g与850g奶粉按件比较、规格不一致仍入样本——单位口径失败"],
    ["异常数据识别剔除完整且优先级正确", "160条原始记录中保留144条、剔除16条；剔除分布为重复4、非国内常规渠道2、价格非正3、规格不一致2、异常低价2、异常高价2、店铺缺失1；七类原因合计=剔除记录数", "异常剔除决定有效样本边界，优先级错误会导致一条记录被多重计数或误留", "附件05异常剔除规则、交付物采集清洗明细Y-Z列、异常数据剔除表", "保留144、剔除16；异常原因合计16；容差±0", "允许增加备注列，但异常优先级、互斥结论和剔除数量不得改变", "只剔除明显错价而保留重复/跨境记录、同一异常重复计数、剔除后样本数不闭合——异常识别失败"],
    ["价格带统计与中位数计算正确", "48个竞品×平台单元均用三日有效样本计算中位、最低、最高标准单价；价格带分布为低价带5、主流带25、中高带15、高端带3，合计48", "中位数可以抵抗单日促销波动，价格带必须按品类阈值判定", "附件05价格带规则、交付物价格带统计", "竞品×平台单元48个；每单元有效样本3条；价格带合计48；中位数容差±0.000001", "允许增加均值或波动指标，但不得用算术平均替代中位数，不得跨品类套用同一阈值", "用三日平均价冒充中位数、样本不足仍判带、价格带合计不等于48——价格带统计失败"],
    ["竞品总体中位数与样本闭合正确", "16个竞品均用三平台九日有效样本计算总体中位标准单价；16个竞品样本合计144条，且与平台单元样本合计、保留记录数一致", "总体中位数是市场定位分子，样本闭合保证没有漏算或重复计算有效记录", "交付物市场定位判定F-G列、勾稽校验、采集清洗明细", "每竞品有效样本9条；样本合计144条；16个竞品中位价均须与有效样本独立复算一致，且只在同品类标准单位下解读；容差±0.000001", "允许调整竞品排序，但样本范围、有效记录过滤和中位数口径不得改变", "把异常记录纳入中位数、只取单平台样本、样本合计不等于144——总体中位数失败"],
    ["市场定位判定正确", "竞品中位标准单价/棉朵基准标准价按<0.85、0.85-0.95、0.95-1.05、1.05-1.20、>1.20判定；定位为低价切入4、性价比贴近4、同带竞争4、略高溢价2、高端溢价2", "定位比值把竞品价格转化为定价策略输入，阈值方向错误会误判竞争压力", "附件02自有基准价、附件05市场定位规则、交付物市场定位判定J-L列", "定位合计16；C04/C08为高端溢价；C01/C05/C09/C13为低价切入；容差±0", "允许增加定位说明或行动建议，但不得改变比值分母和阈值边界", "用竞品之间互相比价代替棉朵基准、阈值方向写反、定位合计不等于16——定位判定失败"],
    ["金额与计数勾稽闭合", "原始实付CNY合计21109.29元=保留18990.84元+剔除2118.45元；金额勾稽差0.00；行数、样本数、定位数、价格带数、异常原因数全部闭合", "勾稽闭合是答案可审计的底线，任何一层不闭合都说明口径或公式有误", "附件05勾稽口径、交付物勾稽校验、采集结论总览", "金额勾稽差0.00；160=144+16；定位16、价格带48、异常16；容差±0.00", "允许增加更多校验项，但不得用说明文字替代实际公式校验", "只给汇总结论不做分层勾稽、金额差非零、计数闭合靠手工填写——勾稽失败"],
    ["公式、缓存与可复算性达标", "交付物必须含真实Excel公式、OOXML缓存与计算底稿快照；公式回读零误差，独立语义复算零误差；百分比保留6位、金额2位", "本题交付物是定价复盘底稿，静态粘贴数字无法支撑审计追溯", "交付物全部工作表，尤其采集清洗明细、价格带统计、市场定位判定、勾稽校验、计算底稿", "公式缓存覆盖率100%；回读误差0；语义复算误差0；金额2位、百分比6位", "允许增加辅助列或说明表，但核心结果必须能由底稿公式复算", "只粘贴结果值、缓存缺失、公式引用外部不可见文件、精度不符合要求——可复算性失败"],
    ["定价洞察与边界意识（加分项）", "在同带竞争、低价切入与高端溢价基础上提出至少1条可执行定价洞察，并明确本题不分析跨境税费、免税价差、保税仓或进口链路", "加分项考察把采集统计转化为定价管理动作的能力，同时考察国内常规采集与跨境专项的边界意识", "交付物市场定位判定运营建议、采集结论总览、附件01排除边界", "建议必须引用具体竞品、定位、价格带或金额，不得空泛；边界说明必须明确", "允许提出券后价防御、规格价值感、内容差异化或高端溢价拆解等等价建议", "只复述统计结果、建议无数据依据，或把跨境/免税渠道纳入国内常规价格分析——不构成加分"],
]
assert len(rubrics) == 10 and all(len(r) == 7 for r in rubrics)

spec = {
    "tid": TID, "s2": "零售定价管理工作流", "s3": "采集竞争商品价格", "industry": "零售电商", "meta_hit": True,
    "skill_desc": skill_desc, "roles": roles, "ability_options": ability_options, "ability_pick": [0, 1, 2, 3, 4],
    "qualification": "8年母婴零售电商定价分析与竞争情报经验，主导过天猫/京东/抖音竞品价格常规采集、跨境口径隔离、币种折算、价格带复盘与市场定位判定；熟悉母婴奶粉、纸尿裤、洗护、服饰的规格换算、异常价格识别、券后价口径和Decimal级审计勾稽；能够把多平台原始采集记录转化为可复算、可审批、可执行的定价策略输入。",
    "prompt": prompt,
    "attach_list": "附件01_竞品价格采集任务书与口径.xlsx；附件02_竞品主数据与自有基准价.xlsx；附件03_国内平台价格采集明细.xlsx；附件04_汇率与采集日历.xlsx；附件05_价格带定位与剔除规则.xlsx（5份）",
    "long_attach1": "本题需要5份附件，因为国内电商平台竞品价格常规采集不是单表比价。附件01固化采集边界、清洗折算、统计与勾稽口径；附件02提供16个竞品主数据、规格、单位缩放与棉朵自有基准价；附件03提供160条天猫/京东/抖音原始采集记录；附件04提供采集窗口汇率与采集日历；附件05提供分品类价格带、市场定位阈值、异常剔除优先级与闭合规则。缺任一附件，币种折算、标准单位、中位数、定位或异常剔除均不能唯一复算。",
    "steps": steps,
    "golden": golden,
    "deliverable": "国内电商平台竞品价格常规采集报告.xlsx（deliverables/，7个工作表：采集结论总览/采集清洗明细/价格带统计/市场定位判定/异常数据剔除/勾稽校验/计算底稿，真实公式含OOXML缓存）",
    "long_attach2": "交付物含7张工作表：采集结论总览保留关键指标；采集清洗明细逐行保留160条原始记录的折算、标准化、异常原因与清洗结论；价格带统计保留48个竞品×平台单元三日中位数；市场定位判定保留16个竞品九日总体中位数、棉朵基准比值与定位；异常数据剔除保留16条剔除记录追溯；勾稽校验保留行数、样本、计数与金额闭合；计算底稿保留汇率、竞品主数据、自有基准、价格带规则与原始采集快照。该底稿是零售定价复盘与审批证据链，压缩会丢失复算路径。",
    "rubrics": rubrics,
    "online": False, "difficulty": "high", "position": "零售定价分析专家"
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

ability_text = ability_options.replace("|||", "\\|\\|\\|") + " [5/5]"
task_md = f'''---
title: 采集竞争商品价格 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 采集竞争商品价格 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 零售定价管理工作流 |
| 三级Skill | 采集竞争商品价格 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 国内电商平台竞品价格常规采集。采集范围为天猫、京东、抖音国内平台常规店铺，窗口为{COLLECT_DATES[0].isoformat()}至{COLLECT_DATES[-1].isoformat()}。任务链路为竞品价格采集整理→币种折算与口径统一→价格带统计与中位数计算→市场定位判定→异常数据识别剔除→勾稽闭合。

## 与同波其他题区隔

- 本题是 wave_79 T1，场景为**国内电商平台常规采集**。
- T4 是跨境与免税渠道专项；本题中的跨境渠道、免税渠道记录只作为边界剔除样例，不分析跨境税费、免税价差、保税仓或进口链路。
- 本题的重点是多平台原始记录清洗、币种折算、标准单位、价格带中位数、棉朵基准定位和异常剔除闭合。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一契约；`ability_pick=[0,1,2,3,4]`。能力串构建器合成 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 原始记录{len(RAW)}条；保留{len(VALID)}条；剔除{len(EXCLUDED)}条。
- 竞品{len(COMP_ORDER)}个；品类{len(CAT_ORDER)}个；竞品×平台单元{len(COMP_ORDER) * len(PLATFORMS)}个。
- 非CNY有效记录{NONCNY_COUNT}条，折CNY金额{amt(NONCNY_AMOUNT)}元。
- 异常原因：{REASON_SUMMARY}。
- 价格带分布：{CELL_BAND_SUMMARY}。
- 市场定位：{POS_SUMMARY}。
- 原始实付CNY合计{amt(RAW_AMOUNT)}元=保留{amt(VALID_AMOUNT)}元+剔除{amt(EXCLUDED_AMOUNT)}元；金额勾稽差0.00元。
- 交付物{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_竞品价格采集任务书与口径.xlsx、附件02_竞品主数据与自有基准价.xlsx、附件03_国内平台价格采集明细.xlsx、附件04_汇率与采集日历.xlsx、附件05_价格带定位与剔除规则.xlsx
- `deliverables/`（1）：国内电商平台竞品价格常规采集报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 采集竞争商品价格 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 采集竞争商品价格

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 零售定价管理工作流 |
| 三级Skill | 采集竞争商品价格 |
| 场景 | 国内电商平台竞品价格常规采集：天猫/京东/抖音采集整理、币种折算、价格带中位数、市场定位、异常剔除 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：竞品价格采集整理、币种折算与口径统一、价格带统计与中位数计算、市场定位判定、异常数据识别剔除。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 采集窗口：{COLLECT_DATES[0].isoformat()}至{COLLECT_DATES[-1].isoformat()}；报告基准日{ASOF.isoformat()}。
- 采集范围：天猫、京东、抖音国内平台常规店铺。
- 数据对象：4个母婴品类、16个竞品、160条原始采集记录。
- 核心计算：同币种实付、折CNY、标准单价、异常剔除、三日/九日中位数、棉朵基准定位。
- 边界：跨境渠道和免税渠道记录只用于剔除核验，不进入国内常规统计，不做跨境/免税专项分析。

## 与同波题目的实质区隔

本题是 wave_79 T1「采集竞争商品价格」P1 题，场景为**国内电商平台常规采集**。T4 使用同一 meta，但场景为跨境与免税渠道专项。本题不分析进口链路、税费、保税仓或免税价差；本题的核心证据是国内平台页面价、券、运费、汇率、规格与店铺可追溯性。

## 关键数字（stats.json实算）

- 原始{len(RAW)}条；保留{len(VALID)}条；剔除{len(EXCLUDED)}条。
- 非CNY有效记录{NONCNY_COUNT}条；折CNY金额{amt(NONCNY_AMOUNT)}元。
- 异常：{REASON_SUMMARY}。
- 价格带：{CELL_BAND_SUMMARY}。
- 定位：{POS_SUMMARY}。
- 金额：原始{amt(RAW_AMOUNT)}元；保留{amt(VALID_AMOUNT)}元；剔除{amt(EXCLUDED_AMOUNT)}元；勾稽差0.00元。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_竞品价格采集任务书与口径.xlsx、附件02_竞品主数据与自有基准价.xlsx、附件03_国内平台价格采集明细.xlsx、附件04_汇率与采集日历.xlsx、附件05_价格带定位与剔除规则.xlsx
- deliverables/：国内电商平台竞品价格常规采集报告.xlsx（{len(wb.sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks"); os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)

BANNED = ['朵' + '芽', 'Do' + 'oya', 'do' + 'oya', '乐' + '购' + '优' + '品']
def scan_forbidden():
    hits = []; paths = []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != '__pycache__']
        for fn in files: paths.append(os.path.join(base, fn))
    if os.path.exists(doc_path): paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text = '\n'.join(z.read(n).decode('utf-8', 'ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text = open(p, encoding='utf-8', errors='ignore').read()
        for word in BANNED:
            if word in text: hits.append((os.path.relpath(p, PKG), word))
    return hits
brand_hits = scan_forbidden()
assert not brand_hits, brand_hits

per_comp = []
for cid in COMP_ORDER:
    c = COMPS[cid]; st = COMP_STATS[cid]
    per_comp.append({"id": cid, "brand": c["brand"], "product": c["product"], "category": c["cat"],
        "own_id": c["own_id"], "valid_samples": st["count"], "median_unit_price": st["median"],
        "min_unit_price": st["min"], "max_unit_price": st["max"], "benchmark_unit_price": st["bench"],
        "ratio_to_benchmark": st["ratio"], "position": st["position"], "price_band": st["band"],
        "stability_range_ratio": st["stability"]})
per_cell = []
for cid in COMP_ORDER:
    for platform in PLATFORMS:
        st = CELL_STATS[(cid, platform)]
        per_cell.append({"competitor_id": cid, "platform": platform, "valid_samples": st["count"],
            "median_unit_price": st["median"], "min_unit_price": st["min"], "max_unit_price": st["max"], "price_band": st["band"]})
stats = {
    "tid": TID, "entity": ENTITY, "company": COMPANY, "generated_date": TODAY, "report_date": ASOF.isoformat(),
    "collect_window": [COLLECT_DATES[0].isoformat(), COLLECT_DATES[-1].isoformat()], "platforms": PLATFORMS,
    "scope": "国内电商平台竞品价格常规采集", "excluded_scope": "跨境渠道/免税渠道仅作剔除样例",
    "raw_records": len(RAW), "valid_records": len(VALID), "excluded_records": len(EXCLUDED),
    "competitor_count": len(COMP_ORDER), "category_count": len(CAT_ORDER), "platform_count": len(PLATFORMS),
    "competitor_platform_cells": len(COMP_ORDER) * len(PLATFORMS),
    "base_valid_rows_by_competitor": {cid: COMP_STATS[cid]["count"] for cid in COMP_ORDER},
    "noncny_valid_records": NONCNY_COUNT, "noncny_detail": NONCNY_DETAIL, "noncny_cny_amount": NONCNY_AMOUNT,
    "fx_rates": {k: float(v) for k, v in FX.items()},
    "raw_amount_cny": RAW_AMOUNT, "valid_amount_cny": VALID_AMOUNT, "excluded_amount_cny": EXCLUDED_AMOUNT,
    "amount_reconciliation_difference": round(RAW_AMOUNT - VALID_AMOUNT - EXCLUDED_AMOUNT, 2),
    "overall_valid_unit_price_median": OVERALL_MEDIAN,
    "position_counts": {k: CNT_POS[k] for k in POS_NAMES},
    "competitor_price_band_counts": {k: CNT_COMP_BAND[k] for k in BAND_NAMES},
    "cell_price_band_counts": {k: CNT_CELL_BAND[k] for k in BAND_NAMES},
    "category_competitor_counts": {k: CNT_CAT[k] for k in CAT_ORDER},
    "anomaly_reason_counts": {k: REASON_CNT[k] for k in REASON_ORDER},
    "closure_differences": {k: float(v) for k, v in CLOSURE_DIFFS.items()},
    "per_competitor": per_comp, "per_competitor_platform": per_cell,
    "anomalies": [{"record_id": r["id"], "competitor_id": r["cid"], "platform": r["platform"], "channel": r["channel"],
        "date": r["day"].isoformat(), "reason": r["reason"], "cny_amount": r["cny"], "standard_unit_price": r["std_price"]} for r in EXCLUDED],
    "attachments": ["附件01_竞品价格采集任务书与口径.xlsx", "附件02_竞品主数据与自有基准价.xlsx", "附件03_国内平台价格采集明细.xlsx", "附件04_汇率与采集日历.xlsx", "附件05_价格带定位与剔除规则.xlsx"],
    "deliverable": DELIVERABLE, "deliverable_sheet_count": len(wb.sheetnames), "deliverable_sheets": wb.sheetnames,
    "formula_count": formula_count, "formula_cached_count": cached, "formula_readback_errors": len(readback_errors),
    "formula_semantics_max_error": formula_semantics_max_error, "formula_semantics_errors": 0,
    "percentage_precision": 6, "money_rounding": "Decimal+ROUND_HALF_UP, 2dp", "brand_scan_hits": brand_hits,
}
assert len(stats["attachments"]) == 5
assert all(os.path.exists(os.path.join(ATT, n)) for n in stats["attachments"])
assert os.path.exists(path)
json.dump(stats, open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print(json.dumps({"tid": TID, "raw": len(RAW), "valid": len(VALID), "excluded": len(EXCLUDED),
    "formulas": formula_count, "cached": cached, "readback_errors": 0, "semantic_errors": 0,
    "positions": {k: CNT_POS[k] for k in POS_NAMES}, "cell_bands": {k: CNT_CELL_BAND[k] for k in BAND_NAMES},
    "amount_diff": stats["amount_reconciliation_difference"], "brand_scan_hits": len(brand_hits)}, ensure_ascii=False))
