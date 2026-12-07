#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037526644625171 零售定价管理工作流 > 测算商品目标毛利（P2，meta_hit=false）
场景：棉朵BloomBaby 2026年4月 12个核心SKU × 3个销售渠道目标毛利测算，
      覆盖采购/物流/平台扣点/营销分摊成本结构拆分、目标毛利率测算、
      六档价格敏感性分析、毛利红线预警与全链路勾稽闭合。
产出：attachments/ 5份输入xlsx + deliverables/ 1份真实公式xlsx + tmp/spec.json + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime
from decimal import Decimal, ROUND_CEILING, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037526644625171"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for _d in (ATT, DEL, TMP):
    os.makedirs(_d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD_START = date(2026, 4, 1)
PERIOD_END = date(2026, 4, 30)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1
BASE_MONTH = "2026-04"
REPORT_DATE = date(2026, 3, 24)
TODAY = date.today().isoformat()

# ============================================================
# 一、精度、样式、公式缓存与通用写表工具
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
NUM4_FMT = "#,##0.0000"
RATIO6_FMT = "0.000000"
PCT2_FMT = "0.00%"
PCT4_FMT = "0.0000%"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q4(x):
    return Decimal(x).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def money2(x):
    return f"{q2(x):,.2f}"


def pct6(x):
    return f"{q6(D(x) * D(100)):.6f}%"


def ceil_cent(x):
    return (D(x) * D(100)).to_integral_value(rounding=ROUND_CEILING) / D(100)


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
# 二、品类、渠道、SKU、价格与销量输入事实
# ============================================================
# 品类：code, 名称, 毛利红线。缓冲带固定为红线+2个百分点。
CATEGORIES = [
    ("DIAPER", "纸尿裤", Decimal("0.16")),
    ("WIPES", "湿巾洗护", Decimal("0.18")),
    ("FEED", "喂养用品", Decimal("0.20")),
    ("SLEEP", "寝居棉品", Decimal("0.23")),
    ("TOY", "益智玩具", Decimal("0.21")),
    ("MATER", "孕产用品", Decimal("0.22")),
]
CAT_BY_CODE = {c[0]: {"name": c[1], "redline": c[2]} for c in CATEGORIES}
CAT_ORDER = [c[0] for c in CATEGORIES]
BUFFER_BAND = Decimal("0.02")
STATUS_TOL = Decimal("0.000001")

# 渠道：code, 名称, 平台扣点率, 支付手续费率, 变动营销分摊率, 销量权重, 弹性修正系数
CHANNELS = [
    ("TMALL", "天猫旗舰店", Decimal("0.025"), Decimal("0.006"), Decimal("0.045"), Decimal("0.48"), Decimal("1.00")),
    ("JD", "京东自营店", Decimal("0.018"), Decimal("0.005"), Decimal("0.038"), Decimal("0.32"), Decimal("0.90")),
    ("DYIN", "抖音商城店", Decimal("0.050"), Decimal("0.007"), Decimal("0.065"), Decimal("0.20"), Decimal("1.20")),
]
CHANNEL_ORDER = [c[0] for c in CHANNELS]
CHANNEL_BY_CODE = {
    c[0]: {
        "name": c[1], "platform_rate": c[2], "payment_rate": c[3], "marketing_rate": c[4],
        "volume_share": c[5], "elasticity_multiplier": c[6],
    }
    for c in CHANNELS
}
assert abs(sum(c[5] for c in CHANNELS) - Decimal("1")) < Decimal("0.000001")

# SKU：采购/入库物流/出库履约/固定营销分摊/售后准备率/基准价/月度销量/品类弹性基数。
SKU_SEED = [
    dict(code="BB-DP001", name="柔薄纸尿裤NB30", cat="DIAPER", purchase=Decimal("42.80"), inbound=Decimal("1.60"), outbound=Decimal("5.20"), fixed_mkt=Decimal("1.20"), aftersales_rate=Decimal("0.008"), prices={"TMALL": Decimal("79.90"), "JD": Decimal("77.90"), "DYIN": Decimal("74.90")}, total_volume=920, elasticity_base=Decimal("1.25")),
    dict(code="BB-DP002", name="柔薄纸尿裤L42", cat="DIAPER", purchase=Decimal("48.30"), inbound=Decimal("1.70"), outbound=Decimal("5.40"), fixed_mkt=Decimal("1.35"), aftersales_rate=Decimal("0.008"), prices={"TMALL": Decimal("89.90"), "JD": Decimal("87.90"), "DYIN": Decimal("84.90")}, total_volume=780, elasticity_base=Decimal("1.25")),
    dict(code="BB-WC001", name="婴童柔湿巾80抽×3", cat="WIPES", purchase=Decimal("13.53"), inbound=Decimal("0.80"), outbound=Decimal("3.60"), fixed_mkt=Decimal("0.55"), aftersales_rate=Decimal("0.006"), prices={"TMALL": Decimal("29.90"), "JD": Decimal("28.90"), "DYIN": Decimal("27.50")}, total_volume=1450, elasticity_base=Decimal("1.35")),
    dict(code="BB-CR001", name="温和洗发沐浴露300ml", cat="WIPES", purchase=Decimal("18.90"), inbound=Decimal("0.90"), outbound=Decimal("4.10"), fixed_mkt=Decimal("0.85"), aftersales_rate=Decimal("0.007"), prices={"TMALL": Decimal("49.90"), "JD": Decimal("47.90"), "DYIN": Decimal("44.90")}, total_volume=860, elasticity_base=Decimal("1.35")),
    dict(code="BB-FD001", name="PPSU宽口奶瓶240ml", cat="FEED", purchase=Decimal("31.50"), inbound=Decimal("1.20"), outbound=Decimal("4.60"), fixed_mkt=Decimal("1.10"), aftersales_rate=Decimal("0.009"), prices={"TMALL": Decimal("69.90"), "JD": Decimal("67.90"), "DYIN": Decimal("63.90")}, total_volume=620, elasticity_base=Decimal("1.05")),
    dict(code="BB-FD002", name="硅胶辅食勺套装", cat="FEED", purchase=Decimal("8.20"), inbound=Decimal("0.50"), outbound=Decimal("3.30"), fixed_mkt=Decimal("0.40"), aftersales_rate=Decimal("0.006"), prices={"TMALL": Decimal("19.90"), "JD": Decimal("18.90"), "DYIN": Decimal("17.90")}, total_volume=980, elasticity_base=Decimal("1.05")),
    dict(code="BB-SL001", name="婴儿纱布睡袋春秋款", cat="SLEEP", purchase=Decimal("68.00"), inbound=Decimal("2.10"), outbound=Decimal("5.80"), fixed_mkt=Decimal("2.20"), aftersales_rate=Decimal("0.010"), prices={"TMALL": Decimal("139.00"), "JD": Decimal("135.00"), "DYIN": Decimal("129.00")}, total_volume=360, elasticity_base=Decimal("0.85")),
    dict(code="BB-AP001", name="A类纯棉连体衣66码", cat="SLEEP", purchase=Decimal("24.60"), inbound=Decimal("0.90"), outbound=Decimal("4.20"), fixed_mkt=Decimal("0.95"), aftersales_rate=Decimal("0.010"), prices={"TMALL": Decimal("59.90"), "JD": Decimal("57.90"), "DYIN": Decimal("54.90")}, total_volume=720, elasticity_base=Decimal("0.85")),
    dict(code="BB-AP002", name="婴儿四季包被90×90", cat="SLEEP", purchase=Decimal("39.80"), inbound=Decimal("1.40"), outbound=Decimal("4.90"), fixed_mkt=Decimal("1.45"), aftersales_rate=Decimal("0.010"), prices={"TMALL": Decimal("89.00"), "JD": Decimal("86.00"), "DYIN": Decimal("82.00")}, total_volume=410, elasticity_base=Decimal("0.85")),
    dict(code="BB-TY001", name="感官训练摇铃套装", cat="TOY", purchase=Decimal("21.36"), inbound=Decimal("0.80"), outbound=Decimal("4.00"), fixed_mkt=Decimal("0.90"), aftersales_rate=Decimal("0.008"), prices={"TMALL": Decimal("45.90"), "JD": Decimal("44.90"), "DYIN": Decimal("41.00")}, total_volume=530, elasticity_base=Decimal("1.15")),
    dict(code="BB-MT001", name="孕产妇待产包18件", cat="MATER", purchase=Decimal("86.50"), inbound=Decimal("2.60"), outbound=Decimal("6.20"), fixed_mkt=Decimal("2.80"), aftersales_rate=Decimal("0.012"), prices={"TMALL": Decimal("169.00"), "JD": Decimal("165.00"), "DYIN": Decimal("159.00")}, total_volume=240, elasticity_base=Decimal("0.80")),
    dict(code="BB-MT002", name="哺乳内衣无钢圈M码", cat="MATER", purchase=Decimal("33.20"), inbound=Decimal("1.10"), outbound=Decimal("4.40"), fixed_mkt=Decimal("1.25"), aftersales_rate=Decimal("0.010"), prices={"TMALL": Decimal("79.00"), "JD": Decimal("76.90"), "DYIN": Decimal("72.90")}, total_volume=380, elasticity_base=Decimal("0.80")),
]
SKU_BY_CODE = {s["code"]: s for s in SKU_SEED}
assert len(SKU_SEED) == 12

SCENARIOS = [
    ("S1降价8%", Decimal("-0.08"), "深度促销压力测试"),
    ("S2降价5%", Decimal("-0.05"), "大促价格压力测试"),
    ("S3降价2%", Decimal("-0.02"), "常规优惠压力测试"),
    ("S0基准价", Decimal("0"), "当前定价基准"),
    ("S4提价2%", Decimal("0.02"), "温和提价测试"),
    ("S5提价5%", Decimal("0.05"), "强势提价测试"),
]
SCENARIO_BY_NAME = {s[0]: {"adjust": s[1], "purpose": s[2]} for s in SCENARIOS}
assert len(SCENARIOS) == 6

# ============================================================
# 三、SKU×渠道基线、成本、毛利、情景与聚合计算
# ============================================================
def allocate_volumes(total_volume):
    """按渠道权重分摊SKU总销量，最大余数法保证渠道合计=SKU总销量。"""
    raw = []
    floors = []
    for idx, code in enumerate(CHANNEL_ORDER):
        exact = D(total_volume) * CHANNEL_BY_CODE[code]["volume_share"]
        raw.append(exact)
        floors.append(int(exact))
    remainder = int(total_volume) - sum(floors)
    order = sorted(range(len(CHANNEL_ORDER)),
                   key=lambda i: (raw[i] - floors[i], -i), reverse=True)
    for i in order[:remainder]:
        floors[i] += 1
    out = {CHANNEL_ORDER[i]: floors[i] for i in range(len(CHANNEL_ORDER))}
    assert sum(out.values()) == total_volume
    return out


def margin_status(margin, redline):
    """毛利红线状态；6位小数口径，贴线容差0.000001。"""
    margin = D(margin)
    redline = D(redline)
    if margin < redline - STATUS_TOL:
        return "红线突破"
    if abs(margin - redline) <= STATUS_TOL:
        return "贴线预警"
    if margin <= redline + BUFFER_BAND + STATUS_TOL:
        return "缓冲预警"
    return "正常"


STATUS_ORDER = ["红线突破", "贴线预警", "缓冲预警", "正常"]
ACTION_BY_STATUS = {
    "红线突破": "立即暂停投放并提价至红线价以上",
    "贴线预警": "冻结降价，复核费用率与采购成本",
    "缓冲预警": "限制促销深度，超过2%降价须审批",
    "正常": "按季度监控，允许常规价格测试",
}


def blank_status_counter():
    return {s: 0 for s in STATUS_ORDER}


baseline_rows = []
combo_index = 0
for sku in SKU_SEED:
    volume_map = allocate_volumes(sku["total_volume"])
    fixed_cost = sku["purchase"] + sku["inbound"] + sku["outbound"] + sku["fixed_mkt"]
    for ch_code in CHANNEL_ORDER:
        ch = CHANNEL_BY_CODE[ch_code]
        price = sku["prices"][ch_code]
        platform_fee = price * ch["platform_rate"]
        payment_fee = price * ch["payment_rate"]
        variable_mkt_fee = price * ch["marketing_rate"]
        aftersales_fee = price * sku["aftersales_rate"]
        variable_rate = ch["platform_rate"] + ch["payment_rate"] + ch["marketing_rate"] + sku["aftersales_rate"]
        variable_cost = platform_fee + payment_fee + variable_mkt_fee + aftersales_fee
        total_cost = fixed_cost + variable_cost
        unit_gp = price - total_cost
        margin = q6(unit_gp / price)
        redline = CAT_BY_CODE[sku["cat"]]["redline"]
        denominator = Decimal("1") - variable_rate - redline
        redline_price = ceil_cent(fixed_cost / max(denominator, Decimal("0.000001")))
        units = volume_map[ch_code]
        monthly_revenue = price * D(units)
        monthly_gp = unit_gp * D(units)
        monthly_cost = total_cost * D(units)
        elasticity = (sku["elasticity_base"] * ch["elasticity_multiplier"]).quantize(
            Decimal("0.01"), rounding=ROUND_HALF_UP)
        status = margin_status(margin, redline)
        row = dict(
            combo_index=combo_index,
            sku=sku["code"], sku_name=sku["name"], cat=sku["cat"], cat_name=CAT_BY_CODE[sku["cat"]]["name"],
            channel=ch_code, channel_name=ch["name"], price=price, units=units,
            purchase=sku["purchase"], inbound=sku["inbound"], outbound=sku["outbound"], fixed_mkt=sku["fixed_mkt"],
            aftersales_rate=sku["aftersales_rate"], platform_rate=ch["platform_rate"],
            payment_rate=ch["payment_rate"], marketing_rate=ch["marketing_rate"],
            platform_fee=platform_fee, payment_fee=payment_fee, variable_mkt_fee=variable_mkt_fee,
            aftersales_fee=aftersales_fee, fixed_cost=fixed_cost, variable_rate=variable_rate,
            variable_cost=variable_cost, total_cost=total_cost, unit_gp=unit_gp,
            margin=margin, redline=redline, buffer=q6(margin - redline),
            redline_price=redline_price, price_gap=price - redline_price,
            monthly_revenue=monthly_revenue, monthly_gp=monthly_gp, monthly_cost=monthly_cost,
            elasticity=elasticity, status=status, action=ACTION_BY_STATUS[status],
        )
        baseline_rows.append(row)
        combo_index += 1

N_SKU = len(SKU_SEED)
N_CHANNEL = len(CHANNELS)
N_COMBO = len(baseline_rows)
N_SCENARIO = len(SCENARIOS)
N_SCEN_ROWS = N_COMBO * N_SCENARIO
assert N_SKU == 12 and N_CHANNEL == 3 and N_COMBO == 36 and N_SCEN_ROWS == 216

# 价格敏感性行情景。行情景价先按ROUND_HALF_UP保留2位，销量按弹性响应后ROUND_HALF_UP取整。
scenario_rows = []
for base in baseline_rows:
    for sc_name, adjust, purpose in SCENARIOS:
        scen_price = q2(base["price"] * (Decimal("1") + adjust))
        volume_factor = Decimal("1") - base["elasticity"] * adjust
        scen_units_raw = D(base["units"]) * volume_factor
        scen_units = max(1, int(scen_units_raw.quantize(Decimal("1"), rounding=ROUND_HALF_UP)))
        scen_platform = scen_price * base["platform_rate"]
        scen_payment = scen_price * base["payment_rate"]
        scen_variable_mkt = scen_price * base["marketing_rate"]
        scen_aftersales = scen_price * base["aftersales_rate"]
        scen_cost = base["fixed_cost"] + scen_platform + scen_payment + scen_variable_mkt + scen_aftersales
        scen_unit_gp = scen_price - scen_cost
        scen_margin = q6(scen_unit_gp / scen_price)
        scen_revenue = scen_price * D(scen_units)
        scen_gp = scen_unit_gp * D(scen_units)
        scen_cost_amount = scen_cost * D(scen_units)
        scen_status = margin_status(scen_margin, base["redline"])
        scenario_rows.append(dict(
            combo_index=base["combo_index"], scenario=sc_name, purpose=purpose, adjust=adjust,
            sku=base["sku"], sku_name=base["sku_name"], cat=base["cat"], cat_name=base["cat_name"],
            channel=base["channel"], channel_name=base["channel_name"], base_price=base["price"],
            price=scen_price, base_units=base["units"], elasticity=base["elasticity"], units=scen_units,
            fixed_cost=base["fixed_cost"], variable_rate=base["variable_rate"],
            platform_rate=base["platform_rate"], payment_rate=base["payment_rate"],
            marketing_rate=base["marketing_rate"], aftersales_rate=base["aftersales_rate"],
            platform_fee=scen_platform, payment_fee=scen_payment, variable_mkt_fee=scen_variable_mkt,
            aftersales_fee=scen_aftersales, total_cost=scen_cost, unit_gp=scen_unit_gp,
            margin=scen_margin, redline=base["redline"], status=scen_status,
            revenue=scen_revenue, gp=scen_gp, cost_amount=scen_cost_amount,
            profit_delta=scen_gp - base["monthly_gp"], margin_delta=q6(scen_margin - base["margin"]),
            is_base=(adjust == 0),
        ))
assert len(scenario_rows) == N_SCEN_ROWS
assert sum(1 for r in scenario_rows if r["is_base"]) == N_COMBO


def aggregate_rows(rows, key=None):
    groups = {}
    for r in rows:
        k = key(r) if key else "ALL"
        if k not in groups:
            groups[k] = dict(rows=0, units=0, revenue=Decimal("0"), gp=Decimal("0"), cost=Decimal("0"),
                             status=blank_status_counter())
        g = groups[k]
        g["rows"] += 1
        g["units"] += r["units"]
        g["revenue"] += r.get("monthly_revenue", r.get("revenue", Decimal("0")))
        g["gp"] += r.get("monthly_gp", r.get("gp", Decimal("0")))
        unit_cost_amount = r.get("monthly_cost", r.get("cost_amount", Decimal("0")))
        g["cost"] += unit_cost_amount
        g["status"][r["status"]] += 1
    for g in groups.values():
        g["margin"] = q6(g["gp"] / g["revenue"]) if g["revenue"] else Decimal("0")
    return groups


channel_agg = aggregate_rows(baseline_rows, lambda r: r["channel"])
cat_agg = aggregate_rows(baseline_rows, lambda r: r["cat"])
company_agg = aggregate_rows(baseline_rows)["ALL"]
scenario_agg = aggregate_rows(scenario_rows, lambda r: r["scenario"])
baseline_status_counts = Counter(r["status"] for r in baseline_rows)
for s in STATUS_ORDER:
    baseline_status_counts.setdefault(s, 0)

TOTAL_UNITS = company_agg["units"]
TOTAL_REVENUE = company_agg["revenue"]
TOTAL_GP = company_agg["gp"]
TOTAL_COST = company_agg["cost"]
WEIGHTED_MARGIN = q6(TOTAL_GP / TOTAL_REVENUE)

component_amounts = {
    "purchase": sum(r["purchase"] * D(r["units"]) for r in baseline_rows),
    "inbound": sum(r["inbound"] * D(r["units"]) for r in baseline_rows),
    "outbound": sum(r["outbound"] * D(r["units"]) for r in baseline_rows),
    "fixed_mkt": sum(r["fixed_mkt"] * D(r["units"]) for r in baseline_rows),
    "platform": sum(r["platform_fee"] * D(r["units"]) for r in baseline_rows),
    "payment": sum(r["payment_fee"] * D(r["units"]) for r in baseline_rows),
    "variable_mkt": sum(r["variable_mkt_fee"] * D(r["units"]) for r in baseline_rows),
    "aftersales": sum(r["aftersales_fee"] * D(r["units"]) for r in baseline_rows),
}
COMPONENT_SUM = sum(component_amounts.values())
assert COMPONENT_SUM == TOTAL_COST
assert TOTAL_REVENUE - TOTAL_COST == TOTAL_GP

# 关键结论对象
min_margin_row = min(baseline_rows, key=lambda r: r["margin"])
max_margin_row = max(baseline_rows, key=lambda r: r["margin"])
worst_scenario = min(SCENARIOS, key=lambda s: s[1])
best_profit_scenario = max(scenario_agg, key=lambda k: scenario_agg[k]["gp"])
best_revenue_scenario = max(scenario_agg, key=lambda k: scenario_agg[k]["revenue"])
base_scenario_name = "S0基准价"
profit_best_delta = scenario_agg[best_profit_scenario]["gp"] - scenario_agg[base_scenario_name]["gp"]
revenue_best_delta = scenario_agg[best_revenue_scenario]["revenue"] - scenario_agg[base_scenario_name]["revenue"]
red_break_rows = [r for r in baseline_rows if r["status"] == "红线突破"]
line_rows = [r for r in baseline_rows if r["status"] == "贴线预警"]
buffer_rows = [r for r in baseline_rows if r["status"] == "缓冲预警"]
assert len(red_break_rows) == 1 and red_break_rows[0]["sku"] == "BB-FD002"
assert len(line_rows) == 1 and line_rows[0]["sku"] == "BB-TY001"
assert len(buffer_rows) == 1 and buffer_rows[0]["sku"] == "BB-WC001"

# 计数与金额闭合断言
assert sum(v["rows"] for v in channel_agg.values()) == N_COMBO
assert sum(v["rows"] for v in cat_agg.values()) == N_COMBO
assert sum(v["units"] for v in channel_agg.values()) == TOTAL_UNITS
assert sum(v["units"] for v in cat_agg.values()) == TOTAL_UNITS
assert sum(v["revenue"] for v in channel_agg.values()) == TOTAL_REVENUE
assert sum(v["revenue"] for v in cat_agg.values()) == TOTAL_REVENUE
assert sum(v["gp"] for v in channel_agg.values()) == TOTAL_GP
assert sum(v["gp"] for v in cat_agg.values()) == TOTAL_GP
assert sum(v["rows"] for v in scenario_agg.values()) == N_SCEN_ROWS
assert scenario_agg[base_scenario_name]["gp"] == TOTAL_GP
assert scenario_agg[base_scenario_name]["revenue"] == TOTAL_REVENUE
assert scenario_agg[base_scenario_name]["units"] == TOTAL_UNITS

print("baseline:", N_COMBO, "combos | units", TOTAL_UNITS,
      "| revenue", TOTAL_REVENUE, "| gp", TOTAL_GP, "| margin", WEIGHTED_MARGIN)
print("status:", dict(baseline_status_counts))
print("scenario summary:", {k: (v["units"], v["revenue"], v["gp"], v["margin"]) for k, v in scenario_agg.items()})

# ============================================================
# 四、附件01 商品目标毛利测算任务书
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "测算任务总览"
task_rows = [
    ["测算批次", f"{BASE_MONTH}月度价格评审", "测算期间", f"{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}（{PERIOD_DAYS}天）"],
    ["测算主体", f"{ENTITY}（{LEGAL_ENTITY}）", "测算对象", f"{N_SKU}个核心SKU × {N_CHANNEL}个销售渠道 = {N_COMBO}个价量组合"],
    ["任务目标", "拆分单位成本结构、测算目标毛利率、执行价格敏感性分析、输出毛利红线预警", "数据截止", REPORT_DATE.isoformat()],
    ["渠道范围", "天猫旗舰店、京东自营店、抖音商城店", "口径边界", "仅测算商品贡献毛利，不测算净利润、仓储租金或总部费用"],
    ["销量口径", "2026年4月月度预测销量，按SKU总量与渠道权重分摊", "价格口径", "含税零售价，平台券前成交价，单位为元"],
    ["交付要求", "形成可复算Excel底稿，公式化展示成本、毛利、敏感性、预警与勾稽", "精度口径", "金额内部保留完整精度、报表显示2位；比例保留6位小数"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={4: DATE_FMT}, widths=[14, 52, 14, 58],
            title=f"{ENTITY} · 附件01 商品目标毛利测算任务书",
            notes=["口径：本附件只定义测算任务、范围与输出要求；SKU成本输入见附件02，渠道价量输入见附件03，费率规则见附件04，敏感性与红线规则见附件05。"])
ws2 = wb.create_sheet("SKU范围清单")
sku_rows = []
for s in SKU_SEED:
    sku_rows.append([s["code"], s["name"], s["cat"], CAT_BY_CODE[s["cat"]]["name"], s["total_volume"],
                     "天猫/京东/抖音三渠道", "纳入本期测算"])
write_table(ws2, 1, ["SKU编码", "商品名称", "品类编码", "品类", "月度总预测销量", "渠道覆盖", "测算状态"],
            sku_rows, fmts={5: INT_FMT}, widths=[12, 28, 10, 12, 14, 24, 14],
            title=f"{ENTITY} · 附件01 测算SKU范围清单（{N_SKU}个）",
            notes=["口径：月度总预测销量为商品中心下达的SKU总量，渠道分摊明细见附件03。"])
ws3 = wb.create_sheet("输出口径")
out_rows = [
    ["成本结构拆分", "采购成本、入库物流、出库履约、固定营销分摊、平台扣点、支付手续费、变动营销分摊、售后准备金"],
    ["目标毛利测算", "单位目标毛利额=基准成交价-单位总成本；目标毛利率=单位目标毛利额÷基准成交价"],
    ["价格敏感性", "六档情景：-8%、-5%、-2%、0%、+2%、+5%；销量按价格弹性响应"],
    ["毛利红线预警", "毛利率低于品类红线判红线突破；贴线与缓冲边界按附件05执行"],
    ["勾稽闭合", "SKU、渠道、品类、公司、情景五层计数与金额必须闭合，差异为0"],
]
write_table(ws3, 1, ["输出模块", "必须包含的内容"], out_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件01 目标毛利测算输出口径")
wb.save(os.path.join(ATT, "附件01_商品目标毛利测算任务书.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 SKU成本结构明细台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU成本明细"
cost_rows = []
for s in SKU_SEED:
    cost_rows.append([s["code"], s["name"], s["cat"], CAT_BY_CODE[s["cat"]]["name"],
                      s["purchase"], s["inbound"], s["outbound"], s["fixed_mkt"], s["aftersales_rate"],
                      "采购合同/物流结算/营销预算/售后准备模型", "2026-04有效"])
write_table(ws, 1, ["SKU编码", "商品名称", "品类编码", "品类", "采购成本元/件", "入库物流元/件",
                    "出库履约元/件", "固定营销分摊元/件", "售后准备率", "成本证据", "生效状态"],
            cost_rows, fmts={5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: PCT4_FMT},
            widths=[12, 28, 10, 12, 14, 14, 14, 16, 12, 40, 14],
            title=f"{ENTITY} · 附件02 SKU成本结构明细台账（{N_SKU}个SKU）",
            notes=["口径：固定营销分摊为月度营销预算按预计销量预分摊后的单位金额；售后准备率按成交价计提；平台扣点、支付手续费和变动营销分摊率不在本表，见附件04。"])
ws2 = wb.create_sheet("成本字段口径")
field_rows = [
    ["采购成本", "供应商含税采购价折算到最小销售单位，含商品本身与必要包装"],
    ["入库物流", "供应商到仓、仓内收货与上架分摊到单位商品的成本"],
    ["出库履约", "拣货、打包、快递与逆向物流基础成本，按单位商品计"],
    ["固定营销分摊", "品牌月度固定营销预算按SKU预计销量预分摊，单位为元/件"],
    ["售后准备率", "退换货、破损补发与客服补偿准备，按成交价的比率计提"],
    ["单位成本精度", "费率型成本在测算底稿中保留完整精度，展示到4位小数；报表金额显示2位"],
]
write_table(ws2, 1, ["字段", "口径说明"], field_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件02 成本字段口径")
ws3 = wb.create_sheet("成本证据矩阵")
evidence_rows = [
    ["采购成本", "采购中心", "采购合同与3月结算单", "按SKU逐笔核对", "异常涨价需采购经理复核"],
    ["入库物流", "供应链中心", "干线运输结算与仓内作业单", "按重量/件数分摊", "缺失按同品类均值暂估"],
    ["出库履约", "履约中心", "快递价卡与仓配操作费表", "按包裹复杂度修正", "大件另走专项价卡"],
    ["固定营销分摊", "品牌市场部", "4月营销预算与投放排期", "按SKU销量权重分摊", "预算调整须版本留痕"],
    ["售后准备率", "客服与质量部", "近12周退换货与补发数据", "按SKU风险等级校准", "质量事故单独计提"],
]
write_table(ws3, 1, ["成本项", "责任部门", "证据来源", "分摊/核对方式", "异常处理"], evidence_rows,
            widths=[18, 16, 36, 28, 38], title=f"{ENTITY} · 附件02 成本证据矩阵")
wb.save(os.path.join(ATT, "附件02_SKU成本结构明细台账.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 渠道价格与销量预测台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道价量明细"
price_rows = []
for r in baseline_rows:
    price_rows.append([r["sku"], r["sku_name"], r["cat"], r["cat_name"], r["channel"], r["channel_name"],
                       r["price"], r["units"], r["elasticity"], PERIOD_START, "2026M03-V2", "商品中心预测口径"])
write_table(ws, 1, ["SKU编码", "商品名称", "品类编码", "品类", "渠道编码", "渠道名称",
                    "基准成交价元", "月度预测销量", "价格弹性系数", "价格生效日期", "预测版本", "数据来源"],
            price_rows, fmts={7: NUM2_FMT, 8: INT_FMT, 9: "0.00", 10: DATE_FMT},
            widths=[12, 28, 10, 12, 10, 14, 14, 13, 13, 13, 13, 20],
            title=f"{ENTITY} · 附件03 渠道价格与销量预测台账（{N_COMBO}个组合）",
            notes=["口径：基准成交价为2026-04计划执行的券前含税零售价；价格弹性系数为正数，表示价格每变动1%时销量反向变动的百分比弹性。"])
ws2 = wb.create_sheet("字段口径")
pv_rows = [
    ["基准成交价", "2026-04计划执行的含税零售价，单位元/件，不含平台券或商家券扣减"],
    ["月度预测销量", "商品中心2026M03-V2版本预测，按SKU总销量与渠道权重分摊到渠道"],
    ["价格弹性系数", "正数口径；销量变动率=-弹性系数×价格变动率；系数已含渠道修正"],
    ["价格生效日期", "本批次价格生效起点，2026-04-01；所有价格均在同一测算期内有效"],
    ["预测版本", "销量预测冻结版本；后续版本变更不得回溯修改本测算底稿"],
]
write_table(ws2, 1, ["字段", "口径说明"], pv_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件03 价量字段口径")
ws3 = wb.create_sheet("销量分摊校验")
vol_rows = []
for s in SKU_SEED:
    vm = allocate_volumes(s["total_volume"])
    vol_rows.append([s["code"], s["name"], s["total_volume"], vm["TMALL"], vm["JD"], vm["DYIN"],
                     vm["TMALL"] + vm["JD"] + vm["DYIN"], vm["TMALL"] + vm["JD"] + vm["DYIN"] - s["total_volume"]])
write_table(ws3, 1, ["SKU编码", "商品名称", "SKU总预测销量", "天猫销量", "京东销量", "抖音销量", "渠道合计", "分摊差异"],
            vol_rows, fmts={3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT},
            widths=[12, 28, 14, 11, 11, 11, 11, 11], bold_last=False,
            title=f"{ENTITY} · 附件03 SKU销量渠道分摊校验",
            notes=["口径：渠道销量采用最大余数法分摊，分摊差异必须为0。"])
wb.save(os.path.join(ATT, "附件03_渠道价格与销量预测台账.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 平台扣点与营销分摊规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道费率规则"
rate_rows = []
for c in CHANNELS:
    rate_rows.append([c[0], c[1], c[2], c[3], c[4],
                      c[2] + c[3] + c[4], "按成交价计提", "2026-04适用"])
write_table(ws, 1, ["渠道编码", "渠道名称", "平台扣点率", "支付手续费率", "变动营销分摊率", "费率小计(不含售后)", "计提基数", "生效状态"],
            rate_rows, fmts={3: PCT4_FMT, 4: PCT4_FMT, 5: PCT4_FMT, 6: PCT4_FMT},
            widths=[10, 14, 12, 13, 15, 18, 18, 14],
            title=f"{ENTITY} · 附件04 平台扣点与营销分摊规则",
            notes=["口径：平台扣点、支付手续费、变动营销分摊均按基准成交价或情景成交价计提；售后准备率按SKU见附件02。"])
ws2 = wb.create_sheet("营销分摊规则")
mk_rows = [
    ["固定营销分摊", "品牌月度固定营销预算按SKU预计销量预分摊为单位金额，已在附件02按元/件给出"],
    ["变动营销分摊", "渠道效果广告、达人佣金与内容投放按成交价比例计提，费率按渠道区分"],
    ["营销费用边界", "只计入可直接归属商品销售的营销成本，不计入品牌公关、总部市场部和门店租金"],
    ["预算调整", "测算期内预算版本冻结；如预算调整，应另起版本重算，不得在底稿内直接覆盖"],
]
write_table(ws2, 1, ["规则项", "规则说明"], mk_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件04 营销分摊规则")
ws3 = wb.create_sheet("费率适用边界")
bd_rows = [
    ["平台扣点", "按成交金额比例计提，不按销量固定计费；退货冲正不在本批次扣减"],
    ["支付手续费", "按成交金额比例计提，含支付通道服务费"],
    ["售后准备", "按SKU售后准备率×成交价计提，用于退换货、补发与客服补偿"],
    ["价格情景", "所有费率随情景成交价同步变动；固定成本项不随价格变化"],
    ["除零保护", "任何价格或分母接近0时使用MAX(分母,0.000001)守卫；本题输入价格均大于0"],
]
write_table(ws3, 1, ["边界项", "适用说明"], bd_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件04 费率适用边界")
wb.save(os.path.join(ATT, "附件04_平台扣点与营销分摊规则.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 价格敏感性与毛利红线规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "品类毛利红线"
red_rows = []
for code, name, redline in CATEGORIES:
    red_rows.append([code, name, redline, redline + BUFFER_BAND,
                     "毛利率低于红线判红线突破；恰贴红线判贴线预警；红线+2个百分点内判缓冲预警"])
write_table(ws, 1, ["品类编码", "品类", "毛利红线", "缓冲预警边界", "判定说明"], red_rows,
            fmts={3: PCT6_FMT, 4: PCT6_FMT}, widths=[10, 12, 12, 14, 78],
            title=f"{ENTITY} · 附件05 品类毛利红线与缓冲带",
            notes=["口径：毛利红线为最低可接受目标毛利率；缓冲带固定为2个百分点；比例计算保留6位小数。"])
ws2 = wb.create_sheet("价格情景矩阵")
sc_rows = []
for name, adj, purpose in SCENARIOS:
    direction = "降价" if adj < 0 else ("提价" if adj > 0 else "基准")
    sc_rows.append([name, adj, direction, purpose,
                    "情景价=基准价×(1+调整幅度)，ROUND_HALF_UP保留2位；销量=基准销量×(1-弹性系数×调整幅度)取整"])
write_table(ws2, 1, ["情景", "价格调整幅度", "方向", "测试目的", "计算规则"], sc_rows,
            fmts={2: PCT2_FMT}, widths=[12, 13, 10, 28, 92],
            title=f"{ENTITY} · 附件05 价格敏感性情景矩阵（{N_SCENARIO}档）",
            notes=["口径：价格弹性系数为正数；降价时销量上升，提价时销量下降；销量取整后最小为1件。"])
ws3 = wb.create_sheet("预警判定规则")
warn_rows = [
    ["红线突破", "目标毛利率 < 品类毛利红线-0.000001", "禁止按当前价格投放，须提价或降本后复核"],
    ["贴线预警", "ABS(目标毛利率-品类毛利红线)≤0.000001", "冻结降价，复核采购成本、物流费用与平台费率"],
    ["缓冲预警", "目标毛利率 ≤ 品类毛利红线+2个百分点+0.000001，且高于贴线区间", "限制促销深度，超过2%的价格下调须审批"],
    ["正常", "目标毛利率高于缓冲预警边界", "按季度监控，可执行常规价格测试"],
    ["红线价格", "红线价=固定成本小计÷(1-综合费率-品类毛利红线)，向上到0.01元", "当前价低于红线价时必须补足价差"],
    ["容差", "比例保留6位小数；贴线容差0.000001；金额勾稽差异必须为0", "不得用四舍五入以外的舍入规则替代"],
]
write_table(ws3, 1, ["判定/规则", "阈值或公式", "处理要求"], warn_rows,
            widths=[16, 68, 56], title=f"{ENTITY} · 附件05 毛利红线预警判定规则")
wb.save(os.path.join(ATT, "附件05_价格敏感性与毛利红线规范.xlsx"))
print("att05 done")

# ============================================================
# 九、交付物：成本结构拆分、目标毛利测算、品类渠道汇总
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "测算结论总览"
ws_cost = wb.create_sheet("成本结构拆分")
ws_margin = wb.create_sheet("目标毛利测算")
ws_group = wb.create_sheet("品类渠道毛利汇总")
ws_sens = wb.create_sheet("价格敏感性分析")
ws_warn = wb.create_sheet("毛利红线预警")
ws_close = wb.create_sheet("勾稽闭合校验")
ws_rep = wb.create_sheet("测算报告与建议")

COST = "'成本结构拆分'"
MARGIN_SHEET = "'目标毛利测算'"
GROUP_SHEET = "'品类渠道毛利汇总'"
SENS_SHEET = "'价格敏感性分析'"
WARN_SHEET = "'毛利红线预警'"
CLOSE_SHEET = "'勾稽闭合校验'"

COST_FIRST = 4
COST_LAST = COST_FIRST + N_COMBO - 1       # 4..39
COST_TOTAL = COST_LAST + 1                 # 40
M_FIRST = 4
M_LAST = M_FIRST + N_COMBO - 1             # 4..39
M_TOTAL = M_LAST + 1                       # 40
CAT_FIRST = 4
CAT_LAST = CAT_FIRST + len(CATEGORIES) - 1 # 4..9
CAT_TOTAL = CAT_LAST + 1                   # 10
CH_FIRST = 14
CH_LAST = CH_FIRST + len(CHANNELS) - 1     # 14..16
CH_TOTAL = CH_LAST + 1                     # 17
SC_SUM_FIRST = 4
SC_SUM_LAST = SC_SUM_FIRST + N_SCENARIO - 1 # 4..9
SC_DETAIL_FIRST = 14
SC_DETAIL_LAST = SC_DETAIL_FIRST + N_SCEN_ROWS - 1 # 14..229
W_FIRST = 4
W_LAST = W_FIRST + N_COMBO - 1             # 4..39
CLOSE_FIRST = 4

# ---- Sheet2 成本结构拆分 ----
cost_headers = ["SKU编码", "商品名称", "品类编码", "品类", "渠道编码", "渠道名称", "基准成交价",
                "采购成本", "入库物流成本", "出库履约成本", "固定营销分摊", "平台扣点",
                "支付手续费", "变动营销分摊", "售后准备金", "单位总成本", "固定成本小计",
                "费率成本小计", "成本占成交价", "采购成本占比", "物流成本占比", "平台费用占比",
                "营销分摊占比", "月度预测销量", "采购成本额", "物流成本额", "平台费用额",
                "营销分摊额", "售后准备金额", "总成本额", "销售收入额", "目标毛利额"]
for c, h in enumerate(cost_headers, 1):
    put(ws_cost, 3, c, h, bold=True, fill=HDR_FILL)
ws_cost.cell(row=1, column=1,
             value=f"{ENTITY} · SKU×渠道成本结构拆分（{N_COMBO}个组合）").font = TITLE_FONT
ws_cost.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cost_headers))
for ri, r in enumerate(baseline_rows, COST_FIRST):
    price = r["price"]
    vals = [
        r["sku"], r["sku_name"], r["cat"], r["cat_name"], r["channel"], r["channel_name"], price,
        r["purchase"], r["inbound"], r["outbound"], r["fixed_mkt"],
        (f"=G{ri}*{r['platform_rate']}", r["platform_fee"]),
        (f"=G{ri}*{r['payment_rate']}", r["payment_fee"]),
        (f"=G{ri}*{r['marketing_rate']}", r["variable_mkt_fee"]),
        (f"=G{ri}*{r['aftersales_rate']}", r["aftersales_fee"]),
        (f"=Q{ri}+R{ri}", r["total_cost"]),
        (f"=SUM(H{ri}:K{ri})", r["fixed_cost"]),
        (f"=SUM(L{ri}:O{ri})", r["variable_cost"]),
        (f"=ROUND(P{ri}/MAX(G{ri},0.000001),6)", q6(r["total_cost"] / price)),
        (f"=ROUND(H{ri}/MAX(G{ri},0.000001),6)", q6(r["purchase"] / price)),
        (f"=ROUND((I{ri}+J{ri})/MAX(G{ri},0.000001),6)", q6((r["inbound"] + r["outbound"]) / price)),
        (f"=ROUND((L{ri}+M{ri})/MAX(G{ri},0.000001),6)", q6((r["platform_fee"] + r["payment_fee"]) / price)),
        (f"=ROUND((K{ri}+N{ri})/MAX(G{ri},0.000001),6)", q6((r["fixed_mkt"] + r["variable_mkt_fee"]) / price)),
        r["units"],
        (f"=H{ri}*X{ri}", r["purchase"] * D(r["units"])),
        (f"=(I{ri}+J{ri})*X{ri}", (r["inbound"] + r["outbound"]) * D(r["units"])),
        (f"=(L{ri}+M{ri})*X{ri}", (r["platform_fee"] + r["payment_fee"]) * D(r["units"])),
        (f"=(K{ri}+N{ri})*X{ri}", (r["fixed_mkt"] + r["variable_mkt_fee"]) * D(r["units"])),
        (f"=O{ri}*X{ri}", r["aftersales_fee"] * D(r["units"])),
        (f"=P{ri}*X{ri}", r["monthly_cost"]),
        (f"=G{ri}*X{ri}", r["monthly_revenue"]),
        (f"=(G{ri}-P{ri})*X{ri}", r["monthly_gp"]),
    ]
    fmts = {7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT, 11: NUM2_FMT,
            12: NUM4_FMT, 13: NUM4_FMT, 14: NUM4_FMT, 15: NUM4_FMT, 16: NUM4_FMT,
            17: NUM4_FMT, 18: NUM4_FMT, 19: PCT6_FMT, 20: PCT6_FMT, 21: PCT6_FMT,
            22: PCT6_FMT, 23: PCT6_FMT, 24: INT_FMT, 25: NUM2_FMT, 26: NUM2_FMT,
            27: NUM2_FMT, 28: NUM2_FMT, 29: NUM2_FMT, 30: NUM2_FMT, 31: NUM2_FMT, 32: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_cost, ri, col, val, fmt=fmts.get(col))

# 合计行。成本金额按未舍入明细逐层加总，显示为2位。
component_total_cache = {
    24: TOTAL_UNITS,
    25: component_amounts["purchase"],
    26: component_amounts["inbound"] + component_amounts["outbound"],
    27: component_amounts["platform"] + component_amounts["payment"],
    28: component_amounts["fixed_mkt"] + component_amounts["variable_mkt"],
    29: component_amounts["aftersales"],
    30: TOTAL_COST,
    31: TOTAL_REVENUE,
    32: TOTAL_GP,
}
put(ws_cost, COST_TOTAL, 1, "合计", bold=True)
for col in range(24, 33):
    letter = get_column_letter(col)
    put(ws_cost, COST_TOTAL, col,
        (f"=SUM({letter}{COST_FIRST}:{letter}{COST_LAST})", component_total_cache[col]),
        fmt=INT_FMT if col == 24 else NUM2_FMT, bold=True)
put(ws_cost, COST_TOTAL, 16, (f"=ROUND(AD{COST_TOTAL}/MAX(AE{COST_TOTAL},0.000001),6)",
                              q6(TOTAL_COST / TOTAL_REVENUE)), fmt=PCT6_FMT, bold=True)
put(ws_cost, COST_TOTAL, 19, (f"=ROUND(AD{COST_TOTAL}/MAX(AE{COST_TOTAL},0.000001),6)",
                              q6(TOTAL_COST / TOTAL_REVENUE)), fmt=PCT6_FMT, bold=True)
autowidth(ws_cost, [11, 25, 9, 11, 9, 13, 12, 11, 12, 12, 13, 11, 11, 13, 11, 12,
                    12, 12, 12, 12, 12, 12, 12, 12, 13, 13, 13, 13, 13, 13, 14, 14])
wrap_all(ws_cost)
print("cost sheet done")

# ---- Sheet3 目标毛利测算 ----
margin_headers = ["SKU编码", "商品名称", "品类", "渠道", "基准成交价", "固定成本小计", "综合费率",
                  "单位总成本", "单位目标毛利额", "目标毛利率", "毛利红线", "红线缓冲",
                  "红线价格", "当前价高出红线价", "月度预测销量", "月度销售收入", "月度目标毛利额",
                  "毛利额占比", "预警状态"]
for c, h in enumerate(margin_headers, 1):
    put(ws_margin, 3, c, h, bold=True, fill=HDR_FILL)
ws_margin.cell(row=1, column=1,
               value=f"{ENTITY} · 商品目标毛利测算（{N_COMBO}个SKU×渠道组合）").font = TITLE_FONT
ws_margin.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(margin_headers))
for ri, r in enumerate(baseline_rows, M_FIRST):
    cost_ri = COST_FIRST + r["combo_index"]
    variable_formula = f"={r['platform_rate']}+{r['payment_rate']}+{r['marketing_rate']}+{r['aftersales_rate']}"
    status_formula = (f"=IF(J{ri}<K{ri}-0.000001,\"红线突破\",IF(ABS(J{ri}-K{ri})<=0.000001,"
                      f"\"贴线预警\",IF(J{ri}<=K{ri}+0.020001,\"缓冲预警\",\"正常\")))")
    vals = [
        r["sku"], r["sku_name"], r["cat_name"], r["channel_name"], r["price"],
        (f"={COST}!Q{cost_ri}", r["fixed_cost"]),
        (variable_formula, r["variable_rate"]),
        (f"=F{ri}+E{ri}*G{ri}", r["total_cost"]),
        (f"=E{ri}-H{ri}", r["unit_gp"]),
        (f"=ROUND(I{ri}/MAX(E{ri},0.000001),6)", r["margin"]),
        r["redline"],
        (f"=ROUND(J{ri}-K{ri},6)", r["buffer"]),
        (f"=CEILING(F{ri}/MAX(1-G{ri}-K{ri},0.000001),0.01)", r["redline_price"]),
        (f"=ROUND(E{ri}-M{ri},2)", r["price_gap"]),
        r["units"],
        (f"=E{ri}*O{ri}", r["monthly_revenue"]),
        (f"=I{ri}*O{ri}", r["monthly_gp"]),
        (f"=IF(SUM($Q${M_FIRST}:$Q${M_LAST})>0,ROUND(Q{ri}/SUM($Q${M_FIRST}:$Q${M_LAST}),6),0)",
         q6(r["monthly_gp"] / TOTAL_GP)),
        (status_formula, r["status"]),
    ]
    fmts = {5: NUM2_FMT, 6: NUM4_FMT, 7: PCT6_FMT, 8: NUM4_FMT, 9: NUM4_FMT,
            10: PCT6_FMT, 11: PCT6_FMT, 12: PCT6_FMT, 13: NUM2_FMT, 14: NUM2_FMT,
            15: INT_FMT, 16: NUM2_FMT, 17: NUM2_FMT, 18: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_margin, ri, col, val, fmt=fmts.get(col))
put(ws_margin, M_TOTAL, 1, "合计", bold=True)
put(ws_margin, M_TOTAL, 10, (f"=ROUND(Q{M_TOTAL}/MAX(P{M_TOTAL},0.000001),6)", WEIGHTED_MARGIN), fmt=PCT6_FMT, bold=True)
put(ws_margin, M_TOTAL, 15, (f"=SUM(O{M_FIRST}:O{M_LAST})", TOTAL_UNITS), fmt=INT_FMT, bold=True)
put(ws_margin, M_TOTAL, 16, (f"=SUM(P{M_FIRST}:P{M_LAST})", TOTAL_REVENUE), fmt=NUM2_FMT, bold=True)
put(ws_margin, M_TOTAL, 17, (f"=SUM(Q{M_FIRST}:Q{M_LAST})", TOTAL_GP), fmt=NUM2_FMT, bold=True)
put(ws_margin, M_TOTAL, 18, (f"=ROUND(Q{M_TOTAL}/SUM($Q${M_FIRST}:$Q${M_LAST}),6)", Decimal("1")), fmt=PCT6_FMT, bold=True)
autowidth(ws_margin, [11, 25, 11, 13, 12, 12, 11, 12, 14, 12, 11, 11, 11, 15, 12, 14, 14, 12, 12])
wrap_all(ws_margin)
print("margin sheet done")

# ---- Sheet4 品类渠道毛利汇总 ----
ws_group.cell(row=1, column=1,
              value=f"{ENTITY} · 品类与渠道目标毛利汇总").font = TITLE_FONT
ws_group.merge_cells(start_row=1, start_column=1, end_row=1, end_column=11)
group_headers = ["编码", "名称", "组合数", "月度销量", "销售收入", "目标毛利额", "加权毛利率",
                 "红线突破", "贴线预警", "缓冲预警", "正常"]
for c, h in enumerate(group_headers, 1):
    put(ws_group, 3, c, h, bold=True, fill=HDR_FILL)
for ri, cat_code in enumerate(CAT_ORDER, CAT_FIRST):
    cat_name = CAT_BY_CODE[cat_code]["name"]
    a = cat_agg[cat_code]
    vals = [
        cat_code, cat_name,
        (f"=COUNTIFS({MARGIN_SHEET}!$C${M_FIRST}:$C${M_LAST},\"{cat_name}\")", a["rows"]),
        (f"=SUMIFS({MARGIN_SHEET}!$O${M_FIRST}:$O${M_LAST},{MARGIN_SHEET}!$C${M_FIRST}:$C${M_LAST},\"{cat_name}\")", a["units"]),
        (f"=SUMIFS({MARGIN_SHEET}!$P${M_FIRST}:$P${M_LAST},{MARGIN_SHEET}!$C${M_FIRST}:$C${M_LAST},\"{cat_name}\")", a["revenue"]),
        (f"=SUMIFS({MARGIN_SHEET}!$Q${M_FIRST}:$Q${M_LAST},{MARGIN_SHEET}!$C${M_FIRST}:$C${M_LAST},\"{cat_name}\")", a["gp"]),
        (f"=ROUND(F{ri}/MAX(E{ri},0.000001),6)", a["margin"]),
        (f"=COUNTIFS({MARGIN_SHEET}!$C${M_FIRST}:$C${M_LAST},\"{cat_name}\",{MARGIN_SHEET}!$S${M_FIRST}:$S${M_LAST},\"红线突破\")", a["status"]["红线突破"]),
        (f"=COUNTIFS({MARGIN_SHEET}!$C${M_FIRST}:$C${M_LAST},\"{cat_name}\",{MARGIN_SHEET}!$S${M_FIRST}:$S${M_LAST},\"贴线预警\")", a["status"]["贴线预警"]),
        (f"=COUNTIFS({MARGIN_SHEET}!$C${M_FIRST}:$C${M_LAST},\"{cat_name}\",{MARGIN_SHEET}!$S${M_FIRST}:$S${M_LAST},\"缓冲预警\")", a["status"]["缓冲预警"]),
        (f"=COUNTIFS({MARGIN_SHEET}!$C${M_FIRST}:$C${M_LAST},\"{cat_name}\",{MARGIN_SHEET}!$S${M_FIRST}:$S${M_LAST},\"正常\")", a["status"]["正常"]),
    ]
    fmts = {3: INT_FMT, 4: INT_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: PCT6_FMT,
            8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_group, ri, col, val, fmt=fmts.get(col))
put(ws_group, CAT_TOTAL, 1, "合计", bold=True)
put(ws_group, CAT_TOTAL, 3, (f"=SUM(C{CAT_FIRST}:C{CAT_LAST})", N_COMBO), fmt=INT_FMT, bold=True)
put(ws_group, CAT_TOTAL, 4, (f"=SUM(D{CAT_FIRST}:D{CAT_LAST})", TOTAL_UNITS), fmt=INT_FMT, bold=True)
put(ws_group, CAT_TOTAL, 5, (f"=SUM(E{CAT_FIRST}:E{CAT_LAST})", TOTAL_REVENUE), fmt=NUM2_FMT, bold=True)
put(ws_group, CAT_TOTAL, 6, (f"=SUM(F{CAT_FIRST}:F{CAT_LAST})", TOTAL_GP), fmt=NUM2_FMT, bold=True)
put(ws_group, CAT_TOTAL, 7, (f"=ROUND(F{CAT_TOTAL}/MAX(E{CAT_TOTAL},0.000001),6)", WEIGHTED_MARGIN), fmt=PCT6_FMT, bold=True)
for col, status in zip(range(8, 12), STATUS_ORDER):
    put(ws_group, CAT_TOTAL, col, (f"=SUM({get_column_letter(col)}{CAT_FIRST}:{get_column_letter(col)}{CAT_LAST})",
                                   baseline_status_counts[status]), fmt=INT_FMT, bold=True)
for c, h in enumerate(group_headers, 1):
    put(ws_group, 13, c, h, bold=True, fill=HDR_FILL)
for ri, ch_code in enumerate(CHANNEL_ORDER, CH_FIRST):
    ch_name = CHANNEL_BY_CODE[ch_code]["name"]
    a = channel_agg[ch_code]
    vals = [
        ch_code, ch_name,
        (f"=COUNTIFS({MARGIN_SHEET}!$D${M_FIRST}:$D${M_LAST},\"{ch_name}\")", a["rows"]),
        (f"=SUMIFS({MARGIN_SHEET}!$O${M_FIRST}:$O${M_LAST},{MARGIN_SHEET}!$D${M_FIRST}:$D${M_LAST},\"{ch_name}\")", a["units"]),
        (f"=SUMIFS({MARGIN_SHEET}!$P${M_FIRST}:$P${M_LAST},{MARGIN_SHEET}!$D${M_FIRST}:$D${M_LAST},\"{ch_name}\")", a["revenue"]),
        (f"=SUMIFS({MARGIN_SHEET}!$Q${M_FIRST}:$Q${M_LAST},{MARGIN_SHEET}!$D${M_FIRST}:$D${M_LAST},\"{ch_name}\")", a["gp"]),
        (f"=ROUND(F{ri}/MAX(E{ri},0.000001),6)", a["margin"]),
        (f"=COUNTIFS({MARGIN_SHEET}!$D${M_FIRST}:$D${M_LAST},\"{ch_name}\",{MARGIN_SHEET}!$S${M_FIRST}:$S${M_LAST},\"红线突破\")", a["status"]["红线突破"]),
        (f"=COUNTIFS({MARGIN_SHEET}!$D${M_FIRST}:$D${M_LAST},\"{ch_name}\",{MARGIN_SHEET}!$S${M_FIRST}:$S${M_LAST},\"贴线预警\")", a["status"]["贴线预警"]),
        (f"=COUNTIFS({MARGIN_SHEET}!$D${M_FIRST}:$D${M_LAST},\"{ch_name}\",{MARGIN_SHEET}!$S${M_FIRST}:$S${M_LAST},\"缓冲预警\")", a["status"]["缓冲预警"]),
        (f"=COUNTIFS({MARGIN_SHEET}!$D${M_FIRST}:$D${M_LAST},\"{ch_name}\",{MARGIN_SHEET}!$S${M_FIRST}:$S${M_LAST},\"正常\")", a["status"]["正常"]),
    ]
    fmts = {3: INT_FMT, 4: INT_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: PCT6_FMT,
            8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_group, ri, col, val, fmt=fmts.get(col))
put(ws_group, CH_TOTAL, 1, "合计", bold=True)
put(ws_group, CH_TOTAL, 3, (f"=SUM(C{CH_FIRST}:C{CH_LAST})", N_COMBO), fmt=INT_FMT, bold=True)
put(ws_group, CH_TOTAL, 4, (f"=SUM(D{CH_FIRST}:D{CH_LAST})", TOTAL_UNITS), fmt=INT_FMT, bold=True)
put(ws_group, CH_TOTAL, 5, (f"=SUM(E{CH_FIRST}:E{CH_LAST})", TOTAL_REVENUE), fmt=NUM2_FMT, bold=True)
put(ws_group, CH_TOTAL, 6, (f"=SUM(F{CH_FIRST}:F{CH_LAST})", TOTAL_GP), fmt=NUM2_FMT, bold=True)
put(ws_group, CH_TOTAL, 7, (f"=ROUND(F{CH_TOTAL}/MAX(E{CH_TOTAL},0.000001),6)", WEIGHTED_MARGIN), fmt=PCT6_FMT, bold=True)
for col, status in zip(range(8, 12), STATUS_ORDER):
    put(ws_group, CH_TOTAL, col, (f"=SUM({get_column_letter(col)}{CH_FIRST}:{get_column_letter(col)}{CH_LAST})",
                                   baseline_status_counts[status]), fmt=INT_FMT, bold=True)
autowidth(ws_group, [10, 14, 10, 12, 14, 14, 12, 10, 10, 10, 10])
wrap_all(ws_group)
print("group sheet done")

# ---- Sheet5 价格敏感性分析 ----
ws_sens.cell(row=1, column=1,
             value=f"{ENTITY} · 价格敏感性分析（{N_COMBO}组合 × {N_SCENARIO}情景 = {N_SCEN_ROWS}行）").font = TITLE_FONT
ws_sens.merge_cells(start_row=1, start_column=1, end_row=1, end_column=12)
sens_sum_headers = ["情景", "价格调整幅度", "销量合计", "销售收入", "目标毛利额", "加权毛利率",
                    "毛利额差异", "红线突破", "贴线预警", "缓冲预警", "正常", "明细行数"]
for c, h in enumerate(sens_sum_headers, 1):
    put(ws_sens, 3, c, h, bold=True, fill=HDR_FILL)
for ri, (sc_name, adjust, purpose) in enumerate(SCENARIOS, SC_SUM_FIRST):
    a = scenario_agg[sc_name]
    profit_delta = a["gp"] - scenario_agg[base_scenario_name]["gp"]
    vals = [
        sc_name, adjust,
        (f"=SUMIFS($K${SC_DETAIL_FIRST}:$K${SC_DETAIL_LAST},$E${SC_DETAIL_FIRST}:$E${SC_DETAIL_LAST},\"{sc_name}\")", a["units"]),
        (f"=SUMIFS($P${SC_DETAIL_FIRST}:$P${SC_DETAIL_LAST},$E${SC_DETAIL_FIRST}:$E${SC_DETAIL_LAST},\"{sc_name}\")", a["revenue"]),
        (f"=SUMIFS($Q${SC_DETAIL_FIRST}:$Q${SC_DETAIL_LAST},$E${SC_DETAIL_FIRST}:$E${SC_DETAIL_LAST},\"{sc_name}\")", a["gp"]),
        (f"=ROUND(E{ri}/MAX(D{ri},0.000001),6)", a["margin"]),
        (f"=ROUND(E{ri}-E${SC_SUM_FIRST + 3},2)", q2(profit_delta)),
        (f"=COUNTIFS($E${SC_DETAIL_FIRST}:$E${SC_DETAIL_LAST},\"{sc_name}\",$O${SC_DETAIL_FIRST}:$O${SC_DETAIL_LAST},\"红线突破\")", a["status"]["红线突破"]),
        (f"=COUNTIFS($E${SC_DETAIL_FIRST}:$E${SC_DETAIL_LAST},\"{sc_name}\",$O${SC_DETAIL_FIRST}:$O${SC_DETAIL_LAST},\"贴线预警\")", a["status"]["贴线预警"]),
        (f"=COUNTIFS($E${SC_DETAIL_FIRST}:$E${SC_DETAIL_LAST},\"{sc_name}\",$O${SC_DETAIL_FIRST}:$O${SC_DETAIL_LAST},\"缓冲预警\")", a["status"]["缓冲预警"]),
        (f"=COUNTIFS($E${SC_DETAIL_FIRST}:$E${SC_DETAIL_LAST},\"{sc_name}\",$O${SC_DETAIL_FIRST}:$O${SC_DETAIL_LAST},\"正常\")", a["status"]["正常"]),
        (f"=COUNTIF($E${SC_DETAIL_FIRST}:$E${SC_DETAIL_LAST},\"{sc_name}\")", a["rows"]),
    ]
    fmts = {2: PCT2_FMT, 3: INT_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: PCT6_FMT, 7: NUM2_FMT,
            8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_sens, ri, col, val, fmt=fmts.get(col))

ws_sens.cell(row=12, column=1,
             value="情景明细：每6行为一个SKU×渠道组合，情景顺序固定为-8%、-5%、-2%、0%、+2%、+5%").font = TITLE_FONT
ws_sens.merge_cells(start_row=12, start_column=1, end_row=12, end_column=22)
sens_headers = ["SKU编码", "商品名称", "品类", "渠道", "情景", "价格调整幅度", "基准价",
                "情景成交价", "基准销量", "弹性系数", "情景销量", "单位目标毛利额",
                "情景毛利率", "毛利红线", "预警状态", "销售收入", "目标毛利额",
                "毛利额差异", "毛利率差异", "固定成本", "综合费率", "是否基准情景"]
for c, h in enumerate(sens_headers, 1):
    put(ws_sens, 13, c, h, bold=True, fill=HDR_FILL)
base_scenario_offset = [i for i, s in enumerate(SCENARIOS) if s[1] == 0][0]
scenario_map = {}
for ri, r in enumerate(scenario_rows, SC_DETAIL_FIRST):
    scenario_map[(r["combo_index"], r["scenario"])] = (ri, r)
    group_start = SC_DETAIL_FIRST + r["combo_index"] * N_SCENARIO
    base_detail_row = group_start + base_scenario_offset
    cost_row = COST_FIRST + r["combo_index"]
    variable_formula = f"={r['platform_rate']}+{r['payment_rate']}+{r['marketing_rate']}+{r['aftersales_rate']}"
    status_formula = (f"=IF(M{ri}<N{ri}-0.000001,\"红线突破\",IF(ABS(M{ri}-N{ri})<=0.000001,"
                      f"\"贴线预警\",IF(M{ri}<=N{ri}+0.020001,\"缓冲预警\",\"正常\")))")
    vals = [
        r["sku"], r["sku_name"], r["cat_name"], r["channel_name"], r["scenario"], r["adjust"], r["base_price"],
        (f"=ROUND(G{ri}*(1+F{ri}),2)", r["price"]),
        r["base_units"], r["elasticity"],
        (f"=MAX(1,ROUND(I{ri}*(1-J{ri}*F{ri}),0))", r["units"]),
        (f"=H{ri}-T{ri}-H{ri}*U{ri}", r["unit_gp"]),
        (f"=ROUND(L{ri}/MAX(H{ri},0.000001),6)", r["margin"]),
        r["redline"],
        (status_formula, r["status"]),
        (f"=H{ri}*K{ri}", r["revenue"]),
        (f"=L{ri}*K{ri}", r["gp"]),
        (f"=ROUND(Q{ri}-Q{base_detail_row},2)", q2(r["profit_delta"])),
        (f"=ROUND(M{ri}-M{base_detail_row},6)", r["margin_delta"]),
        (f"={COST}!Q{cost_row}", r["fixed_cost"]),
        (variable_formula, r["variable_rate"]),
        (f"=IF(F{ri}=0,\"是\",\"否\")", "是" if r["is_base"] else "否"),
    ]
    fmts = {6: PCT2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: INT_FMT, 10: "0.00", 11: INT_FMT,
            12: NUM4_FMT, 13: PCT6_FMT, 14: PCT6_FMT, 16: NUM2_FMT, 17: NUM2_FMT,
            18: NUM2_FMT, 19: PCT6_FMT, 20: NUM4_FMT, 21: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_sens, ri, col, val, fmt=fmts.get(col))
autowidth(ws_sens, [11, 25, 11, 13, 11, 12, 11, 12, 11, 10, 11, 14, 12, 11, 12, 13, 13, 13, 12, 12, 11, 12])
wrap_all(ws_sens)
print("sensitivity sheet done")

# ---- Sheet6 毛利红线预警 ----
warn_headers = ["SKU编码", "商品名称", "品类", "渠道", "基准价", "基准毛利率", "毛利红线",
                "基准预警状态", "红线价格", "当前价高出红线价", "-8%情景毛利率", "-8%预警状态",
                "+5%情景毛利率", "+5%预警状态", "六档最低毛利率", "最差预警状态",
                "-8%毛利额差异", "建议动作"]
for c, h in enumerate(warn_headers, 1):
    put(ws_warn, 3, c, h, bold=True, fill=HDR_FILL)
ws_warn.cell(row=1, column=1,
             value=f"{ENTITY} · 毛利红线预警与处置建议（{N_COMBO}个组合）").font = TITLE_FONT
ws_warn.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(warn_headers))
for ri, base in enumerate(baseline_rows, W_FIRST):
    margin_row = M_FIRST + base["combo_index"]
    group_rows = [scenario_map[(base["combo_index"], sc[0])] for sc in SCENARIOS]
    group_start = group_rows[0][0]
    group_end = group_rows[-1][0]
    minus8_row, minus8 = scenario_map[(base["combo_index"], "S1降价8%")]
    plus5_row, plus5 = scenario_map[(base["combo_index"], "S5提价5%")]
    worst_margin = min(x[1]["margin"] for x in group_rows)
    worst_status = min((x[1] for x in group_rows), key=lambda x: x["margin"])["status"]
    action_formula = (f"=IF(H{ri}=\"红线突破\",\"立即暂停投放并提价至红线价以上\","
                      f"IF(H{ri}=\"贴线预警\",\"冻结降价，复核费用率与采购成本\","
                      f"IF(H{ri}=\"缓冲预警\",\"限制促销深度，超过2%降价须审批\",\"按季度监控，允许常规价格测试\")))")
    vals = [
        base["sku"], base["sku_name"], base["cat_name"], base["channel_name"], base["price"],
        (f"={MARGIN_SHEET}!J{margin_row}", base["margin"]),
        base["redline"],
        (f"={MARGIN_SHEET}!S{margin_row}", base["status"]),
        (f"={MARGIN_SHEET}!M{margin_row}", base["redline_price"]),
        (f"={MARGIN_SHEET}!N{margin_row}", base["price_gap"]),
        (f"={SENS_SHEET}!M{minus8_row}", minus8["margin"]),
        (f"={SENS_SHEET}!O{minus8_row}", minus8["status"]),
        (f"={SENS_SHEET}!M{plus5_row}", plus5["margin"]),
        (f"={SENS_SHEET}!O{plus5_row}", plus5["status"]),
        (f"=MIN({SENS_SHEET}!M{group_start}:M{group_end})", worst_margin),
        (f"=L{ri}", worst_status),
        (f"={SENS_SHEET}!R{minus8_row}", q2(minus8["profit_delta"])),
        (action_formula, base["action"]),
    ]
    fmts = {5: NUM2_FMT, 6: PCT6_FMT, 7: PCT6_FMT, 9: NUM2_FMT, 10: NUM2_FMT,
            11: PCT6_FMT, 13: PCT6_FMT, 15: PCT6_FMT, 17: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_warn, ri, col, val, fmt=fmts.get(col))
autowidth(ws_warn, [11, 25, 11, 13, 11, 12, 11, 13, 11, 15, 14, 12, 14, 12, 14, 12, 14, 42])
wrap_all(ws_warn)
print("warning sheet done")

# ---- Sheet7 勾稽闭合校验 ----
close_headers = ["校验项目", "目标毛利测算层", "品类汇总层", "渠道汇总层", "敏感性基准层", "成本/预警层", "最大绝对差", "判定"]
for c, h in enumerate(close_headers, 1):
    put(ws_close, 3, c, h, bold=True, fill=HDR_FILL)
ws_close.cell(row=1, column=1,
              value=f"{ENTITY} · 目标毛利测算勾稽闭合校验").font = TITLE_FONT
ws_close.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(close_headers))


def write_close_row(ri, name, formulas, expected, is_money=False):
    assert len(formulas) == 5
    fmt = NUM2_FMT if is_money else INT_FMT
    put(ws_close, ri, 1, name)
    for col, formula in enumerate(formulas, 2):
        put(ws_close, ri, col, (formula, expected), fmt=fmt)
    diff_formula = (f"=ROUND(MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}),ABS(B{ri}-F{ri})),2)"
                    if is_money else
                    f"=MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}),ABS(B{ri}-F{ri}))")
    put(ws_close, ri, 7, (diff_formula, Decimal("0")), fmt=fmt)
    put(ws_close, ri, 8, (f"=IF(G{ri}=0,\"闭合\",\"不闭合\")", "闭合"))


close_specs = [
    ("SKU渠道组合数", [
        f"=COUNTA({MARGIN_SHEET}!$A${M_FIRST}:$A${M_LAST})",
        f"=SUM({GROUP_SHEET}!$C${CAT_FIRST}:$C${CAT_LAST})",
        f"=SUM({GROUP_SHEET}!$C${CH_FIRST}:$C${CH_LAST})",
        f"=COUNTIF({SENS_SHEET}!$V${SC_DETAIL_FIRST}:$V${SC_DETAIL_LAST},\"是\")",
        f"=COUNTA({WARN_SHEET}!$A${W_FIRST}:$A${W_LAST})",
    ], N_COMBO, False),
    ("价格敏感性明细行数", [
        f"=COUNTA({SENS_SHEET}!$A${SC_DETAIL_FIRST}:$A${SC_DETAIL_LAST})",
        f"=COUNTIF({SENS_SHEET}!$V${SC_DETAIL_FIRST}:$V${SC_DETAIL_LAST},\"是\")*6",
        f"=COUNTA({MARGIN_SHEET}!$A${M_FIRST}:$A${M_LAST})*6",
        f"=COUNTA({SENS_SHEET}!$A${SC_SUM_FIRST}:$A${SC_SUM_LAST})*36",
        f"=COUNTA({WARN_SHEET}!$A${W_FIRST}:$A${W_LAST})*6",
    ], N_SCEN_ROWS, False),
    ("月度预测销量合计", [
        f"=SUM({MARGIN_SHEET}!$O${M_FIRST}:$O${M_LAST})",
        f"=SUM({GROUP_SHEET}!$D${CAT_FIRST}:$D${CAT_LAST})",
        f"=SUM({GROUP_SHEET}!$D${CH_FIRST}:$D${CH_LAST})",
        f"=SUMIFS({SENS_SHEET}!$K${SC_DETAIL_FIRST}:$K${SC_DETAIL_LAST},{SENS_SHEET}!$F${SC_DETAIL_FIRST}:$F${SC_DETAIL_LAST},0)",
        f"=SUM({COST}!$X${COST_FIRST}:$X${COST_LAST})",
    ], TOTAL_UNITS, False),
    ("销售收入合计", [
        f"=SUM({MARGIN_SHEET}!$P${M_FIRST}:$P${M_LAST})",
        f"=SUM({GROUP_SHEET}!$E${CAT_FIRST}:$E${CAT_LAST})",
        f"=SUM({GROUP_SHEET}!$E${CH_FIRST}:$E${CH_LAST})",
        f"=SUMIFS({SENS_SHEET}!$P${SC_DETAIL_FIRST}:$P${SC_DETAIL_LAST},{SENS_SHEET}!$F${SC_DETAIL_FIRST}:$F${SC_DETAIL_LAST},0)",
        f"=SUM({COST}!$AE${COST_FIRST}:$AE${COST_LAST})",
    ], TOTAL_REVENUE, True),
    ("目标毛利额合计", [
        f"=SUM({MARGIN_SHEET}!$Q${M_FIRST}:$Q${M_LAST})",
        f"=SUM({GROUP_SHEET}!$F${CAT_FIRST}:$F${CAT_LAST})",
        f"=SUM({GROUP_SHEET}!$F${CH_FIRST}:$F${CH_LAST})",
        f"=SUMIFS({SENS_SHEET}!$Q${SC_DETAIL_FIRST}:$Q${SC_DETAIL_LAST},{SENS_SHEET}!$F${SC_DETAIL_FIRST}:$F${SC_DETAIL_LAST},0)",
        f"=SUM({COST}!$AF${COST_FIRST}:$AF${COST_LAST})",
    ], TOTAL_GP, True),
    ("总成本额合计", [
        f"=SUM({MARGIN_SHEET}!$P${M_FIRST}:$P${M_LAST})-SUM({MARGIN_SHEET}!$Q${M_FIRST}:$Q${M_LAST})",
        f"=SUM({GROUP_SHEET}!$E${CAT_FIRST}:$E${CAT_LAST})-SUM({GROUP_SHEET}!$F${CAT_FIRST}:$F${CAT_LAST})",
        f"=SUM({GROUP_SHEET}!$E${CH_FIRST}:$E${CH_LAST})-SUM({GROUP_SHEET}!$F${CH_FIRST}:$F${CH_LAST})",
        f"=SUMIFS({SENS_SHEET}!$P${SC_DETAIL_FIRST}:$P${SC_DETAIL_LAST},{SENS_SHEET}!$F${SC_DETAIL_FIRST}:$F${SC_DETAIL_LAST},0)-SUMIFS({SENS_SHEET}!$Q${SC_DETAIL_FIRST}:$Q${SC_DETAIL_LAST},{SENS_SHEET}!$F${SC_DETAIL_FIRST}:$F${SC_DETAIL_LAST},0)",
        f"=SUM({COST}!$AD${COST_FIRST}:$AD${COST_LAST})",
    ], TOTAL_COST, True),
]
for idx, (name, formulas, expected, is_money) in enumerate(close_specs):
    write_close_row(CLOSE_FIRST + idx, name, formulas, expected, is_money)
status_close_start = CLOSE_FIRST + len(close_specs)
status_group_cols = {"红线突破": "H", "贴线预警": "I", "缓冲预警": "J", "正常": "K"}
for offset, status in enumerate(STATUS_ORDER):
    ri = status_close_start + offset
    gc = status_group_cols[status]
    formulas = [
        f"=COUNTIF({MARGIN_SHEET}!$S${M_FIRST}:$S${M_LAST},\"{status}\")",
        f"=SUM({GROUP_SHEET}!${gc}${CAT_FIRST}:${gc}${CAT_LAST})",
        f"=SUM({GROUP_SHEET}!${gc}${CH_FIRST}:${gc}${CH_LAST})",
        f"=COUNTIFS({SENS_SHEET}!$F${SC_DETAIL_FIRST}:$F${SC_DETAIL_LAST},0,{SENS_SHEET}!$O${SC_DETAIL_FIRST}:$O${SC_DETAIL_LAST},\"{status}\")",
        f"=COUNTIF({WARN_SHEET}!$H${W_FIRST}:$H${W_LAST},\"{status}\")",
    ]
    write_close_row(ri, f"{status}行数", formulas, baseline_status_counts[status], False)
CLOSE_LAST = status_close_start + len(STATUS_ORDER) - 1
autowidth(ws_close, [22, 16, 16, 16, 16, 16, 13, 10])
wrap_all(ws_close)
print("closure sheet done", CLOSE_LAST)

# ---- Sheet1 测算结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · {BASE_MONTH}商品目标毛利测算结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)

sum_p = f"SUM({MARGIN_SHEET}!$P${M_FIRST}:$P${M_LAST})"
sum_q = f"SUM({MARGIN_SHEET}!$Q${M_FIRST}:$Q${M_LAST})"
summary_metrics = [
    ("SKU数", (f"=COUNTA({COST}!$A${COST_FIRST}:$A${COST_LAST})/3", N_SKU), "个", "附件01范围清单", INT_FMT),
    ("渠道数", (f"=COUNTA({GROUP_SHEET}!$A${CH_FIRST}:$A${CH_LAST})", N_CHANNEL), "个", "天猫/京东/抖音", INT_FMT),
    ("SKU渠道组合数", (f"={CLOSE_SHEET}!B{CLOSE_FIRST}", N_COMBO), "个", "12×3闭合", INT_FMT),
    ("价格敏感性情景数", (f"=COUNTA({SENS_SHEET}!$A${SC_SUM_FIRST}:$A${SC_SUM_LAST})", N_SCENARIO), "档", "-8/-5/-2/0/+2/+5", INT_FMT),
    ("敏感性明细行数", (f"={CLOSE_SHEET}!B{CLOSE_FIRST + 1}", N_SCEN_ROWS), "行", "36×6闭合", INT_FMT),
    ("月度预测销量", (f"={CLOSE_SHEET}!B{CLOSE_FIRST + 2}", TOTAL_UNITS), "件", "2026-04预测", INT_FMT),
    ("月度销售收入", (f"={CLOSE_SHEET}!B{CLOSE_FIRST + 3}", TOTAL_REVENUE), "元", "36个SKU×渠道组合", NUM2_FMT),
    ("月度目标毛利额", (f"={CLOSE_SHEET}!B{CLOSE_FIRST + 4}", TOTAL_GP), "元", "收入-总成本", NUM2_FMT),
    ("月度总成本额", (f"={CLOSE_SHEET}!B{CLOSE_FIRST + 5}", TOTAL_COST), "元", "八项成本合计", NUM2_FMT),
    ("加权目标毛利率", (f"=ROUND({sum_q}/MAX({sum_p},0.000001),6)", WEIGHTED_MARGIN), "比例", "目标毛利额÷销售收入", PCT6_FMT),
    ("采购成本额", (f"=SUM({COST}!$Y${COST_FIRST}:$Y${COST_LAST})", component_amounts["purchase"]), "元", "采购成本×销量", NUM2_FMT),
    ("物流成本额", (f"=SUM({COST}!$Z${COST_FIRST}:$Z${COST_LAST})", component_amounts["inbound"] + component_amounts["outbound"]), "元", "入库+出库履约", NUM2_FMT),
    ("平台费用额", (f"=SUM({COST}!$AA${COST_FIRST}:$AA${COST_LAST})", component_amounts["platform"] + component_amounts["payment"]), "元", "平台扣点+支付手续费", NUM2_FMT),
    ("营销分摊额", (f"=SUM({COST}!$AB${COST_FIRST}:$AB${COST_LAST})", component_amounts["fixed_mkt"] + component_amounts["variable_mkt"]), "元", "固定+变动营销分摊", NUM2_FMT),
    ("售后准备金额", (f"=SUM({COST}!$AC${COST_FIRST}:$AC${COST_LAST})", component_amounts["aftersales"]), "元", "SKU售后准备率×成交价", NUM2_FMT),
    ("采购成本收入占比", (f"=ROUND(SUM({COST}!$Y${COST_FIRST}:$Y${COST_LAST})/MAX(SUM({COST}!$AE${COST_FIRST}:$AE${COST_LAST}),0.000001),6)", q6(component_amounts["purchase"] / TOTAL_REVENUE)), "比例", "采购成本额÷销售收入", PCT6_FMT),
    ("物流成本收入占比", (f"=ROUND(SUM({COST}!$Z${COST_FIRST}:$Z${COST_LAST})/MAX(SUM({COST}!$AE${COST_FIRST}:$AE${COST_LAST}),0.000001),6)", q6((component_amounts["inbound"] + component_amounts["outbound"]) / TOTAL_REVENUE)), "比例", "物流成本额÷销售收入", PCT6_FMT),
    ("平台费用收入占比", (f"=ROUND(SUM({COST}!$AA${COST_FIRST}:$AA${COST_LAST})/MAX(SUM({COST}!$AE${COST_FIRST}:$AE${COST_LAST}),0.000001),6)", q6((component_amounts["platform"] + component_amounts["payment"]) / TOTAL_REVENUE)), "比例", "平台费用额÷销售收入", PCT6_FMT),
    ("营销分摊收入占比", (f"=ROUND(SUM({COST}!$AB${COST_FIRST}:$AB${COST_LAST})/MAX(SUM({COST}!$AE${COST_FIRST}:$AE${COST_LAST}),0.000001),6)", q6((component_amounts["fixed_mkt"] + component_amounts["variable_mkt"]) / TOTAL_REVENUE)), "比例", "营销分摊额÷销售收入", PCT6_FMT),
    ("售后准备收入占比", (f"=ROUND(SUM({COST}!$AC${COST_FIRST}:$AC${COST_LAST})/MAX(SUM({COST}!$AE${COST_FIRST}:$AE${COST_LAST}),0.000001),6)", q6(component_amounts["aftersales"] / TOTAL_REVENUE)), "比例", "售后准备金额÷销售收入", PCT6_FMT),
    ("红线突破行数", (f"={CLOSE_SHEET}!B{CLOSE_FIRST + 6}", baseline_status_counts["红线突破"]), "行", "目标毛利率低于品类红线", INT_FMT),
    ("贴线预警行数", (f"={CLOSE_SHEET}!B{CLOSE_FIRST + 7}", baseline_status_counts["贴线预警"]), "行", "恰贴品类红线", INT_FMT),
    ("缓冲预警行数", (f"={CLOSE_SHEET}!B{CLOSE_FIRST + 8}", baseline_status_counts["缓冲预警"]), "行", "红线+2个百分点内", INT_FMT),
    ("正常组合行数", (f"={CLOSE_SHEET}!B{CLOSE_FIRST + 9}", baseline_status_counts["正常"]), "行", "高于缓冲边界", INT_FMT),
    ("最低毛利率SKU", (f"=INDEX({WARN_SHEET}!$A${W_FIRST}:$A${W_LAST},MATCH(MIN({WARN_SHEET}!$F${W_FIRST}:$F${W_LAST}),{WARN_SHEET}!$F${W_FIRST}:$F${W_LAST},0))", min_margin_row["sku"]), "SKU", "基准价目标毛利率最低", None),
    ("最低目标毛利率", (f"=MIN({WARN_SHEET}!$F${W_FIRST}:$F${W_LAST})", min_margin_row["margin"]), "比例", "最低组合为BB-FD002抖音", PCT6_FMT),
    ("最高毛利率SKU", (f"=INDEX({WARN_SHEET}!$A${W_FIRST}:$A${W_LAST},MATCH(MAX({WARN_SHEET}!$F${W_FIRST}:$F${W_LAST}),{WARN_SHEET}!$F${W_FIRST}:$F${W_LAST},0))", max_margin_row["sku"]), "SKU", "基准价目标毛利率最高", None),
    ("最高目标毛利率", (f"=MAX({WARN_SHEET}!$F${W_FIRST}:$F${W_LAST})", max_margin_row["margin"]), "比例", "最高组合为BB-CR001天猫", PCT6_FMT),
    ("利润最优情景", (f"=INDEX({SENS_SHEET}!$A${SC_SUM_FIRST}:$A${SC_SUM_LAST},MATCH(MAX({SENS_SHEET}!$E${SC_SUM_FIRST}:$E${SC_SUM_LAST}),{SENS_SHEET}!$E${SC_SUM_FIRST}:$E${SC_SUM_LAST},0))", best_profit_scenario), "情景", "按月度目标毛利额", None),
    ("利润最优情景毛利额", (f"=MAX({SENS_SHEET}!$E${SC_SUM_FIRST}:$E${SC_SUM_LAST})", scenario_agg[best_profit_scenario]["gp"]), "元", "六档情景最大值", NUM2_FMT),
    ("利润最优较基准增量", (f"=MAX({SENS_SHEET}!$E${SC_SUM_FIRST}:$E${SC_SUM_LAST})-{SENS_SHEET}!E${SC_SUM_FIRST + 3}", profit_best_delta), "元", "利润最优情景-基准情景", NUM2_FMT),
    ("收入最优情景", (f"=INDEX({SENS_SHEET}!$A${SC_SUM_FIRST}:$A${SC_SUM_LAST},MATCH(MAX({SENS_SHEET}!$D${SC_SUM_FIRST}:$D${SC_SUM_LAST}),{SENS_SHEET}!$D${SC_SUM_FIRST}:$D${SC_SUM_LAST},0))", best_revenue_scenario), "情景", "按月度销售收入", None),
    ("收入最优情景收入", (f"=MAX({SENS_SHEET}!$D${SC_SUM_FIRST}:$D${SC_SUM_LAST})", scenario_agg[best_revenue_scenario]["revenue"]), "元", "六档情景最大值", NUM2_FMT),
    ("降价8%红线突破行数", (f"={SENS_SHEET}!H${SC_SUM_FIRST}", scenario_agg["S1降价8%"]["status"]["红线突破"]), "行", "深度促销压力测试", INT_FMT),
    ("提价5%红线突破行数", (f"={SENS_SHEET}!H${SC_SUM_LAST}", scenario_agg["S5提价5%"]["status"]["红线突破"]), "行", "强势提价压力测试", INT_FMT),
    ("最大勾稽差异", (f"=MAX({CLOSE_SHEET}!$G${CLOSE_FIRST}:$G${CLOSE_LAST})", Decimal("0")), "元/行", "计数与金额闭合最大值", NUM2_FMT),
    ("全部闭合", (f"=IF(MAX({CLOSE_SHEET}!$G${CLOSE_FIRST}:$G${CLOSE_LAST})=0,\"是\",\"否\")", "是"), "判定", "最大勾稽差异为0", None),
    ("边界判例数", len(red_break_rows) + len(line_rows) + len(buffer_rows), "项", "红线突破/贴线预警/缓冲预警各1行", INT_FMT),
]
for ri, row in enumerate(summary_metrics, 4):
    for col, val in enumerate(row, 1):
        fmt = row[4] if col == 2 else None
        put(ws, ri, col, val, fmt=fmt)
SUMMARY_LAST = 3 + len(summary_metrics)
autowidth(ws, [26, 18, 10, 58])
wrap_all(ws)
print("summary sheet done", SUMMARY_LAST)

# ---- Sheet8 测算报告与建议 ----
red0 = red_break_rows[0]
line0 = line_rows[0]
buf0 = buffer_rows[0]
scenario_s1 = scenario_agg["S1降价8%"]
scenario_s2 = scenario_agg["S2降价5%"]
scenario_s0 = scenario_agg[base_scenario_name]
scenario_s5 = scenario_agg["S5提价5%"]
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · {BASE_MONTH}商品目标毛利测算报告").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
rep_lines = [
    ("一、测算范围与口径",
     f"本次测算覆盖{N_SKU}个核心SKU、{N_CHANNEL}个销售渠道、{N_COMBO}个SKU×渠道组合，"
     f"测算期间为{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}。"
     "目标毛利口径为含税成交价扣除采购成本、入库物流、出库履约、固定营销分摊、平台扣点、支付手续费、变动营销分摊和售后准备金后的商品贡献毛利；"
     "不测算净利润、仓储租金、总部费用或所得税。"),
    ("二、成本结构结论",
     f"月度销售收入{money2(TOTAL_REVENUE)}元，月度总成本{money2(TOTAL_COST)}元，目标毛利额{money2(TOTAL_GP)}元，"
     f"加权目标毛利率{pct6(WEIGHTED_MARGIN)}。采购成本{money2(component_amounts['purchase'])}元，占收入{pct6(component_amounts['purchase'] / TOTAL_REVENUE)}；"
     f"物流成本{money2(component_amounts['inbound'] + component_amounts['outbound'])}元，占收入{pct6((component_amounts['inbound'] + component_amounts['outbound']) / TOTAL_REVENUE)}；"
     f"平台费用{money2(component_amounts['platform'] + component_amounts['payment'])}元，营销分摊{money2(component_amounts['fixed_mkt'] + component_amounts['variable_mkt'])}元，"
     f"售后准备{money2(component_amounts['aftersales'])}元。"),
    ("三、目标毛利测算结论",
     f"{N_COMBO}个组合中{baseline_status_counts['正常']}个正常、{baseline_status_counts['缓冲预警']}个缓冲预警、{baseline_status_counts['贴线预警']}个贴线预警、{baseline_status_counts['红线突破']}个红线突破。"
     f"最高目标毛利率为{max_margin_row['sku']}在{max_margin_row['channel_name']}的{pct6(max_margin_row['margin'])}；"
     f"最低目标毛利率为{min_margin_row['sku']}在{min_margin_row['channel_name']}的{pct6(min_margin_row['margin'])}。"
     f"天猫、京东、抖音三渠道加权毛利率分别为{pct6(channel_agg['TMALL']['margin'])}、{pct6(channel_agg['JD']['margin'])}、{pct6(channel_agg['DYIN']['margin'])}，"
     "抖音渠道受平台扣点和变动营销分摊影响最明显。"),
    ("四、毛利红线预警",
     f"{red0['sku']}（{red0['sku_name']}）抖音商城店目标毛利率{pct6(red0['margin'])}，低于喂养用品红线{pct6(red0['redline'])}，"
     f"红线价{money2(red0['redline_price'])}元，当前价{money2(red0['price'])}元，需至少提价{money2(red0['redline_price'] - red0['price'])}元。"
     f"{line0['sku']}抖音商城店目标毛利率恰为{pct6(line0['margin'])}，与益智玩具红线一致，判贴线预警。"
     f"{buf0['sku']}抖音商城店目标毛利率{pct6(buf0['margin'])}，恰处于湿巾洗护红线+2个百分点缓冲边界，判缓冲预警。"),
    ("五、价格敏感性结论",
     f"六档情景共{N_SCEN_ROWS}行明细。降价8%情景销量升至{scenario_s1['units']}件，但目标毛利额降至{money2(scenario_s1['gp'])}元，"
     f"红线突破行数升至{scenario_s1['status']['红线突破']}行；降价5%情景销售收入最高，为{money2(scenario_s2['revenue'])}元，"
     "但收入增量不能抵消毛利率下移。提价5%情景目标毛利额最高，"
     f"为{money2(scenario_s5['gp'])}元，较基准增加{money2(scenario_s5['gp'] - scenario_s0['gp'])}元，且红线突破行数降为{scenario_s5['status']['红线突破']}。"),
    ("六、勾稽闭合验证",
     "SKU渠道组合数、敏感性明细行数、月度销量、销售收入、目标毛利额、总成本额以及四类预警状态行数，"
     "在目标毛利测算层、品类汇总层、渠道汇总层、敏感性基准层、成本/预警层之间逐级核对，最大绝对差为0。"
     f"销售收入{money2(TOTAL_REVENUE)}元-总成本{money2(TOTAL_COST)}元-目标毛利{money2(TOTAL_GP)}元的金额勾稽差为0.00元。"),
    ("七、管理建议",
     f"1. {red0['sku']}抖音商城店立即暂停增量投放，价格至少调整至{money2(red0['redline_price'])}元红线价以上，或同步压降采购/履约成本后复测。\n"
     f"2. {line0['sku']}抖音商城店冻结任何降价动作，采购与平台费用复核前不得进入大促深水区。\n"
     f"3. {buf0['sku']}抖音商城店处于缓冲边界，超过2%的降价须提交毛利审批。\n"
     "4. 抖音渠道整体毛利率低于天猫和京东，应复核达人佣金、内容投放分摊与平台扣点。\n"
     "5. 若经营目标是利润最大化，可小步测试+2%提价；若目标是收入规模，降价5%虽提高收入但牺牲毛利，不建议作为默认策略。"),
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
        ws.row_dimensions[r].height = max(30, 16 * (len(para) // 62 + 1))
        r += 1
    r += 1
autowidth(ws, [24, 110])
print("report sheet done")

# ============================================================
# 十、保存交付物、OOXML缓存回读与语义复算
# ============================================================
deliv_path = os.path.join(DEL, "棉朵BloomBaby_商品目标毛利测算与价格敏感性底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified", len(expected_cache))

wb_formula = openpyxl.load_workbook(deliv_path, data_only=False)
wb_values = openpyxl.load_workbook(deliv_path, data_only=True)
semantic_errors = []
max_semantic_error = Decimal("0")


def as_dec(v):
    if isinstance(v, Decimal):
        return v
    if v is None:
        return Decimal("0")
    return Decimal(str(v))


def check_close(label, actual, expected, tol=Decimal("0.000001")):
    global max_semantic_error
    diff = abs(as_dec(actual) - D(expected))
    if diff > max_semantic_error:
        max_semantic_error = diff
    if diff > tol:
        semantic_errors.append(f"{label}: {actual!r} != {expected!r}, diff={diff}")


# 公式节点与缓存节点
formula_nodes = 0
cached_formula_nodes = 0
for wsx in wb_formula.worksheets:
    wsv = wb_values[wsx.title]
    for row in wsx.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                formula_nodes += 1
                if wsv.cell(row=cell.row, column=cell.column).value is not None:
                    cached_formula_nodes += 1
if formula_nodes != cached_formula_nodes:
    semantic_errors.append(f"公式缓存缺失 {formula_nodes - cached_formula_nodes} 个")
if formula_nodes != len(expected_cache):
    semantic_errors.append(f"公式节点 {formula_nodes} != 缓存登记 {len(expected_cache)}")

ws_cost_v = wb_values["成本结构拆分"]
ws_margin_v = wb_values["目标毛利测算"]
ws_group_v = wb_values["品类渠道毛利汇总"]
ws_sens_v = wb_values["价格敏感性分析"]
ws_warn_v = wb_values["毛利红线预警"]
ws_close_v = wb_values["勾稽闭合校验"]

# 结构计数
cost_rows_read = sum(1 for i in range(COST_FIRST, COST_LAST + 1) if ws_cost_v.cell(row=i, column=1).value)
margin_rows_read = sum(1 for i in range(M_FIRST, M_LAST + 1) if ws_margin_v.cell(row=i, column=1).value)
warn_rows_read = sum(1 for i in range(W_FIRST, W_LAST + 1) if ws_warn_v.cell(row=i, column=1).value)
sens_rows_read = sum(1 for i in range(SC_DETAIL_FIRST, SC_DETAIL_LAST + 1) if ws_sens_v.cell(row=i, column=1).value)
for label, actual, expected in [
    ("成本结构行数", cost_rows_read, N_COMBO), ("目标毛利行数", margin_rows_read, N_COMBO),
    ("预警行数", warn_rows_read, N_COMBO), ("敏感性行数", sens_rows_read, N_SCEN_ROWS)]:
    if actual != expected:
        semantic_errors.append(f"{label} {actual} != {expected}")

# 关键合计、闭合差、状态计数
check_close("成本表销售收入合计", ws_cost_v.cell(row=COST_TOTAL, column=31).value, TOTAL_REVENUE)
check_close("成本表总成本合计", ws_cost_v.cell(row=COST_TOTAL, column=30).value, TOTAL_COST)
check_close("成本表目标毛利合计", ws_cost_v.cell(row=COST_TOTAL, column=32).value, TOTAL_GP)
check_close("毛利表销量合计", ws_margin_v.cell(row=M_TOTAL, column=15).value, TOTAL_UNITS)
check_close("毛利表收入合计", ws_margin_v.cell(row=M_TOTAL, column=16).value, TOTAL_REVENUE)
check_close("毛利表毛利合计", ws_margin_v.cell(row=M_TOTAL, column=17).value, TOTAL_GP)
check_close("品类收入合计", ws_group_v.cell(row=CAT_TOTAL, column=5).value, TOTAL_REVENUE)
check_close("渠道收入合计", ws_group_v.cell(row=CH_TOTAL, column=5).value, TOTAL_REVENUE)
check_close("品类毛利合计", ws_group_v.cell(row=CAT_TOTAL, column=6).value, TOTAL_GP)
check_close("渠道毛利合计", ws_group_v.cell(row=CH_TOTAL, column=6).value, TOTAL_GP)
for i in range(CLOSE_FIRST, CLOSE_LAST + 1):
    check_close(f"闭合校验G{i}", ws_close_v.cell(row=i, column=7).value, Decimal("0"))
    if ws_close_v.cell(row=i, column=8).value != "闭合":
        semantic_errors.append(f"闭合校验H{i}不是闭合")

status_read = Counter(ws_margin_v.cell(row=i, column=19).value for i in range(M_FIRST, M_LAST + 1))
for status in STATUS_ORDER:
    if status_read[status] != baseline_status_counts[status]:
        semantic_errors.append(f"{status}计数 {status_read[status]} != {baseline_status_counts[status]}")

# 敏感性基准层与公司合计语义复算
base_sens = [r for r in scenario_rows if r["is_base"]]
check_close("敏感性基准销量复算", sum(r["units"] for r in base_sens), TOTAL_UNITS)
check_close("敏感性基准收入复算", sum(r["revenue"] for r in base_sens), TOTAL_REVENUE)
check_close("敏感性基准毛利复算", sum(r["gp"] for r in base_sens), TOTAL_GP)
for sc_name, adjust, _purpose in SCENARIOS:
    cache_units = ws_sens_v.cell(row=SC_SUM_FIRST + [s[0] for s in SCENARIOS].index(sc_name), column=3).value
    check_close(f"{sc_name}销量汇总", cache_units, scenario_agg[sc_name]["units"])

# 特殊判例语义复算
special_expectations = {
    ("BB-FD002", "抖音商城店"): "红线突破",
    ("BB-TY001", "抖音商城店"): "贴线预警",
    ("BB-WC001", "抖音商城店"): "缓冲预警",
}
for i in range(M_FIRST, M_LAST + 1):
    key = (ws_margin_v.cell(row=i, column=1).value, ws_margin_v.cell(row=i, column=4).value)
    if key in special_expectations and ws_margin_v.cell(row=i, column=19).value != special_expectations[key]:
        semantic_errors.append(f"{key} 特殊判例状态错误: {ws_margin_v.cell(row=i, column=19).value}")

# 独立复算成本合计与收入-成本-毛利差
independent_cost = sum(component_amounts.values())
check_close("八项成本独立复算", independent_cost, TOTAL_COST)
check_close("收入-成本-毛利勾稽", TOTAL_REVENUE - TOTAL_COST - TOTAL_GP, Decimal("0"))
assert not semantic_errors, "语义复核失败: " + "; ".join(semantic_errors[:20])
print("semantic recheck OK; formula nodes", formula_nodes)

# ============================================================
# 十一、spec.json、TASK.md、docs/tasks、stats.json 与禁词扫描
# ============================================================
def dec_float(x):
    return float(D(x))


channel_margin_text = "、".join(
    f"{CHANNEL_BY_CODE[c]['name']}{pct6(channel_agg[c]['margin'])}" for c in CHANNEL_ORDER)
scenario_perf_text = "；".join(
    f"{sc[0]}销量{scenario_agg[sc[0]]['units']}件、收入{money2(scenario_agg[sc[0]]['revenue'])}元、毛利{money2(scenario_agg[sc[0]]['gp'])}元"
    for sc in SCENARIOS)
component_text = (
    f"采购{money2(component_amounts['purchase'])}元、物流{money2(component_amounts['inbound'] + component_amounts['outbound'])}元、"
    f"平台费用{money2(component_amounts['platform'] + component_amounts['payment'])}元、"
    f"营销分摊{money2(component_amounts['fixed_mkt'] + component_amounts['variable_mkt'])}元、"
    f"售后准备{money2(component_amounts['aftersales'])}元")

prompt = f"""你是{ENTITY}（{LEGAL_ENTITY}）零售定价管理与商品经营分析联合组的资深毛利测算专家。公司已完成{BASE_MONTH}月度价格评审基础数据归集，需要对{N_SKU}个核心SKU在{N_CHANNEL}个销售渠道的{N_COMBO}个SKU×渠道组合开展商品目标毛利测算，并输出结构化Excel底稿。请仅依据附件01-05独立完成，不要使用外部资料。

必须完成的工作：
1. 读取附件01测算任务书，锁定{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}测算期间、{N_SKU}个SKU、{N_CHANNEL}个渠道、{N_COMBO}个组合与输出口径。
2. 按附件02拆分成本结构：采购成本、入库物流、出库履约、固定营销分摊、售后准备率；按附件04叠加平台扣点、支付手续费、变动营销分摊；不得遗漏任何成本项。
3. 使用附件03的基准成交价、月度预测销量与价格弹性系数，测算每个SKU×渠道组合的单位总成本、单位目标毛利额、目标毛利率、月度销售收入与月度目标毛利额。
4. 按附件05品类毛利红线执行预警：低于红线判红线突破，恰贴红线判贴线预警，红线+2个百分点内判缓冲预警，其余正常；同步计算红线价格和当前价高出红线价。
5. 完成六档价格敏感性分析：-8%、-5%、-2%、0%、+2%、+5%；情景价ROUND_HALF_UP保留2位，销量按“基准销量×(1-弹性系数×价格调整幅度)”取整，最小为1件。
6. 汇总品类、渠道、公司与情景层面的销量、收入、目标毛利额、加权毛利率和预警行数；检查计数与金额勾稽差均为0。
7. 输出单一xlsx交付物，至少包含测算结论总览、成本结构拆分、目标毛利测算、品类渠道毛利汇总、价格敏感性分析、毛利红线预警、勾稽闭合校验、测算报告与建议8张工作表。关键计算必须使用真实Excel公式并保留可回读缓存值。

纪律要求：比例保留6位小数；金额内部保留完整精度、报表显示2位；使用Decimal+ROUND_HALF_UP处理舍入；除零风险用MAX(分母,0.000001)守卫；附件中没有给出的数据不得虚构；不得把净利润、仓储租金或总部费用混入商品贡献毛利。"""

golden = f"""《棉朵BloomBaby_商品目标毛利测算与价格敏感性底稿》目标结论

一、测算范围与总体结论
本次测算覆盖{N_SKU}个核心SKU、{N_CHANNEL}个销售渠道、{N_COMBO}个SKU×渠道组合，期间为2026-04-01至2026-04-30。月度预测销量{TOTAL_UNITS}件，月度销售收入{money2(TOTAL_REVENUE)}元，月度总成本{money2(TOTAL_COST)}元，月度目标毛利额{money2(TOTAL_GP)}元，加权目标毛利率{pct6(WEIGHTED_MARGIN)}。收入-成本-毛利勾稽差0.00元。

二、成本结构拆分
八项成本完整拆分并闭合：{component_text}。采购成本占收入{pct6(component_amounts['purchase'] / TOTAL_REVENUE)}，物流成本占收入{pct6((component_amounts['inbound'] + component_amounts['outbound']) / TOTAL_REVENUE)}，平台费用占收入{pct6((component_amounts['platform'] + component_amounts['payment']) / TOTAL_REVENUE)}，营销分摊占收入{pct6((component_amounts['fixed_mkt'] + component_amounts['variable_mkt']) / TOTAL_REVENUE)}，售后准备占收入{pct6(component_amounts['aftersales'] / TOTAL_REVENUE)}。

三、目标毛利与渠道结论
{N_COMBO}个组合中，正常{baseline_status_counts['正常']}行、缓冲预警{baseline_status_counts['缓冲预警']}行、贴线预警{baseline_status_counts['贴线预警']}行、红线突破{baseline_status_counts['红线突破']}行。渠道加权毛利率为{channel_margin_text}。最高目标毛利率为{max_margin_row['sku']}在{max_margin_row['channel_name']}的{pct6(max_margin_row['margin'])}；最低目标毛利率为{min_margin_row['sku']}在{min_margin_row['channel_name']}的{pct6(min_margin_row['margin'])}。

四、毛利红线预警
{red0['sku']}（{red0['sku_name']}）抖音商城店目标毛利率{pct6(red0['margin'])}，低于喂养用品红线{pct6(red0['redline'])}，判红线突破；红线价{money2(red0['redline_price'])}元，当前价{money2(red0['price'])}元，至少需提价{money2(red0['redline_price'] - red0['price'])}元。{line0['sku']}抖音商城店目标毛利率恰为{pct6(line0['margin'])}，判贴线预警。{buf0['sku']}抖音商城店目标毛利率{pct6(buf0['margin'])}，恰处红线+2个百分点缓冲边界，判缓冲预警。

五、价格敏感性结论
六档情景共{N_SCEN_ROWS}行明细。{scenario_perf_text}。降价8%时销量升至{scenario_s1['units']}件，但目标毛利额降至{money2(scenario_s1['gp'])}元，红线突破行数升至{scenario_s1['status']['红线突破']}行；提价5%时目标毛利额最高，为{money2(scenario_s5['gp'])}元，较基准增加{money2(scenario_s5['gp'] - scenario_s0['gp'])}元，红线突破行数降为{scenario_s5['status']['红线突破']}。

六、勾稽闭合与交付物
SKU渠道组合数、敏感性明细行数、销量、销售收入、目标毛利额、总成本额以及四类预警状态行数，在目标毛利测算层、品类汇总层、渠道汇总层、敏感性基准层、成本/预警层之间全部闭合，最大绝对差0。交付物为8表结构化Excel底稿，含{formula_nodes}个真实公式单元格，OOXML缓存回读零误差，语义复算零误差。"""

steps = [
    "读取附件01任务书，锁定2026-04测算期间、12个SKU、3个渠道、36个SKU×渠道组合与商品贡献毛利边界。",
    "读取附件02成本明细与附件04费率规则，逐项拆分采购、入库物流、出库履约、固定营销、平台扣点、支付手续费、变动营销和售后准备。",
    "读取附件03价量台账，计算每个组合的单位总成本、单位目标毛利额、目标毛利率、月度销售收入与月度目标毛利额。",
    "按附件05品类毛利红线判定红线突破、贴线预警、缓冲预警和正常，计算红线价格与当前价高出红线价。",
    "执行-8%、-5%、-2%、0%、+2%、+5%六档价格敏感性分析，按弹性系数重算情景销量、收入、毛利和预警状态。",
    "汇总品类、渠道、公司和情景层面指标，核对SKU数、组合数、行情景数、销量、收入、毛利、成本和预警行数全链路闭合。",
    "编制8表Excel底稿，保留真实公式与OOXML缓存，完成公式回读、语义复算、边界判例和管理建议输出。",
]

rubrics = [
    [
        "测算范围、对象与输入台账完整性",
        f"正确识别测算期间2026-04-01至2026-04-30、{N_SKU}个SKU、{N_CHANNEL}个渠道、{N_COMBO}个SKU×渠道组合、月度预测销量{TOTAL_UNITS}件；逐行使用SKU、商品、品类、渠道、价格、销量、弹性系数和成本输入，无遗漏、无重复、无串项。",
        "目标毛利测算的第一控制点是对象边界和输入一致性；输入池错误会传导到成本、毛利、敏感性和预警全部层级。",
        "附件01「SKU范围清单」；附件02「SKU成本明细」；附件03「渠道价量明细」；交付物「成本结构拆分」「目标毛利测算」。",
        f"SKU=12、渠道=3、组合=36、销量合计{TOTAL_UNITS}件；计数误差为0。",
        "SKU在品类间分布可不均衡，渠道价格可不同，但每个SKU×渠道组合只能出现一次，且销量渠道合计必须等于SKU总销量。",
        "只做SKU不做渠道、漏掉组合、把SKU总销量当渠道销量、把价格弹性当毛利弹性、用外部价格替换附件价格。",
    ],
    [
        "成本结构拆分完整且口径正确",
        f"完整拆分采购成本、入库物流、出库履约、固定营销分摊、平台扣点、支付手续费、变动营销分摊、售后准备金八项成本；单位总成本=固定成本小计+成交价×综合费率；月度总成本{money2(TOTAL_COST)}元。",
        "成本拆分是目标毛利率的分子基础；遗漏费率型成本或把固定营销与变动营销混同会系统性高估毛利。",
        "附件02「SKU成本明细」「成本字段口径」；附件04「渠道费率规则」；交付物「成本结构拆分」。",
        f"采购{money2(component_amounts['purchase'])}元、物流{money2(component_amounts['inbound'] + component_amounts['outbound'])}元、平台费用{money2(component_amounts['platform'] + component_amounts['payment'])}元、营销分摊{money2(component_amounts['fixed_mkt'] + component_amounts['variable_mkt'])}元、售后{money2(component_amounts['aftersales'])}元；八项合计{money2(TOTAL_COST)}元，勾稽差0。",
        "费率型单位成本可保留完整精度，报表金额可显示2位；只要底层未舍入口径一致且合计闭合即可。",
        "漏算支付手续费或售后准备、把固定营销分摊再乘费率、把物流拆项重复计入、成本合计与八项拆分不一致。",
    ],
    [
        "目标毛利额与目标毛利率测算正确",
        f"逐组合计算单位目标毛利额=基准成交价-单位总成本、目标毛利率=单位目标毛利额÷基准成交价；月度销售收入{money2(TOTAL_REVENUE)}元、目标毛利额{money2(TOTAL_GP)}元、加权目标毛利率{pct6(WEIGHTED_MARGIN)}。",
        "目标毛利率是本题核心输出；分母、费率和销量口径错任何一项都会使定价评审失真。",
        "附件03「渠道价量明细」；交付物「目标毛利测算」「测算结论总览」。",
        f"收入{money2(TOTAL_REVENUE)}元、成本{money2(TOTAL_COST)}元、毛利{money2(TOTAL_GP)}元、加权毛利率{pct6(WEIGHTED_MARGIN)}；收入-成本-毛利差0.00元。",
        "金额可用完整精度参与计算、显示2位；比例可用小数或百分数表达但须保留6位小数并注明口径。",
        "用毛利率简单平均代替加权毛利率、把销售收入当毛利额、用售价含税/不含税混算、漏除零保护。",
    ],
    [
        "毛利红线规则与预警判定正确",
        f"按品类红线执行四态判定：目标毛利率低于红线判红线突破，恰贴红线判贴线预警，红线+2个百分点内判缓冲预警，其余正常；{red0['sku']}抖音判红线突破、{line0['sku']}抖音判贴线预警、{buf0['sku']}抖音判缓冲预警，其余{baseline_status_counts['正常']}行正常。",
        "红线预警决定是否能投放和是否需要审批；边界方向错误会直接改变经营动作。",
        "附件05「品类毛利红线」「预警判定规则」；交付物「目标毛利测算」「毛利红线预警」。",
        f"红线突破{baseline_status_counts['红线突破']}行、贴线预警{baseline_status_counts['贴线预警']}行、缓冲预警{baseline_status_counts['缓冲预警']}行、正常{baseline_status_counts['正常']}行；{red0['sku']}目标毛利率{pct6(red0['margin'])}，{line0['sku']}为{pct6(line0['margin'])}，{buf0['sku']}为{pct6(buf0['margin'])}。",
        "贴线容差可使用0.000001；缓冲边界按红线+2个百分点闭区间处理；不得把恰贴红线判正常。",
        "把低于红线判正常、漏掉贴线或缓冲边界、用公司统一红线替代品类红线、只看毛利率不输出状态。",
    ],
    [
        "红线价格与价差测算正确",
        f"红线价=固定成本小计÷(1-综合费率-品类毛利红线)并向上到0.01元；BB-FD002抖音红线价{money2(red0['redline_price'])}元、当前价{money2(red0['price'])}元、至少需提价{money2(red0['redline_price'] - red0['price'])}元；BB-TY001抖音红线价{money2(line0['redline_price'])}元与当前价一致。",
        "红线价格把比例阈值转换成可执行价格动作，是从测算到定价决策的关键桥梁。",
        "附件05「预警判定规则」；交付物「目标毛利测算」M-N列、「毛利红线预警」I-J列。",
        f"BB-FD002价差{money2(red0['price_gap'])}元；BB-TY001价差{money2(line0['price_gap'])}元；BB-WC001红线价{money2(buf0['redline_price'])}元。",
        "红线价允许向上到分位；若当前价高于红线价，价差为正；若低于红线价，价差为负并须说明提价额。",
        "用目标毛利率直接乘成本、不向上到分、忽略费率随价格变化、把价差符号写反。",
    ],
    [
        "价格敏感性分析完整且结论正确",
        f"完成-8%、-5%、-2%、0%、+2%、+5%六档情景共{N_SCEN_ROWS}行；每档重算情景价、弹性销量、收入、毛利、毛利率、毛利差异和预警状态。降价8%毛利{money2(scenario_s1['gp'])}元且红线突破{scenario_s1['status']['红线突破']}行；提价5%毛利{money2(scenario_s5['gp'])}元且红线突破{scenario_s5['status']['红线突破']}行。",
        "价格敏感性揭示销量弹性与毛利质量之间的权衡，是促销深度和提价测试的核心证据。",
        "附件03价格弹性系数；附件05「价格情景矩阵」；交付物「价格敏感性分析」。",
        f"六档收入/毛利分别为：S1 {money2(scenario_s1['revenue'])}/{money2(scenario_s1['gp'])}元，S2 {money2(scenario_s2['revenue'])}/{money2(scenario_s2['gp'])}元，S3 {money2(scenario_agg['S3降价2%']['revenue'])}/{money2(scenario_agg['S3降价2%']['gp'])}元，S0 {money2(scenario_s0['revenue'])}/{money2(scenario_s0['gp'])}元，S4 {money2(scenario_agg['S4提价2%']['revenue'])}/{money2(scenario_agg['S4提价2%']['gp'])}元，S5 {money2(scenario_s5['revenue'])}/{money2(scenario_s5['gp'])}元。",
        "情景价先按2位保留，销量按弹性响应后取整且最小为1；允许明细行按SKU优先或情景优先排列，但总数必须为216。",
        "只做毛利率敏感性不做销量弹性、漏掉基准情景、降价时销量不增、情景价不保留2位、敏感性行数不足216。",
    ],
    [
        "品类与渠道汇总分析正确",
        f"按6个品类和3个渠道汇总组合数、销量、销售收入、目标毛利额、加权毛利率与四态行数；渠道加权毛利率为{channel_margin_text}；品类、渠道合计均等于公司合计。",
        "品类回答什么商品有风险，渠道回答哪里费用侵蚀毛利；两者是定价治理的两个必要维度。",
        "交付物「品类渠道毛利汇总」；附件03渠道价量台账；附件05品类红线。",
        f"公司合计销量{TOTAL_UNITS}件、收入{money2(TOTAL_REVENUE)}元、毛利{money2(TOTAL_GP)}元；抖音加权毛利率{pct6(channel_agg['DYIN']['margin'])}，红线突破/贴线/缓冲全部发生在抖音。",
        "品类或渠道排序可调整，但维度值、加权毛利率和状态计数必须与明细层闭合。",
        "只汇总公司不看渠道、把品类当渠道、用简单平均毛利率、状态计数与明细层不一致。",
    ],
    [
        "勾稽闭合与计数金额一致性",
        "SKU渠道组合数、敏感性明细行数、月度销量、销售收入、目标毛利额、总成本额、红线突破/贴线/缓冲/正常行数，在目标毛利测算层、品类汇总层、渠道汇总层、敏感性基准层、成本/预警层之间全部一致，最大绝对差为0。",
        "勾稽闭合是底稿可信度的最终闸门；任一层级非零差异说明存在漏行、重行或口径断层。",
        "交付物「勾稽闭合校验」；tmp/stats.json「closure_differences」。",
        f"组合36、行情景明细216、销量{TOTAL_UNITS}、收入{money2(TOTAL_REVENUE)}元、毛利{money2(TOTAL_GP)}元、成本{money2(TOTAL_COST)}元；最大绝对差0。",
        "金额内部可用完整精度、报表显示2位；只要各层使用同一明细池且差异为0即达标。",
        "只校验毛利一项、用近似相等放过非零差异、闭合表无公式、计数或状态行数不参与闭合。",
    ],
    [
        "Excel交付物结构、真实公式与可复算性",
        f"交付物为单一xlsx，包含测算结论总览、成本结构拆分、目标毛利测算、品类渠道毛利汇总、价格敏感性分析、毛利红线预警、勾稽闭合校验、测算报告与建议8张工作表；{formula_nodes}个公式单元格全部保留OOXML缓存，回读零误差，语义复算零误差。",
        "公式化底稿使每个结论能回到附件独立复算，是定价评审可审计性的硬要求。",
        "交付物全部8表；tmp/stats.json「formula_verification」。",
        f"8表齐全；公式节点{formula_nodes}个、缓存节点{cached_formula_nodes}个、缓存错误0、语义错误0；比例6位小数。",
        "汇总指标可用SUM/SUMIFS/COUNTIFS/IF/ROUND/CEILING等基础公式；判定文字可由公式返回，但缓存值必须与公式语义一致。",
        "只放静态数值无公式、公式引用错列错行、缓存缺失或回读不符、缺少敏感性或闭合校验表、百分比位数不足。",
    ],
    [
        "毛利治理洞察与定价建议（加分项）",
        f"在实算结果上给出可执行建议：{red0['sku']}抖音至少提价至{money2(red0['redline_price'])}元红线价以上或同步降本；{line0['sku']}冻结降价；{buf0['sku']}限制促销深度并设置审批；复核抖音渠道达人佣金、内容投放分摊与平台扣点；用+2%小步提价测试验证利润弹性。",
        "加分项考察能否把目标毛利底稿转化为定价动作；只给数字不给处置路径的底稿不完整。",
        "交付物「测算报告与建议」；附件05「预警判定规则」。",
        "建议必须引用具体SKU、渠道、红线价、毛利率或情景毛利额；不得虚构附件外数据，不得改变已判定状态。",
        "建议可侧重提价、降本、渠道费用复核或促销审批任一路径，但必须与预警对象一一对应。",
        "只对正常组合提建议、建议脱离实算数字、把红线突破解释为可接受、用收入最大化掩盖毛利损失。",
    ],
]
assert len(rubrics) == 10 and all(len(r) == 7 for r in rubrics)

spec = {
    "tid": TID,
    "s2": "零售定价管理工作流",
    "s3": "测算商品目标毛利",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上母婴零售定价管理、商品经营分析与毛利核算经验，主导过SKU×渠道成本结构拆分、目标毛利率测算、价格敏感性分析、毛利红线治理和定价评审底稿建设；熟悉采购、物流、平台扣点、支付手续费、营销分摊、售后准备的单位经济模型，能够用Decimal精度、真实Excel公式和闭合校验输出可审计的毛利测算底稿。",
    "prompt": prompt,
    "attach_list": "附件01_商品目标毛利测算任务书.xlsx；附件02_SKU成本结构明细台账.xlsx；附件03_渠道价格与销量预测台账.xlsx；附件04_平台扣点与营销分摊规则.xlsx；附件05_价格敏感性与毛利红线规范.xlsx",
    "long_attach1": "5份附件分别承载测算任务与输出边界、SKU固定成本结构、渠道价量与弹性输入、平台/支付/营销费率规则、品类红线与价格情景矩阵。目标毛利测算必须跨附件关联SKU成本、渠道价格、费率、销量弹性和红线阈值，缺少任一附件都无法唯一复算单位成本、目标毛利率、情景销量、红线价或预警状态，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": "棉朵BloomBaby_商品目标毛利测算与价格敏感性底稿.xlsx",
    "long_attach2": "理想回复附件是完整Excel毛利测算底稿，内含36个SKU×渠道组合的成本结构拆分、目标毛利测算、品类渠道汇总、216行价格敏感性明细、毛利红线预警、勾稽闭合校验和管理建议，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐行证据链、公式审计、金额勾稽和边界判例，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "零售定价与商品毛利管理专家",
}
with open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8") as f:
    json.dump(spec, f, ensure_ascii=False, indent=1)
print("spec.json written")

ability_text = spec["ability"].replace("|||", "\\|\\|\\|")
task_md = f"""---
title: 测算商品目标毛利 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 测算商品目标毛利 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 零售定价管理工作流 |
| 三级Skill | 测算商品目标毛利 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby（棉朵（上海）母婴科技有限公司）2026年4月价格评审：对12个核心SKU在天猫旗舰店、京东自营店、抖音商城店的36个SKU×渠道组合做商品目标毛利测算。任务链路为成本结构拆分→目标毛利率测算→毛利红线预警→六档价格敏感性分析→品类/渠道/公司/情景勾稽闭合→8表结构化Excel底稿。

meta 说明：本题为 wave_79 T6 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 测算规模：{N_SKU}个SKU、{N_CHANNEL}个渠道、{N_COMBO}个SKU×渠道组合、{N_SCENARIO}档价格情景、{N_SCEN_ROWS}行情景明细、月度预测销量{TOTAL_UNITS}件。
- 金额勾稽：销售收入{money2(TOTAL_REVENUE)}元、总成本{money2(TOTAL_COST)}元、目标毛利{money2(TOTAL_GP)}元；收入-成本-毛利差0.00元。
- 加权目标毛利率{pct6(WEIGHTED_MARGIN)}；渠道毛利率：{channel_margin_text}。
- 成本结构：{component_text}。
- 预警：正常{baseline_status_counts['正常']}行、缓冲预警{baseline_status_counts['缓冲预警']}行、贴线预警{baseline_status_counts['贴线预警']}行、红线突破{baseline_status_counts['红线突破']}行；{red0['sku']}抖音红线价{money2(red0['redline_price'])}元，至少提价{money2(red0['redline_price'] - red0['price'])}元。
- 敏感性：降价8%毛利{money2(scenario_s1['gp'])}元、红线突破{scenario_s1['status']['红线突破']}行；提价5%毛利{money2(scenario_s5['gp'])}元、红线突破{scenario_s5['status']['红线突破']}行。
- 闭合校验：组合/情景/销量/收入/毛利/成本/预警计数各层最大绝对差0。
- 交付物公式：{formula_nodes}个公式单元格，OOXML缓存回读零误差，语义复算零误差。

## 产物清单

- `attachments/`（5）：附件01_商品目标毛利测算任务书.xlsx、附件02_SKU成本结构明细台账.xlsx、附件03_渠道价格与销量预测台账.xlsx、附件04_平台扣点与营销分摊规则.xlsx、附件05_价格敏感性与毛利红线规范.xlsx
- `deliverables/`（1）：棉朵BloomBaby_商品目标毛利测算与价格敏感性底稿.xlsx（8表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
with open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8") as f:
    f.write(task_md)
print("TASK.md written")

doc_md = f"""---
title: 测算商品目标毛利 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 测算商品目标毛利

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 零售定价管理工作流 |
| 三级Skill | 测算商品目标毛利 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | 棉朵BloomBaby 2026年4月价格评审：12个SKU×3渠道目标毛利测算，覆盖成本结构拆分、目标毛利率、价格敏感性分析、毛利红线预警与勾稽闭合 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**测算商品目标毛利**，不是定价方案发布、价格规则核验或竞争价格采集。
- 核心证据是SKU固定成本、渠道价量与弹性、平台/支付/营销费率、品类毛利红线和六档价格情景。
- 成本口径为商品贡献毛利：采购、入库物流、出库履约、固定营销、平台扣点、支付手续费、变动营销、售后准备；不混入净利润或总部费用。
- 预警口径为品类红线：低于红线判红线突破，恰贴红线判贴线预警，红线+2个百分点内判缓冲预警。

## 关键数字（tmp/stats.json 实算）

- 规模：12 SKU、3渠道、36组合、6情景、216行情景明细、销量{TOTAL_UNITS}件。
- 金额：收入{money2(TOTAL_REVENUE)}元、成本{money2(TOTAL_COST)}元、毛利{money2(TOTAL_GP)}元；勾稽差0.00元。
- 毛利率：加权{pct6(WEIGHTED_MARGIN)}；渠道{channel_margin_text}。
- 成本：{component_text}。
- 预警：红线突破{baseline_status_counts['红线突破']}、贴线{baseline_status_counts['贴线预警']}、缓冲{baseline_status_counts['缓冲预警']}、正常{baseline_status_counts['正常']}；特殊判例为{red0['sku']}/{line0['sku']}/{buf0['sku']}抖音。
- 敏感性：降价8%毛利{money2(scenario_s1['gp'])}元且红线突破{scenario_s1['status']['红线突破']}行；提价5%毛利{money2(scenario_s5['gp'])}元且红线突破{scenario_s5['status']['红线突破']}行。
- 公式质量：{formula_nodes}个公式单元格，缓存{cached_formula_nodes}个，回读零误差，语义复核零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_商品目标毛利测算任务书.xlsx, 附件02_SKU成本结构明细台账.xlsx, 附件03_渠道价格与销量预测台账.xlsx, 附件04_平台扣点与营销分摊规则.xlsx, 附件05_价格敏感性与毛利红线规范.xlsx |
| `deliverables/`（GT） | 棉朵BloomBaby_商品目标毛利测算与价格敏感性底稿.xlsx（8表：测算结论总览/成本结构拆分/目标毛利测算/品类渠道毛利汇总/价格敏感性分析/毛利红线预警/勾稽闭合校验/测算报告与建议，含真实Excel公式与OOXML缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
"""
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
with open(doc_path, "w", encoding="utf-8") as f:
    f.write(doc_md)
print("docs/tasks written")

# 禁用品牌词扫描。字面量拆分，扫描覆盖xlsx内部XML与当前文本资产。
BANNED = ["朵" + "芽", "Do" + "oya", "do" + "oya", "乐" + "购" + "优" + "品"]
brand_hits = []
scan_paths = []
for base, dirs, files in os.walk(PKG):
    dirs[:] = [d for d in dirs if d != "__pycache__"]
    for fn in files:
        scan_paths.append(os.path.join(base, fn))
scan_paths.append(doc_path)
for p in dict.fromkeys(scan_paths):
    if p.endswith(".xlsx"):
        with zipfile.ZipFile(p) as zf:
            text = "\n".join(zf.read(n).decode("utf-8", errors="ignore")
                             for n in zf.namelist() if n.endswith(".xml"))
    else:
        text = open(p, encoding="utf-8", errors="ignore").read()
    for word in BANNED:
        if word in text:
            brand_hits.append((os.path.relpath(p, PKG), word))
assert not brand_hits, brand_hits[:5]

residue = []
for base, dirs, files in os.walk(PKG):
    for name in dirs:
        if name == "__pycache__":
            residue.append(os.path.join(base, name))
    for name in files:
        if name == ".DS_Store":
            residue.append(os.path.join(base, name))
assert not residue, residue

closure_differences = {
    "sku_channel_combos": N_COMBO - 36,
    "scenario_rows": N_SCEN_ROWS - 216,
    "channel_units_minus_company": sum(v["units"] for v in channel_agg.values()) - TOTAL_UNITS,
    "category_units_minus_company": sum(v["units"] for v in cat_agg.values()) - TOTAL_UNITS,
    "channel_revenue_minus_company": sum(v["revenue"] for v in channel_agg.values()) - TOTAL_REVENUE,
    "category_revenue_minus_company": sum(v["revenue"] for v in cat_agg.values()) - TOTAL_REVENUE,
    "channel_gp_minus_company": sum(v["gp"] for v in channel_agg.values()) - TOTAL_GP,
    "category_gp_minus_company": sum(v["gp"] for v in cat_agg.values()) - TOTAL_GP,
    "component_sum_minus_total_cost": COMPONENT_SUM - TOTAL_COST,
    "revenue_minus_cost_minus_gp": TOTAL_REVENUE - TOTAL_COST - TOTAL_GP,
    "baseline_scenario_gp_minus_company": scenario_agg[base_scenario_name]["gp"] - TOTAL_GP,
}
assert all(v == 0 or v == Decimal("0") for v in closure_differences.values())

stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "generated_date": TODAY,
    "period": {"start": PERIOD_START.isoformat(), "end": PERIOD_END.isoformat(), "days": PERIOD_DAYS, "base_month": BASE_MONTH},
    "counts": {
        "skus": N_SKU,
        "channels": N_CHANNEL,
        "categories": len(CATEGORIES),
        "sku_channel_combos": N_COMBO,
        "scenarios": N_SCENARIO,
        "scenario_rows": N_SCEN_ROWS,
        "baseline_units": TOTAL_UNITS,
    },
    "money": {
        "revenue_exact": dec_float(TOTAL_REVENUE),
        "revenue_reported": dec_float(q2(TOTAL_REVENUE)),
        "cost_exact": dec_float(TOTAL_COST),
        "cost_reported": dec_float(q2(TOTAL_COST)),
        "target_gp_exact": dec_float(TOTAL_GP),
        "target_gp_reported": dec_float(q2(TOTAL_GP)),
        "weighted_margin_ratio": dec_float(WEIGHTED_MARGIN),
        "weighted_margin_pct6": pct6(WEIGHTED_MARGIN),
    },
    "cost_components_exact": {k: dec_float(v) for k, v in component_amounts.items()},
    "cost_components_reported": {k: dec_float(q2(v)) for k, v in component_amounts.items()},
    "status_counts": dict(baseline_status_counts),
    "channel_summary": {
        c: {
            "name": CHANNEL_BY_CODE[c]["name"], "rows": channel_agg[c]["rows"], "units": channel_agg[c]["units"],
            "revenue": dec_float(channel_agg[c]["revenue"]), "target_gp": dec_float(channel_agg[c]["gp"]),
            "weighted_margin_ratio": dec_float(channel_agg[c]["margin"]),
            "status_counts": channel_agg[c]["status"],
        } for c in CHANNEL_ORDER
    },
    "category_summary": {
        c: {
            "name": CAT_BY_CODE[c]["name"], "rows": cat_agg[c]["rows"], "units": cat_agg[c]["units"],
            "revenue": dec_float(cat_agg[c]["revenue"]), "target_gp": dec_float(cat_agg[c]["gp"]),
            "weighted_margin_ratio": dec_float(cat_agg[c]["margin"]),
            "status_counts": cat_agg[c]["status"],
        } for c in CAT_ORDER
    },
    "scenario_summary": {
        sc[0]: {
            "adjust": dec_float(sc[1]), "units": scenario_agg[sc[0]]["units"],
            "revenue": dec_float(scenario_agg[sc[0]]["revenue"]),
            "target_gp": dec_float(scenario_agg[sc[0]]["gp"]),
            "weighted_margin_ratio": dec_float(scenario_agg[sc[0]]["margin"]),
            "profit_delta_vs_base": dec_float(scenario_agg[sc[0]]["gp"] - scenario_agg[base_scenario_name]["gp"]),
            "status_counts": scenario_agg[sc[0]]["status"],
        } for sc in SCENARIOS
    },
    "redline_cases": {
        "breakthrough": {"sku": red0["sku"], "channel": red0["channel_name"], "margin_ratio": dec_float(red0["margin"]),
                          "redline_ratio": dec_float(red0["redline"]), "price": dec_float(red0["price"]),
                          "redline_price": dec_float(red0["redline_price"]),
                          "minimum_price_increase": dec_float(red0["redline_price"] - red0["price"])},
        "on_line": {"sku": line0["sku"], "channel": line0["channel_name"], "margin_ratio": dec_float(line0["margin"]),
                     "redline_ratio": dec_float(line0["redline"]), "price": dec_float(line0["price"]),
                     "redline_price": dec_float(line0["redline_price"]), "price_gap": dec_float(line0["price_gap"])},
        "buffer": {"sku": buf0["sku"], "channel": buf0["channel_name"], "margin_ratio": dec_float(buf0["margin"]),
                    "redline_ratio": dec_float(buf0["redline"]), "price": dec_float(buf0["price"]),
                    "redline_price": dec_float(buf0["redline_price"]), "price_gap": dec_float(buf0["price_gap"])},
    },
    "closure_differences": {k: dec_float(v) for k, v in closure_differences.items()},
    "formula_verification": {
        "formula_nodes": formula_nodes,
        "cached_formula_nodes": cached_formula_nodes,
        "cache_mismatch_errors": cache_errors,
        "semantic_errors": semantic_errors,
        "max_semantic_error": str(max_semantic_error),
    },
    "attachments": [
        "附件01_商品目标毛利测算任务书.xlsx",
        "附件02_SKU成本结构明细台账.xlsx",
        "附件03_渠道价格与销量预测台账.xlsx",
        "附件04_平台扣点与营销分摊规则.xlsx",
        "附件05_价格敏感性与毛利红线规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_商品目标毛利测算与价格敏感性底稿.xlsx",
    "deliverable_sheet_count": len(wb.sheetnames),
    "deliverable_sheets": wb.sheetnames,
    "brand_scan_hits": brand_hits,
    "assertions": {
        "skus_eq_12": N_SKU == 12,
        "channels_eq_3": N_CHANNEL == 3,
        "combos_eq_36": N_COMBO == 36,
        "scenarios_eq_6": N_SCENARIO == 6,
        "scenario_rows_eq_216": N_SCEN_ROWS == 216,
        "attachments_eq_5": len([x for x in os.listdir(ATT) if x.endswith(".xlsx")]) == 5,
        "deliverables_eq_1": len([x for x in os.listdir(DEL) if x.endswith(".xlsx")]) == 1,
        "status_counts_exact": dict(baseline_status_counts) == {"正常": 33, "缓冲预警": 1, "红线突破": 1, "贴线预警": 1},
        "closure_all_zero": all(v == 0 or v == Decimal("0") for v in closure_differences.values()),
        "money_reconciliation_zero": TOTAL_REVENUE - TOTAL_COST - TOTAL_GP == 0,
        "component_reconciliation_zero": COMPONENT_SUM - TOTAL_COST == 0,
        "formula_cache_complete": formula_nodes == cached_formula_nodes == len(expected_cache),
        "cache_readback_zero_error": not cache_errors,
        "semantic_recheck_zero_error": not semantic_errors,
        "boundary_cases_present": len(red_break_rows) == len(line_rows) == len(buffer_rows) == 1,
        "banned_token_scan_clean": not brand_hits,
        "no_pycache_or_ds_store": not residue,
    },
}
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
print("stats.json written; assertions all pass")
print("ALL DONE")
