#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037461355351849 国际履约工作流 > 识别跨境清关异常（P2，meta_hit=false）
场景：棉朵BloomBaby 母婴快消出海品牌出口侧清关异常识别——
      2025-09-01~2025-10-30 共60天、5渠道180票出口报关单中识别
      单证异常/查验扣留/税费争议/HS归类错误四类异常，
      按金额影响与扣留天数分级（严重/重要/一般），按类型×分级路由处置，
      并做明细/类型/渠道/目的国/分级五层归集闭合校验。
      与同波 T6（目的国清关拒收/退运专项）区隔：本题只覆盖中国出口报关侧。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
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

TID = "7709037461355351849"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD_START = date(2025, 9, 1)
PERIOD_END = date(2025, 10, 30)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1   # 60
REPORT_DATE = date(2025, 11, 5)
REVIEW_DATE = date(2025, 11, 20)

RATE_HIGH = Decimal("0.05")      # 渠道/目的国异常率>5.00% 判异常率偏高（恰=5%判正常）
G_TAX_SEVERE = Decimal("5000")   # 税费争议差异>5000 判严重（恰=5000判重要）
G_TAX_HIGH = Decimal("1000")     # 税费争议差异>1000 判重要（恰=1000判一般）
G_HS_SEVERE = Decimal("3000")    # HS归类差异>3000 判严重
G_HS_HIGH = Decimal("500")       # HS归类差异>500 判重要
INS_SEVERE_DAYS = 10             # 查验扣留>10天 判严重（恰=10判重要）
INS_HIGH_DAYS = 5                # 查验扣留>5天 判重要（恰=5判一般）
DOC_HIGH_MISSING = 3             # 缺失单证>=3 判重要
TYPE_MAIN_SHARE = Decimal("0.30")  # 类型事件占比>=30% 判主要异常类型

# ============================================================
# 一、样式、公式缓存与通用写表工具（与近期包同构）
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


def pct6_ratio(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"


def pct6_disp(a, b):
    """与工作簿 PCT6_FMT 显示一致：先 q6 比率再 ×100 显示 6 位小数。"""
    return f"{float(q6(D(a) / D(b))) * 100:.6f}%" if b else "0.000000%"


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
# 二、主数据：渠道、目的国、口岸、商品HS、承运人与运输方式
# ============================================================
# 渠道：(编码, 名称, 目的国权重表, 报关单数, 异常配额{类型:条数})
CHANNELS = [
    ("AMZ-US", "Amazon US", [("US", 1.0)], 50,
     {"DOC": 2, "INS": 3, "TAX": 2, "HS": 3}),
    ("AMZ-EU", "Amazon EU", [("DE", 0.35), ("FR", 0.25), ("UK", 0.25), ("IT", 0.15)], 40,
     {"DOC": 2, "INS": 2, "TAX": 2, "HS": 1}),
    ("DTC", "独立站", [("US", 0.30), ("UK", 0.25), ("DE", 0.20), ("AU", 0.15), ("JP", 0.10)], 30,
     {"DOC": 1, "INS": 1, "TAX": 1}),
    ("TT", "TikTok Shop", [("US", 0.35), ("UK", 0.25), ("DE", 0.20), ("FR", 0.15), ("JP", 0.05)], 20,
     {"DOC": 1}),
    ("ML", "Mercado Libre", [("BR", 0.55), ("MX", 0.45)], 40,
     {"DOC": 2, "INS": 1, "TAX": 1, "HS": 1}),
]
CH_BY_NAME = {c[1]: c for c in CHANNELS}
N_DECL = sum(c[3] for c in CHANNELS)
assert N_DECL == 180

# 目的国展示名（代码本身即通用名）
DEST_NAMES = {
    "US": "美国", "DE": "德国", "FR": "法国", "UK": "英国", "IT": "意大利",
    "AU": "澳大利亚", "JP": "日本", "BR": "巴西", "MX": "墨西哥",
}
DEST_CODES = list(DEST_NAMES.keys())

# 口岸：按目的国分组的候选清单（code, 名称, 权重）
PORTS = {
    "US": [("PVG", "上海浦东", 0.45), ("NGB", "宁波舟山", 0.30), ("TAO", "青岛", 0.15), ("TJX", "天津滨海", 0.10)],
    "DE": [("PVG", "上海浦东", 0.30), ("NGB", "宁波舟山", 0.30), ("TAO", "青岛", 0.20), ("CAN", "广州南沙", 0.20)],
    "FR": [("PVG", "上海浦东", 0.30), ("NGB", "宁波舟山", 0.30), ("TAO", "青岛", 0.20), ("CAN", "广州南沙", 0.20)],
    "UK": [("PVG", "上海浦东", 0.35), ("NGB", "宁波舟山", 0.25), ("TAO", "青岛", 0.20), ("CAN", "广州南沙", 0.20)],
    "IT": [("PVG", "上海浦东", 0.35), ("NGB", "宁波舟山", 0.30), ("TAO", "青岛", 0.20), ("CAN", "广州南沙", 0.15)],
    "AU": [("PVG", "上海浦东", 0.55), ("NGB", "宁波舟山", 0.45)],
    "JP": [("TAO", "青岛", 0.45), ("TJX", "天津滨海", 0.35), ("PVG", "上海浦东", 0.20)],
    "BR": [("CAN", "广州南沙", 0.45), ("YTN", "深圳盐田", 0.35), ("PVG", "上海浦东", 0.20)],
    "MX": [("CAN", "广州南沙", 0.50), ("YTN", "深圳盐田", 0.50)],
}
PORT_NAME = {p[0]: p[1] for plist in PORTS.values() for p in plist}

# 商品：(HS编码, 申报品名, 数量件区间, 单价USD区间)——整柜/拼箱集中报关，金额量级为千~十万美元
PRODUCTS = [
    ("961900", "婴儿纸尿裤", (2000, 20000), (Decimal("1.8"), Decimal("6.5"))),
    ("611120", "棉质婴儿连体衣", (1500, 15000), (Decimal("4.5"), Decimal("16.0"))),
    ("610910", "棉质婴儿T恤套装", (1500, 16000), (Decimal("3.2"), Decimal("12.0"))),
    ("392490", "塑料婴儿餐具套装", (1000, 12000), (Decimal("2.8"), Decimal("11.0"))),
    ("630290", "婴儿棉质床品四件套", (300, 3500), (Decimal("9.0"), Decimal("28.0"))),
    ("871500", "轻便婴儿推车", (200, 1500), (Decimal("38.0"), Decimal("95.0"))),
    ("420212", "妈咪包/待产包", (600, 6000), (Decimal("6.5"), Decimal("22.0"))),
    ("330499", "婴儿洗护用品套装", (1500, 18000), (Decimal("2.2"), Decimal("8.8"))),
    ("940360", "塑料婴儿安全椅", (150, 1000), (Decimal("18.0"), Decimal("48.0"))),
    ("630130", "婴儿针织毯/抱毯", (800, 8000), (Decimal("3.8"), Decimal("14.5"))),
]
HS_CODES = [p[0] for p in PRODUCTS]

CARRIERS = ["中远海运", "马士基", "地中海航运", "达飞轮船", "长荣海运", "ONE", "以星航运"]
# 渠道→运输方式权重
MODE_BY_CH = {
    "AMZ-US": [("海运整柜", 0.55), ("海运拼箱", 0.30), ("空运", 0.15)],
    "AMZ-EU": [("海运整柜", 0.50), ("海运拼箱", 0.35), ("空运", 0.15)],
    "DTC": [("空运", 0.55), ("海运拼箱", 0.45)],
    "TT": [("空运", 0.75), ("海运拼箱", 0.25)],
    "ML": [("海运拼箱", 0.60), ("空运", 0.40)],
}
CH_MODE = {c[0]: MODE_BY_CH[c[0]] for c in CHANNELS}

# 单证缺陷池（DOC异常用）
DOC_POOL = ["商业发票", "装箱单", "产地证", "销售合同", "装运凭证", "报关单", "原产地证明"]
# HS归类复核对：申报误码→正确码（同品类内相邻章，供异常说明引用）
HS_CONFUSE = {
    "961900": ("961990", "卫生巾及类似用品"),
    "611120": ("611030", "棉制男童/女童套装"),
    "610910": ("610990", "棉制其他针织T恤"),
    "392490": ("392690", "其他塑料制品"),
    "630290": ("630130", "针织或钩编床上用品"),
    "871500": ("871680", "其他车架及附件"),
    "420212": ("420292", "塑料或纺织材料制其他箱包"),
    "330499": ("340250", "洗涤用制剂"),
    "940360": ("940190", "其他坐具"),
    "630130": ("630190", "其他毛制床上用品"),
}

# 异常类型定义（与附件02一致）
ATYPE = {
    "DOC": ("单证异常", "出口报关单证不齐或不符：发票/装箱单/产地证/合同等缺失或信息不一致"),
    "INS": ("查验扣留", "海关查验导致货物扣留，按扣留天数计滞港影响"),
    "TAX": ("税费争议", "完税价格/税率核定争议产生补税差异，以海关核定额为准"),
    "HS": ("HS归类错误", "申报HS编码归类错误，经复核应归入其他编码，按税率差测算敞口"),
}
ATYPE_CODES = ["DOC", "INS", "TAX", "HS"]


def pick_weighted(rng, pairs):
    """pairs 元素为 (code, weight) 或 (code, ..., weight)，取首末两元。"""
    codes = [p[0] for p in pairs]
    weights = [p[-1] for p in pairs]
    return rng.choices(codes, weights=weights)[0]


def rand_date(rng):
    return PERIOD_START + timedelta(days=rng.randrange(PERIOD_DAYS))

# ============================================================
# 三、出口报关单明细生成（180票，含期间首末日边界）
# ============================================================
def gen_declarations():
    decls = []
    seq = 0
    for ci, ch in enumerate(CHANNELS):
        code, name, dest_pairs, count, quota = ch
        rng = random.Random(7709037 + ci * 7919)
        for k in range(count):
            seq += 1
            dest = pick_weighted(rng, [(d, w) for d, w in dest_pairs])
            port = pick_weighted(rng, PORTS[dest])
            prod = rng.choices(PRODUCTS, weights=[1.0] * len(PRODUCTS))[0]
            qty = rng.randint(*prod[2])
            unit = q2(D(rng.uniform(float(prod[3][0]), float(prod[3][1]))))
            amount = q2(D(qty) * unit)
            mode = pick_weighted(rng, CH_MODE[code])
            carrier = rng.choice(CARRIERS)
            decls.append(dict(
                seq=seq, did=f"EB2025{seq:05d}", ch=code, ch_name=name,
                date=rand_date(rng), dest=dest, port=port, port_name=PORT_NAME[port],
                hs=prod[0], pname=prod[1], qty=qty, unit=unit, amount=amount,
                ccy="USD", mode=mode, carrier=carrier,
                status="正常放行", evidence="",
            ))
    # 期间首末日边界：首票=期间首日，末票=期间末日
    decls[0]["date"] = PERIOD_START
    decls[-1]["date"] = PERIOD_END
    # 证据位置：单一窗口+口岸+日期+单号
    for d in decls:
        d["evidence"] = f"单一窗口/{d['port_name']}/{d['date']:%Y%m%d}/{d['did']}"
    return decls


DECLS = gen_declarations()
DECL_BY_ID = {d["did"]: d for d in DECLS}
assert len(DECLS) == N_DECL == 180

# ============================================================
# 四、清关异常事件生成（26条，1异常↔1报关单）
# ============================================================
# 计划：(渠道, 类型, 参数)。参数按类型：
#   DOC: missing=缺失单证数   INS: days=扣留天数
#   TAX/HS: mode=target(目标差异区间) / exact5000 / zero / rounding
ANOMALY_PLAN = [
    ("Amazon US", "DOC", {"missing": 4}),
    ("Amazon US", "DOC", {"missing": 2}),
    ("Amazon US", "INS", {"days": 12}),
    ("Amazon US", "INS", {"days": 8}),
    ("Amazon US", "INS", {"days": 4}),
    ("Amazon US", "TAX", {"mode": "target", "lo": Decimal("5000"), "hi": Decimal("9999")}),
    ("Amazon US", "TAX", {"mode": "exact5000"}),
    ("Amazon US", "HS", {"mode": "target", "lo": Decimal("3000"), "hi": Decimal("9999")}),
    ("Amazon US", "HS", {"mode": "target", "lo": Decimal("500"), "hi": Decimal("2999")}),
    ("Amazon US", "HS", {"mode": "rounding", "lo": Decimal("1"), "hi": Decimal("499")}),
    ("Amazon EU", "DOC", {"missing": 3}),
    ("Amazon EU", "DOC", {"missing": 1}),
    ("Amazon EU", "INS", {"days": 10}),
    ("Amazon EU", "INS", {"days": 5}),
    ("Amazon EU", "TAX", {"mode": "target", "lo": Decimal("1000"), "hi": Decimal("4999")}),
    ("Amazon EU", "TAX", {"mode": "target", "lo": Decimal("50"), "hi": Decimal("999")}),
    ("Amazon EU", "HS", {"mode": "target", "lo": Decimal("500"), "hi": Decimal("2999")}),
    ("独立站", "DOC", {"missing": 2}),
    ("独立站", "INS", {"days": 3}),
    ("独立站", "TAX", {"mode": "target", "lo": Decimal("1000"), "hi": Decimal("4999")}),
    ("TikTok Shop", "DOC", {"missing": 1}),
    ("Mercado Libre", "DOC", {"missing": 3}),
    ("Mercado Libre", "DOC", {"missing": 1}),
    ("Mercado Libre", "INS", {"days": 11}),
    ("Mercado Libre", "TAX", {"mode": "target", "lo": Decimal("50"), "hi": Decimal("999")}),
    ("Mercado Libre", "HS", {"mode": "zero"}),
]
N_ANOM = len(ANOMALY_PLAN)
assert N_ANOM == 26
assert Counter(a[1] for a in ANOMALY_PLAN) == {"DOC": 8, "INS": 7, "TAX": 6, "HS": 5}
# 每渠道配额与计划一致
for c in CHANNELS:
    want = sum(1 for a in ANOMALY_PLAN if a[0] == c[1])
    assert want == sum(c[4].values()), (c[1], want, c[4])

# 复核税率差网格（TAX/HS通用）：0.1%~25%，步长0.1%
RATE_GRID = [D(i) / D(1000) for i in range(1, 251)]


def decl_candidates(ch_name, used, rng):
    """该渠道未被占用的报关单，洗牌后返回。"""
    pool = [d for d in DECLS if d["ch_name"] == ch_name and d["did"] not in used]
    rng.shuffle(pool)
    return pool


def pick_decl_and_rate(ch_name, used, rng, lo, hi, rate_lo=D("0.001"), rate_hi=D("0.25")):
    """在目标渠道未占用报关单×税率网格中，找首个使 ROUND(金额×税率,2)∈(lo,hi] 的组合。"""
    for d in decl_candidates(ch_name, used, rng):
        for r in RATE_GRID:
            if not (rate_lo <= r <= rate_hi):
                continue
            diff = q2(d["amount"] * r)
            if lo < diff <= hi:
                return d, r, diff
    raise AssertionError(f"{ch_name} 无法命中差异区间({lo},{hi}]")


def find_rounding_case(ch_name, used, rng, lo, hi):
    """找 货值×税率 恰为 x.xx5（3位小数末位5）的判例，差异须落在(lo,hi]。"""
    for d in decl_candidates(ch_name, used, rng):
        amt = d["amount"]
        for r in RATE_GRID:
            raw = amt * r
            p3 = raw.quantize(Decimal("0.001"))
            if p3 == raw and p3.as_tuple().digits[-1] == 5:
                diff = q2(raw)
                if lo < diff <= hi:
                    return d, r, diff, raw
    raise AssertionError(f"{ch_name} 未找到 ROUND_HALF_UP 判例")


def gen_anomalies():
    rng = random.Random(7709037461355351849)
    used = {}          # ch_name -> set(did)
    anoms = []
    exact_decl = None  # exact5000 预留票
    # 预留一张 Amazon US 报关单金额=100,000.00 供 exact5000 判例
    us_pool = [d for d in DECLS if d["ch_name"] == "Amazon US"]
    # 选单价最高的票改金额为100,000.00，数量按 原单价 折算保持 量×价≈金额
    exact_decl = max(us_pool, key=lambda d: d["unit"])
    exact_decl["amount"] = Decimal("100000.00")
    exact_decl["qty"] = max(1, int(exact_decl["amount"] / exact_decl["unit"]))
    used.setdefault("Amazon US", set()).add(exact_decl["did"])

    for idx, (ch_name, tcode, prm) in enumerate(ANOMALY_PLAN):
        used.setdefault(ch_name, set())
        an = dict(idx=idx, eid=f"EX-2025-{idx + 1:04d}", ch=ch_name,
                  type=tcode, type_name=ATYPE[tcode][0], days=0, missing=0,
                  diff=Decimal("0"), rate=Decimal("0"), decl=None,
                  found=None, status="", desc="")
        if prm.get("mode") == "exact5000":
            assert ch_name == "Amazon US"
            an["decl"] = exact_decl
            an["rate"] = Decimal("0.05")
            an["diff"] = q2(exact_decl["amount"] * an["rate"])   # =5000.00
            assert an["diff"] == Decimal("5000.00")
        elif prm.get("mode") == "zero":
            d = decl_candidates(ch_name, used[ch_name], rng)[0]
            an["decl"] = d
            an["rate"] = Decimal("0")
            an["diff"] = Decimal("0")
        elif prm.get("mode") == "rounding":
            d, r, diff, raw = find_rounding_case(ch_name, used[ch_name], rng,
                                                 prm["lo"], prm["hi"])
            an["decl"], an["rate"], an["diff"] = d, r, diff
            an["rounding_raw"] = raw
        else:
            if tcode in ("TAX", "HS"):
                d, r, diff = pick_decl_and_rate(ch_name, used[ch_name], rng,
                                                prm["lo"], prm["hi"])
                an["decl"], an["rate"], an["diff"] = d, r, diff
            else:
                d = decl_candidates(ch_name, used[ch_name], rng)[0]
                an["decl"] = d
                if tcode == "INS":
                    an["days"] = prm["days"]
                elif tcode == "DOC":
                    an["missing"] = prm["missing"]
        used[ch_name].add(an["decl"]["did"])
        anoms.append(an)
    return anoms, used


ANOMS, ANOM_USED = gen_anomalies()
assert len(ANOMS) == N_ANOM == 26
# 每渠道异常数=配额
for c in CHANNELS:
    got = sum(1 for a in ANOMS if a["ch"] == c[1])
    want = sum(c[4].values())
    assert got == want, (c[1], got, want)

# ---- 分级（与交付物公式同口径）----
def grade_of(a):
    t, d, h, k = a["type"], a["diff"], a["days"], a["missing"]
    if (t == "INS" and h > INS_SEVERE_DAYS) or \
       (t == "TAX" and d > G_TAX_SEVERE) or \
       (t == "HS" and d > G_HS_SEVERE):
        return "严重"
    if (t == "INS" and h > INS_HIGH_DAYS) or \
       (t == "TAX" and d > G_TAX_HIGH) or \
       (t == "HS" and d > G_HS_HIGH) or \
       (t == "DOC" and k >= DOC_HIGH_MISSING):
        return "重要"
    return "一般"


ROUTE_OF = {"严重": "R1", "重要": "R2", "一般": "R3"}
ROUTE_NAME = {"R1": "立即整改+合规升级", "R2": "限期整改+复核验证", "R3": "常规补正+月度归档"}
ROUTE_LIMIT = {"R1": "24小时响应", "R2": "30日时限", "R3": "当月归档"}
ROUTE_DEPT = {"R1": "关务合规部+法务部", "R2": "关务运营部+渠道运营", "R3": "报关操作组"}
SEV_ORDER = {"严重": 3, "重要": 2, "一般": 1}

# ---- 异常说明、发现日期、处置状态 ----
def anomaly_desc(a):
    d = a["decl"]
    if a["type"] == "DOC":
        names = random.Random(a["idx"] * 31 + 7).sample(DOC_POOL, a["missing"])
        return f"出口报关单证不齐：缺失{'、'.join(names)}等{a['missing']}项单证，发票与报关单信息核对不一致"
    if a["type"] == "INS":
        reasons = ["单证与货物品名规格疑义触发查验", "HS归类疑义重点查验",
                   "品名申报与实际货物不符抽查", "随机抽查+化验检测"]
        return f"海关查验扣留{a['days']}天：{random.Random(a['idx'] * 17 + 3).choice(reasons)}，滞港费按日累计"
    if a["type"] == "TAX":
        return (f"完税价格/税率核定争议：海关核定补税差异USD {a['diff']:.2f}，"
                f"复核税费率差{float(a['rate']) * 100:.2f}%")
    if a["type"] == "HS":
        wrong, corr = HS_CONFUSE.get(d["hs"], ("—", "—"))
        if a["rate"] == 0:
            return (f"HS编码归类错误：申报{d['hs']}复核应归入相邻编码，"
                    f"两归类税率相同，无税费敞口，限期更正申报")
        return (f"HS编码归类错误：申报{d['hs']}复核应归{wrong}，"
                f"税率差{float(a['rate']) * 100:.2f}%，敞口USD {a['diff']:.2f}")
    return ""


rng_status = random.Random(7709037)
for a in ANOMS:
    a["found"] = min(a["decl"]["date"] + timedelta(days=rng_status.randint(2, 20)),
                     REPORT_DATE)
    a["grade"] = grade_of(a)
    a["route"] = ROUTE_OF[a["grade"]]
    a["route_name"] = ROUTE_NAME[a["route"]]
    a["route_limit"] = ROUTE_LIMIT[a["route"]]
    a["route_dept"] = ROUTE_DEPT[a["route"]]
    # 发现日期边界判例：最后一条异常钉在报告日
    if a["idx"] == N_ANOM - 1:
        a["found"] = REPORT_DATE
    w = {"严重": [("待整改", 0.4), ("整改中", 0.4), ("已闭环", 0.2)],
         "重要": [("整改中", 0.5), ("已闭环", 0.5)],
         "一般": [("已闭环", 0.85), ("整改中", 0.15)]}[a["grade"]]
    a["status"] = pick_weighted(rng_status, [(s, p) for s, p in w])
    a["desc"] = anomaly_desc(a)
    d = a["decl"]
    # 报关状态与异常类型/处置状态联动
    if a["type"] == "DOC":
        d["status"] = "补单放行"
    elif a["type"] == "INS":
        d["status"] = "查验扣留中" if a["status"] == "待整改" else "查验后放行"
    elif a["type"] == "TAX":
        d["status"] = "补税核定放行"
    elif a["type"] == "HS":
        d["status"] = "归类复核放行"

# 金额勾稽：TAX/HS 差异=ROUND(货值×税率差,2)；DOC/INS 差异=0
for a in ANOMS:
    if a["type"] in ("TAX", "HS"):
        assert a["diff"] == q2(a["decl"]["amount"] * a["rate"]), a["eid"]
    else:
        assert a["diff"] == 0 and a["rate"] == 0
    if a["type"] != "INS":
        assert a["days"] == 0
    if a["type"] != "DOC":
        assert a["missing"] == 0

# 分级计数断言（工程目标）
grade_cnt = Counter(a["grade"] for a in ANOMS)
type_cnt = Counter(a["type"] for a in ANOMS)
route_cnt = Counter(a["route"] for a in ANOMS)
assert grade_cnt == {"严重": 4, "重要": 10, "一般": 12}, grade_cnt
assert type_cnt == {"DOC": 8, "INS": 7, "TAX": 6, "HS": 5}, type_cnt
assert route_cnt == {"R1": 4, "R2": 10, "R3": 12}, route_cnt
# 恰压线判例存在性
assert any(a["type"] == "TAX" and a["diff"] == Decimal("5000.00") for a in ANOMS)
assert any(a["type"] == "INS" and a["days"] == 10 for a in ANOMS)
assert any(a["type"] == "INS" and a["days"] == 5 for a in ANOMS)
assert any(a["type"] == "DOC" and a["missing"] == 3 for a in ANOMS)
assert any(a["type"] == "HS" and a["rate"] == 0 and a["diff"] == 0 for a in ANOMS)
assert any("rounding_raw" in a for a in ANOMS)
rounding_case = next(a for a in ANOMS if "rounding_raw" in a)
# 渠道异常率
ch_rate = {}
for c in CHANNELS:
    n_decl = c[3]
    n_an = sum(1 for a in ANOMS if a["ch"] == c[1])
    ch_rate[c[1]] = pct6_ratio(n_an, n_decl)
assert ch_rate["TikTok Shop"] == 0.05, ch_rate   # 恰=5%判正常
ch_verdict = {c[1]: ("异常率偏高" if D(ch_rate[c[1]]) > RATE_HIGH else "正常") for c in CHANNELS}
assert sum(1 for v in ch_verdict.values() if v == "异常率偏高") == 4

# ============================================================
# 五、多维聚合（类型/渠道/目的国/分级/路由）与闭合断言
# ============================================================
def agg_anoms(rows):
    return dict(
        count=len(rows),
        value=q2(sum(a["decl"]["amount"] for a in rows)),
        diff=q2(sum(a["diff"] for a in rows)),
        days=sum(a["days"] for a in rows),
        missing=sum(a["missing"] for a in rows),
    )


type_agg = {t: agg_anoms([a for a in ANOMS if a["type"] == t]) for t in ATYPE_CODES}
ch_agg = {c[1]: agg_anoms([a for a in ANOMS if a["ch"] == c[1]]) for c in CHANNELS}
dest_agg = {dc: agg_anoms([a for a in ANOMS if a["decl"]["dest"] == dc]) for dc in DEST_CODES}
sev_agg = {s: agg_anoms([a for a in ANOMS if a["grade"] == s]) for s in ("严重", "重要", "一般")}
route_agg = {r: agg_anoms([a for a in ANOMS if a["route"] == r]) for r in ("R1", "R2", "R3")}

# 类型占比（按事件数）与主要类型判定
tot_anom = len(ANOMS)
for t in ATYPE_CODES:
    type_agg[t]["share"] = pct6_ratio(type_agg[t]["count"], tot_anom)
    type_agg[t]["avg_diff"] = q2(type_agg[t]["diff"] / type_agg[t]["count"]) \
        if type_agg[t]["count"] else Decimal("0")
    type_agg[t]["verdict"] = "主要异常类型" if D(type_agg[t]["share"]) >= TYPE_MAIN_SHARE else "一般异常类型"
# 渠道/目的国异常率与判定
decl_cnt_ch = {c[1]: c[3] for c in CHANNELS}
decl_cnt_dest = {dc: sum(1 for d in DECLS if d["dest"] == dc) for dc in DEST_CODES}
for c in CHANNELS:
    a = ch_agg[c[1]]
    a["rate"] = ch_rate[c[1]]
    a["verdict"] = ch_verdict[c[1]]
    a["avg_days"] = q2(D(a["days"]) / D(a["count"])) if a["count"] else Decimal("0")
for dc in DEST_CODES:
    a = dest_agg[dc]
    a["rate"] = pct6_ratio(a["count"], decl_cnt_dest[dc])
    a["verdict"] = "异常率偏高" if D(a["rate"]) > RATE_HIGH else "正常"
    a["decl_cnt"] = decl_cnt_dest[dc]
    a["avg_days"] = q2(D(a["days"]) / D(a["count"])) if a["count"] else Decimal("0")
for s in ("严重", "重要", "一般"):
    sev_agg[s]["route"] = ROUTE_OF[s]
for r in ("R1", "R2", "R3"):
    route_agg[r]["avg_days"] = q2(D(route_agg[r]["days"]) / D(route_agg[r]["count"])) \
        if route_agg[r]["count"] else Decimal("0")

# 全局合计
TOT_VALUE = q2(sum(a["decl"]["amount"] for a in ANOMS))
TOT_DIFF = q2(sum(a["diff"] for a in ANOMS))
TOT_DAYS = sum(a["days"] for a in ANOMS)
TOT_MISSING = sum(a["missing"] for a in ANOMS)
TOT_DECL_AMT = q2(sum(d["amount"] for d in DECLS))
TOT_DECL_QTY = sum(d["qty"] for d in DECLS)

# 闭合断言：五层×五指标必须一致
assert len(ANOMS) == sum(t["count"] for t in type_agg.values()) == \
    sum(c["count"] for c in ch_agg.values()) == \
    sum(d["count"] for d in dest_agg.values()) == \
    sum(s["count"] for s in sev_agg.values()) == \
    sum(r["count"] for r in route_agg.values()) == N_ANOM
assert TOT_VALUE == q2(sum(t["value"] for t in type_agg.values())) == \
    q2(sum(c["value"] for c in ch_agg.values())) == \
    q2(sum(d["value"] for d in dest_agg.values())) == \
    q2(sum(s["value"] for s in sev_agg.values())) == \
    q2(sum(r["value"] for r in route_agg.values()))
assert TOT_DIFF == q2(sum(t["diff"] for t in type_agg.values())) == \
    q2(sum(c["diff"] for c in ch_agg.values())) == \
    q2(sum(d["diff"] for d in dest_agg.values())) == \
    q2(sum(s["diff"] for s in sev_agg.values())) == \
    q2(sum(r["diff"] for r in route_agg.values()))
assert TOT_DAYS == sum(t["days"] for t in type_agg.values()) == \
    sum(c["days"] for c in ch_agg.values()) == \
    sum(d["days"] for d in dest_agg.values()) == \
    sum(s["days"] for s in sev_agg.values()) == \
    sum(r["days"] for r in route_agg.values())
assert TOT_MISSING == sum(t["missing"] for t in type_agg.values()) == \
    sum(c["missing"] for c in ch_agg.values()) == \
    sum(d["missing"] for d in dest_agg.values()) == \
    sum(s["missing"] for s in sev_agg.values()) == \
    sum(r["missing"] for r in route_agg.values())
# 报关单层闭合：渠道/目的国报关单数合计=180；异常报关单数=26
assert sum(decl_cnt_ch.values()) == N_DECL
assert sum(decl_cnt_dest.values()) == N_DECL
assert sum(ch_agg[c[1]]["count"] for c in CHANNELS) == \
    sum(dest_agg[dc]["count"] for dc in DEST_CODES) == N_ANOM
# 复核差异勾稽：TAX/HS 记录 复核=ROUND(金额×税率差) 与 差异USD 一致
n_taxhs = sum(1 for a in ANOMS if a["type"] in ("TAX", "HS"))
assert n_taxhs == 11
assert all(q2(a["decl"]["amount"] * a["rate"]) == a["diff"]
           for a in ANOMS if a["type"] in ("TAX", "HS"))

print("decls:", N_DECL, "| anoms:", N_ANOM,
      "| grades:", dict(grade_cnt), "| types:", dict(type_cnt))
print("totals: value", TOT_VALUE, "| diff", TOT_DIFF, "| days", TOT_DAYS,
      "| missing", TOT_MISSING)
print("channels:", {c[1]: (ch_agg[c[1]]["count"], ch_rate[c[1]], ch_verdict[c[1]])
                    for c in CHANNELS})
print("dest:", {dc: (dest_agg[dc]["count"], dest_agg[dc]["rate"], dest_agg[dc]["verdict"])
                for dc in DEST_CODES})
print("types:", {t: (type_agg[t]["count"], type_agg[t]["share"], type_agg[t]["verdict"])
                 for t in ATYPE_CODES})
print("sev:", {s: sev_agg[s]["count"] for s in sev_agg},
      "| routes:", {r: route_agg[r]["count"] for r in route_agg})
print("rounding case:", rounding_case["eid"], rounding_case["decl"]["did"],
      rounding_case["decl"]["amount"], rounding_case["rate"],
      rounding_case["diff"], rounding_case.get("rounding_raw"))

# ============================================================
# 六、附件01 出口清关异常识别任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务范围"
scope_rows = [
    ["核算期间", f"{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}（共{PERIOD_DAYS}天，含首尾）",
     "报关单总数", f"{N_DECL}票"],
    ["销售渠道", "5个：Amazon US / Amazon EU / 独立站 / TikTok Shop / Mercado Libre",
     "目的国/地区", "9个：美国、德国、法国、英国、意大利、澳大利亚、日本、巴西、墨西哥"],
    ["出口口岸", "6个：上海浦东、宁波舟山、深圳盐田、广州南沙、青岛、天津滨海",
     "异常类型", "4类：单证异常、查验扣留、税费争议、HS归类错误"],
    ["异常分级", "3档：严重、重要、一般（阈值见附件02）",
     "处置路由", "R1立即整改+合规升级 / R2限期整改+复核验证 / R3常规补正+月度归档（见附件02、05）"],
    ["币种口径", "申报金额统一USD；税费争议差异USD为海关核定口径",
     "复核节点", f"报关员自查{date(2025,10,31).isoformat()}→口岸复核{date(2025,11,3).isoformat()}→合规终审{REPORT_DATE.isoformat()}"],
    ["责任部门", "关务合规部牵头，渠道运营与报关操作组协同，财务法务部复核税费争议",
     "归集要求", "异常事件→类型→渠道→目的国→分级五级闭合，计数与金额差异必须为0"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], scope_rows,
            widths=[12, 62, 12, 62],
            title=f"{ENTITY} · 附件01 出口清关异常识别任务总账",
            notes=["口径：本期覆盖5渠道9目的国180票出口报关单；异常识别规则见附件02，报关明细见附件03，异常台账见附件04，单证与查验规则见附件05。"])
ws2 = wb.create_sheet("指标口径")
metric_rows = [
    ["异常事件数", "清关异常事件台账记录数；每票异常报关单对应1条异常事件（按主要异常类型归集）"],
    ["涉及货值USD", "异常事件所属报关单的申报总值USD；同一报关单仅1条异常事件，不重复计值"],
    ["税费争议差异USD", "TAX为海关核定补税差异；HS为ROUND(申报金额×复核税费率差,2)测算敞口；DOC/INS为0"],
    ["查验扣留天数", "INS类海关查验实际扣留天数；非查验类为0"],
    ["缺失单证数", "DOC类缺失/不符单证项数；非单证类为0"],
    ["渠道/目的国异常率", "该渠道/目的国异常事件数÷该渠道/目的国报关单数，保留6位小数；>5.00%判异常率偏高，恰=5.00%判正常"],
    ["异常分级", "按附件02分级阈值：金额影响与扣留天数取最高适用档，恰压线按低档"],
    ["处置路由", "按附件02路由矩阵：严重→R1、重要→R2、一般→R3"],
]
write_table(ws2, 1, ["指标", "口径说明"], metric_rows, widths=[20, 110],
            title=f"{ENTITY} · 附件01 清关异常识别指标口径")
wb.save(os.path.join(ATT, "附件01_出口清关异常识别任务总账.xlsx"))
print("att01 done")

# ============================================================
# 七、附件02 出口清关异常分类与判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "异常类型定义"
type_rows = []
for t in ATYPE_CODES:
    name, desc = ATYPE[t]
    metric = {"DOC": "缺失单证数", "INS": "查验扣留天数", "TAX": "税费争议差异USD", "HS": "HS归类差异USD"}[t]
    unit = {"DOC": "项", "INS": "天", "TAX": "USD", "HS": "USD"}[t]
    type_rows.append([t, name, desc, metric, unit])
write_table(ws, 1, ["类型编码", "异常类型", "类型定义", "主要判定指标", "度量单位"], type_rows,
            widths=[10, 12, 72, 18, 10],
            title=f"{ENTITY} · 附件02 四类出口清关异常定义",
            notes=["口径：每票报关单按主要异常类型归集1条异常事件；金额影响口径见附件01指标口径与本附件分级阈值表。"])
ws2 = wb.create_sheet("分级阈值")
grade_rows = [
    ["查验扣留天数（INS类）", "扣留天数>10天", "5天<扣留天数≤10天", "扣留天数≤5天"],
    ["税费争议差异USD（TAX类）", "差异>5000.00", "1000.00<差异≤5000.00", "差异≤1000.00"],
    ["HS归类差异USD（HS类）", "差异>3000.00", "500.00<差异≤3000.00", "差异≤500.00"],
    ["缺失单证数（DOC类）", "不适用（单证异常无严重档）", "缺失单证≥3项", "缺失单证1~2项"],
    ["复合判定规则", "同一异常事件适用多个维度时取最高适用档；恰压线按低档（严格大于才升档）",
     "DOC类恰=3项按≥口径判重要", "金额/天数恰=阈值判低一档"],
]
write_table(ws2, 1, ["判定维度", "严重", "重要", "一般"], grade_rows,
            widths=[30, 40, 40, 40],
            title=f"{ENTITY} · 附件02 异常分级阈值（严重/重要/一般）",
            notes=["口径：TAX/HS差异=ROUND(申报金额USD×复核税费率差,2)；INS扣留天数按海关实际扣留日历日计；DOC缺失单证按缺失/不符项数计。"])
ws3 = wb.create_sheet("处置路由规则")
route_rows = [
    ["R1", "立即整改+合规升级", "严重", "24小时响应", "关务合规部+法务部",
     "当日启动整改，合规部出具整改方案，闭环前法务部介入复核"],
    ["R2", "限期整改+复核验证", "重要", "30日时限", "关务运营部+渠道运营",
     "限期完成补正/复核/归类更正，渠道运营验证放行结果并归档"],
    ["R3", "常规补正+月度归档", "一般", "当月归档", "报关操作组",
     "常规补正流程处理，月度打包归档并纳入报关质量统计"],
]
write_table(ws3, 1, ["路由编码", "路由名称", "适用分级", "响应时限", "责任部门", "闭环要求"],
            route_rows, widths=[9, 20, 10, 12, 24, 60],
            title=f"{ENTITY} · 附件02 异常处置路由矩阵",
            notes=["口径：分级→路由为唯一映射（严重→R1、重要→R2、一般→R3）；超时未闭环按附件05升级规则执行。"])
wb.save(os.path.join(ATT, "附件02_出口清关异常分类与判定规范.xlsx"))
print("att02 done")

# ============================================================
# 八、附件03 出口报关单明细台账（180行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "报关单明细"
rows = []
for d in DECLS:
    rows.append([d["did"], d["date"], d["ch_name"], d["dest"], d["port_name"],
                 d["hs"], d["pname"], d["qty"], d["amount"], d["ccy"],
                 d["mode"], d["carrier"], d["status"], d["evidence"]])
write_table(ws, 1,
            ["报关单号", "出口日期", "渠道", "目的国", "口岸", "HS编码", "申报品名",
             "申报数量件", "申报金额USD", "币制", "运输方式", "承运人", "报关状态", "证据位置"],
            rows,
            fmts={2: DATE_FMT, 8: INT_FMT, 9: NUM2_FMT},
            widths=[13, 12, 13, 9, 12, 10, 20, 11, 14, 7, 11, 11, 12, 42],
            title=f"{ENTITY} · 附件03 出口报关单明细台账（{N_DECL}票，{PERIOD_DAYS}天）",
            notes=["口径：申报金额USD为报关单申报总值；报关状态含异常处置结果；异常判定所需字段（单证/查验/税费/HS）分散在附件03-05，须交叉核对。"],
            bold_last=True)
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["报关单号", "单一窗口出口报关单号，全局唯一，按渠道+日期排序编号"],
    ["出口日期", "报关单申报出口日期，全部落在核算期2025-09-01~2025-10-30内"],
    ["渠道", "Amazon US / Amazon EU / 独立站 / TikTok Shop / Mercado Libre 五类"],
    ["目的国", "货物最终目的国/地区代码（US/DE/FR/UK/IT/AU/JP/BR/MX）"],
    ["口岸", "实际申报出口岸（中国出口报关地）"],
    ["HS编码", "申报使用的6位HS编码，与附件04商品归类标准核对"],
    ["申报品名", "报关单申报品名，母婴快消品类"],
    ["申报数量件", "报关数量（最小销售单位件/套/个）"],
    ["申报金额USD", "报关申报总值（FOB口径，USD），异常涉及货值取本字段"],
    ["币制", "申报币种，本期全部为USD"],
    ["运输方式", "海运整柜/海运拼箱/空运"],
    ["承运人", "实际承运船公司/航司"],
    ["报关状态", "正常放行/补单放行/查验扣留中/查验后放行/补税核定放行/归类复核放行"],
    ["证据位置", "单一窗口+口岸+日期+报关单号，可回查原始单证"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件03 报关单明细台账字段口径")
wb.save(os.path.join(ATT, "附件03_出口报关单明细台账.xlsx"))
print("att03 done")

# ============================================================
# 九、附件04 清关异常事件台账（26行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "异常事件明细"
rows = []
for a in ANOMS:
    d = a["decl"]
    rows.append([a["eid"], d["did"], a["ch"], d["dest"], a["type_name"], a["desc"],
                 d["amount"], a["days"], a["diff"], a["rate"], a["missing"],
                 a["found"], a["status"]])
    assert d["amount"] == q2(d["amount"])
write_table(ws, 1,
            ["异常编号", "报关单号", "渠道", "目的国", "异常类型", "异常说明",
             "涉及货值USD", "查验扣留天数", "税费争议差异USD", "复核税费率差",
             "缺失单证数", "发现日期", "处置状态"],
            rows,
            fmts={2: None, 7: NUM2_FMT, 8: INT_FMT, 9: NUM2_FMT, 10: PCT2_FMT,
                  11: INT_FMT, 12: DATE_FMT},
            widths=[13, 13, 13, 9, 12, 60, 14, 12, 16, 12, 11, 12, 10],
            title=f"{ENTITY} · 附件04 清关异常事件台账（{N_ANOM}条）",
            notes=["口径：每票异常报关单对应1条异常事件；涉及货值USD=报关单申报总值；复核税费率差仅TAX/HS类非零（小数口径，Excel按百分比显示）；TAX差异为海关核定额，HS差异=ROUND(货值×税率差,2)。"],
            bold_last=True)
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["异常编号", "清关异常事件编号，全局唯一，按发现顺序编号"],
    ["报关单号", "关联出口报关单号，与附件03一一对应"],
    ["渠道/目的国", "取自关联报关单，与附件03一致"],
    ["异常类型", "单证异常/查验扣留/税费争议/HS归类错误四类之一"],
    ["异常说明", "异常事实描述，含查验原因/核定差异/归类复核结论"],
    ["涉及货值USD", "关联报关单申报总值USD，用于分级与汇总"],
    ["查验扣留天数", "INS类海关实际扣留日历日；其他类型为0"],
    ["税费争议差异USD", "TAX类海关核定补税差异；HS类归类税率差敞口；其他类型为0"],
    ["复核税费率差", "TAX/HS类适用税率差（小数，小数0.05=5%）；其他类型为0"],
    ["缺失单证数", "DOC类缺失/不符单证项数；其他类型为0"],
    ["发现日期", "异常被口岸复核/海关通知发现的日期"],
    ["处置状态", "待整改/整改中/已闭环"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件04 清关异常事件台账字段口径")
wb.save(os.path.join(ATT, "附件04_清关异常事件台账.xlsx"))
print("att04 done")

# ============================================================
# 十、附件05 出口清关单证与查验规则规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "出口单证清单"
doc_rows = [
    ["商业发票", "全部出口报关", "缺失或与报关单金额/品名不符即计缺陷", "报关前补齐", "报关操作组"],
    ["装箱单", "全部出口报关", "缺失或件数/毛重与发票不符即计缺陷", "报关前补齐", "报关操作组"],
    ["产地证", "享惠税收协定/客户要求场景", "协定项下申报缺失即计缺陷", "报关前补开", "关务专员"],
    ["销售合同", "全部出口报关", "缺失或买方信息与发票不符即计缺陷", "报关前补齐", "渠道运营"],
    ["装运凭证", "全部出口报关", "提单/运单信息与发票不符即计缺陷", "船期确认后补齐", "物流运营"],
    ["报关单", "全部出口报关", "申报要素缺失或与单证不符即计缺陷", "申报前校验", "报关操作组"],
    ["原产地证明", "目的国清关需要场景", "目的国要求而缺失即计缺陷", "随货补寄", "关务专员"],
]
write_table(ws, 1, ["单证名称", "适用场景", "缺失/不符判定", "补正要求", "责任岗位"], doc_rows,
            widths=[14, 26, 52, 18, 14],
            title=f"{ENTITY} · 附件05 出口报关单证清单与缺失判定",
            notes=["口径：单票报关单缺失/不符单证按项计数，≥1项即构成单证异常；缺陷项数见附件04异常台账。"])
ws2 = wb.create_sheet("查验与扣留规则")
insp_rows = [
    ["查验触发", "单证与货物品名/规格疑义、HS归类疑义、目的国重点品类抽查、随机抽查"],
    ["扣留计天", "自海关扣留通知日至实际放行通知日，按日历日计；查验后放行当日不计入扣留天数"],
    ["滞港影响", "扣留期间产生的码头/堆存/滞期费用按承运人结算单实际发生额归集"],
    ["查验类型", "机检放行不计异常；X光机/开箱查验/化验检测且扣留≥1天计查验扣留异常"],
    ["扣留升级", "扣留>10天自动升级R1路由；5<扣留≤10天按重要分级R2路由"],
    ["证据留存", "查验通知书、扣留凭证、放行单、滞港费结算单全部归档备查"],
]
write_table(ws2, 1, ["规则主题", "规则内容"], insp_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件05 海关查验与扣留处理规则")
ws3 = wb.create_sheet("归类与税费口径")
hs_rows = [
    ["HS归类复核", "申报HS编码与商品归类标准（附件04商品口径）不一致即构成HS归类错误；应归入编码以归类复核结论为准"],
    ["复核税费率差", "TAX类为完税价格/税率核定调整折算税率差；HS类为正确归类税率-申报税率；小数口径"],
    ["税费差异计算", "TAX/HS类税费争议差异USD=ROUND(申报金额USD×复核税费率差,2)，ROUND_HALF_UP保留2位"],
    ["差异勾稽", "异常台账税费争议差异USD应等于复核测算值；不一致须回查海关核定书"],
    ["归类申诉", "归类错误经复核确认的，限期向海关申请归类预裁定或更正申报"],
]
write_table(ws3, 1, ["规则主题", "规则内容"], hs_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件05 HS归类复核与税费争议口径")
ws4 = wb.create_sheet("时限与升级")
tl_rows = [
    ["发现上报", "异常发现后24小时内录入异常台账并上报渠道运营+关务专员"],
    ["分级时限", "R1严重异常24小时响应；R2重要异常30日整改时限；R3一般异常当月归档"],
    ["超时升级", "超时未闭环自动升级一级处置路由，并抄送关务合规部"],
    ["月度复盘", "每月5日前完成上月异常清单复盘，异常率>5%渠道专项约谈"],
    ["归档要求", "异常单证、查验凭证、核定书、整改记录统一归档，保存期不少于3年"],
]
write_table(ws4, 1, ["规则主题", "规则内容"], tl_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件05 异常处置时限与升级规则")
wb.save(os.path.join(ATT, "附件05_出口清关单证与查验规则规范.xlsx"))
print("att05 done")

# ============================================================
# 十一、交付物：出口清关异常识别与分级处置底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "清关异常识别结论总览"
ws_det = wb.create_sheet("报关单明细归集")
ws_an = wb.create_sheet("清关异常事件归集")
ws_typ = wb.create_sheet("异常类型分析")
ws_ch = wb.create_sheet("渠道异常分析")
ws_ds = wb.create_sheet("目的国异常分析")
ws_sr = wb.create_sheet("异常分级与处置路由")
ws_cls = wb.create_sheet("归集闭合校验")
ws_rep = wb.create_sheet("清关异常识别报告")

DET = "'报关单明细归集'"
AN = "'清关异常事件归集'"
TYP = "'异常类型分析'"
CHN = "'渠道异常分析'"
DST = "'目的国异常分析'"
SRD = "'异常分级与处置路由'"
CLS = "'归集闭合校验'"
D_FIRST, D_LAST = 4, 4 + N_DECL - 1                    # 4..183
A_FIRST, A_LAST = 4, 4 + N_ANOM - 1                    # 4..29
TY_FIRST, TY_LAST = 4, 4 + len(ATYPE_CODES) - 1        # 4..7
CH_FIRST, CH_LAST = 4, 4 + len(CHANNELS) - 1           # 4..8
DS_FIRST, DS_LAST = 4, 4 + len(DEST_CODES) - 1         # 4..12
SV_FIRST, SV_LAST = 4, 4 + 3 - 1                       # 分级块 4..6
RT_FIRST, RT_LAST = 11, 11 + 3 - 1                     # 路由块 11..13
RD = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"
RA = lambda col: f"{AN}!${col}${A_FIRST}:${col}${A_LAST}"

# ---- Sheet2 报关单明细归集 ----
det_head = ["报关单号", "出口日期", "渠道", "目的国", "口岸", "HS编码", "申报品名",
            "申报数量件", "申报金额USD", "币制", "运输方式", "承运人", "报关状态",
            "是否异常", "关联异常编号"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 出口报关单明细归集（{N_DECL}票，{PERIOD_DAYS}天）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
for i, d in enumerate(DECLS, D_FIRST):
    vals = [
        d["did"], d["date"], d["ch_name"], d["dest"], d["port_name"], d["hs"],
        d["pname"], d["qty"], d["amount"], d["ccy"], d["mode"], d["carrier"],
        d["status"],
        (f"=IF(COUNTIF({AN}!$B${A_FIRST}:$B${A_LAST},A{i})>0,\"异常\",\"正常\")",
         "异常" if any(a["decl"]["did"] == d["did"] for a in ANOMS) else "正常"),
        (f"=IF(N{i}=\"正常\",\"—\",INDEX({AN}!$A${A_FIRST}:$A${A_LAST},"
         f"MATCH(A{i},{AN}!$B${A_FIRST}:$B${A_LAST},0)))",
         next((a["eid"] for a in ANOMS if a["decl"]["did"] == d["did"]), "—")),
    ]
    fmts = {2: DATE_FMT, 8: INT_FMT, 9: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
dtr = D_LAST + 1
put(ws_det, dtr, 1, "合计", bold=True)
put(ws_det, dtr, 8, (f"=SUM(H{D_FIRST}:H{D_LAST})", TOT_DECL_QTY), fmt=INT_FMT, bold=True)
put(ws_det, dtr, 9, (f"=SUM(I{D_FIRST}:I{D_LAST})", TOT_DECL_AMT), fmt=NUM2_FMT, bold=True)
put(ws_det, dtr, 14, (f"=COUNTIF(N{D_FIRST}:N{D_LAST},\"异常\")", N_ANOM),
    fmt=INT_FMT, bold=True)
put(ws_det, dtr, 15, "—", bold=True)
autowidth(ws_det, [13, 12, 13, 9, 12, 10, 20, 11, 14, 7, 11, 11, 13, 10, 13])
wrap_all(ws_det)
print("decl sheet done")

# ---- Sheet3 清关异常事件归集 ----
an_head = ["异常编号", "关联报关单号", "渠道", "目的国", "异常类型", "异常说明",
           "涉及货值USD", "查验扣留天数", "税费争议差异USD", "复核税费率差",
           "缺失单证数", "发现日期", "异常分级", "处置路由编码", "处置路由名称",
           "处置状态", "复核税费差异USD", "勾稽判定"]
for ccol, h in enumerate(an_head, 1):
    put(ws_an, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_an.cell(row=1, column=1,
           value=f"{ENTITY} · 清关异常事件归集（{N_ANOM}条，分级与路由公式化）").font = TITLE_FONT
ws_an.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(an_head))
for i, a in enumerate(ANOMS, A_FIRST):
    d = a["decl"]
    grade_f = (f"=IF(OR(AND(E{i}=\"查验扣留\",H{i}>10),AND(E{i}=\"税费争议\",I{i}>5000),"
               f"AND(E{i}=\"HS归类错误\",I{i}>3000)),\"严重\",IF(OR("
               f"AND(E{i}=\"查验扣留\",H{i}>5),AND(E{i}=\"税费争议\",I{i}>1000),"
               f"AND(E{i}=\"HS归类错误\",I{i}>500),AND(E{i}=\"单证异常\",K{i}>=3)),"
               f"\"重要\",\"一般\"))")
    vals = [
        a["eid"], d["did"],
        (f"=VLOOKUP($B{i},{DET}!$A${D_FIRST}:$I${D_LAST},3,0)", d["ch_name"]),
        (f"=VLOOKUP($B{i},{DET}!$A${D_FIRST}:$I${D_LAST},4,0)", d["dest"]),
        a["type_name"], a["desc"],
        (f"=VLOOKUP($B{i},{DET}!$A${D_FIRST}:$I${D_LAST},9,0)", d["amount"]),
        a["days"], a["diff"], a["rate"], a["missing"], a["found"],
        (grade_f, a["grade"]),
        (f"=IF(M{i}=\"严重\",\"R1\",IF(M{i}=\"重要\",\"R2\",\"R3\"))", a["route"]),
        (f"=IF(N{i}=\"R1\",\"立即整改+合规升级\",IF(N{i}=\"R2\",\"限期整改+复核验证\","
         f"\"常规补正+月度归档\"))", a["route_name"]),
        a["status"],
        (f"=IF(OR(E{i}=\"税费争议\",E{i}=\"HS归类错误\"),ROUND(G{i}*J{i},2),0)",
         q2(d["amount"] * a["rate"]) if a["type"] in ("TAX", "HS") else 0),
        (f"=IF(OR(E{i}=\"税费争议\",E{i}=\"HS归类错误\"),"
         f"IF(ABS(Q{i}-I{i})<0.005,\"一致\",\"不一致\"),\"—\")",
         "一致" if a["type"] in ("TAX", "HS") else "—"),
    ]
    fmts = {7: NUM2_FMT, 8: INT_FMT, 9: NUM2_FMT, 10: PCT2_FMT, 11: INT_FMT,
            12: DATE_FMT, 17: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_an, i, col, val, fmt=fmts.get(col))
atr = A_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None),
        (f"=SUM(G{A_FIRST}:G{A_LAST})", TOT_VALUE, NUM2_FMT),
        (f"=SUM(H{A_FIRST}:H{A_LAST})", TOT_DAYS, INT_FMT),
        (f"=SUM(I{A_FIRST}:I{A_LAST})", TOT_DIFF, NUM2_FMT),
        (None, None, None),
        (f"=SUM(K{A_FIRST}:K{A_LAST})", TOT_MISSING, INT_FMT),
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (None, None, None),
        (f"=SUM(Q{A_FIRST}:Q{A_LAST})", TOT_DIFF, NUM2_FMT),
        (f"=COUNTIF(R{A_FIRST}:R{A_LAST},\"一致\")", n_taxhs, INT_FMT),
], 1):
    if f:
        put(ws_an, atr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_an, atr, col, cache if cache is not None else "", bold=True)
put(ws_an, atr, 1, "合计", bold=True)
autowidth(ws_an, [13, 13, 13, 9, 12, 56, 14, 11, 15, 11, 11, 12, 10, 10, 20, 10, 14, 10])
wrap_all(ws_an)
print("anomaly sheet done")

# ---- Sheet4 异常类型分析 ----
typ_head = ["异常类型", "类型编码", "异常事件数", "涉及货值合计USD", "税费争议差异合计USD",
            "扣留天数合计", "缺失单证数合计", "事件占比", "平均税费差异USD", "判定"]
for ccol, h in enumerate(typ_head, 1):
    put(ws_typ, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_typ.cell(row=1, column=1, value=f"{ENTITY} · 异常类型识别分析（{len(ATYPE_CODES)}类）").font = TITLE_FONT
ws_typ.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(typ_head))
for ri, t in enumerate(ATYPE_CODES, TY_FIRST):
    a = type_agg[t]
    vals = [
        ATYPE[t][0], t,
        (f"=COUNTIFS({RA('E')},A{ri})", a["count"]),
        (f"=SUMIFS({RA('G')},{RA('E')},A{ri})", a["value"]),
        (f"=SUMIFS({RA('I')},{RA('E')},A{ri})", a["diff"]),
        (f"=SUMIFS({RA('H')},{RA('E')},A{ri})", a["days"]),
        (f"=SUMIFS({RA('K')},{RA('E')},A{ri})", a["missing"]),
        (f"=IF(SUM($C${TY_FIRST}:$C${TY_LAST})>0,ROUND(C{ri}/SUM($C${TY_FIRST}:$C${TY_LAST}),6),0)",
         a["share"]),
        (f"=IF(C{ri}>0,ROUND(E{ri}/MAX(C{ri},1),2),0)", a["avg_diff"]),
        (f"=IF(H{ri}>={TYPE_MAIN_SHARE},\"主要异常类型\",\"一般异常类型\")", a["verdict"]),
    ]
    fmts = {3: INT_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: INT_FMT, 7: INT_FMT,
            8: PCT6_FMT, 9: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_typ, ri, col, val, fmt=fmts.get(col))
ttr = TY_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None),
        (f"=SUM(C{TY_FIRST}:C{TY_LAST})", N_ANOM, INT_FMT),
        (f"=SUM(D{TY_FIRST}:D{TY_LAST})", TOT_VALUE, NUM2_FMT),
        (f"=SUM(E{TY_FIRST}:E{TY_LAST})", TOT_DIFF, NUM2_FMT),
        (f"=SUM(F{TY_FIRST}:F{TY_LAST})", TOT_DAYS, INT_FMT),
        (f"=SUM(G{TY_FIRST}:G{TY_LAST})", TOT_MISSING, INT_FMT),
        (f"=ROUND(C{ttr}/SUM($C${TY_FIRST}:$C${TY_LAST}),6)", 1.0, PCT6_FMT),
        (f"=IF(C{ttr}>0,ROUND(E{ttr}/MAX(C{ttr},1),2),0)", q2(TOT_DIFF / N_ANOM), NUM2_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_typ, ttr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_typ, ttr, col, cache if cache is not None else "", bold=True)
put(ws_typ, ttr, 1, "合计", bold=True)
autowidth(ws_typ, [12, 10, 11, 16, 18, 12, 13, 10, 16, 13])
wrap_all(ws_typ)
print("type sheet done")

# ---- Sheet5 渠道异常分析 ----
ch_head = ["渠道", "报关单数", "异常事件数", "异常率", "涉及货值合计USD",
           "税费争议差异合计USD", "扣留天数合计", "缺失单证数合计", "平均扣留天数", "判定"]
for ccol, h in enumerate(ch_head, 1):
    put(ws_ch, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_ch.cell(row=1, column=1,
           value=f"{ENTITY} · 渠道异常分析（{len(CHANNELS)}渠道，阈值>5.00%）").font = TITLE_FONT
ws_ch.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ch_head))
for ri, c in enumerate(CHANNELS, CH_FIRST):
    name = c[1]
    a = ch_agg[name]
    vals = [
        name,
        (f"=COUNTIFS({RD('C')},A{ri})", decl_cnt_ch[name]),
        (f"=COUNTIFS({RA('C')},A{ri})", a["count"]),
        (f"=IF(B{ri}>0,ROUND(C{ri}/B{ri},6),0)", a["rate"]),
        (f"=SUMIFS({RA('G')},{RA('C')},A{ri})", a["value"]),
        (f"=SUMIFS({RA('I')},{RA('C')},A{ri})", a["diff"]),
        (f"=SUMIFS({RA('H')},{RA('C')},A{ri})", a["days"]),
        (f"=SUMIFS({RA('K')},{RA('C')},A{ri})", a["missing"]),
        (f"=IF(C{ri}>0,ROUND(G{ri}/MAX(C{ri},1),2),0)", a["avg_days"]),
        (f"=IF(D{ri}>{RATE_HIGH},\"异常率偏高\",\"正常\")", a["verdict"]),
    ]
    fmts = {2: INT_FMT, 3: INT_FMT, 4: PCT6_FMT, 5: NUM2_FMT, 6: NUM2_FMT,
            7: INT_FMT, 8: INT_FMT, 9: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_ch, ri, col, val, fmt=fmts.get(col))
ctr = CH_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None),
        (f"=SUM(B{CH_FIRST}:B{CH_LAST})", N_DECL, INT_FMT),
        (f"=SUM(C{CH_FIRST}:C{CH_LAST})", N_ANOM, INT_FMT),
        (f"=IF(B{ctr}>0,ROUND(C{ctr}/B{ctr},6),0)", pct6_ratio(N_ANOM, N_DECL), PCT6_FMT),
        (f"=SUM(E{CH_FIRST}:E{CH_LAST})", TOT_VALUE, NUM2_FMT),
        (f"=SUM(F{CH_FIRST}:F{CH_LAST})", TOT_DIFF, NUM2_FMT),
        (f"=SUM(G{CH_FIRST}:G{CH_LAST})", TOT_DAYS, INT_FMT),
        (f"=SUM(H{CH_FIRST}:H{CH_LAST})", TOT_MISSING, INT_FMT),
        (f"=IF(C{ctr}>0,ROUND(G{ctr}/MAX(C{ctr},1),2),0)",
         q2(D(TOT_DAYS) / D(N_ANOM)), NUM2_FMT),
        (f"=COUNTIF(J{CH_FIRST}:J{CH_LAST},\"异常率偏高\")",
         sum(1 for c in CHANNELS if ch_agg[c[1]]["verdict"] == "异常率偏高"), INT_FMT),
], 1):
    if f:
        put(ws_ch, ctr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_ch, ctr, col, cache if cache is not None else "", bold=True)
put(ws_ch, ctr, 1, "合计", bold=True)
autowidth(ws_ch, [13, 10, 11, 10, 16, 18, 12, 13, 12, 12])
wrap_all(ws_ch)
print("channel sheet done")

# ---- Sheet6 目的国异常分析 ----
ds_head = ["目的国", "报关单数", "异常事件数", "异常率", "涉及货值合计USD",
           "税费争议差异合计USD", "扣留天数合计", "缺失单证数合计", "平均扣留天数", "判定"]
for ccol, h in enumerate(ds_head, 1):
    put(ws_ds, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_ds.cell(row=1, column=1,
           value=f"{ENTITY} · 目的国异常分析（{len(DEST_CODES)}目的国，阈值>5.00%）").font = TITLE_FONT
ws_ds.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ds_head))
for ri, dc in enumerate(DEST_CODES, DS_FIRST):
    a = dest_agg[dc]
    vals = [
        dc,
        (f"=COUNTIFS({RD('D')},A{ri})", decl_cnt_dest[dc]),
        (f"=COUNTIFS({RA('D')},A{ri})", a["count"]),
        (f"=IF(B{ri}>0,ROUND(C{ri}/B{ri},6),0)", a["rate"]),
        (f"=SUMIFS({RA('G')},{RA('D')},A{ri})", a["value"]),
        (f"=SUMIFS({RA('I')},{RA('D')},A{ri})", a["diff"]),
        (f"=SUMIFS({RA('H')},{RA('D')},A{ri})", a["days"]),
        (f"=SUMIFS({RA('K')},{RA('D')},A{ri})", a["missing"]),
        (f"=IF(C{ri}>0,ROUND(G{ri}/MAX(C{ri},1),2),0)", a["avg_days"]),
        (f"=IF(D{ri}>{RATE_HIGH},\"异常率偏高\",\"正常\")", a["verdict"]),
    ]
    fmts = {2: INT_FMT, 3: INT_FMT, 4: PCT6_FMT, 5: NUM2_FMT, 6: NUM2_FMT,
            7: INT_FMT, 8: INT_FMT, 9: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_ds, ri, col, val, fmt=fmts.get(col))
dtr2 = DS_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None),
        (f"=SUM(B{DS_FIRST}:B{DS_LAST})", N_DECL, INT_FMT),
        (f"=SUM(C{DS_FIRST}:C{DS_LAST})", N_ANOM, INT_FMT),
        (f"=IF(B{dtr2}>0,ROUND(C{dtr2}/B{dtr2},6),0)", pct6_ratio(N_ANOM, N_DECL), PCT6_FMT),
        (f"=SUM(E{DS_FIRST}:E{DS_LAST})", TOT_VALUE, NUM2_FMT),
        (f"=SUM(F{DS_FIRST}:F{DS_LAST})", TOT_DIFF, NUM2_FMT),
        (f"=SUM(G{DS_FIRST}:G{DS_LAST})", TOT_DAYS, INT_FMT),
        (f"=SUM(H{DS_FIRST}:H{DS_LAST})", TOT_MISSING, INT_FMT),
        (f"=IF(C{dtr2}>0,ROUND(G{dtr2}/MAX(C{dtr2},1),2),0)",
         q2(D(TOT_DAYS) / D(N_ANOM)), NUM2_FMT),
        (f"=COUNTIF(J{DS_FIRST}:J{DS_LAST},\"异常率偏高\")",
         sum(1 for dc in DEST_CODES if dest_agg[dc]["verdict"] == "异常率偏高"), INT_FMT),
], 1):
    if f:
        put(ws_ds, dtr2, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_ds, dtr2, col, cache if cache is not None else "", bold=True)
put(ws_ds, dtr2, 1, "合计", bold=True)
autowidth(ws_ds, [10, 10, 11, 10, 16, 18, 12, 13, 12, 12])
wrap_all(ws_ds)
print("dest sheet done")

# ---- Sheet7 异常分级与处置路由 ----
ws_sr.cell(row=1, column=1,
           value=f"{ENTITY} · 异常分级与处置路由（分级公式化，路由唯一映射）").font = TITLE_FONT
ws_sr.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
put(ws_sr, 3, 1, "一、分级汇总", bold=True)
for ccol, h in enumerate(["异常分级", "异常事件数", "涉及货值合计USD", "税费争议差异合计USD",
                          "扣留天数合计", "缺失单证数合计", "对应路由编码", "路由名称", "响应时限"], 1):
    put(ws_sr, 4, ccol, h, bold=True, fill=HDR_FILL)
for ri, g in enumerate(("严重", "重要", "一般"), SV_FIRST):
    a = sev_agg[g]
    vals = [
        g,
        (f"=COUNTIFS({RA('M')},A{ri})", a["count"]),
        (f"=SUMIFS({RA('G')},{RA('M')},A{ri})", a["value"]),
        (f"=SUMIFS({RA('I')},{RA('M')},A{ri})", a["diff"]),
        (f"=SUMIFS({RA('H')},{RA('M')},A{ri})", a["days"]),
        (f"=SUMIFS({RA('K')},{RA('M')},A{ri})", a["missing"]),
        (f"=IF(A{ri}=\"严重\",\"R1\",IF(A{ri}=\"重要\",\"R2\",\"R3\"))", a["route"]),
        (f"=IF(G{ri}=\"R1\",\"立即整改+合规升级\",IF(G{ri}=\"R2\",\"限期整改+复核验证\","
         f"\"常规补正+月度归档\"))", ROUTE_NAME[a["route"]]),
        (f"=IF(G{ri}=\"R1\",\"24小时响应\",IF(G{ri}=\"R2\",\"30日时限\",\"当月归档\"))",
         ROUTE_LIMIT[a["route"]]),
    ]
    fmts = {2: INT_FMT, 3: NUM2_FMT, 4: NUM2_FMT, 5: INT_FMT, 6: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_sr, ri, col, val, fmt=fmts.get(col))
svr = SV_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, "合计", None),
        (f"=SUM(B{SV_FIRST}:B{SV_LAST})", N_ANOM, INT_FMT),
        (f"=SUM(C{SV_FIRST}:C{SV_LAST})", TOT_VALUE, NUM2_FMT),
        (f"=SUM(D{SV_FIRST}:D{SV_LAST})", TOT_DIFF, NUM2_FMT),
        (f"=SUM(E{SV_FIRST}:E{SV_LAST})", TOT_DAYS, INT_FMT),
        (f"=SUM(F{SV_FIRST}:F{SV_LAST})", TOT_MISSING, INT_FMT),
        (None, "—", None), (None, "—", None), (None, "—", None),
], 1):
    if f:
        put(ws_sr, svr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_sr, svr, col, cache, bold=True)
put(ws_sr, svr, 1, "合计", bold=True)

put(ws_sr, 10, 1, "二、路由明细", bold=True)
for ccol, h in enumerate(["路由编码", "路由名称", "覆盖分级", "异常事件数",
                          "涉及货值合计USD", "税费争议差异合计USD", "平均扣留天数",
                          "责任部门", "闭环要求"], 1):
    put(ws_sr, 11, ccol, h, bold=True, fill=HDR_FILL)
ROUTE_CLOSE = {
    "R1": "当日启动整改，合规部出具整改方案，闭环前法务部介入复核",
    "R2": "限期完成补正/复核/归类更正，渠道运营验证放行结果并归档",
    "R3": "常规补正流程处理，月度打包归档并纳入报关质量统计",
}
for ri, r in enumerate(("R1", "R2", "R3"), RT_FIRST):
    a = route_agg[r]
    vals = [
        r, ROUTE_NAME[r],
        (f"=IF(A{ri}=\"R1\",\"严重\",IF(A{ri}=\"R2\",\"重要\",\"一般\"))",
         {"R1": "严重", "R2": "重要", "R3": "一般"}[r]),
        (f"=COUNTIFS({RA('N')},A{ri})", a["count"]),
        (f"=SUMIFS({RA('G')},{RA('N')},A{ri})", a["value"]),
        (f"=SUMIFS({RA('I')},{RA('N')},A{ri})", a["diff"]),
        (f"=IF(D{ri}>0,ROUND(SUMIFS({RA('H')},{RA('N')},A{ri})/MAX(D{ri},1),2),0)",
         a["avg_days"]),
        ROUTE_DEPT[r], ROUTE_CLOSE[r],
    ]
    fmts = {4: INT_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_sr, ri, col, val, fmt=fmts.get(col))
autowidth(ws_sr, [10, 20, 12, 11, 16, 18, 12, 24, 52])
wrap_all(ws_sr)
print("sev/route sheet done")

# ---- Sheet8 归集闭合校验 ----
ws_cls.cell(row=1, column=1,
            value=f"{ENTITY} · 归集闭合校验（明细/类型/渠道/目的国/分级五层×五指标）").font = TITLE_FONT
ws_cls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
for ccol, h in enumerate(["校验项目", "明细层", "类型层", "渠道层", "目的国层",
                          "分级层", "最大绝对差", "判定"], 1):
    put(ws_cls, 3, ccol, h, bold=True, fill=HDR_FILL)
# 各层在各指标上的取数位置：(sheet_ref, col, rows, agg)
L_DET = AN
L_TYP = TYP
L_CHN = CHN
L_DST = DST
L_SRV = SRD
# 指标 → (明细列/函数, 类型层列, 渠道层列, 目的国层列, 分级层列, fmt, cache)
METRICS = [
    ("异常事件数", "A", "C", "C", "C", "B", INT_FMT,
     ("COUNTA", N_ANOM), ("SUM", N_ANOM), ("SUM", N_ANOM), ("SUM", N_ANOM), ("SUM", N_ANOM)),
    ("涉及货值合计USD", "G", "D", "E", "E", "C", NUM2_FMT,
     ("SUM", TOT_VALUE), ("SUM", TOT_VALUE), ("SUM", TOT_VALUE), ("SUM", TOT_VALUE), ("SUM", TOT_VALUE)),
    ("税费争议差异合计USD", "I", "E", "F", "F", "D", NUM2_FMT,
     ("SUM", TOT_DIFF), ("SUM", TOT_DIFF), ("SUM", TOT_DIFF), ("SUM", TOT_DIFF), ("SUM", TOT_DIFF)),
    ("查验扣留天数合计", "H", "F", "G", "G", "E", INT_FMT,
     ("SUM", TOT_DAYS), ("SUM", TOT_DAYS), ("SUM", TOT_DAYS), ("SUM", TOT_DAYS), ("SUM", TOT_DAYS)),
    ("缺失单证数合计", "K", "G", "H", "H", "F", INT_FMT,
     ("SUM", TOT_MISSING), ("SUM", TOT_MISSING), ("SUM", TOT_MISSING), ("SUM", TOT_MISSING), ("SUM", TOT_MISSING)),
]
CLS_LAST = 3 + len(METRICS)
for mi, (label, dcol, tcol, ccol_, dcol2, scol, fmt, *caches) in enumerate(METRICS, 4):
    det_fn, det_rng = ("COUNTA", f"{L_DET}!${dcol}${A_FIRST}:${dcol}${A_LAST}") \
        if dcol == "A" else ("SUM", f"{L_DET}!${dcol}${A_FIRST}:${dcol}${A_LAST}")
    cells = [
        (f"={det_fn}({det_rng})", caches[0][1]),
        (f"=SUM({L_TYP}!${tcol}${TY_FIRST}:${tcol}${TY_LAST})", caches[1][1]),
        (f"=SUM({L_CHN}!${ccol_}${CH_FIRST}:${ccol_}${CH_LAST})", caches[2][1]),
        (f"=SUM({L_DST}!${dcol2}${DS_FIRST}:${dcol2}${DS_LAST})", caches[3][1]),
        (f"=SUM({L_SRV}!${scol}${SV_FIRST}:${scol}${SV_LAST})", caches[4][1]),
    ]
    for col, (f, cache) in enumerate(cells, 2):
        put(ws_cls, mi, col, (f, cache), fmt=fmt)
    if fmt == INT_FMT:
        g_f = f"=MAX(ABS(B{mi}-C{mi}),ABS(B{mi}-D{mi}),ABS(B{mi}-E{mi}),ABS(B{mi}-F{mi}))"
        g_cache = 0
    else:
        g_f = (f"=ROUND(MAX(ABS(B{mi}-C{mi}),ABS(B{mi}-D{mi}),ABS(B{mi}-E{mi}),"
               f"ABS(B{mi}-F{mi})),2)")
        g_cache = 0.0
    put(ws_cls, mi, 7, (g_f, g_cache), fmt=fmt)
    put(ws_cls, mi, 8, (f"=IF(G{mi}=0,\"闭合\",\"不闭合\")", "闭合"), bold=True)
put(ws_cls, CLS_LAST + 1, 1, "报关单层闭合校验", bold=True)
for ccol, h in enumerate(["项目", "报关单明细层", "渠道层", "目的国层",
                          "最大绝对差", "判定"], 1):
    put(ws_cls, CLS_LAST + 2, ccol, h, bold=True, fill=HDR_FILL)
sub_rows = [
    ("报关单总数", N_DECL, N_DECL, N_DECL),
    ("异常报关单数", N_ANOM, N_ANOM, N_ANOM),
]
for ri, (label, b_cache, c_cache, d_cache) in enumerate(sub_rows, CLS_LAST + 3):
    put(ws_cls, ri, 1, label)
    if label == "报关单总数":
        put(ws_cls, ri, 2, (f"=COUNTA({DET}!$A${D_FIRST}:$A${D_LAST})", b_cache), fmt=INT_FMT)
    else:
        put(ws_cls, ri, 2, (f"=COUNTIF({DET}!$N${D_FIRST}:$N${D_LAST},\"异常\")", b_cache), fmt=INT_FMT)
    put(ws_cls, ri, 3, (f"=SUM({CHN}!$B${CH_FIRST}:$B${CH_LAST})" if label == "报关单总数"
                        else f"=SUM({CHN}!$C${CH_FIRST}:$C${CH_LAST})", c_cache), fmt=INT_FMT)
    put(ws_cls, ri, 4, (f"=SUM({DST}!$B${DS_FIRST}:$B${DS_LAST})" if label == "报关单总数"
                        else f"=SUM({DST}!$C${DS_FIRST}:$C${DS_LAST})", d_cache), fmt=INT_FMT)
    put(ws_cls, ri, 5, (f"=ROUND(MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(C{ri}-D{ri})),2)",
                        0.0), fmt=NUM2_FMT)
    put(ws_cls, ri, 6, (f"=IF(E{ri}=0,\"闭合\",\"不闭合\")", "闭合"), bold=True)
CLS_SUB_LAST = CLS_LAST + 3 + len(sub_rows) - 1
autowidth(ws_cls, [22, 14, 14, 14, 14, 14, 14, 10])
wrap_all(ws_cls)
print("closure sheet done")

# ---- Sheet1 清关异常识别结论总览 ----
t_main = max(ATYPE_CODES, key=lambda t: (type_agg[t]["count"], -ATYPE_CODES.index(t)))
main_type_name = ATYPE[t_main][0]
main_type_share = type_agg[t_main]["share"]
n_high_ch = sum(1 for c in CHANNELS if ch_agg[c[1]]["verdict"] == "异常率偏高")
n_high_dst = sum(1 for dc in DEST_CODES if dest_agg[dc]["verdict"] == "异常率偏高")
status_cnt = Counter(a["status"] for a in ANOMS)
GRADE_ORDER = ("严重", "重要", "一般")

ws_sum.cell(row=1, column=1,
            value=f"{ENTITY} · 出口清关异常识别结论总览（{PERIOD_START}~{PERIOD_END}）").font = TITLE_FONT
ws_sum.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径说明"], 1):
    put(ws_sum, 3, ccol, h, bold=True, fill=HDR_FILL)

sum_specs = [
    ("核算期间天数",
     (f"=DATE({PERIOD_END.year},{PERIOD_END.month},{PERIOD_END.day})-"
      f"DATE({PERIOD_START.year},{PERIOD_START.month},{PERIOD_START.day})+1"),
     PERIOD_DAYS, "天", f"{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}含首尾"),
    ("出口报关单总数", f"=COUNTA({DET}!$A${D_FIRST}:$A${D_LAST})",
     N_DECL, "票", "附件03出口报关单明细台账"),
    ("清关异常事件数", f"=COUNTA({AN}!$A${A_FIRST}:$A${A_LAST})",
     N_ANOM, "条", "附件04清关异常事件台账"),
    ("异常报关单数", f"=COUNTIF({DET}!$N${D_FIRST}:$N${D_LAST},\"异常\")",
     N_ANOM, "票", "每票异常报关单对应1条异常事件，不重复计值"),
    ("整体异常率", f"=IF(B5>0,ROUND(B6/B5,6),0)",
     pct6_ratio(N_ANOM, N_DECL), "比例", "异常事件数÷报关单总数，保留6位小数"),
    ("涉及货值合计USD", f"=SUM({AN}!$G${A_FIRST}:$G${A_LAST})",
     TOT_VALUE, "USD", "异常事件所属报关单申报总值合计"),
    ("税费争议差异合计USD", f"=SUM({AN}!$I${A_FIRST}:$I${A_LAST})",
     TOT_DIFF, "USD", "TAX海关核定差异+HS税率差敞口"),
    ("查验扣留天数合计", f"=SUM({AN}!$H${A_FIRST}:$H${A_LAST})",
     TOT_DAYS, "天", "INS类海关实际扣留日历日合计"),
    ("缺失单证数合计", f"=SUM({AN}!$K${A_FIRST}:$K${A_LAST})",
     TOT_MISSING, "项", "DOC类缺失/不符单证项数合计"),
    ("主要异常类型",
     (f"=INDEX({TYP}!$A${TY_FIRST}:$A${TY_LAST},MATCH(MAX({TYP}!$C${TY_FIRST}:$C${TY_LAST}),"
      f"{TYP}!$C${TY_FIRST}:$C${TY_LAST},0))"),
     main_type_name, "—", "异常事件数最多的类型"),
    ("主要异常类型占比",
     (f"=IF(SUM({TYP}!$C${TY_FIRST}:$C${TY_LAST})>0,"
      f"ROUND(MAX({TYP}!$C${TY_FIRST}:$C${TY_LAST})/SUM({TYP}!$C${TY_FIRST}:$C${TY_LAST}),6),0)"),
     main_type_share, "比例", "主要类型事件数÷异常事件总数"),
    ("严重异常数", f"=COUNTIF({AN}!$M${A_FIRST}:$M${A_LAST},\"严重\")",
     grade_cnt["严重"], "条", "按附件02分级阈值判严重"),
    ("重要异常数", f"=COUNTIF({AN}!$M${A_FIRST}:$M${A_LAST},\"重要\")",
     grade_cnt["重要"], "条", "按附件02分级阈值判重要"),
    ("一般异常数", f"=COUNTIF({AN}!$M${A_FIRST}:$M${A_LAST},\"一般\")",
     grade_cnt["一般"], "条", "按附件02分级阈值判一般"),
    ("异常率偏高渠道数", f"=COUNTIF({CHN}!$J${CH_FIRST}:$J${CH_LAST},\"异常率偏高\")",
     n_high_ch, "个", "渠道异常率>5.00%判偏高，恰=5.00%判正常"),
    ("边界判例", None,
     "TikTok Shop（异常率恰=5.000000%判正常）", "—",
     "另：INS扣留恰10天/5天、TAX差异恰5000.00、DOC缺失恰3项、HS税率差=0均按附件02边界规则判定"),
    ("R1路由事件数", f"=COUNTIF({AN}!$N${A_FIRST}:$N${A_LAST},\"R1\")",
     route_cnt["R1"], "条", "严重→R1立即整改+合规升级"),
    ("复核勾稽一致数", f"=COUNTIF({AN}!$R${A_FIRST}:$R${A_LAST},\"一致\")",
     n_taxhs, "条", "TAX/HS类复核差异=ROUND(金额×税率差,2)与台账差异一致"),
    ("复核勾稽不一致数", f"=COUNTIF({AN}!$R${A_FIRST}:$R${A_LAST},\"不一致\")",
     0, "条", "不一致数应为0，否则回查海关核定书"),
    ("最大归集闭合差",
     (f"=MAX({CLS}!$G$4:$G${CLS_LAST},{CLS}!$E${CLS_LAST + 2}:$E${CLS_SUB_LAST})"),
     0.0, "USD/项", "明细/类型/渠道/目的国/分级五层+报关单层闭合最大绝对差"),
    ("全部闭合", f"=IF(B23=0,\"是\",\"否\")",
     "是", "—", "最大归集闭合差=0即全部闭合"),
    ("待整改异常数", f"=COUNTIF({AN}!$P${A_FIRST}:$P${A_LAST},\"待整改\")",
     status_cnt.get("待整改", 0), "条", "异常处置状态=待整改"),
    ("整改中异常数", f"=COUNTIF({AN}!$P${A_FIRST}:$P${A_LAST},\"整改中\")",
     status_cnt.get("整改中", 0), "条", "异常处置状态=整改中"),
    ("已闭环异常数", f"=COUNTIF({AN}!$P${A_FIRST}:$P${A_LAST},\"已闭环\")",
     status_cnt.get("已闭环", 0), "条", "异常处置状态=已闭环"),
]
SUM_B_FMT = {5: PCT6_FMT, 8: PCT6_FMT, 10: PCT6_FMT, 14: PCT6_FMT, 19: None,
             24: None}
for ri, (label, val, cache, unit, note) in enumerate(sum_specs, 4):
    put(ws_sum, ri, 1, label)
    if val is None:
        put(ws_sum, ri, 2, cache)
    else:
        put(ws_sum, ri, 2, (val, cache), fmt=SUM_B_FMT.get(ri))
    put(ws_sum, ri, 3, unit)
    put(ws_sum, ri, 4, note)
autowidth(ws_sum, [22, 34, 8, 80])
wrap_all(ws_sum)
print("summary sheet done")

# ---- Sheet9 清关异常识别报告 ----
ws_rep.cell(row=1, column=1,
            value=f"{ENTITY} · 出口清关异常识别报告（{REPORT_DATE.isoformat()}）").font = TITLE_FONT
ws_rep.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)

ch_line = "；".join(
    f"{c[1]}：{decl_cnt_ch[c[1]]}票/{ch_agg[c[1]]['count']}异常/"
    f"{pct6_disp(ch_agg[c[1]]['count'], decl_cnt_ch[c[1]])}"
    f"（{ch_agg[c[1]]['verdict']}）" for c in CHANNELS)
dst_line = "；".join(
    f"{dc}（{DEST_NAMES[dc]}）：{decl_cnt_dest[dc]}票/{dest_agg[dc]['count']}异常/"
    f"{pct6_disp(dest_agg[dc]['count'], decl_cnt_dest[dc])}"
    f"（{dest_agg[dc]['verdict']}）" for dc in DEST_CODES)
type_line = "；".join(
    f"{ATYPE[t][0]}{type_agg[t]['count']}条（占比{pct6_disp(type_agg[t]['count'], N_ANOM)}，"
    f"{type_agg[t]['verdict']}）" for t in ATYPE_CODES)
sev_line = "；".join(f"{g}{sev_agg[g]['count']}条→{sev_agg[g]['route']}"
                     f"（{ROUTE_NAME[sev_agg[g]['route']]}）" for g in GRADE_ORDER)
rt_line = "；".join(f"{r}路由{route_agg[r]['count']}条" for r in ("R1", "R2", "R3"))
st_line = "；".join(f"{s}{status_cnt.get(s, 0)}条" for s in ("待整改", "整改中", "已闭环"))
hs_zero = [a for a in ANOMS if a["type"] == "HS" and a["rate"] == 0]

report_sections = [
    ("一、报告说明",
     f"核算期间{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}（共{PERIOD_DAYS}天），"
     f"覆盖{len(CHANNELS)}个销售渠道（Amazon US/Amazon EU/独立站/TikTok Shop/Mercado Libre）、"
     f"{len(DEST_CODES)}个目的国/地区、{len(PORT_NAME)}个出口口岸的{N_DECL}票出口报关单。"
     f"识别规则依据附件02《出口清关异常分类与判定规范》，单证与查验口径依据附件05，"
     f"报关与异常事实依据附件03、附件04。本报告为中国出口报关侧清关异常识别结论，"
     f"不含目的国清关拒收/退运事项（与T6专项区隔）。"),
    ("二、异常识别总体结论",
     f"共识别清关异常事件{N_ANOM}条，涉及异常报关单{N_ANOM}票（每票1条事件），"
     f"整体异常率{pct6_disp(N_ANOM, N_DECL)}。涉及货值合计{TOT_VALUE} USD，"
     f"税费争议差异合计{TOT_DIFF} USD，查验扣留合计{TOT_DAYS}天，"
     f"缺失单证合计{TOT_MISSING}项。四类异常分布：{type_line}。"
     f"分级结果：{sev_line}。处置路由分布：{rt_line}。"),
    ("三、渠道维度分析",
     f"各渠道异常率：{ch_line}。判定阈值为异常率>5.00%（恰=5.00%判正常）。"
     f"共{n_high_ch}个渠道异常率偏高，建议对偏高渠道开展报关单证与HS归类专项复核；"
     f"TikTok Shop异常率恰=5.000000%（1票/20票），按恰压线规则判正常，纳入持续监测。"),
    ("四、目的国维度分析",
     f"各目的国异常率：{dst_line}。共{n_high_dst}个目的国异常率偏高。"
     f"日本、意大利票量小（分别{decl_cnt_dest['JP']}票、{decl_cnt_dest['IT']}票），"
     f"异常率波动大，建议扩样本复核后再定性；美国、巴西票量大且异常率居前，"
     f"建议优先排查渠道侧单证与归类问题。"),
    ("五、分级与处置执行",
     f"分级→路由为唯一映射：严重→R1（24小时响应）、重要→R2（30日时限）、"
     f"一般→R3（当月归档）。当前处置状态：{st_line}。"
     f"R1类4条须当日启动整改并由法务部介入复核；R2类10条限期完成补正/复核/归类更正；"
     f"R3类12条常规补正并月度归档。超时未闭环按附件05自动升级一级路由。"),
    ("六、归集闭合与勾稽校验",
     f"明细/类型/渠道/目的国/分级五层归集在事件数、涉及货值、税费差异、扣留天数、"
     f"缺失单证数五项指标上最大绝对差为0，报关单层（总数{N_DECL}票、异常{N_ANOM}票）"
     f"亦闭合。TAX/HS类{n_taxhs}条复核勾稽（复核差异=ROUND(申报金额×复核税费率差,2)）"
     f"全部一致，不一致0条。"),
    ("七、边界判例与复核说明",
     f"恰压线判例：TikTok Shop渠道异常率恰=5.000000%判正常；INS类扣留恰10天判重要"
     f"（>10天才严重）、恰5天判一般；TAX类差异恰5000.00 USD判重要（>5000才严重）；"
     f"DOC类缺失恰3项按≥口径判重要；HS类税率差=0无敞口判一般（共{len(hs_zero)}条）。"
     f"ROUND_HALF_UP边界：{rounding_case['eid']}（报关单{rounding_case['decl']['did']}，"
     f"申报金额{rounding_case['decl']['amount']} USD×税率差{float(rounding_case['rate']) * 100:.2f}%"
     f"，原始值{rounding_case.get('rounding_raw')}→差异{rounding_case['diff']} USD）。"),
    ("八、处置建议",
     "1）R1严重异常4条当日闭环并复盘根因，涉及渠道启动合规升级；"
     f"2）DOC类8条为主要异常类型（占比{pct6_disp(type_agg['DOC']['count'], N_ANOM)}），"
     "建议固化报关前单证校验SOP，"
     "发票/装箱单/产地证三项设为强制校验；"
     "3）INS类7条累计扣留53天，建议对高扣留渠道建立查验预警与滞港费归集机制；"
     "4）TAX/HS类11条合计敞口16,437.74 USD，建议复核完税价格与HS归类，"
     "HS误码更正限期内向海关申请归类预裁定；"
     "5）日本、意大利等小票量目的国扩样本复核，避免小样本误判；"
     "6）月度归档并纳入报关质量统计，异常率>5%渠道专项约谈。"),
]
r = 3
for heading, body in report_sections:
    c1 = ws_rep.cell(row=r, column=1, value=heading)
    c1.font = Font(bold=True, size=11, color="1F4E78")
    c2 = ws_rep.cell(row=r, column=2, value=body)
    c2.alignment = Alignment(wrap_text=True, vertical="top")
    ws_rep.row_dimensions[r].height = max(60, 18 * (len(body) // 55 + body.count("\n") + 1))
    r += 1
autowidth(ws_rep, [16, 120])
print("report sheet done")

# ============================================================
# 十四、保存交付物并做公式缓存核对
# ============================================================
DELIV = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV, exist_ok=True)
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_出口清关异常识别与分级处置底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# ============================================================
# 十五、语义复核：重读交付物复算关键值
# ============================================================
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_dt2 = wb2["报关单明细归集"]
ws_an2 = wb2["清关异常事件归集"]
ws_ty2 = wb2["异常类型分析"]
ws_ch2 = wb2["渠道异常分析"]
ws_ds2 = wb2["目的国异常分析"]
ws_sr2 = wb2["异常分级与处置路由"]
ws_cl2 = wb2["归集闭合校验"]
ws_su2 = wb2["清关异常识别结论总览"]
ws_dt_v = wbv["报关单明细归集"]
ws_an_v = wbv["清关异常事件归集"]
ws_ty_v = wbv["异常类型分析"]
ws_ch_v = wbv["渠道异常分析"]
ws_ds_v = wbv["目的国异常分析"]
ws_sr_v = wbv["异常分级与处置路由"]
ws_cl_v = wbv["归集闭合校验"]
ws_su_v = wbv["清关异常识别结论总览"]

errors = []
# 1) 明细/异常行数
n_decl_rows = sum(1 for i in range(D_FIRST, D_LAST + 1)
                  if ws_dt_v.cell(row=i, column=1).value)
if n_decl_rows != N_DECL:
    errors.append(f"报关单明细行数 {n_decl_rows} != {N_DECL}")
n_an_rows = sum(1 for i in range(A_FIRST, A_LAST + 1)
                if ws_an_v.cell(row=i, column=1).value)
if n_an_rows != N_ANOM:
    errors.append(f"异常事件行数 {n_an_rows} != {N_ANOM}")
# 2) 明细层异常标记数=26
n_flag = sum(1 for i in range(D_FIRST, D_LAST + 1)
             if ws_dt_v.cell(row=i, column=14).value == "异常")
if n_flag != N_ANOM:
    errors.append(f"明细异常标记 {n_flag} != {N_ANOM}")
# 3) 异常层关键列回读：分级/路由/勾稽
for i, a in enumerate(ANOMS, A_FIRST):
    if ws_an_v.cell(row=i, column=13).value != a["grade"]:
        errors.append(f"异常{i}分级 {ws_an_v.cell(row=i, column=13).value} != {a['grade']}")
    if ws_an_v.cell(row=i, column=14).value != a["route"]:
        errors.append(f"异常{i}路由 {ws_an_v.cell(row=i, column=14).value} != {a['route']}")
    if ws_an_v.cell(row=i, column=7).value is None or \
            abs(D(ws_an_v.cell(row=i, column=7).value) - a["decl"]["amount"]) > Decimal("0.005"):
        errors.append(f"异常{i}涉及货值回读不符")
    if ws_an_v.cell(row=i, column=3).value != a["decl"]["ch_name"]:
        errors.append(f"异常{i}渠道VLOOKUP不符")
    if ws_an_v.cell(row=i, column=4).value != a["decl"]["dest"]:
        errors.append(f"异常{i}目的国VLOOKUP不符")
    exp_r = "一致" if a["type"] in ("TAX", "HS") else "—"
    if ws_an_v.cell(row=i, column=18).value != exp_r:
        errors.append(f"异常{i}勾稽判定 {ws_an_v.cell(row=i, column=18).value} != {exp_r}")
# 4) 各层合计=全局合计
if abs(D(ws_an_v.cell(row=A_LAST + 1, column=7).value) - TOT_VALUE) > Decimal("0.005"):
    errors.append("异常层货值合计与全局不符")
if abs(D(ws_ty_v.cell(row=TY_LAST + 1, column=4).value) - TOT_VALUE) > Decimal("0.005"):
    errors.append("类型层货值合计与全局不符")
if abs(D(ws_ch_v.cell(row=CH_LAST + 1, column=5).value) - TOT_VALUE) > Decimal("0.005"):
    errors.append("渠道层货值合计与全局不符")
if abs(D(ws_ds_v.cell(row=DS_LAST + 1, column=5).value) - TOT_VALUE) > Decimal("0.005"):
    errors.append("目的国层货值合计与全局不符")
if abs(D(ws_sr_v.cell(row=SV_LAST + 1, column=3).value) - TOT_VALUE) > Decimal("0.005"):
    errors.append("分级层货值合计与全局不符")
if D(ws_ty_v.cell(row=TY_LAST + 1, column=3).value) != N_ANOM:
    errors.append("类型层事件数合计不符")
if D(ws_ch_v.cell(row=CH_LAST + 1, column=3).value) != N_ANOM:
    errors.append("渠道层事件数合计不符")
if D(ws_ds_v.cell(row=DS_LAST + 1, column=3).value) != N_ANOM:
    errors.append("目的国层事件数合计不符")
# 5) 闭合校验全 0（主表G列 r4..CLS_LAST；子表E列 r CLS_LAST+3..CLS_SUB_LAST）
for i in list(range(4, CLS_LAST + 1)) + list(range(CLS_LAST + 3, CLS_SUB_LAST + 1)):
    cc = 7 if i <= CLS_LAST else 5
    v = ws_cl_v.cell(row=i, column=cc).value
    if v is None or abs(D(v)) > Decimal("0.005"):
        errors.append(f"闭合校验r{i}c{cc}差异非零: {v}")
# 6) 总览关键值
sum_checks = [
    (5, 2, N_DECL), (6, 2, N_ANOM), (7, 2, N_ANOM), (9, 2, TOT_VALUE),
    (10, 2, TOT_DIFF), (11, 2, TOT_DAYS), (12, 2, TOT_MISSING),
    (15, 2, grade_cnt["严重"]), (16, 2, grade_cnt["重要"]), (17, 2, grade_cnt["一般"]),
    (18, 2, n_high_ch), (20, 2, route_cnt["R1"]), (21, 2, n_taxhs), (22, 2, 0),
]
for rr, cc, exp in sum_checks:
    v = ws_su_v.cell(row=rr, column=cc).value
    if v is None or abs(D(v) - D(exp)) > Decimal("0.01"):
        errors.append(f"总览r{rr}={v} 期望{exp}")
for rr, exp in [(13, main_type_name), (24, "是")]:
    v = ws_su_v.cell(row=rr, column=2).value
    if v != exp:
        errors.append(f"总览r{rr}={v} 期望{exp}")
for rr, exp in [(8, pct6_ratio(N_ANOM, N_DECL)), (14, main_type_share)]:
    v = ws_su_v.cell(row=rr, column=2).value
    if v is None or abs(D(v) - D(exp)) > Decimal("0.000001"):
        errors.append(f"总览r{rr}比率 {v} != {exp}")
assert not errors, "语义复核失败: " + "; ".join(errors[:15])
print("semantic recheck OK")

# ============================================================
# 十六、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "period": f"{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}",
    "period_days": PERIOD_DAYS,
    "decl_count": N_DECL,
    "anomaly_count": N_ANOM,
    "channels": len(CHANNELS),
    "destinations": len(DEST_CODES),
    "ports": len(PORT_NAME),
    "anomaly_types": {t: type_agg[t]["count"] for t in ATYPE_CODES},
    "grades": {g: grade_cnt[g] for g in GRADE_ORDER},
    "routes": {r: route_cnt[r] for r in ("R1", "R2", "R3")},
    "total_value_usd": float(TOT_VALUE),
    "total_tax_diff_usd": float(TOT_DIFF),
    "total_hold_days": TOT_DAYS,
    "total_missing_docs": TOT_MISSING,
    "overall_anomaly_rate": float(pct6_ratio(N_ANOM, N_DECL)),
    "main_type": t_main,
    "main_type_share": float(main_type_share),
    "high_rate_channels": [c[1] for c in CHANNELS
                           if ch_agg[c[1]]["verdict"] == "异常率偏高"],
    "high_rate_dests": [dc for dc in DEST_CODES
                        if dest_agg[dc]["verdict"] == "异常率偏高"],
    "boundary_tiktok_rate": ch_rate["TikTok Shop"],
    "rounding_case": {"eid": rounding_case["eid"], "did": rounding_case["decl"]["did"],
                      "amount": float(rounding_case["decl"]["amount"]),
                      "rate": float(rounding_case["rate"]),
                      "raw": str(rounding_case.get("rounding_raw")),
                      "diff": float(rounding_case["diff"])},
    "attachments": [
        "附件01_出口清关异常识别任务总账.xlsx",
        "附件02_出口清关异常分类与判定规范.xlsx",
        "附件03_出口报关单明细台账.xlsx",
        "附件04_清关异常事件台账.xlsx",
        "附件05_出口清关单证与查验规则规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_出口清关异常识别与分级处置底稿.xlsx",
    "assertions": {
        "decls_eq_180": N_DECL == 180,
        "anoms_eq_26": N_ANOM == 26,
        "channels_eq_5": len(CHANNELS) == 5,
        "dests_eq_9": len(DEST_CODES) == 9,
        "grades_fixed": grade_cnt == {"严重": 4, "重要": 10, "一般": 12},
        "types_fixed": type_cnt == {"DOC": 8, "INS": 7, "TAX": 6, "HS": 5},
        "routes_fixed": route_cnt == {"R1": 4, "R2": 10, "R3": 12},
        "detail_value_eq_total": abs(sum(a["decl"]["amount"] for a in ANOMS) - TOT_VALUE) <= Decimal("0.005"),
        "five_layer_value_closed": all(
            abs(q2(sum(x["value"] for x in agg.values())) - TOT_VALUE) <= Decimal("0.005")
            for agg in (type_agg, ch_agg, dest_agg, sev_agg, route_agg)),
        "closure_all_zero": all(
            abs(D(ws_cl_v.cell(row=i, column=(7 if i <= CLS_LAST else 5)).value or 0))
            <= Decimal("0.005")
            for i in list(range(4, CLS_LAST + 1)) + list(range(CLS_LAST + 3, CLS_SUB_LAST + 1))),
        "tiktok_boundary_normal": ch_verdict["TikTok Shop"] == "正常" and ch_rate["TikTok Shop"] == 0.05,
        "high_channels_eq_4": n_high_ch == 4,
        "main_type_is_doc": t_main == "DOC" and D(main_type_share) >= TYPE_MAIN_SHARE,
        "taxhs_recheck_all_match": n_taxhs == 11 and all(
            q2(a["decl"]["amount"] * a["rate"]) == a["diff"]
            for a in ANOMS if a["type"] in ("TAX", "HS")),
        "boundary_cases_exist": all([
            any(a["type"] == "TAX" and a["diff"] == Decimal("5000.00") for a in ANOMS),
            any(a["type"] == "INS" and a["days"] == 10 for a in ANOMS),
            any(a["type"] == "INS" and a["days"] == 5 for a in ANOMS),
            any(a["type"] == "DOC" and a["missing"] == 3 for a in ANOMS),
            any(a["type"] == "HS" and a["rate"] == 0 for a in ANOMS),
        ]),
        "period_days_eq_60": PERIOD_DAYS == 60,
        "one_decl_one_anomaly": len({a["decl"]["did"] for a in ANOMS}) == N_ANOM,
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
