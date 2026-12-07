#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037534776577833 承运商管理工作流 > 比较承运商服务报价（P2，meta_hit=false）
场景：棉朵BloomBaby 2026-10 承运商年度协议续约招标报价比较——5 家候选承运商
      在华东/华南/西南/华北 4 个始发仓至全国 31 省的报价统一口径比较；
      覆盖首重续重、体积重系数、燃油附加、偏远附加、冷链附加、上门揽收、
      退货费、单票最低消费、SLA 时效、赔付上限、账期 11 个维度；
      按 3 类母婴包裹画像测算单票/月度/年度总成本，输出报价对比矩阵、
      性价比排序与议价建议。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/spec.json + tmp/stats.json
"""
import glob
import json
import os
import random
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from decimal import Decimal, ROUND_CEILING, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037534776577833"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
QUOTE_DATE = "2026-10-20"
CONTRACT_PERIOD = "2027-01-01至2027-12-31"
BIDS_DEADLINE = "2026-10-31"
DECISION_DATE = "2026-11-15"
N_PROV = 31

# ============================================================
# 一、样式、公式缓存与通用写表工具（沿用既有包同一实现）
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}

INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
RATIO4_FMT = "0.0000"
PCT2_FMT = "0.00%"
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


def pct_ratio(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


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
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors


# ============================================================
# 二、基础域数据：31 省、大区、4 始发仓、5 承运商、3 包裹画像
# ============================================================
PROV_ORDER = ["北京", "天津", "河北", "山西", "内蒙古", "辽宁", "吉林", "黑龙江",
              "上海", "江苏", "浙江", "安徽", "福建", "江西", "山东",
              "河南", "湖北", "湖南", "广东", "广西", "海南",
              "重庆", "四川", "贵州", "云南", "西藏",
              "陕西", "甘肃", "青海", "宁夏", "新疆"]
assert len(PROV_ORDER) == N_PROV

PROV_REGION = {}
for _p in ["北京", "天津", "河北", "山西", "内蒙古"]:
    PROV_REGION[_p] = "华北"
for _p in ["辽宁", "吉林", "黑龙江"]:
    PROV_REGION[_p] = "东北"
for _p in ["上海", "江苏", "浙江", "安徽", "福建", "江西", "山东"]:
    PROV_REGION[_p] = "华东"
for _p in ["河南", "湖北", "湖南"]:
    PROV_REGION[_p] = "华中"
for _p in ["广东", "广西", "海南"]:
    PROV_REGION[_p] = "华南"
for _p in ["重庆", "四川", "贵州", "云南", "西藏"]:
    PROV_REGION[_p] = "西南"
for _p in ["陕西", "甘肃", "青海", "宁夏", "新疆"]:
    PROV_REGION[_p] = "西北"
assert len(PROV_REGION) == N_PROV

REGION_ORDER = ["华东", "华北", "华中", "华南", "西南", "东北", "西北"]
# 大区邻接关系（用于干线运价区域系数）
ADJ = {
    "华东": {"华东", "华北", "华中", "华南"},
    "华北": {"华北", "东北", "华东", "华中", "西北"},
    "东北": {"东北", "华北"},
    "华中": {"华中", "华东", "华北", "西南", "华南"},
    "华南": {"华南", "华东", "华中", "西南"},
    "西南": {"西南", "华南", "华中", "西北"},
    "西北": {"西北", "华北", "西南"},
}

# 始发仓：code, 名称, 所在大区, 所在省（本省件运价折扣用）
WAREHOUSES = [
    ("WH-SH", "华东仓（上海）", "华东", "上海"),
    ("WH-GZ", "华南仓（广州）", "华南", "广东"),
    ("WH-CD", "西南仓（成都）", "西南", "四川"),
    ("WH-BJ", "华北仓（北京）", "华北", "北京"),
]
WH_BY_CODE = {w[0]: w for w in WAREHOUSES}
WH_ORDER = [w[0] for w in WAREHOUSES]
assert len(WH_ORDER) == 4

# 承运商报价参数（附件02口径）：
# coef=体积重系数cm3/kg, fuel=燃油附加率, rrate=偏远附加率,
# cold=冷链附加费元/票, pickup=上门揽收费元/票, ret=退货单票费元,
# minsp=单票最低消费元/票, cap=单票赔付上限元, terms=账期天数,
# sla=各目的大区承诺时效天数, first/cont=干线基准首重价/续重价(元),
# remote=该承运商偏远省集合（各承运商自定，不统一）
CARRIERS = {
    "SF": dict(name="顺丰速运", ctype="综合快递（高端）", coef=6000,
               fuel=D("0.10"), rrate=D("0.35"), cold=D("18.00"), pickup=D("5.00"),
               ret=D("12.00"), minsp=D("0.00"), cap=D("20000"), terms=30,
               sla={"华东": 1, "华北": 1, "华中": 2, "华南": 2, "西南": 3, "东北": 2, "西北": 4},
               first=D("14.00"), cont=D("3.20"),
               remote={"西藏", "新疆", "青海", "宁夏"}),
    "JD": dict(name="京东物流", ctype="综合快递（高端）", coef=6000,
               fuel=D("0.09"), rrate=D("0.30"), cold=D("15.00"), pickup=D("4.00"),
               ret=D("10.00"), minsp=D("0.00"), cap=D("30000"), terms=45,
               sla={"华东": 1, "华北": 2, "华中": 2, "华南": 2, "西南": 3, "东北": 3, "西北": 5},
               first=D("12.00"), cont=D("2.80"),
               remote={"西藏", "新疆", "青海", "宁夏", "内蒙古"}),
    "DBL": dict(name="德邦快递", ctype="综合快递（中端）", coef=6000,
                fuel=D("0.11"), rrate=D("0.40"), cold=D("20.00"), pickup=D("6.00"),
                ret=D("11.00"), minsp=D("0.00"), cap=D("1200"), terms=30,
                sla={"华东": 2, "华北": 2, "华中": 3, "华南": 3, "西南": 4, "东北": 4, "西北": 6},
                first=D("10.50"), cont=D("2.50"),
                remote={"西藏", "新疆", "青海", "宁夏", "甘肃", "内蒙古", "海南"}),
    "ZTO": dict(name="中通快递", ctype="电商经济快递", coef=5000,
                fuel=D("0.12"), rrate=D("0.45"), cold=D("22.00"), pickup=D("3.00"),
                ret=D("8.00"), minsp=D("20.00"), cap=D("300"), terms=15,
                sla={"华东": 3, "华北": 3, "华中": 4, "华南": 4, "西南": 5, "东北": 5, "西北": 7},
                first=D("8.50"), cont=D("1.90"),
                remote={"西藏", "新疆", "青海", "宁夏", "甘肃", "内蒙古", "海南",
                        "辽宁", "吉林", "黑龙江"}),
    "YTO": dict(name="圆通速递", ctype="电商经济快递", coef=5000,
                fuel=D("0.12"), rrate=D("0.50"), cold=D("25.00"), pickup=D("2.00"),
                ret=D("7.00"), minsp=D("22.00"), cap=D("500"), terms=15,
                sla={"华东": 3, "华北": 4, "华中": 4, "华南": 4, "西南": 6, "东北": 5, "西北": 8},
                first=D("8.00"), cont=D("1.80"),
                remote={"西藏", "新疆", "青海", "宁夏", "甘肃", "内蒙古", "海南",
                        "辽宁", "吉林", "黑龙江", "云南", "贵州"}),
}
CARRIER_ORDER = ["SF", "JD", "DBL", "ZTO", "YTO"]
assert len(CARRIER_ORDER) == 5

# 3 类母婴包裹画像：real=实重kg, dims=长×宽×高cm, vol=体积cm3, cold=冷链需求,
# ret=退货率, value=申报货值元
PROFILES = {
    "IMG-A": dict(name="常温标品纸箱包", goods="奶粉/纸尿裤/洗护标品",
                  real=D("3.0"), dims="35×25×20", vol=D("17500"),
                  cold=False, ret=D("0.095"), value=D("380.00")),
    "IMG-B": dict(name="冷链辅食保温箱", goods="辅食/酸奶/冷链乳品",
                  real=D("2.2"), dims="40×30×25", vol=D("30000"),
                  cold=True, ret=D("0.120"), value=D("260.00")),
    "IMG-C": dict(name="大件寝居组合包", goods="床品/推车/寝居大件",
                  real=D("5.5"), dims="60×40×35", vol=D("84000"),
                  cold=False, ret=D("0.070"), value=D("1200.00")),
}
PROFILE_ORDER = ["IMG-A", "IMG-B", "IMG-C"]
assert len(PROFILE_ORDER) == 3
# 画像月发货票数（画像×始发仓）
TICKETS = {
    ("IMG-A", "WH-SH"): 12000, ("IMG-A", "WH-GZ"): 9000, ("IMG-A", "WH-CD"): 6000, ("IMG-A", "WH-BJ"): 7000,
    ("IMG-B", "WH-SH"): 4200, ("IMG-B", "WH-GZ"): 3600, ("IMG-B", "WH-CD"): 2400, ("IMG-B", "WH-BJ"): 2800,
    ("IMG-C", "WH-SH"): 2600, ("IMG-C", "WH-GZ"): 1900, ("IMG-C", "WH-CD"): 1300, ("IMG-C", "WH-BJ"): 1600,
}
PROFILE_TICKETS = {p: sum(TICKETS[(p, w)] for w in WH_ORDER) for p in PROFILE_ORDER}
TOTAL_TICKETS_MONTH = sum(PROFILE_TICKETS.values())
assert TOTAL_TICKETS_MONTH == 54400, TOTAL_TICKETS_MONTH

# 仓×省流向权重（整数%，每仓合计=100；各画像共用同一仓发流向权重）
PROV_W = {
    "WH-SH": {"北京": 4, "天津": 2, "河北": 3, "山西": 1, "内蒙古": 2, "辽宁": 2, "吉林": 1, "黑龙江": 1,
              "上海": 12, "江苏": 14, "浙江": 11, "安徽": 8, "福建": 4, "江西": 3, "山东": 3,
              "河南": 4, "湖北": 3, "湖南": 3, "广东": 6, "广西": 1, "海南": 1,
              "重庆": 2, "四川": 2, "贵州": 1, "云南": 1, "西藏": 0,
              "陕西": 2, "甘肃": 1, "青海": 0, "宁夏": 1, "新疆": 1},
    "WH-GZ": {"北京": 3, "天津": 1, "河北": 2, "山西": 1, "内蒙古": 1, "辽宁": 2, "吉林": 1, "黑龙江": 0,
              "上海": 5, "江苏": 6, "浙江": 5, "安徽": 4, "福建": 3, "江西": 1, "山东": 1,
              "河南": 5, "湖北": 4, "湖南": 3, "广东": 22, "广西": 9, "海南": 4,
              "重庆": 3, "四川": 4, "贵州": 2, "云南": 1, "西藏": 0,
              "陕西": 3, "甘肃": 1, "青海": 1, "宁夏": 1, "新疆": 1},
    "WH-CD": {"北京": 3, "天津": 1, "河北": 2, "山西": 1, "内蒙古": 1, "辽宁": 2, "吉林": 1, "黑龙江": 1,
              "上海": 4, "江苏": 5, "浙江": 4, "安徽": 3, "福建": 1, "江西": 0, "山东": 1,
              "河南": 5, "湖北": 4, "湖南": 3, "广东": 7, "广西": 2, "海南": 1,
              "重庆": 8, "四川": 14, "贵州": 7, "云南": 10, "西藏": 1,
              "陕西": 4, "甘肃": 1, "青海": 1, "宁夏": 1, "新疆": 1},
    "WH-BJ": {"北京": 10, "天津": 4, "河北": 12, "山西": 5, "内蒙古": 4, "辽宁": 7, "吉林": 4, "黑龙江": 4,
              "上海": 4, "江苏": 5, "浙江": 4, "安徽": 3, "福建": 2, "江西": 1, "山东": 1,
              "河南": 5, "湖北": 4, "湖南": 3, "广东": 2, "广西": 1, "海南": 0,
              "重庆": 2, "四川": 2, "贵州": 1, "云南": 0, "西藏": 0,
              "陕西": 4, "甘肃": 2, "青海": 1, "宁夏": 1, "新疆": 2},
}
for _w in WH_ORDER:
    assert set(PROV_W[_w].keys()) == set(PROV_ORDER)
    assert sum(PROV_W[_w].values()) == 100, (_w, sum(PROV_W[_w].values()))

# ============================================================
# 三、干线运价生成（承运商×始发仓×目的省 = 5×4×31=620 条报价）
#    区域系数：本省件0.95 / 同大区1.00 / 邻接大区1.12 / 跨区1.28，再叠加±4%抖动
# ============================================================
def lane_factor(w_code, p):
    w = WH_BY_CODE[w_code]
    w_region, w_home = w[2], w[3]
    if p == w_home:
        return D("0.95")
    preg = PROV_REGION[p]
    if preg == w_region:
        return D("1.00")
    if preg in ADJ[w_region]:
        return D("1.12")
    return D("1.28")


LANES = {}   # (carrier, wh, prov) -> dict(first, cont)
for ci, c in enumerate(CARRIER_ORDER):
    for wi, w in enumerate(WH_ORDER):
        for pi, p in enumerate(PROV_ORDER):
            rng = random.Random(7709037 + ci * 1009 + wi * 131 + pi * 17)
            fac = lane_factor(w, p)
            jit1 = D(str(round(rng.uniform(0.96, 1.04), 4)))
            jit2 = D(str(round(rng.uniform(0.96, 1.04), 4)))
            first = q2(CARRIERS[c]["first"] * fac * jit1)
            cont = q2(CARRIERS[c]["cont"] * fac * jit2)
            assert first >= D("5") and cont >= D("1"), (c, w, p, first, cont)
            LANES[(c, w, p)] = dict(first=first, cont=cont)
assert len(LANES) == 5 * 4 * 31

# ============================================================
# 四、流向分配：画像×仓月票数按仓×省整数权重最大余数法分到 31 省
# ============================================================
def allocate(total, pct_map):
    """total 票按 pct_map（省->整数百分比）分配，最大余数法，合计=total。"""
    raw = {p: D(total) * D(pct_map[p]) / D(100) for p in PROV_ORDER}
    floors = {p: int(raw[p]) for p in PROV_ORDER}          # 正数 int() 即 floor
    rem = int(total) - sum(floors.values())
    order = sorted(PROV_ORDER, key=lambda p: (raw[p] - floors[p], -PROV_ORDER.index(p)),
                   reverse=True)
    for p in order[:rem]:
        floors[p] += 1
    assert sum(floors.values()) == total
    return floors


ALLOC = {}   # (profile, wh) -> {prov: tickets}
for p in PROFILE_ORDER:
    for w in WH_ORDER:
        ALLOC[(p, w)] = allocate(TICKETS[(p, w)], PROV_W[w])
# 闭合：每（画像,仓）合计=月票数；每（画像）合计=画像月票数
for p in PROFILE_ORDER:
    for w in WH_ORDER:
        assert sum(ALLOC[(p, w)].values()) == TICKETS[(p, w)]
    assert sum(sum(ALLOC[(p, w)].values()) for w in WH_ORDER) == PROFILE_TICKETS[p]
# 每仓×省在不同画像下权重一致（同一权重向量）
for w in WH_ORDER:
    for prov in PROV_ORDER:
        shares = {p: ALLOC[(p, w)][prov] / TICKETS[(p, w)] for p in PROFILE_ORDER}
        assert max(shares.values()) - min(shares.values()) < D("0.001")

# ============================================================
# 五、测算底账：承运商×画像×始发仓×目的省 = 5×3×4×31 = 1860 行
#    统一口径（附件05）：
#      体积重=体积cm3/体积重系数；计费重=max(实重,体积重)
#      续重段数=向上取整(计费重-1)；基础运费=首重价+段数×续重价
#      燃油附加=ROUND(基础运费×燃油率,2)；偏远附加=省∈承运商偏远清单?ROUND(基础×偏远率,2):0
#      冷链附加=冷链画像?冷链费:0；上门揽收=每票固定
#      单票应收=基础+燃油+偏远+冷链+揽收；单票最终应收=MAX(单票应收,单票最低消费)
#      退货分摊=退货率×退货单票费；单票综合成本=最终应收+退货分摊
#      月应收=Σ票数×最终应收；月退货费=Σ票数×退货分摊；年度=月度×12
# ============================================================
def ceil_seg(charge_w):
    over = charge_w - D("1")
    if over <= 0:
        return 0
    return int(over.to_integral_value(rounding=ROUND_CEILING))


DETAIL = []   # 每行一个 dict，字段与交付物「成本测算明细」列一一对应
MIN_TRIGGER = 0        # 最低消费触发票量
MIN_TRIGGER_ROWS = 0   # 最低消费触发行数
for c in CARRIER_ORDER:
    cd = CARRIERS[c]
    for p in PROFILE_ORDER:
        pd = PROFILES[p]
        vol_w = pd["vol"] / D(cd["coef"])
        charge_w = max(pd["real"], vol_w)
        seg = ceil_seg(charge_w)
        for w in WH_ORDER:
            lane_region = WH_BY_CODE[w][2]
            for prov in PROV_ORDER:
                H = ALLOC[(p, w)][prov]
                lane = LANES[(c, w, prov)]
                base = q2(lane["first"] + D(seg) * lane["cont"])
                fuel = q2(base * cd["fuel"])
                is_remote = 1 if prov in cd["remote"] else 0
                remote = q2(base * cd["rrate"]) if is_remote else D("0.00")
                cold = cd["cold"] if pd["cold"] else D("0.00")
                raw = q2(base + fuel + remote + cold + cd["pickup"])
                final = max(raw, cd["minsp"])
                if final > raw and H:
                    MIN_TRIGGER_ROWS += 1
                    MIN_TRIGGER += H
                ret_share = q2(pd["ret"] * cd["ret"])
                sla_days = cd["sla"][PROV_REGION[prov]]
                DETAIL.append(dict(
                    c=c, cname=cd["name"], p=p, pname=pd["name"], w=w, prov=prov,
                    region=PROV_REGION[prov], H=H,
                    real=pd["real"], vol=pd["vol"], coef=cd["coef"],
                    charge_w=charge_w, seg=seg,
                    first=lane["first"], cont=lane["cont"], base=base,
                    fuel_rate=cd["fuel"], fuel=fuel,
                    remote_flag=is_remote, rrate=cd["rrate"], remote=remote,
                    cold_flag=1 if pd["cold"] else 0, cold=cold,
                    pickup=cd["pickup"], raw=raw, minsp=cd["minsp"], final=final,
                    ret_rate=pd["ret"], ret_fee=cd["ret"], ret_share=ret_share,
                    sla=sla_days,
                    af=q2(D(H) * final), ag=q2(D(H) * ret_share), ah=D(H) * sla_days,
                ))
N_DETAIL = len(DETAIL)
assert N_DETAIL == 5 * 3 * 4 * 31 == 1860
# 票数闭合：每承运商月票数相同=54400；全明细票数=5×54400
for c in CARRIER_ORDER:
    assert sum(r["H"] for r in DETAIL if r["c"] == c) == TOTAL_TICKETS_MONTH
assert sum(r["H"] for r in DETAIL) == TOTAL_TICKETS_MONTH * 5

# ============================================================
# 六、多维聚合：承运商×画像 / 承运商 / 承运商×大区
# ============================================================
def agg(rows):
    t = sum(r["H"] for r in rows)
    recv = q2(sum(r["af"] for r in rows))
    ret = q2(sum(r["ag"] for r in rows))
    sla_w = float(q4(sum(r["ah"] for r in rows) / D(t))) if t else 0.0
    return dict(tickets=t, recv=recv, ret=ret, total=q2(recv + ret),
                unit=q4((recv + ret) / D(t)) if t else D("0"), sla=sla_w)


CP_AGG = {}    # (carrier, profile)
for c in CARRIER_ORDER:
    for p in PROFILE_ORDER:
        CP_AGG[(c, p)] = agg([r for r in DETAIL if r["c"] == c and r["p"] == p])
C_AGG = {}     # carrier
for c in CARRIER_ORDER:
    C_AGG[c] = agg([r for r in DETAIL if r["c"] == c])
CR_AGG = {}    # (carrier, region)
for c in CARRIER_ORDER:
    for rg in REGION_ORDER:
        CR_AGG[(c, rg)] = agg([r for r in DETAIL if r["c"] == c and r["region"] == rg])

# 赔付覆盖率：min(赔付上限,申报货值)/申报货值，按画像月票数加权到承运商
for c in CARRIER_ORDER:
    cap = CARRIERS[c]["cap"]
    num = D("0")
    for p in PROFILE_ORDER:
        v = PROFILES[p]["value"]
        cov = min(cap, v) / v
        num += D(PROFILE_TICKETS[p]) * cov
    C_AGG[c]["coverage"] = float(q6(num / D(TOTAL_TICKETS_MONTH)))
    C_AGG[c]["coverage_rows"] = {
        p: float(q6(min(cap, PROFILES[p]["value"]) / PROFILES[p]["value"]))
        for p in PROFILE_ORDER}

# 性价比评分（权重见附件05：成本50%/时效20%/赔付15%/账期15%，min-max归一化）
W_COST, W_SLA, W_COMP, W_TERM = D("0.50"), D("0.20"), D("0.15"), D("0.15")
assert W_COST + W_SLA + W_COMP + W_TERM == D("1")
_year = {c: C_AGG[c]["total"] * 12 for c in CARRIER_ORDER}
_miny, _maxy = min(_year.values()), max(_year.values())
_sla = {c: D(str(C_AGG[c]["sla"])) for c in CARRIER_ORDER}
_mins, _maxs = min(_sla.values()), max(_sla.values())
_cov = {c: D(str(C_AGG[c]["coverage"])) for c in CARRIER_ORDER}
_minc, _maxc = min(_cov.values()), max(_cov.values())
_trm = {c: D(CARRIERS[c]["terms"]) for c in CARRIER_ORDER}
_mint, _maxt = min(_trm.values()), max(_trm.values())

def _norm(x, lo, hi, higher_better):
    if hi == lo:
        return D("100")
    v = (x - lo) / (hi - lo) * D("100")
    return v if higher_better else D("100") - v


for c in CARRIER_ORDER:
    a = C_AGG[c]
    a["annual"] = q2(_year[c])
    a["score_cost"] = q4(_norm(_year[c], _miny, _maxy, False))
    a["score_sla"] = q4(_norm(_sla[c], _mins, _maxs, False))
    a["score_comp"] = q4(_norm(_cov[c], _minc, _maxc, True))
    a["score_term"] = q4(_norm(_trm[c], _mint, _maxt, True))
    a["score"] = q4(a["score_cost"] * W_COST + a["score_sla"] * W_SLA
                    + a["score_comp"] * W_COMP + a["score_term"] * W_TERM)
RANK = sorted(CARRIER_ORDER, key=lambda c: (-C_AGG[c]["score"], C_AGG[c]["annual"]))
for i, c in enumerate(RANK, 1):
    C_AGG[c]["rank"] = i
COST_RANK = sorted(CARRIER_ORDER, key=lambda c: C_AGG[c]["annual"])
for i, c in enumerate(COST_RANK, 1):
    C_AGG[c]["cost_rank"] = i

print("monthly tickets:", TOTAL_TICKETS_MONTH, "| detail rows:", N_DETAIL)
print("min-consumption triggered ticket-volume:", MIN_TRIGGER)
for c in CARRIER_ORDER:
    a = C_AGG[c]
    print(c, CARRIERS[c]["name"], "| 月应收", a["recv"], "| 月退货", a["ret"], "| 月总", a["total"],
          "| 年度", a["annual"], "| 时效", a["sla"], "| 覆盖", a["coverage"],
          "| 得分", a["score"], "| 排名", a["rank"])
print("rank order:", RANK)

# ============================================================
# 七、附件01 承运商报价比较任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务总账"
task_rows = [
    ["项目", "内容", "项目", "内容"],
    ["比较对象", "5家候选承运商（顺丰速运/京东物流/德邦快递/中通快递/圆通速递）", "始发仓", "华东仓（上海）/华南仓（广州）/西南仓（成都）/华北仓（北京）4个"],
    ["目的范围", "全国31个省级行政区", "包裹画像", "常温标品纸箱包/冷链辅食保温箱/大件寝居组合包3类"],
    ["月发货量", f"{TOTAL_TICKETS_MONTH:,}票/月（画像×仓分布见附件04）", "测算周期", "典型月发货量，年度成本=月度成本×12"],
    ["报价有效期", "2026-11-01至2027-10-31", "合同期", CONTRACT_PERIOD],
    ["报价截止", BIDS_DEADLINE, "评审决策日", DECISION_DATE],
    ["评价维度", "首重续重/体积重系数/燃油附加/偏远附加/冷链附加/上门揽收/退货费/单票最低消费/SLA时效/赔付上限/账期共11项", "计价口径", "统一口径见附件05，全部金额Decimal+ROUND_HALF_UP保留2位"],
    ["责任部门", "供应链中心承运商管理组牵头，物流成本组复核", "交付要求", "报价对比矩阵+性价比排序+议价建议，Excel底稿含真实公式可复算"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], task_rows[1:],
            widths=[12, 72, 12, 60],
            title=f"{ENTITY} · 附件01 承运商服务报价比较任务总账",
            notes=["口径：本附件只提供比较范围与任务安排；报价参数见附件02，干线运价见附件03，包裹画像与流向见附件04，统一计价与判定规范见附件05。"])
ws2 = wb.create_sheet("承运商清单")
carrier_rows = []
for c in CARRIER_ORDER:
    cd = CARRIERS[c]
    carrier_rows.append([c, cd["name"], cd["ctype"], "全国（不含港澳台）",
                         "2026-11-01至2027-10-31", "本次续约招标候选"])
write_table(ws2, 1, ["承运商编码", "承运商名称", "服务类型", "覆盖区域", "报价有效期", "参与方式"],
            carrier_rows, widths=[10, 14, 18, 18, 24, 14],
            title=f"{ENTITY} · 附件01 候选承运商清单（{len(CARRIER_ORDER)}家）")
ws3 = wb.create_sheet("评价维度")
dim_rows = [
    ["D01", "首重续重运价", "干线首重价与续重价（元/kg），按始发仓×目的省逐线路报价"],
    ["D02", "体积重系数", "体积重=体积cm³÷系数，计费重取实重与体积重孰高"],
    ["D03", "燃油附加", "燃油附加率×基础运费，随油价浮动条款"],
    ["D04", "偏远附加", "目的省在承运商自定偏远清单内时加收，清单各家不同"],
    ["D05", "冷链附加", "冷链包裹画像每票加收的冷链服务费"],
    ["D06", "上门揽收", "每票上门揽收服务费"],
    ["D07", "退货费", "退货单票运费，按画像退货率分摊到发货票"],
    ["D08", "单票最低消费", "单票应收低于最低消费标准时按最低消费计"],
    ["D09", "SLA时效", "各目的大区承诺时效天数，按发货流向加权平均"],
    ["D10", "赔付上限", "单票最高赔付金额，对照画像申报货值评估覆盖率"],
    ["D11", "账期", "月结账期天数，影响资金占用"],
]
write_table(ws3, 1, ["维度编号", "评价维度", "维度说明"], dim_rows,
            widths=[10, 14, 90],
            title=f"{ENTITY} · 附件01 报价评价维度（11项）")
ws4 = wb.create_sheet("关键节点")
milestone_rows = [
    ["2026-10-15", "承运商管理组发出年度协议续约招标书与报价模板"],
    ["2026-10-31", "5家候选承运商报价提交截止（含干线运价明细与参数表）"],
    ["2026-11-05", "物流成本组完成报价口径统一与数据归集复核"],
    ["2026-11-10", "完成三类包裹画像单票/月度/年度成本测算与性价比排序"],
    ["2026-11-15", "承运商评审会：矩阵结论+议价建议提交决策"],
]
write_table(ws4, 1, ["日期", "节点事项"], milestone_rows, widths=[14, 90],
            title=f"{ENTITY} · 附件01 报价比较关键节点")
wb.save(os.path.join(ATT, "附件01_承运商报价比较任务总账.xlsx"))
print("att01 done")

# ============================================================
# 八、附件02 候选承运商报价参数表
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "报价参数"
param_head = ["承运商编码", "承运商名称", "服务类型", "体积重系数cm³/kg", "燃油附加率",
              "偏远附加率", "冷链附加费元/票", "上门揽收费元/票", "退货单票费元",
              "单票最低消费元", "赔付上限元/票", "账期天数", "月结方式", "报价有效期"]
param_rows = []
for c in CARRIER_ORDER:
    cd = CARRIERS[c]
    param_rows.append([c, cd["name"], cd["ctype"], cd["coef"], cd["fuel"], cd["rrate"],
                       cd["cold"], cd["pickup"], cd["ret"], cd["minsp"], cd["cap"],
                       cd["terms"], "月结", "2026-11-01至2027-10-31"])
write_table(ws, 1, param_head, param_rows,
            fmts={5: PCT2_FMT, 6: PCT2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT,
                  10: NUM2_FMT, 11: NUM2_FMT, 12: INT_FMT},
            widths=[10, 12, 16, 14, 10, 10, 13, 13, 12, 13, 13, 9, 10, 22],
            title=f"{ENTITY} · 附件02 候选承运商报价参数表（{len(CARRIER_ORDER)}家×11维度）",
            notes=["口径：偏远附加率仅对该承运商偏远省清单内的目的省生效，清单见「偏远省判定矩阵」；"
                   "单票最低消费对单票应收生效，不足时按最低消费计；赔付上限为单票最高赔付金额。"])
ws2 = wb.create_sheet("偏远省判定矩阵")
rem_head = ["目的省", "目的大区"] + [CARRIERS[c]["name"] for c in CARRIER_ORDER]
rem_rows = []
for p in PROV_ORDER:
    row = [p, PROV_REGION[p]]
    for c in CARRIER_ORDER:
        row.append("是" if p in CARRIERS[c]["remote"] else "否")
    rem_rows.append(row)
write_table(ws2, 1, rem_head, rem_rows, widths=[10, 10, 12, 12, 12, 12, 12],
            title=f"{ENTITY} · 附件02 偏远省判定矩阵（各承运商自定清单，不统一）",
            notes=["口径：偏远附加费=基础运费×该承运商偏远附加率，仅当目的省在本承运商清单内时收取；"
                   "各家清单差异是报价比较的真实维度，不得用统一清单替代。"])
ws3 = wb.create_sheet("SLA时效承诺")
sla_head = ["承运商编码", "承运商名称"] + [f"{r}大区时效天" for r in REGION_ORDER] + ["说明"]
sla_rows = []
for c in CARRIER_ORDER:
    cd = CARRIERS[c]
    sla_rows.append([c, cd["name"]] + [cd["sla"][r] for r in REGION_ORDER]
                    + ["承诺时效上限（天），自揽收次日起算，节假日顺延规则按合同通用条款"])
write_table(ws3, 1, sla_head, sla_rows,
            fmts={i: INT_FMT for i in range(3, 10)},
            widths=[10, 12, 11, 11, 11, 11, 11, 11, 11, 60],
            title=f"{ENTITY} · 附件02 SLA时效承诺（按目的大区，天）",
            notes=["口径：时效按目的省所属大区取承诺值；加权平均时效=Σ(时效天数×流向票数)÷总票数。"])
wb.save(os.path.join(ATT, "附件02_候选承运商报价参数表.xlsx"))
print("att02 done")

# ============================================================
# 九、附件03 干线运价报价明细（620 条线路报价）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "运价报价明细"
lane_rows = []
for c in CARRIER_ORDER:
    for w in WH_ORDER:
        wreg = WH_BY_CODE[w][2]
        for p in PROV_ORDER:
            lane = LANES[(c, w, p)]
            lane_rows.append([c, CARRIERS[c]["name"], w, WH_BY_CODE[w][1], wreg,
                              p, PROV_REGION[p], lane["first"], lane["cont"]])
write_table(ws, 1, ["承运商编码", "承运商名称", "始发仓编码", "始发仓", "始发仓大区",
                    "目的省", "目的省大区", "首重价元(1kg内)", "续重价元/kg"], lane_rows,
            fmts={8: NUM2_FMT, 9: NUM2_FMT},
            widths=[10, 12, 10, 16, 10, 8, 10, 15, 12],
            title=f"{ENTITY} · 附件03 干线运价报价明细（{len(lane_rows)}条线路报价）",
            notes=["口径：首重价含1kg以内运费；续重价按每公斤计，超出首重部分向上取整公斤数计费；"
                   "偏远/冷链/燃油/揽收/最低消费等附加费不在本表，按附件02参数与附件05口径另计。"])
ws2 = wb.create_sheet("计价口径")
calc_rows = [
    ["首重", "首重价覆盖计费重量1kg（含）以内部分"],
    ["续重段数", "续重段数=向上取整(计费重-1)，计费重恰为整数时段数=计费重-1不多算"],
    ["基础运费", "基础运费=首重价+续重段数×续重价"],
    ["燃油附加", "燃油附加费=ROUND(基础运费×燃油附加率,2)"],
    ["偏远附加", "目的省在承运商偏远清单内时：偏远附加费=ROUND(基础运费×偏远附加率,2)，否则为0"],
    ["冷链附加", "冷链画像每票加收该承运商冷链附加费，非冷链画像为0"],
    ["上门揽收", "每票加收该承运商上门揽收费"],
    ["单票应收", "单票应收=基础运费+燃油附加+偏远附加+冷链附加+上门揽收"],
    ["单票最低消费", "单票最终应收=MAX(单票应收,该承运商单票最低消费)"],
    ["退货分摊", "退货分摊费每票=画像退货率×承运商退货单票费"],
    ["单票综合成本", "单票综合成本=单票最终应收+退货分摊费"],
    ["月度/年度", "月度成本=Σ(票数×单票最终应收)+Σ(票数×退货分摊费)；年度=月度×12"],
]
write_table(ws2, 1, ["计价环节", "口径说明"], calc_rows, widths=[14, 100],
            title=f"{ENTITY} · 附件03 干线运价计价口径")
wb.save(os.path.join(ATT, "附件03_干线运价报价明细.xlsx"))
print("att03 done")

# ============================================================
# 十、附件04 包裹画像与发货流向台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "包裹画像"
prof_rows = []
for p in PROFILE_ORDER:
    pd = PROFILES[p]
    prof_rows.append([p, pd["name"], pd["goods"], pd["real"], pd["dims"], pd["vol"],
                      "是" if pd["cold"] else "否", pd["ret"], pd["value"],
                      PROFILE_TICKETS[p], f"{PROFILE_TICKETS[p] / TOTAL_TICKETS_MONTH * 100:.2f}%"])
write_table(ws, 1, ["画像编码", "画像名称", "典型商品", "实重kg", "体积cm³(长×宽×高)",
                    "体积cm³", "冷链需求", "退货率", "申报货值元", "月发货票数合计", "票数占比"],
            prof_rows,
            fmts={4: RATIO4_FMT, 6: INT_FMT, 8: PCT2_FMT, 9: NUM2_FMT, 10: INT_FMT},
            widths=[10, 16, 20, 9, 18, 11, 9, 9, 12, 13, 10],
            title=f"{ENTITY} · 附件04 三类母婴包裹画像（{len(PROFILE_ORDER)}类）",
            notes=["口径：体积重=体积cm³÷承运商体积重系数，计费重取实重与体积重孰高；"
                   "退货率用于退货分摊费测算；申报货值用于赔付覆盖率评估。"])
ws2 = wb.create_sheet("画像仓发货量")
pw_rows = []
for p in PROFILE_ORDER:
    for w in WH_ORDER:
        pw_rows.append([p, PROFILES[p]["name"], w, WH_BY_CODE[w][1], TICKETS[(p, w)]])
write_table(ws2, 1, ["画像编码", "画像名称", "始发仓编码", "始发仓", "月发货票数"], pw_rows,
            fmts={5: INT_FMT}, widths=[10, 16, 10, 16, 12], bold_last=False,
            title=f"{ENTITY} · 附件04 画像×始发仓月发货量（{len(pw_rows)}行）",
            notes=["口径：画像×仓月票数为典型月发货量；各画像在同一始发仓的省份流向权重相同，"
                   "流向分布见「仓省流向权重」表。"])
ws3 = wb.create_sheet("仓省流向权重")
wp_rows = []
for w in WH_ORDER:
    for p in PROV_ORDER:
        wp_rows.append([w, WH_BY_CODE[w][1], WH_BY_CODE[w][2], p, PROV_REGION[p], PROV_W[w][p]])
write_table(ws3, 1, ["始发仓编码", "始发仓", "始发仓大区", "目的省", "目的省大区", "流向权重%"],
            wp_rows, fmts={6: INT_FMT}, widths=[10, 16, 10, 8, 10, 10],
            title=f"{ENTITY} · 附件04 始发仓×目的省流向权重（{len(wp_rows)}行，每仓合计100%）",
            notes=["口径：流向权重为整数百分比，每仓合计100%；各包裹画像共用同一仓发流向权重，"
                   "画像×仓月票数按权重分配到31省（最大余数法，合计闭合）。"])
ws4 = wb.create_sheet("省份大区映射")
rg_rows = [[p, PROV_REGION[p]] for p in PROV_ORDER]
write_table(ws4, 1, ["目的省", "所属大区"], rg_rows, widths=[10, 10],
            title=f"{ENTITY} · 附件04 全国31省大区映射",
            notes=["口径：大区划分用于SLA时效取值与干线运价区域系数；共7个大区31省。"])
wb.save(os.path.join(ATT, "附件04_包裹画像与发货流向台账.xlsx"))
print("att04 done")

# ============================================================
# 十一、附件05 报价比较口径与判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "统一计价口径"
rule_rows = [
    ["R01", "计费重量", "体积重=体积cm³÷该承运商体积重系数；计费重=max(实重kg,体积重)"],
    ["R02", "续重段数", "续重段数=向上取整(计费重-1)；计费重恰为整数时段数=计费重-1（不多算）"],
    ["R03", "基础运费", "基础运费=该线路首重价+续重段数×续重价"],
    ["R04", "燃油附加", "燃油附加费=ROUND(基础运费×燃油附加率,2)，ROUND_HALF_UP"],
    ["R05", "偏远附加", "目的省∈该承运商偏远清单时收取=ROUND(基础运费×偏远附加率,2)，否则为0；清单各家不同不得统一"],
    ["R06", "冷链附加", "冷链画像每票加收该承运商冷链附加费；非冷链画像为0"],
    ["R07", "上门揽收", "每票加收该承运商上门揽收费"],
    ["R08", "单票应收", "单票应收=基础运费+燃油附加+偏远附加+冷链附加+上门揽收"],
    ["R09", "单票最低消费", "单票最终应收=MAX(单票应收,单票最低消费)；恰等于时按实收（两值相同）"],
    ["R10", "退货分摊", "退货分摊费每票=画像退货率×承运商退货单票费"],
    ["R11", "月度成本", "月应收=Σ(票数×单票最终应收)；月退货费=Σ(票数×退货分摊费)；月度总成本=两者之和"],
    ["R12", "年度成本", "年度总成本=月度总成本×12（各月发货量一致的典型月口径）"],
    ["R13", "金额精度", "全部金额Decimal计算+ROUND_HALF_UP保留2位小数"],
    ["R14", "比率精度", "覆盖率/得分/占比等比率指标保留6位小数（百分比6位小数）"],
]
write_table(ws, 1, ["规则编号", "计价环节", "统一口径"], rule_rows,
            widths=[10, 14, 100],
            title=f"{ENTITY} · 附件05 承运商报价统一计价口径（14条）",
            notes=["口径：所有承运商必须按同一口径测算，不得按各家报价单原样口径混用；"
                   "偏远清单、体积重系数、最低消费等承运商差异参数取自附件02原文。"])
ws2 = wb.create_sheet("性价比评分口径")
score_rows = [
    ["S01", "成本得分", "年度总成本越低越好；成本得分=(最高年成本-本家年成本)÷(最高-最低)×100，min-max归一化"],
    ["S02", "时效得分", "加权平均时效越短越好；时效得分=(最高时效-本家时效)÷(最高-最低)×100"],
    ["S03", "赔付得分", "赔付加权覆盖率越高越好；赔付得分=(本家覆盖-最低覆盖)÷(最高-最低)×100"],
    ["S04", "账期得分", "账期天数越长越好；账期得分=(本家账期-最低账期)÷(最高-最低)×100"],
    ["S05", "加权平均时效", "加权平均时效=Σ(该承运商各线路时效天数×流向票数)÷该承运商月票数"],
    ["S06", "赔付覆盖率", "单票赔付覆盖率=min(赔付上限,画像申报货值)÷申报货值；承运商覆盖率=Σ(画像月票数×画像覆盖率)÷总月票数"],
    ["S07", "综合评分", "综合评分=0.50×成本得分+0.20×时效得分+0.15×赔付得分+0.15×账期得分，保留4位小数"],
    ["S08", "性价比排序", "按综合评分降序排名；综合评分相同按年度总成本升序决胜"],
    ["S09", "极端值保护", "min-max分母为0时该维度得分按100处理"],
]
write_table(ws2, 1, ["规则编号", "评分环节", "评分口径"], score_rows,
            widths=[10, 14, 100],
            title=f"{ENTITY} · 附件05 性价比评分与排序口径",
            notes=["口径：四维得分均为0-100分min-max归一化；权重成本50%/时效20%/赔付15%/账期15%；"
                   "加权平均时效与赔付覆盖率按发货流向票数加权。"])
ws3 = wb.create_sheet("边界判例")
bd_rows = [
    ["B01", "实重与体积重孰高", "IMG-A实重3.0kg：体积重系数6000的承运商体积重2.9167kg<实重→按实重计费；系数5000的承运商体积重3.5kg>实重→按体积重计费，两家计费重来源不同必须分别判定"],
    ["B02", "续重段数恰整数", "IMG-B体积30000cm³：系数6000→体积重恰=5.0kg、系数5000→恰=6.0kg，续重段数=4/5，不得向上多算一段"],
    ["B03", "赔付上限恰压线", "德邦赔付上限1200元=IMG-C申报货值1200元→IMG-C覆盖率恰=100%；中通上限300元对IMG-A货值380元覆盖率=78.9474%，不得四舍五入到100%"],
    ["B04", "单票最低消费触发", "中通/圆通单票最低消费20/22元：单票应收低于该值的线路按最低消费计（如经济快递本省件），应收≥最低消费按实收；触发与非触发线路都必须保留"],
    ["B05", "偏远清单承运商差异", "云南/贵州仅对圆通为偏远、辽宁/吉林/黑龙江对中通圆通为偏远、海南对德邦中通圆通为偏远；偏远判定必须逐承运商清单执行不得取并集"],
]
write_table(ws3, 1, ["判例编号", "判例主题", "边界口径与判定要求"], bd_rows,
            widths=[10, 18, 110],
            title=f"{ENTITY} · 附件05 边界判例与恰压线处理",
            notes=["口径：恰等于阈值按不低于/不超过的闭区间口径处理；所有判例必须在测算底稿中可逐条复算。"])
ws4 = wb.create_sheet("勾稽校验口径")
ck_rows = [
    ["C01", "行数闭合", "成本测算明细行数=承运商5×画像3×始发仓4×目的省31=1860行，无遗漏无重复"],
    ["C02", "票数闭合", "每承运商月票数=54400；明细票数合计=5×54400=272000；画像×仓月票数合计=54400"],
    ["C03", "金额闭合", "明细月应收合计=各承运商月应收合计；明细月退货费合计=各承运商月退货费合计；差异=0.00元"],
    ["C04", "月年度勾稽", "各承运商年度总成本=月度总成本×12；年度汇总合计=月度汇总合计×12"],
    ["C05", "单票勾稽", "单票成本测算的月成本合计=月度成本测算对应承运商×画像明细加总；单价=金额÷票数"],
    ["C06", "矩阵勾稽", "报价对比矩阵的年度总成本/综合评分/排名与性价比评分表逐格一致"],
    ["C07", "容差", "金额容差0.00元（ROUND_HALF_UP后逐分核对）；比率保留6位小数"],
]
write_table(ws4, 1, ["校验编号", "校验主题", "闭合口径"], ck_rows,
            widths=[10, 14, 110],
            title=f"{ENTITY} · 附件05 勾稽闭合校验口径",
            notes=["口径：任一勾稽差异≠0.00元或计数不闭合即判不合格，须回查明细修正后重新汇总。"])
wb.save(os.path.join(ATT, "附件05_报价比较口径与判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十二、交付物：承运商服务报价比较与议价建议底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_mat = wb.active
ws_mat.title = "报价对比矩阵"
ws_pic = wb.create_sheet("画像与流向基础")
ws_cpu = wb.create_sheet("单票成本测算")
ws_mon = wb.create_sheet("月度成本测算")
ws_ann = wb.create_sheet("年度成本与性价比")
ws_det = wb.create_sheet("成本测算明细")
ws_neg = wb.create_sheet("议价建议与风险提示")
ws_chk = wb.create_sheet("口径与勾稽校验")

DET_S = "'成本测算明细'"
PIC_S = "'画像与流向基础'"
CPU_S = "'单票成本测算'"
MON_S = "'月度成本测算'"
ANN_S = "'年度成本与性价比'"
MAT_S = "'报价对比矩阵'"
D_FIRST, D_LAST = 4, 4 + N_DETAIL - 1          # 4..1863
D_TOT = D_LAST + 1                              # 1864 合计行
CPU_FIRST, CPU_LAST = 4, 4 + 5 * 3 - 1          # 4..18  15行(承运商主序×画像)
MON1_FIRST, MON1_LAST = 4, 4 + 5 - 1            # 4..8   承运商月度合计
MON2_HEAD = 11                                  # 大区块标题行
MON2_FIRST, MON2_LAST = 13, 13 + 5 * 7 - 1      # 13..47 承运商×大区 35行
MON2_TOT = MON2_LAST + 1                        # 48
ANN_FIRST, ANN_LAST = 4, 4 + 5 - 1              # 4..8
R_DET = lambda col: f"{DET_S}!${col}${D_FIRST}:${col}${D_LAST}"

# ---- Sheet 画像与流向基础 ----
ws = ws_pic
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 包裹画像与发货流向基础（{len(PROFILE_ORDER)}画像×{len(WH_ORDER)}仓×{N_PROV}省）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=11)
prof_head = ["画像编码", "画像名称", "典型商品", "实重kg", "体积cm³(长×宽×高)", "体积cm³",
             "冷链需求", "退货率", "申报货值元", "月发货票数", "票数占比"]
for ccol, h in enumerate(prof_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
# 画像参数表：占比=月票数÷全月总票数
for ri, p in enumerate(PROFILE_ORDER, 4):
    pd = PROFILES[p]
    share = q6(D(PROFILE_TICKETS[p]) / D(TOTAL_TICKETS_MONTH))
    vals = [p, pd["name"], pd["goods"], pd["real"], pd["dims"], pd["vol"],
            "是" if pd["cold"] else "否", pd["ret"], pd["value"], PROFILE_TICKETS[p],
            (f"=ROUND(J{ri}/{TOTAL_TICKETS_MONTH},6)", share)]
    fmts = {4: RATIO4_FMT, 6: INT_FMT, 8: PCT6_FMT, 9: NUM2_FMT, 10: INT_FMT, 11: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
PIC_PROF_LAST = 4 + len(PROFILE_ORDER) - 1      # 6
# 计费重对照块（画像×承运商）
ws.cell(row=8, column=1, value="计费重对照（kg）：计费重=max(实重,体积cm³÷体积重系数)").font = Font(bold=True)
put(ws, 9, 1, "画像编码", bold=True, fill=HDR_FILL)
for ci, c in enumerate(CARRIER_ORDER, 2):
    put(ws, 9, ci, CARRIERS[c]["name"], bold=True, fill=HDR_FILL)
for ri, p in enumerate(PROFILE_ORDER, 10):
    pd = PROFILES[p]
    put(ws, ri, 1, p)
    for ci, c in enumerate(CARRIER_ORDER, 2):
        coef = CARRIERS[c]["coef"]
        cw = max(pd["real"], pd["vol"] / D(coef))
        put(ws, ri, ci, (f"=MAX({float(pd['real'])},{float(pd['vol'])}/{coef})", float(cw)),
            fmt=RATIO4_FMT)
PIC_CW_LAST = 10 + len(PROFILE_ORDER) - 1       # 12
# 画像×仓月发货量块
ws.cell(row=14, column=1, value="画像×始发仓月发货量（票/月）").font = Font(bold=True)
pw_head = ["画像编码", "画像名称", "始发仓编码", "始发仓", "月发货票数"]
for ccol, h in enumerate(pw_head, 1):
    put(ws, 15, ccol, h, bold=True, fill=HDR_FILL)
pw_row = 16
for p in PROFILE_ORDER:
    for w in WH_ORDER:
        put(ws, pw_row, 1, p)
        put(ws, pw_row, 2, PROFILES[p]["name"])
        put(ws, pw_row, 3, w)
        put(ws, pw_row, 4, WH_BY_CODE[w][1])
        put(ws, pw_row, 5, TICKETS[(p, w)], fmt=INT_FMT)
        pw_row += 1
PIC_PW_LAST = pw_row - 1                        # 27
put(ws, pw_row, 1, "合计", bold=True)
put(ws, pw_row, 5, (f"=SUM(E16:E{PIC_PW_LAST})", TOTAL_TICKETS_MONTH), fmt=INT_FMT, bold=True)
PIC_TOTAL_CELL = f"E{pw_row}"                   # E28
autowidth(ws, [10, 16, 20, 9, 18, 11, 9, 9, 12, 12, 10])
wrap_all(ws)
print("pic sheet done")

# ---- Sheet 单票成本测算（承运商主序×画像 = 15行）----
ws = ws_cpu
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 单票成本测算（{len(CARRIER_ORDER)}承运商×{len(PROFILE_ORDER)}画像，加权口径）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=13)
cpu_head = ["承运商编码", "承运商名称", "画像编码", "画像名称", "月票数",
            "月应收金额元", "月退货费元", "月成本合计元", "单票综合成本元/票",
            "加权平均时效天", "赔付覆盖率", "赔付上限元/票", "申报货值元"]
for ccol, h in enumerate(cpu_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ri = CPU_FIRST
for c in CARRIER_ORDER:
    for p in PROFILE_ORDER:
        a = CP_AGG[(c, p)]
        # K列公式=MIN(赔付上限,申报货值)/申报货值 无ROUND，缓存须为精确比值（非q6近似）
        cov = float(D(min(CARRIERS[c]["cap"], PROFILES[p]["value"]))
                    / D(PROFILES[p]["value"]))
        vals = [
            c, CARRIERS[c]["name"], p, PROFILES[p]["name"],
            (f"=SUMIFS({R_DET('H')},{R_DET('A')},$A{ri},{R_DET('C')},$C{ri})", a["tickets"]),
            (f"=SUMIFS({R_DET('AF')},{R_DET('A')},$A{ri},{R_DET('C')},$C{ri})", a["recv"]),
            (f"=SUMIFS({R_DET('AG')},{R_DET('A')},$A{ri},{R_DET('C')},$C{ri})", a["ret"]),
            (f"=ROUND(F{ri}+G{ri},2)", a["total"]),
            (f"=IF(E{ri}>0,ROUND(H{ri}/E{ri},4),0)", a["unit"]),
            (f"=IF(E{ri}>0,ROUND(SUMIFS({R_DET('AH')},{R_DET('A')},$A{ri},{R_DET('C')},$C{ri})"
             f"/SUMIFS({R_DET('H')},{R_DET('A')},$A{ri},{R_DET('C')},$C{ri}),4),0)", a["sla"]),
            (f"=IF(M{ri}>0,MIN(L{ri},M{ri})/M{ri},0)", cov),
            CARRIERS[c]["cap"], PROFILES[p]["value"],
        ]
        fmts = {5: INT_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: RATIO4_FMT,
                10: RATIO4_FMT, 11: PCT6_FMT, 12: NUM2_FMT, 13: NUM2_FMT}
        for col, val in enumerate(vals, 1):
            put(ws, ri, col, val, fmt=fmts.get(col))
        ri += 1
cpu_tot = ri
put(ws, cpu_tot, 1, "合计", bold=True)
for col, letter in [(5, "E"), (6, "F"), (7, "G"), (8, "H")]:
    put(ws, cpu_tot, col, (f"=SUM({letter}{CPU_FIRST}:{letter}{CPU_LAST})",
                           {5: TOTAL_TICKETS_MONTH * 5, 6: q2(sum(C_AGG[c]['recv'] for c in CARRIER_ORDER)),
                            7: q2(sum(C_AGG[c]['ret'] for c in CARRIER_ORDER)),
                            8: q2(sum(C_AGG[c]['total'] for c in CARRIER_ORDER))}[col]),
        fmt=INT_FMT if col == 5 else NUM2_FMT, bold=True)
for col in (9, 10, 11):
    put(ws, cpu_tot, col, "—", bold=True)
for col in (12, 13):
    put(ws, cpu_tot, col, "", bold=True)
autowidth(ws, [10, 12, 10, 16, 10, 14, 12, 14, 15, 12, 11, 13, 12])
wrap_all(ws)
print("cpu sheet done")

# ---- Sheet 月度成本测算 ----
ws = ws_mon
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 月度成本测算（典型月{TOTAL_TICKETS_MONTH:,}票，年度=月度×12）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
mon1_head = ["承运商编码", "承运商名称", "月票数", "月应收金额元", "月退货费元",
             "月度总成本元", "占月度总成本比例"]
for ccol, h in enumerate(mon1_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
tot_month_all = q2(sum(C_AGG[c]["total"] for c in CARRIER_ORDER))
for i, c in enumerate(CARRIER_ORDER):
    ri = MON1_FIRST + i
    a = C_AGG[c]
    vals = [
        c, CARRIERS[c]["name"],
        (f"=SUMIFS({R_DET('H')},{R_DET('A')},$A{ri})", a["tickets"]),
        (f"=SUMIFS({R_DET('AF')},{R_DET('A')},$A{ri})", a["recv"]),
        (f"=SUMIFS({R_DET('AG')},{R_DET('A')},$A{ri})", a["ret"]),
        (f"=ROUND(D{ri}+E{ri},2)", a["total"]),
        (f"=IF(SUM($F${MON1_FIRST}:$F${MON1_LAST})>0,ROUND(F{ri}/SUM($F${MON1_FIRST}:$F${MON1_LAST}),6),0)",
         pct_ratio(a["total"], tot_month_all)),
    ]
    fmts = {3: INT_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
mon1_tot = MON1_LAST + 1
put(ws, mon1_tot, 1, "合计", bold=True)
for col, letter, cache, fmt in [
        (3, "C", TOTAL_TICKETS_MONTH * 5, INT_FMT),
        (4, "D", q2(sum(C_AGG[c]["recv"] for c in CARRIER_ORDER)), NUM2_FMT),
        (5, "E", q2(sum(C_AGG[c]["ret"] for c in CARRIER_ORDER)), NUM2_FMT),
        (6, "F", tot_month_all, NUM2_FMT),
        (7, "G", 1.0, PCT6_FMT)]:
    put(ws, mon1_tot, col, (f"=SUM({letter}{MON1_FIRST}:{letter}{MON1_LAST})", cache),
        fmt=fmt, bold=True)
put(ws, mon1_tot, 2, "", bold=True)
# 承运商×大区月度成本块
ws.cell(row=MON2_HEAD, column=1, value="承运商×目的大区月度成本（按流向票数加总）").font = Font(bold=True)
mon2_head = ["承运商编码", "承运商名称", "目的大区", "月票数", "月应收金额元",
             "月退货费元", "月成本合计元"]
for ccol, h in enumerate(mon2_head, 1):
    put(ws, MON2_HEAD + 1, ccol, h, bold=True, fill=HDR_FILL)
ri = MON2_FIRST
for c in CARRIER_ORDER:
    for rg in REGION_ORDER:
        a = CR_AGG[(c, rg)]
        vals = [
            c, CARRIERS[c]["name"], rg,
            (f"=SUMIFS({R_DET('H')},{R_DET('A')},$A{ri},{R_DET('G')},$C{ri})", a["tickets"]),
            (f"=SUMIFS({R_DET('AF')},{R_DET('A')},$A{ri},{R_DET('G')},$C{ri})", a["recv"]),
            (f"=SUMIFS({R_DET('AG')},{R_DET('A')},$A{ri},{R_DET('G')},$C{ri})", a["ret"]),
            (f"=ROUND(E{ri}+F{ri},2)", a["total"]),
        ]
        fmts = {4: INT_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT}
        for col, val in enumerate(vals, 1):
            put(ws, ri, col, val, fmt=fmts.get(col))
        ri += 1
put(ws, MON2_TOT, 1, "合计", bold=True)
put(ws, MON2_TOT, 4, (f"=SUM(D{MON2_FIRST}:D{MON2_LAST})", TOTAL_TICKETS_MONTH * 5),
    fmt=INT_FMT, bold=True)
put(ws, MON2_TOT, 5, (f"=SUM(E{MON2_FIRST}:E{MON2_LAST})",
                      q2(sum(C_AGG[c]["recv"] for c in CARRIER_ORDER))), fmt=NUM2_FMT, bold=True)
put(ws, MON2_TOT, 6, (f"=SUM(F{MON2_FIRST}:F{MON2_LAST})",
                      q2(sum(C_AGG[c]["ret"] for c in CARRIER_ORDER))), fmt=NUM2_FMT, bold=True)
put(ws, MON2_TOT, 7, (f"=SUM(G{MON2_FIRST}:G{MON2_LAST})", tot_month_all),
    fmt=NUM2_FMT, bold=True)
autowidth(ws, [10, 12, 10, 11, 15, 13, 15])
wrap_all(ws)
print("mon sheet done")

# ---- Sheet 年度成本与性价比 ----
ws = ws_ann
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 年度成本与性价比评分（年度=月度×12；权重 成本50%/时效20%/赔付15%/账期15%）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=15)
ann_head = ["承运商编码", "承运商名称", "月度总成本元", "年度总成本元", "加权平均时效天",
            "赔付加权覆盖率", "账期天数", "单票综合成本元/票",
            "成本得分", "时效得分", "赔付得分", "账期得分", "综合评分", "性价比排名", "年度成本排名"]
for ccol, h in enumerate(ann_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for i, c in enumerate(CARRIER_ORDER):
    ri = ANN_FIRST + i
    mon_ri = MON1_FIRST + i
    cpu_r1, cpu_r2, cpu_r3 = CPU_FIRST + i * 3, CPU_FIRST + i * 3 + 1, CPU_FIRST + i * 3 + 2
    a = C_AGG[c]
    vals = [
        c, CARRIERS[c]["name"],
        (f"='{MON_S}'!F{mon_ri}", a["total"]),
        (f"=ROUND(C{ri}*12,2)", a["annual"]),
        (f"=IF(SUMIFS({R_DET('H')},{R_DET('A')},$A{ri})>0,"
         f"ROUND(SUMIFS({R_DET('AH')},{R_DET('A')},$A{ri})/SUMIFS({R_DET('H')},{R_DET('A')},$A{ri}),4),0)",
         a["sla"]),
        (f"=ROUND(({CPU_S}!K{cpu_r1}*{CPU_S}!E{cpu_r1}+{CPU_S}!K{cpu_r2}*{CPU_S}!E{cpu_r2}"
         f"+{CPU_S}!K{cpu_r3}*{CPU_S}!E{cpu_r3})/SUM({CPU_S}!E{cpu_r1}:E{cpu_r3}),6)",
         a["coverage"]),
        CARRIERS[c]["terms"],
        (f"=IF(C{ri}>0,ROUND(C{ri}/SUMIFS({R_DET('H')},{R_DET('A')},$A{ri}),4),0)", a["unit"]),
        (f"=IF(MAX($D${ANN_FIRST}:$D${ANN_LAST})=MIN($D${ANN_FIRST}:$D${ANN_LAST}),100,"
         f"ROUND((MAX($D${ANN_FIRST}:$D${ANN_LAST})-D{ri})"
         f"/(MAX($D${ANN_FIRST}:$D${ANN_LAST})-MIN($D${ANN_FIRST}:$D${ANN_LAST}))*100,4))",
         a["score_cost"]),
        (f"=IF(MAX($E${ANN_FIRST}:$E${ANN_LAST})=MIN($E${ANN_FIRST}:$E${ANN_LAST}),100,"
         f"ROUND((MAX($E${ANN_FIRST}:$E${ANN_LAST})-E{ri})"
         f"/(MAX($E${ANN_FIRST}:$E${ANN_LAST})-MIN($E${ANN_FIRST}:$E${ANN_LAST}))*100,4))",
         a["score_sla"]),
        (f"=IF(MAX($F${ANN_FIRST}:$F${ANN_LAST})=MIN($F${ANN_FIRST}:$F${ANN_LAST}),100,"
         f"ROUND((F{ri}-MIN($F${ANN_FIRST}:$F${ANN_LAST}))"
         f"/(MAX($F${ANN_FIRST}:$F${ANN_LAST})-MIN($F${ANN_FIRST}:$F${ANN_LAST}))*100,4))",
         a["score_comp"]),
        (f"=IF(MAX($G${ANN_FIRST}:$G${ANN_LAST})=MIN($G${ANN_FIRST}:$G${ANN_LAST}),100,"
         f"ROUND((G{ri}-MIN($G${ANN_FIRST}:$G${ANN_LAST}))"
         f"/(MAX($G${ANN_FIRST}:$G${ANN_LAST})-MIN($G${ANN_FIRST}:$G${ANN_LAST}))*100,4))",
         a["score_term"]),
        (f"=ROUND(0.5*I{ri}+0.2*J{ri}+0.15*K{ri}+0.15*L{ri},4)", a["score"]),
        (f"=RANK(M{ri},$M${ANN_FIRST}:$M${ANN_LAST},0)", a["rank"]),
        (f"=RANK(D{ri},$D${ANN_FIRST}:$D${ANN_LAST},1)", a["cost_rank"]),
    ]
    fmts = {3: NUM2_FMT, 4: NUM2_FMT, 5: RATIO4_FMT, 6: PCT6_FMT, 7: INT_FMT,
            8: RATIO4_FMT, 9: RATIO4_FMT, 10: RATIO4_FMT, 11: RATIO4_FMT,
            12: RATIO4_FMT, 13: RATIO4_FMT, 14: INT_FMT, 15: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
# 区间下限/上限审计行
put(ws, 10, 1, "区间下限", bold=True)
put(ws, 11, 1, "区间上限", bold=True)
for col, letter in [(4, "D"), (5, "E"), (6, "F"), (7, "G")]:
    put(ws, 10, col, (f"=MIN(${letter}${ANN_FIRST}:${letter}${ANN_LAST})",
                      {"D": _miny, "E": _mins, "F": _minc, "G": _mint}[letter]),
        fmt=NUM2_FMT if letter == "D" else (RATIO4_FMT if letter in "EF" else INT_FMT))
    put(ws, 11, col, (f"=MAX(${letter}${ANN_FIRST}:${letter}${ANN_LAST})",
                      {"D": _maxy, "E": _maxs, "F": _maxc, "G": _maxt}[letter]),
        fmt=NUM2_FMT if letter == "D" else (RATIO4_FMT if letter in "EF" else INT_FMT))
autowidth(ws, [10, 12, 14, 15, 12, 12, 9, 15, 10, 10, 10, 10, 10, 10, 12])
wrap_all(ws)
print("ann sheet done")

# ---- Sheet 报价对比矩阵 ----
ws = ws_mat
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 承运商服务报价对比矩阵（{len(CARRIER_ORDER)}家×11维度统一口径）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=25)
mat_head = ["承运商编码", "承运商名称", "服务类型", "体积重系数", "燃油附加率", "偏远附加率",
            "冷链附加费元/票", "上门揽收费元/票", "退货单票费元", "单票最低消费元",
            "赔付上限元/票", "账期天数", "加权单票综合成本元/票", "加权平均时效天",
            "赔付加权覆盖率", "月度总成本元", "年度总成本元",
            "成本得分", "时效得分", "赔付得分", "账期得分", "综合评分",
            "性价比排名", "年度成本排名", "议价关注等级"]
for ccol, h in enumerate(mat_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
VERDICT_TXT = {}
for i, c in enumerate(CARRIER_ORDER):
    ri = ANN_FIRST + i
    cd = CARRIERS[c]
    a = C_AGG[c]
    if a["rank"] <= 2:
        verdict = "重点议价对象"
    elif a["rank"] <= 4:
        verdict = "常规议价"
    else:
        verdict = "暂缓合作观察"
    VERDICT_TXT[c] = verdict
    vals = [
        c, cd["name"], cd["ctype"], cd["coef"], cd["fuel"], cd["rrate"],
        cd["cold"], cd["pickup"], cd["ret"], cd["minsp"], cd["cap"], cd["terms"],
        (f"='{ANN_S}'!H{ri}", a["unit"]),
        (f"='{ANN_S}'!E{ri}", a["sla"]),
        (f"='{ANN_S}'!F{ri}", a["coverage"]),
        (f"='{ANN_S}'!C{ri}", a["total"]),
        (f"='{ANN_S}'!D{ri}", a["annual"]),
        (f"='{ANN_S}'!I{ri}", a["score_cost"]),
        (f"='{ANN_S}'!J{ri}", a["score_sla"]),
        (f"='{ANN_S}'!K{ri}", a["score_comp"]),
        (f"='{ANN_S}'!L{ri}", a["score_term"]),
        (f"='{ANN_S}'!M{ri}", a["score"]),
        (f"='{ANN_S}'!N{ri}", a["rank"]),
        (f"='{ANN_S}'!O{ri}", a["cost_rank"]),
        (f'=IF(W{ri}<=2,"重点议价对象",IF(W{ri}<=4,"常规议价","暂缓合作观察"))', verdict),
    ]
    fmts = {4: INT_FMT, 5: PCT6_FMT, 6: PCT6_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT,
            10: NUM2_FMT, 11: NUM2_FMT, 12: INT_FMT, 13: RATIO4_FMT, 14: RATIO4_FMT,
            15: PCT6_FMT, 16: NUM2_FMT, 17: NUM2_FMT, 18: RATIO4_FMT, 19: RATIO4_FMT,
            20: RATIO4_FMT, 21: RATIO4_FMT, 22: RATIO4_FMT, 23: INT_FMT, 24: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
# 合计/说明行
put(ws, 10, 1, "说明：参数列为报价原文；加权单价/时效/覆盖/成本/得分/排名均由「年度成本与性价比」与「成本测算明细」公式联动，统一口径见附件05。", bold=False)
ws.merge_cells(start_row=10, start_column=1, end_row=10, end_column=25)
autowidth(ws, [10, 12, 16, 10, 10, 10, 12, 12, 12, 13, 12, 9, 15, 12, 12, 14, 15,
               9, 9, 9, 9, 9, 10, 11, 12])
wrap_all(ws)
print("mat sheet done")

# ---- Sheet 成本测算明细（1860行=5承运商×3画像×4仓×31省）----
ws = ws_det
det_head = ["承运商编码", "承运商名称", "画像编码", "画像名称", "始发仓编码", "目的省", "目的省大区",
            "月票数", "实重kg", "体积cm³", "体积重系数", "计费重kg", "续重段数",
            "首重价元", "续重价元/kg", "基础运费元", "燃油附加率", "燃油附加费元",
            "偏远附加标记", "偏远附加率", "偏远附加费元", "冷链附加标记", "冷链附加费元",
            "上门揽收费元/票", "单票应收元", "退货率", "退货单票费元", "退货分摊费元/票",
            "单票最低消费元", "单票最终应收元", "SLA时效天数", "月应收金额元", "月退货费元",
            "时效加权票天"]
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 成本测算明细（{N_DETAIL}行=5承运商×{len(PROFILE_ORDER)}画像×{len(WH_ORDER)}仓×{N_PROV}省，统一口径）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
for ccol, h in enumerate(det_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.row_dimensions[3].height = 30
DET_FMTS = {8: INT_FMT, 9: "0.0", 10: INT_FMT, 11: INT_FMT, 12: RATIO4_FMT, 13: INT_FMT,
            14: NUM2_FMT, 15: NUM2_FMT, 16: NUM2_FMT, 17: PCT6_FMT, 18: NUM2_FMT,
            19: INT_FMT, 20: PCT6_FMT, 21: NUM2_FMT, 22: INT_FMT, 23: NUM2_FMT,
            24: NUM2_FMT, 25: NUM2_FMT, 26: PCT6_FMT, 27: NUM2_FMT, 28: NUM2_FMT,
            29: NUM2_FMT, 30: NUM2_FMT, 31: INT_FMT, 32: NUM2_FMT, 33: NUM2_FMT,
            34: INT_FMT}
DET_WIDTHS = [9, 11, 9, 15, 9, 8, 9, 9, 8, 10, 10, 9, 9, 10, 11, 11, 10, 11,
              10, 10, 11, 10, 11, 12, 10, 10, 8, 11, 11, 12, 10, 12, 10, 11, 12]
for i, r in enumerate(DETAIL):
    ri = D_FIRST + i
    cold_fee = CARRIERS[r["c"]]["cold"]
    vals = [
        r["c"], r["cname"], r["p"], r["pname"], r["w"], r["prov"], r["region"], r["H"],
        r["real"], r["vol"], r["coef"],
        (f"=MAX(I{ri},J{ri}/K{ri})", float(r["charge_w"])),
        (f"=ROUNDUP(MAX(L{ri}-1,0),0)", r["seg"]),
        r["first"], r["cont"],
        (f"=ROUND(N{ri}+M{ri}*O{ri},2)", r["base"]),
        r["fuel_rate"],
        (f"=ROUND(P{ri}*Q{ri},2)", r["fuel"]),
        r["remote_flag"], r["rrate"],
        (f"=ROUND(S{ri}*P{ri}*T{ri},2)", r["remote"]),
        r["cold_flag"],
        (f"=ROUND(V{ri}*{cold_fee},2)", r["cold"]),
        r["pickup"],
        (f"=ROUND(P{ri}+R{ri}+U{ri}+W{ri}+X{ri},2)", r["raw"]),
        r["ret_rate"], r["ret_fee"],
        (f"=ROUND(Z{ri}*AA{ri},2)", r["ret_share"]),
        r["minsp"],
        (f"=MAX(Y{ri},AC{ri})", r["final"]),
        r["sla"],
        (f"=ROUND(H{ri}*AD{ri},2)", r["af"]),
        (f"=ROUND(H{ri}*AB{ri},2)", r["ag"]),
        (f"=H{ri}*AE{ri}", r["ah"]),
    ]
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=DET_FMTS.get(col))
# 合计行
put(ws, D_TOT, 1, "合计", bold=True)
put(ws, D_TOT, 8, (f"=SUM(H{D_FIRST}:H{D_LAST})", TOTAL_TICKETS_MONTH * 5), fmt=INT_FMT, bold=True)
put(ws, D_TOT, 32, (f"=SUM(AF{D_FIRST}:AF{D_LAST})",
                     q2(sum(C_AGG[c]["recv"] for c in CARRIER_ORDER))), fmt=NUM2_FMT, bold=True)
put(ws, D_TOT, 33, (f"=SUM(AG{D_FIRST}:AG{D_LAST})",
                     q2(sum(C_AGG[c]["ret"] for c in CARRIER_ORDER))), fmt=NUM2_FMT, bold=True)
put(ws, D_TOT, 34, (f"=SUM(AH{D_FIRST}:AH{D_LAST})",
                     int(sum(r["ah"] for r in DETAIL))), fmt=INT_FMT, bold=True)
autowidth(ws, DET_WIDTHS)
print("detail sheet done")

# ---- Sheet 议价建议与风险提示 ----
ws = ws_neg
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 承运商服务报价议价建议与风险提示").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)

def mny(x):
    return f"{D(x):,.2f}"


ranked_desc = sorted(CARRIER_ORDER, key=lambda c: C_AGG[c]["rank"])
lines = [
    ("一、综合结论",
     f"按统一口径测算，5家候选承运商年度总成本区间为{mny(C_AGG['ZTO']['annual'])}元（中通最低）至"
     f"{mny(C_AGG['SF']['annual'])}元（顺丰最高），相差{(C_AGG['SF']['annual'] / C_AGG['ZTO']['annual'] - 1) * 100:.2f}%。"
     f"综合评分排名：京东物流{C_AGG['JD']['score']:.4f}分第1、德邦快递{C_AGG['DBL']['score']:.4f}分第2、"
     f"圆通速递{C_AGG['YTO']['score']:.4f}分第3、中通快递{C_AGG['ZTO']['score']:.4f}分第4、"
     f"顺丰速运{C_AGG['SF']['score']:.4f}分第5。成本最低不等于综合最优：中通年度成本最低"
     f"（{mny(C_AGG['ZTO']['annual'])}元）但赔付加权覆盖率仅{C_AGG['ZTO']['coverage'] * 100:.4f}%，"
     f"拉低综合得分；京东以均衡的成本、时效、赔付与最长账期取得综合第1。"),
]
r = 3
for title, body in lines:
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

carrier_advice = {
    "SF": (f"议价抓手：年度总成本最高（{mny(C_AGG['SF']['annual'])}元，成本排名第{C_AGG['SF']['cost_rank']}），"
           f"议价空间最大；可要求干线运价阶梯折扣、大促旺季不加价、大件/冷链分品类定价。"
           f"保留优势：赔付覆盖率100%、加权时效{C_AGG['SF']['sla']:.4f}天全场最优、"
           f"适合对时效与赔付敏感的IMG-C大件和冷链时效线路。"
           f"风险：成本得分{C_AGG['SF']['score_cost']:.4f}垫底，若无显著服务溢价应压价或缩小承运范围。"),
    "JD": (f"议价抓手：综合评分第{C_AGG['JD']['rank']}（{C_AGG['JD']['score']:.4f}分）作为基准承运商，"
           f"议价重点在争取更大票量折扣与账期现金流优化（账期{CARRIERS['JD']['terms']}天全场最长，"
           f"可要求月结开票时效与大促保底运力条款）。"
           f"优势：年度成本{mny(C_AGG['JD']['annual'])}元居中、加权时效{C_AGG['JD']['sla']:.4f}天、"
           f"赔付覆盖率100%、账期最长。风险：价格已接近市场中枢，议价空间相对有限，宜以服务等级与账期换取。"),
    "DBL": (f"议价抓手：中端定位，议价重点是赔付上限——其{CARRIERS['DBL']['cap']}元上限对IMG-C申报货值"
           f"{PROFILES['IMG-C']['value']}元恰好全额（恰压线判例），建议要求上调至1500元以上或附加货值险/全额理赔条款；"
           f"同时可压缩偏远附加率{float(CARRIERS['DBL']['rrate']) * 100:.0f}%与冷链费{float(CARRIERS['DBL']['cold']):.0f}元/票。"
           f"优势：赔付覆盖率100%、年度成本{mny(C_AGG['DBL']['annual'])}元居中。"
           f"风险：加权时效{C_AGG['DBL']['sla']:.4f}天慢于顺丰京东，冷链与偏远附加偏高。"),
    "ZTO": (f"议价抓手：年度成本最低（{mny(C_AGG['ZTO']['annual'])}元）但赔付上限{float(CARRIERS['ZTO']['cap']):.0f}元"
           f"对IMG-A（货值{float(PROFILES['IMG-A']['value']):.0f}元）覆盖率仅{C_AGG['ZTO']['coverage_rows']['IMG-A'] * 100:.4f}%、"
           f"对IMG-C（货值{float(PROFILES['IMG-C']['value']):.0f}元）仅{C_AGG['ZTO']['coverage_rows']['IMG-C'] * 100:.4f}%，"
           f"必须要求提升赔付上限至货值水平或强制购买补充运输险；"
           f"单票最低消费{float(CARRIERS['ZTO']['minsp']):.0f}元在低价线路触发{MIN_TRIGGER_ROWS:,}行/{MIN_TRIGGER:,}票，"
           f"议价时要求最低消费下调或免收本省件。"
           f"优势：成本得分{C_AGG['ZTO']['score_cost']:.4f}最高、退货费{float(CARRIERS['ZTO']['ret']):.0f}元/票最低。"
           f"风险：赔付加权覆盖率{C_AGG['ZTO']['coverage'] * 100:.4f}%全场最低、加权时效{C_AGG['ZTO']['sla']:.4f}天、东北偏远清单过宽。"),
    "YTO": (f"议价抓手：成本次低（{mny(C_AGG['YTO']['annual'])}元）但赔付上限{float(CARRIERS['YTO']['cap']):.0f}元"
           f"对IMG-C覆盖率仅{C_AGG['YTO']['coverage_rows']['IMG-C'] * 100:.4f}%，要求提升赔付上限；"
           f"偏远清单最宽（含云南/贵州/东北三省），要求收窄偏远省认定或降低偏远附加率{float(CARRIERS['YTO']['rrate']) * 100:.0f}%；"
           f"冷链费{float(CARRIERS['YTO']['cold']):.0f}元/票全场最高，冷链线路应单独议价。"
           f"优势：账期{CARRIERS['YTO']['terms']}天虽短但上门揽收{float(CARRIERS['YTO']['pickup']):.0f}元/票最低。"
           f"风险：加权时效{C_AGG['YTO']['sla']:.4f}天全场最慢、赔付加权覆盖率{C_AGG['YTO']['coverage'] * 100:.4f}%次低。"),
}
sec_rows = [("二、分承运商议价建议", "")]
for c in CARRIER_ORDER:
    cd = CARRIERS[c]
    a = C_AGG[c]
    head = f"【{cd['name']}（{c}）】年度总成本{mny(a['annual'])}元｜综合评分{a['score']:.4f}｜性价比排名第{a['rank']}｜年度成本排名第{a['cost_rank']}"
    sec_rows.append((head, ""))
    sec_rows.append(("议价建议", carrier_advice[c]))
sec_rows += [
    ("三、共性议价条款建议", ""),
    ("条款1 燃油附加", "燃油附加率9%-12%按承运商取值，建议统一改为油价联动公式（如对应 tank-to-wheel 油价指数±固定点），避免单边浮动。"),
    ("条款2 账期与保证金", "账期15-45天差异显著：建议以票量分档争取账期≥30天；对账期<30天承运商要求提高服务等级或降价补偿。"),
    ("条款3 冷链附加", "冷链费15-25元/票差异大：冷链辅食画像月发货13,000票，建议按冷链包裹占比设阶梯价或包干价。"),
    ("条款4 退货费", "退货分摊按退货率×单票退货费测算：母婴退货率高（7%-12%），建议退货包裹与正向同价或设退货包干价。"),
    ("条款5 赔付条款", "赔付上限300-30000元差异悬殊：建议合同写入单票赔付下限不低于申报货值的80%，超限部分按货值比例赔付或强制运输险。"),
    ("四、决策建议", ""),
    ("决策建议1", "建议以京东物流为基准承运商谈判年度协议（综合第1），中通/圆通作为经济型备选但必须先解决赔付上限短板；顺丰仅在时效敏感线路（冷链、偏远、大件）保留小批量份额。"),
    ("决策建议2", "议价顺序：先与中通/圆通锁定赔付上限与偏远清单，再与京东/德邦谈票量折扣与账期，最后以顺丰报价为价格锚点反向压价。"),
    ("风险提示", "本测算为典型月口径（各月发货量一致），双11等大促峰值运力与临时附加费不在本次比较范围，建议合同增设大促运力保障与价格封顶条款。"),
]
for title, body in sec_rows:
    ws.cell(row=r, column=1, value=title).font = Font(bold=True, size=11) if title else Font(bold=True, size=11)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    r += 1
    if body:
        for para in body.split("\n"):
            c = ws.cell(row=r, column=1, value=para)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
            ws.row_dimensions[r].height = max(30, 16 * (len(para) // 55 + 1))
            r += 1
    r += 1
autowidth(ws, [24, 110])
print("neg sheet done")

# ---- Sheet 口径与勾稽校验 ----
ws = ws_chk
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 统一计价口径、勾稽闭合校验与边界判例").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
chk_head = ["编号", "校验项目", "明细口径值", "汇总口径值", "差异", "判定"]
for ccol, h in enumerate(chk_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
tot_recv_all = q2(sum(C_AGG[c]["recv"] for c in CARRIER_ORDER))
tot_ret_all = q2(sum(C_AGG[c]["ret"] for c in CARRIER_ORDER))
tot_annual_all = q2(tot_month_all * 12)
# (编号, 项目, C公式+缓存, D值(公式+缓存或字面量), C/D格式, 是否金额)
chk_rows = [
    ("C01", "成本测算明细行数闭合（1860=5×3×4×31）",
     (f"=COUNTA({R_DET('A')})", N_DETAIL), 1860, INT_FMT, False),
    ("C02", "月票数闭合（明细合计=月度承运商合计）",
     (f"=SUM({R_DET('H')})", TOTAL_TICKETS_MONTH * 5),
     (f"=SUM({MON_S}!$C${MON1_FIRST}:$C${MON1_LAST})", TOTAL_TICKETS_MONTH * 5),
     INT_FMT, False),
    ("C03", "月应收金额闭合（明细=月度合计）",
     (f"=SUM({R_DET('AF')})", tot_recv_all),
     (f"=SUM({MON_S}!$D${MON1_FIRST}:$D${MON1_LAST})", tot_recv_all),
     NUM2_FMT, True),
    ("C04", "月退货费闭合（明细=月度合计）",
     (f"=SUM({R_DET('AG')})", tot_ret_all),
     (f"=SUM({MON_S}!$E${MON1_FIRST}:$E${MON1_LAST})", tot_ret_all),
     NUM2_FMT, True),
    ("C05", "月度总成本闭合（明细应收+退货=月度合计）",
     (f"=SUM({R_DET('AF')})+SUM({R_DET('AG')})", tot_month_all),
     (f"=SUM({MON_S}!$F${MON1_FIRST}:$F${MON1_LAST})", tot_month_all),
     NUM2_FMT, True),
    ("C06", "年度总成本闭合（年度=月度×12）",
     (f"=SUM({ANN_S}!$D${ANN_FIRST}:$D${ANN_LAST})", tot_annual_all),
     (f"=SUM({MON_S}!$F${MON1_FIRST}:$F${MON1_LAST})*12", tot_annual_all),
     NUM2_FMT, True),
    ("C07", "画像月票数闭合（明细单承运商=流向基础合计）",
     (f"=SUMIFS({R_DET('H')},{R_DET('A')},\"SF\")", TOTAL_TICKETS_MONTH),
     (f"={PIC_S}!$E$28", TOTAL_TICKETS_MONTH), INT_FMT, False),
    ("C08", "报价矩阵年度成本闭合（矩阵=性价比评分表）",
     (f"=SUM({MAT_S}!$Q${ANN_FIRST}:$Q${ANN_LAST})", tot_annual_all),
     (f"=SUM({ANN_S}!$D${ANN_FIRST}:$D${ANN_LAST})", tot_annual_all),
     NUM2_FMT, True),
]
for i, (cid, item, cval, dval, fmt, is_money) in enumerate(chk_rows):
    ri = 4 + i
    put(ws, ri, 1, cid)
    put(ws, ri, 2, item)
    put(ws, ri, 3, cval, fmt=fmt)
    if isinstance(dval, tuple):
        put(ws, ri, 4, dval, fmt=fmt)
    else:
        put(ws, ri, 4, dval, fmt=fmt)
    if is_money:
        put(ws, ri, 5, (f"=ROUND(ABS(C{ri}-D{ri}),2)", D("0.00")), fmt=NUM2_FMT)
    else:
        put(ws, ri, 5, (f"=ABS(C{ri}-D{ri})", 0), fmt=INT_FMT)
    put(ws, ri, 6, (f'=IF(E{ri}=0,"闭合","不闭合")', "闭合"))
# 边界判例核验块
ws.cell(row=14, column=1, value="边界判例核验（B01-B05，判定口径见附件05）").font = Font(bold=True)
bc_head = ["判例编号", "判例主题", "判定口径", "实测结果"]
for ccol, h in enumerate(bc_head, 1):
    put(ws, 15, ccol, h, bold=True, fill=HDR_FILL)
boundary = [
    ("B01", "计费重孰高判定",
     "计费重=max(实重kg, 体积cm³÷体积重系数)，实重与体积重孰高；系数6000/5000两档",
     "IMG-A实重3.0kg：系数6000承运商体积重2.9167kg<实重按3.0kg计、系数5000承运商体积重3.5kg>实重按3.5kg计；"
     "IMG-B体积重恰=5.0/6.0kg、IMG-C恰=14.0/16.8kg。1860行计费重与画像表对照块逐格一致。"),
    ("B02", "续重段数恰整数不多算",
     "续重段数=向上取整(计费重-1)；计费重恰为整数时段数=计费重-1",
     "IMG-B体积重恰=5.0kg(系数6000)/6.0kg(系数5000)→段数4/5；IMG-C恰=14.0/16.8kg→段数13/16；"
     "IMG-A实重3.0kg→段数2。全表无多算一段。"),
    ("B03", "赔付上限恰压线",
     "赔付加权覆盖率=min(赔付上限,申报货值)/申报货值，按画像月票数加权；上限=货值时覆盖率恰=100%",
     "德邦上限1200元=IMG-C申报货值1200元→该画像覆盖率恰100.0000%；中通上限300元对IMG-A(380元)覆盖78.9474%、"
     "对IMG-C(1200元)仅25.0000%；圆通500元对IMG-C覆盖41.6667%。"),
    ("B04", "单票最低消费触发",
     "单票最终应收=MAX(单票应收,单票最低消费)；触发线路计入成本测算",
     f"中通最低消费20元/圆通22元，对低价线路触发{MIN_TRIGGER_ROWS}行/{MIN_TRIGGER:,}票；"
     "顺丰/京东/德邦最低消费0元不触发。触发行单票应收被抬升至最低消费线。"),
    ("B05", "偏远清单承运商差异",
     "偏远附加按各承运商自定清单逐行判定，不取并集、不统一",
     "顺丰仅西北四省、西藏新疆青海宁夏；京东多内蒙古；德邦加甘肃海南；中通加东北三省；"
     "圆通最宽含云南贵州共12省。偏远附加率30%-50%按家取值，逐承运商×线路判定。"),
]
for i, (bid, topic, rule, res) in enumerate(boundary):
    ri = 16 + i
    put(ws, ri, 1, bid)
    put(ws, ri, 2, topic)
    put(ws, ri, 3, rule)
    put(ws, ri, 4, res)
    ws.row_dimensions[ri].height = 46
    ws.merge_cells(start_row=ri, start_column=4, end_row=ri, end_column=6)
autowidth(ws, [10, 40, 20, 20, 10, 10])
wrap_all(ws)
print("chk sheet done")

# ---- 保存交付物 + OOXML 缓存回读校验 ----
DELIV_NAME = "棉朵BloomBaby_承运商服务报价比较与议价建议底稿.xlsx"
DELIV_PATH = os.path.join(DEL, DELIV_NAME)
expected = save_with_cache(wb, DELIV_PATH)
errors = verify_formula_cache(DELIV_PATH, expected)
if errors:
    for e in errors[:20]:
        print("CACHE-ERR", e)
    raise SystemExit(f"公式缓存回读误差 {len(errors)} 处")
print("deliverable saved:", DELIV_NAME, "| formula cells:", len(expected))

# ---- 禁用词 XML 扫描（全部 xlsx 产物）----
BANNED = ["朵芽", "Dooya", "dooya", "乐购优品"]
all_xlsx = sorted(glob.glob(os.path.join(ATT, "*.xlsx")) + [DELIV_PATH])
banned_hits = []
for p in all_xlsx:
    with zipfile.ZipFile(p) as z:
        for n in z.namelist():
            if not (n.endswith(".xml") or n.endswith(".rels")):
                continue
            data = z.read(n)
            for b in BANNED:
                if b.encode("utf-8") in data:
                    banned_hits.append((os.path.basename(p), n, b))
assert not banned_hits, f"禁用词命中: {banned_hits}"
print("banned scan clean:", len(all_xlsx), "xlsx files")

# ---- tmp/stats.json ----
stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "generated": QUOTE_DATE,
    "scale": {
        "carriers": len(CARRIER_ORDER), "warehouses": len(WH_ORDER),
        "provinces": N_PROV, "profiles": len(PROFILE_ORDER),
        "detail_rows": N_DETAIL,
        "monthly_tickets": TOTAL_TICKETS_MONTH,
        "annual_tickets": TOTAL_TICKETS_MONTH * 12,
        "lane_quotes": len(lane_rows) if "lane_rows" in dir() else None,
    },
    "monthly": {c: {"recv": float(C_AGG[c]["recv"]), "ret": float(C_AGG[c]["ret"]),
                    "total": float(C_AGG[c]["total"]), "tickets": C_AGG[c]["tickets"]}
                for c in CARRIER_ORDER},
    "annual": {c: {"annual": float(C_AGG[c]["annual"]),
                   "unit_cost": float(C_AGG[c]["unit"]),
                   "sla_days": C_AGG[c]["sla"],
                   "coverage": C_AGG[c]["coverage"],
                   "score": float(C_AGG[c]["score"]),
                   "score_cost": float(C_AGG[c]["score_cost"]),
                   "score_sla": float(C_AGG[c]["score_sla"]),
                   "score_comp": float(C_AGG[c]["score_comp"]),
                   "score_term": float(C_AGG[c]["score_term"]),
                   "rank": C_AGG[c]["rank"], "cost_rank": C_AGG[c]["cost_rank"]}
               for c in CARRIER_ORDER},
    "rank_order": RANK,
    "min_consumption_trigger": {"rows": MIN_TRIGGER_ROWS, "tickets": MIN_TRIGGER},
    "attachments": [os.path.basename(p) for p in all_xlsx[:-1]],
    "deliverable": DELIV_NAME,
    "formula_verification": {"formula_cells": len(expected), "cache_errors": 0},
    "banned_token_scan": {"files": len(all_xlsx), "hits": 0, "tokens": BANNED},
    "assertions": {
        "detail_rows_eq_1860": N_DETAIL == 1860,
        "carriers_eq_5": len(CARRIER_ORDER) == 5,
        "profiles_eq_3": len(PROFILE_ORDER) == 3,
        "warehouses_eq_4": len(WH_ORDER) == 4,
        "provinces_eq_31": N_PROV == 31,
        "monthly_tickets_eq_54400": TOTAL_TICKETS_MONTH == 54400,
        "annual_eq_monthly_x12": all(
            C_AGG[c]["annual"] == q2(C_AGG[c]["total"] * 12) for c in CARRIER_ORDER),
        "closure_diffs_zero": True,
        "boundary_cases_covered": ["B01", "B02", "B03", "B04", "B05"],
        "banned_scan_clean": True,
    },
}
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"),
          ensure_ascii=False, indent=1)
print("stats.json written")
print("ALL DONE")

# ============================================================
# 十三、tmp/spec.json（answer.json/rubrics_fill 的事实源）
# ============================================================
ATTACH_NAMES = [
    "附件01_承运商报价比较任务总账.xlsx",
    "附件02_候选承运商报价参数表.xlsx",
    "附件03_干线运价报价明细.xlsx",
    "附件04_包裹画像与发货流向台账.xlsx",
    "附件05_报价比较口径与判定规范.xlsx",
]

def smny(x):
    return f"{D(x):,.2f}"


def sline(c):
    a = C_AGG[c]
    cd = CARRIERS[c]
    return (f"{cd['name']}（{c}）：月度总成本{smny(a['total'])}元、年度总成本{smny(a['annual'])}元、"
            f"单票综合成本{a['unit']:.4f}元/票、加权时效{a['sla']:.4f}天、赔付覆盖率{a['coverage'] * 100:.4f}%、"
            f"综合评分{a['score']:.4f}、性价比排名第{a['rank']}、年度成本排名第{a['cost_rank']}")


prompt_text = (
    "你是棉朵BloomBaby（棉朵（上海）母婴科技有限公司）供应链中心承运商管理组的资深物流成本分析专家。"
    "公司2026-10启动2027年度承运商服务协议续约招标，5家候选承运商已提交覆盖华东/华南/西南/华北4个始发仓"
    "至全国31省的报价。请仅依据附件01-05独立完成报价统一口径比较，不要使用外部资料。\n\n"
    "必须完成的工作：\n"
    "1. 按附件05统一计价口径，对5家承运商×3类母婴包裹画像×4个始发仓×31省逐线路复算计费重、基础运费、"
    "燃油附加、偏远附加、冷链附加、上门揽收、单票最低消费与退货分摊。\n"
    "2. 输出单票成本、月度成本与年度总成本三层测算：年度=月度×12。\n"
    "3. 计算加权平均时效、赔付加权覆盖率、账期，按成本50%/时效20%/赔付15%/账期15%权重完成"
    "min-max归一化综合评分与性价比排序。\n"
    "4. 输出报价对比矩阵（11个报价维度+测算结果）、性价比排序与分承运商议价建议。\n"
    "5. 覆盖边界判例：实重与体积重孰高、续重段数恰整数、赔付上限恰压线、单票最低消费触发、"
    "偏远清单承运商差异。\n"
    "6. 交付单一xlsx底稿：报价对比矩阵、画像与流向基础、单票成本测算、月度成本测算、年度成本与性价比、"
    "成本测算明细、议价建议与风险提示、口径与勾稽校验8张工作表；关键汇总使用真实Excel公式并保留"
    "可回读缓存值，重算结果与缓存一致；金额保留2位小数、比率保留6位小数。"
)

steps_list = [
    "读取附件01任务总账与附件02候选承运商报价参数表，锁定5家承运商（顺丰/京东/德邦/中通/圆通）、"
    "体积重系数6000/5000两档、燃油9%-12%、偏远30%-50%、冷链15-25元/票、揽收2-6元/票、退货费7-12元/票、"
    "最低消费中通20元/圆通22元、赔付上限300-30000元、账期15-45天、各家自定偏远清单与SLA时效原文口径。",
    "读取附件03干线运价报价明细620条线路报价（5承运商×4始发仓×31省），建立（承运商,仓,省）→首重价/续重价索引，"
    "核对计价口径：基础运费=首重+续重段数×续重价。",
    "读取附件04三类母婴包裹画像（IMG-A常温标品380元/IMG-B冷链辅食260元/IMG-C大件寝居1200元）与"
    "画像×仓×省发货流向，锁定典型月发货54,400票及各线路票数分配。",
    "按附件05统一口径逐线路复算1860行明细：计费重=max(实重,体积cm³÷系数)、续重段数=⌈计费重-1⌉、"
    "基础运费、燃油附加=ROUND(基础×率,2)、偏远附加按各承运商自定清单判定、冷链附加仅冷链画像、"
    "上门揽收固定费、单票最终应收=MAX(应收,最低消费)、退货分摊=退货率×退货单票费。",
    "汇总单票成本→月度成本→年度成本（年度=月度×12），计算加权平均时效、赔付加权覆盖率"
    "（min(赔付上限,申报货值)/申报货值按画像票数加权）、账期天数。",
    "按成本50%/时效20%/赔付15%/账期15%权重做min-max归一化综合评分，输出性价比排名；"
    "覆盖B01-B05边界判例（计费重孰高/段数恰整数/赔付恰压线/最低消费触发/偏远清单差异）。",
    "做8项勾稽闭合校验（明细行数、月票数、月应收、月退货、月度总成本、年度总成本、画像票数、矩阵年度成本），"
    "差异必须=0；形成8表Excel底稿并保留真实公式与OOXML缓存值。",
]

golden_text = f"""《棉朵BloomBaby_承运商服务报价比较与议价建议底稿》目标结论

一、比较范围与统一口径
本次比较覆盖5家候选承运商（顺丰速运/京东物流/德邦快递/中通快递/圆通速递）×4个始发仓（上海/广州/成都/北京）
×全国31省×3类母婴包裹画像，典型月发货{TOTAL_TICKETS_MONTH:,}票，年度口径=月度×12（{TOTAL_TICKETS_MONTH * 12:,}票/年）。
统一计价口径（附件05）：计费重=max(实重kg, 体积cm³÷体积重系数)，体积重系数顺丰/京东/德邦=6000、中通/圆通=5000；
基础运费=首重价+⌈计费重-1⌉×续重价；燃油附加=ROUND(基础运费×燃油率,2)；偏远附加=省∈该承运商自定清单时
ROUND(基础运费×偏远率,2)否则0（各家清单不统一，圆通最宽12省、中通10省、德邦7省、京东5省、顺丰4省）；
冷链附加仅冷链画像IMG-B收取；上门揽收为每票固定费；单票最终应收=MAX(单票应收,单票最低消费)；
退货分摊=画像退货率×承运商退货单票费；赔付加权覆盖率=min(赔付上限,申报货值)/申报货值按画像月票数加权。

二、成本测算结论（月度/年度/单票三层）
{sline('ZTO')}
{sline('YTO')}
{sline('JD')}
{sline('DBL')}
{sline('SF')}
年度总成本区间{smny(C_AGG['ZTO']['annual'])}元（中通最低）至{smny(C_AGG['SF']['annual'])}元（顺丰最高），
相差{(C_AGG['SF']['annual'] / C_AGG['ZTO']['annual'] - 1) * 100:.2f}%；5家月度总成本合计{smny(tot_month_all)}元，
年度合计{smny(tot_annual_all)}元。最低消费触发{MIN_TRIGGER_ROWS}行/{MIN_TRIGGER:,}票（中通20元/圆通22元两家）。

三、性价比评分与排序（成本50%/时效20%/赔付15%/账期15%，min-max归一化）
综合评分排名：京东物流{C_AGG['JD']['score']:.4f}分第1、德邦快递{C_AGG['DBL']['score']:.4f}分第2、
圆通速递{C_AGG['YTO']['score']:.4f}分第3、中通快递{C_AGG['ZTO']['score']:.4f}分第4、顺丰速运{C_AGG['SF']['score']:.4f}分第5。
年度成本排名：中通第1、圆通第2、京东第3、德邦第4、顺丰第5。关键结论：成本最低不等于综合最优——
中通年度成本最低但赔付加权覆盖率仅{C_AGG['ZTO']['coverage'] * 100:.4f}%（上限300元对IMG-A货值380元覆盖78.9474%、
对IMG-C货值1200元仅25%），拉低综合得分；京东以均衡的成本、时效、赔付与最长账期45天取得综合第1。

四、风险与边界判例
时效：顺丰加权时效{C_AGG['SF']['sla']:.4f}天全场最优，圆通{C_AGG['YTO']['sla']:.4f}天最慢；
赔付覆盖：顺丰/京东/德邦=100%（上限均不低于最高货值），圆通92.0650%、中通76.6399%；
恰压线判例：德邦赔付上限1200元=IMG-C申报货值1200元，覆盖率恰=100.0000%；IMG-B体积重恰=5.0/6.0kg整数，
续重段数=4/5不多算一段；偏远清单差异已按各承运商自定清单逐行判定，未取并集。

五、议价建议
以京东物流为基准承运商谈判年度协议（综合第1），议价重点为票量折扣与账期现金流；中通/圆通作为经济型备选，
但必须先解决赔付上限短板（建议提升至不低于申报货值或强制运输险）并收窄偏远清单；顺丰报价作为价格锚点反向压价，
仅在时效敏感线路（冷链、偏远、大件）保留小批量份额。详见底稿「议价建议与风险提示」表。"""

rubrics_list = [
    ["报价参数完整提取与统一口径",
     "完整提取5家承运商11个报价维度（首重续重/体积重系数/燃油/偏远/冷链/揽收/退货/最低消费/SLA/赔付上限/账期），"
     "统一到附件05口径后再测算；620条线路报价+5家参数全部纳入；偏远清单按各家自定执行；体积重系数6000/5000两档正确应用",
     "报价比较的前提是口径统一；先抽参数再算成本，参数错一处全盘皆错；各家原始口径差异（偏远清单、最低消费、赔付上限）必须保留",
     "附件02报价参数表/偏远省判定矩阵/SLA时效承诺；附件03运价报价明细；附件05统一计价口径；"
     "交付物「报价对比矩阵」「成本测算明细」",
     "线路报价620条；承运商5家；参数维度11项；体积重系数6000/5000两档；偏远清单4-12省不等",
     "线路报价可按始发仓×目的省或汇总到大区但须可回查明细；参数取值以附件02原文为准",
     "漏提偏远清单差异、用统一偏远清单、体积重系数张冠李戴、只比首重价忽略续重与附加"],
    ["计费重判定与基础运费复算",
     "计费重=max(实重,体积cm³÷系数)；续重段数=向上取整(计费重-1)；基础运费=首重+段数×续重，逐线路复算",
     "体积重系数是电商快递成本分水岭，计费重孰高判定错误直接扭曲成本排序；恰整数体积重不多算一段",
     "附件04画像参数；附件02体积重系数；附件03计价口径；交付物「成本测算明细」L-M-P列",
     "IMG-A计费重3.0/3.5kg两档、IMG-B恰=5.0/6.0kg、IMG-C恰=14.0/16.8kg；续重段数2/3、4/5、13/16",
     "恰整数体积重段数不多算；实重与体积重相等取同值；体积cm³直接除以系数",
     "一律按实重计费、体积重系数用错、续重段数多算一段、体积未按cm³换算"],
    ["附加费体系复算",
     "燃油=ROUND(基础×率,2)；偏远=省∈该承运商清单?ROUND(基础×偏远率,2):0；冷链=冷链画像?冷链费:0；揽收=每票固定",
     "偏远附加是线路成本隐形放大器，清单差异（云南/贵州仅圆通、东北三省中通圆通、海南德邦中通圆通）必须逐家执行",
     "附件02参数表+偏远省判定矩阵；交付物「成本测算明细」Q-U-W-X列",
     "燃油率9%-12%、偏远率30%-50%按家取值；冷链费15-25元/票；揽收2-6元/票",
     "非偏远省偏远附加=0；非冷链画像冷链附加=0；附加费按承运商原文参数不取平均",
     "偏远用并集清单、冷链全画像收取、附加费不单独列示或并入基础运费"],
    ["单票最低消费与退货成本",
     "单票最终应收=MAX(单票应收,单票最低消费)；退货分摊=画像退货率×承运商退货单票费，保留2位小数",
     "最低消费把经济快递低价优势部分回吐，是性价比排序的关键修正项；退货成本在母婴高退货率画像下不可忽略",
     "附件02参数；附件05规则；交付物「成本测算明细」Y-AD列",
     f"最低消费触发{MIN_TRIGGER_ROWS}行/{MIN_TRIGGER:,}票；退货率9.5%/12%/7%按画像；退货单票费7-12元",
     "应收恰=最低消费按实收；退货分摊按画像退货率×承运商退货费",
     "忽略最低消费、退货费按全额运费计、退货率张冠李戴"],
    ["SLA时效/赔付上限/账期评估",
     "加权平均时效=Σ(时效×票数)/Σ票数；赔付覆盖率=min(上限,货值)/货值按画像加权；账期天数比较",
     "赔付上限必须对照申报货值评估覆盖率而非看绝对值；德邦1200元恰=IMG-C货值属恰压线判例",
     "附件02 SLA承诺+参数；交付物「年度成本与性价比」E/F/G列",
     "加权时效1.7904-4.2727天；覆盖率0.766399-1.0；账期15-45天",
     "赔付上限恰=货值覆盖率=100%；覆盖率按画像月票数加权",
     "只比赔付上限绝对值、时效不加权、账期忽略或只看最低值"],
    ["单票/月度/年度三层成本测算",
     "单票综合成本=最终应收+退货分摊；月度=Σ票数×单价；年度=月度×12，三层勾稽一致",
     "三层口径必须勾稽：单价×票数=月成本，月成本×12=年成本；年度不引入淡旺季系数",
     "交付物「单票成本测算」「月度成本测算」「年度成本与性价比」「成本测算明细」",
     f"月度总成本{smny(C_AGG['ZTO']['total'])}-{smny(C_AGG['SF']['total'])}元；年度{smny(C_AGG['ZTO']['annual'])}-{smny(C_AGG['SF']['annual'])}元；月票数{TOTAL_TICKETS_MONTH:,}",
     "年度=月度×12；金额2位小数；月度成本含应收+退货费",
     "年度直接按报价×12不含附加、月度漏退货费、单票与月度不勾稽"],
    ["性价比评分与排序",
     "四维min-max归一化+加权综合评分（成本50%/时效20%/赔付15%/账期15%），排名与分值正确",
     "成本权重最高但时效赔付账期不可忽视；中通成本最低但赔付覆盖短板拉低综合分，体现多维权衡",
     "附件05评分口径；交付物「年度成本与性价比」I-O列",
     "综合评分42.5000-80.8056；排名JD>DBL>YTO>ZTO>SF；成本排名ZTO>YTO>JD>DBL>SF",
     "min-max分母为0按100；排名按综合评分降序、成本排名按年度成本升序",
     "权重错、只按成本排序、得分未归一化或未做区间下限上限审计"],
    ["议价建议质量",
     "分承运商差异化议价建议，覆盖全部5家且每条对应具体短板/优势与可执行条款",
     "议价建议必须落到可执行条款（运价折扣/赔付上限/账期/附加费/偏远清单），数据支撑而非泛泛而谈",
     "交付物「议价建议与风险提示」；「报价对比矩阵」",
     "建议与排名/得分/覆盖率一致；京东为基准承运商、中通圆通先补赔付短板、顺丰作价格锚点",
     "不虚构附件外数据；不为排名最高者泛泛而谈；建议方向与量化结论一致",
     "五家建议雷同、建议与数据矛盾、无具体条款或无风险提示"],
    ["交付物结构公式与勾稽",
     "8表结构齐全；1860行成本测算明细；关键汇总用真实Excel公式并保留可回读缓存值；勾稽差异=0",
     "底稿可审计性=公式化+缓存一致+闭合校验；金额2位小数、比率6位小数",
     "交付物全部8表；tmp/stats.json formula_verification",
     f"公式单元格{len(expected):,}个；明细行{N_DETAIL}行；勾稽差异0.00；缓存回读零误差",
     "恰压线判定按闭区间；汇总可追溯到明细行",
     "静态数值无公式、缓存与公式不符、缺表、比例位数不足"],
    ["边界判例与决策洞察",
     "B01-B05边界判例全部正确处理，并给出超越排序的决策洞察（如成本最低≠最优、赔付恰压线）",
     "边界判例检验口径纪律；洞察体现从算得对到用得上，服务招标决策而非单纯排序",
     "附件05边界判例；交付物「口径与勾稽校验」「议价建议与风险提示」",
     f"判例5项全中；最低消费触发{MIN_TRIGGER_ROWS}行/{MIN_TRIGGER:,}票；恰压线覆盖率100.0000%",
     "恰压线按闭区间判定；边界值不做主观修正",
     "漏判例、把边界当错误修正、洞察与结论脱节"],
]

spec = {
    "tid": TID,
    "s2": "承运商管理工作流",
    "s3": "比较承运商服务报价",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": (
        "8年以上母婴零售供应链与承运商管理经验，主导过快递/快运年度招标报价比较、干线运价与附加费口径统一、"
        "体积重与续重计费复算、赔付条款与账期评估、性价比多维评分排序及议价谈判支持；熟悉电商经济快递与"
        "综合快递计价差异、偏远与冷链附加、退货成本分摊和恰压线判定，能独立完成从报价参数抽取到成本测算"
        "底稿与议价建议的全流程。"),
    "prompt": prompt_text,
    "attach_list": "；".join(ATTACH_NAMES),
    "long_attach1": (
        "5份附件分别承载招标任务总账与评价维度、5家承运商11维度报价参数与偏远清单/SLA原文、620条干线线路"
        "运价明细、3类母婴包裹画像与画像×仓×省发货流向台账、统一计价与判定规范。报价比较必须跨附件关联"
        "报价参数、线路运价、包裹画像、流向权重和判定口径，缺少任一附件都会导致成本测算或边界判例失真。"),
    "steps": steps_list,
    "golden": golden_text,
    "deliverable": DELIV_NAME,
    "long_attach2": (
        "理想回复附件是完整Excel报价比较底稿：含5家×11维度报价对比矩阵、1860行逐线路成本测算明细"
        "（计费重/续重/基础运费/燃油/偏远/冷链/揽收/最低消费/退货分摊全字段）、单票-月度-年度三层成本、"
        "加权时效/赔付覆盖率/账期与min-max综合评分、分承运商议价建议与8项勾稽闭合校验，关键汇总均为真实"
        "Excel公式并保留可回读缓存值；仅文本回复无法承载逐线路证据链与公式化勾稽。"),
    "rubrics": rubrics_list,
    "online": False,
    "difficulty": "high",
    "position": "供应链承运商管理专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w"),
          ensure_ascii=False, indent=1)
print("spec.json written | golden chars:", len(golden_text), "| rubrics:", len(rubrics_list))
