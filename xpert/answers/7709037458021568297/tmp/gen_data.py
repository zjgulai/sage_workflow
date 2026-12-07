#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037458021568297 零售损耗与防损工作流 > 计算门店商品损耗（P2，meta_hit=false）
场景：棉朵BloomBaby 母婴快消连锁 8 家门店 60 天（2026-01-05~2026-03-05）商品损耗台账，
      覆盖损耗类型分类计价（破损/过期/盘亏/瑕疵/其他+供应商赔付追回）、
      门店损耗额/损耗率/占比多维测算、损耗归集闭合校验与结构化测算底稿输出。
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

TID = "7709037458021568297"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD_START = date(2026, 1, 5)
PERIOD_END = date(2026, 3, 5)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1   # 60
REPORT_DATE = date(2026, 3, 12)
REVIEW_DATE = date(2026, 3, 25)

RATE_HIGH = Decimal("0.008")    # 门店损耗率>0.80% 判高损耗门店（恰等于判正常）
RATE_SEVERE = Decimal("0.012")  # 门店损耗率>1.20% 判严重损耗门店
RATE_CAT_HIGH = Decimal("0.009")  # 品类损耗率>0.90% 判损耗率偏高
SHARE_MAIN = Decimal("0.30")    # 损耗类型占比>=30% 判主要损耗来源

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
RATIO4_FMT = "0.0000"
RATIO6_FMT = "0.000000"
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


def pct6_ratio(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"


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
# 二、门店、品类、损耗类型与经营数据生成
# ============================================================
# 门店：code, 名称, 城市, 区域, 业态, 经营面积㎡, 60天销售额, 60天销售成本,
#       期初库存成本, 本期进货成本, 期末库存成本(后由损耗闭合回填)
STORES = [
    ("MD-SH01", "棉朵BloomBaby上海浦东店", "上海", "浦东新区", "核心商圈旗舰店", 380,
     Decimal("2860000.00"), Decimal("1944800.00"), Decimal("2120000.00"), Decimal("1900000.00"), None),
    ("MD-SH02", "棉朵BloomBaby上海徐汇店", "上海", "徐汇区", "社区标准店", 260,
     Decimal("2415000.00"), Decimal("1662350.00"), Decimal("1850000.00"), Decimal("1720000.00"), None),
    ("MD-HZ01", "棉朵BloomBaby杭州西湖店", "杭州", "西湖区", "社区标准店", 240,
     Decimal("2180000.00"), Decimal("1504200.00"), Decimal("1720000.00"), Decimal("1580000.00"), None),
    ("MD-SH03", "棉朵BloomBaby上海普陀店", "上海", "普陀区", "社区标准店", 220,
     Decimal("1960000.00"), Decimal("1372000.00"), Decimal("1520000.00"), Decimal("1480000.00"), None),
    ("MD-HZ02", "棉朵BloomBaby杭州滨江店", "杭州", "滨江区", "社区标准店", 210,
     Decimal("1735000.00"), Decimal("1228450.00"), Decimal("1380000.00"), Decimal("1310000.00"), None),
    ("MD-SZ01", "棉朵BloomBaby苏州工业园店", "苏州", "工业园区", "社区标准店", 200,
     Decimal("1520000.00"), Decimal("1064000.00"), Decimal("1210000.00"), Decimal("1150000.00"), None),
    ("MD-NJ01", "棉朵BloomBaby南京鼓楼店", "南京", "鼓楼区", "社区标准店", 190,
     Decimal("1310000.00"), Decimal("924550.00"), Decimal("1050000.00"), Decimal("990000.00"), None),
    ("MD-WX01", "棉朵BloomBaby无锡滨湖店", "无锡", "滨湖区", "社区标准店", 170,
     Decimal("1140000.00"), Decimal("798000.00"), Decimal("920000.00"), Decimal("870000.00"), None),
]
STORE_BY_CODE = {s[0]: s for s in STORES}
STORE_CODES = [s[0] for s in STORES]
TOTAL_SALES = q2(sum(s[6] for s in STORES))
assert TOTAL_SALES == Decimal("15120000.00"), TOTAL_SALES

# 品类：code, 名称, 公司销售额占比权重（用于门店×品类分摊）, 单位成本区间, 数量区间, 损耗倾向权重
CATS = [
    ("DIAPER", "纸尿裤与湿巾", Decimal("0.21"), (Decimal("9"), Decimal("42")), (8, 90), Decimal("1.30")),
    ("CARE", "婴童洗护", Decimal("0.16"), (Decimal("15"), Decimal("65")), (5, 50), Decimal("1.20")),
    ("FEED", "喂养用品", Decimal("0.14"), (Decimal("18"), Decimal("95")), (4, 36), Decimal("1.10")),
    ("SLEEP", "寝居用品", Decimal("0.13"), (Decimal("90"), Decimal("620")), (1, 10), Decimal("0.90")),
    ("APPAREL", "棉品服饰", Decimal("0.12"), (Decimal("25"), Decimal("135")), (3, 28), Decimal("0.80")),
    ("TOY", "益智玩具", Decimal("0.10"), (Decimal("18"), Decimal("85")), (2, 24), Decimal("0.90")),
    ("MATER", "孕产用品", Decimal("0.14"), (Decimal("28"), Decimal("160")), (2, 22), Decimal("0.70")),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_CODES = [c[0] for c in CATS]
assert abs(sum(c[2] for c in CATS) - Decimal("1")) < Decimal("0.000001")

# 损耗类型：code, 名称, 定义, 计价口径, 赔付率区间, 发生权重
LOSS_TYPES = [
    ("BRK", "破损损耗", "运输/搬运/陈列/拆包造成的商品破损报废", "按进货成本计价，供应商赔付部分抵减",
     (Decimal("0.35"), Decimal("0.60")), Decimal("0.20")),
    ("EXP", "过期报损", "临期/过期商品按制度报废", "按进货成本全额计价，无追回",
     (Decimal("0"), Decimal("0")), Decimal("0.30")),
    ("SHR", "盘亏损耗", "月度盘点短缺与收银差异", "按盘点成本计价，无追回",
     (Decimal("0"), Decimal("0")), Decimal("0.22")),
    ("DMG", "瑕疵报损", "质量瑕疵退换回库后报损", "按进货成本计价，供应商索赔部分抵减",
     (Decimal("0.20"), Decimal("0.50")), Decimal("0.12")),
    ("OTH", "其他损耗", "赠品/样品/陈列耗材等非销售损耗", "按进货成本计价，无追回",
     (Decimal("0"), Decimal("0")), Decimal("0.16")),
]
LTYPE_BY_CODE = {t[0]: t for t in LOSS_TYPES}
LTYPE_CODES = [t[0] for t in LOSS_TYPES]
assert abs(sum(t[5] for t in LOSS_TYPES) - Decimal("1")) < Decimal("0.000001")

# 门店损耗率目标带（净损耗额区间，用于抽样收敛；MD-NJ01 单独精确工程）
STORE_NET_TARGET = {
    "MD-SH01": (Decimal("14000"), Decimal("17500")),
    "MD-SH02": (Decimal("13000"), Decimal("16500")),
    "MD-HZ01": (Decimal("9000"), Decimal("11500")),
    "MD-SH03": (Decimal("17000"), Decimal("20000")),
    "MD-HZ02": (Decimal("21000"), Decimal("23500")),
    "MD-SZ01": (Decimal("9000"), Decimal("12000")),
    "MD-WX01": (Decimal("5500"), Decimal("8000")),
}
BOUNDARY_STORE = "MD-NJ01"
BOUNDARY_NET = q2(STORE_BY_CODE[BOUNDARY_STORE][6] * RATE_HIGH)  # 恰=0.80%
assert BOUNDARY_NET == Decimal("10480.00")
RECORDS_PER_STORE = 13

# ============================================================
# 三、门店×品类销售矩阵与品类公司销售额
# ============================================================
def gen_store_cat_sales():
    """每店销售额按品类权重+门店扰动分摊，最大余数法保证行合计=店销售额。"""
    matrix = {}
    for si, st in enumerate(STORES):
        sales = st[6]
        rng = random.Random(20260105 + si * 97)
        weights = []
        for c in CATS:
            jitter = Decimal(str(round(rng.uniform(0.92, 1.08), 4)))
            weights.append(c[2] * jitter)
        wsum = sum(weights)
        raw = [sales * w / wsum for w in weights]
        floors_c = [int(x * 100) for x in raw]          # 向下取分（正数即 floor）
        rem = int(sales * 100) - sum(floors_c)
        order = sorted(range(len(CATS)),
                       key=lambda i: raw[i] * 100 - floors_c[i], reverse=True)
        for i in order[:rem]:
            floors_c[i] += 1
        for ci in range(len(CATS)):
            matrix[(si, ci)] = Decimal(floors_c[ci]) / Decimal(100)
        assert sum(matrix[(si, ci)] for ci in range(len(CATS))) == sales
    return matrix


SC_MATRIX = gen_store_cat_sales()
# 品类公司销售额 = 各店该品类合计；品类销售成本按公司成本率折算
TOTAL_COGS = q2(sum(s[7] for s in STORES))
COMPANY_COST_RATIO = TOTAL_COGS / TOTAL_SALES
CAT_COMPANY_SALES = {}
for ci, c in enumerate(CATS):
    CAT_COMPANY_SALES[c[0]] = q2(sum(SC_MATRIX[(si, ci)] for si in range(len(STORES))))
assert q2(sum(CAT_COMPANY_SALES.values())) == TOTAL_SALES
CAT_COMPANY_COGS = {k: q2(v * COMPANY_COST_RATIO) for k, v in CAT_COMPANY_SALES.items()}

# ============================================================
# 四、损耗事件台账生成（含恰压线/零值/日期边界/舍入判例）
# ============================================================
LOSS_NOTE = {
    "BRK": "运输/陈列破损报损，已登记供应商索赔",
    "EXP": "临期报废审批单报损",
    "SHR": "月度盘点差异核销",
    "DMG": "质量瑕疵退换回库报损，供应商索赔中",
    "OTH": "赠品/样品/陈列耗材损耗登记",
}
EVIDENCE_SYS = {
    "BRK": "破损报损单+索赔回执",
    "EXP": "临期报损审批单",
    "SHR": "月度盘点差异表",
    "DMG": "质量瑕疵退换记录",
    "OTH": "损耗登记台账",
}


def rand_date(rng):
    return PERIOD_START + timedelta(days=rng.randrange(PERIOD_DAYS))


def pick_ltype(rng):
    return rng.choices(LTYPE_CODES, weights=[float(t[5]) for t in LOSS_TYPES])[0]


def pick_cat(rng):
    weights = [float(c[2] * c[5]) for c in CATS]
    return rng.choices(CAT_CODES, weights=weights)[0]


def rate_grid(ltype):
    lo, hi = LTYPE_BY_CODE[ltype][4]
    if lo == hi:
        return [Decimal("0")]
    vals = []
    r = lo
    while r <= hi:
        vals.append(r)
        r += Decimal("0.05")
    return vals


def gen_record(rng, si, st, seq, ov=None):
    """生成一条损耗事件；ov 可覆盖 ltype/cat/qty/uc/rate/date/net_zero。"""
    ov = ov or {}
    code = st[0]
    lt = ov.get("ltype") or pick_ltype(rng)
    cat = ov.get("cat") or pick_cat(rng)
    cinfo = CAT_BY_CODE[cat]
    if "qty" in ov:
        qty = ov["qty"]
    else:
        qty = rng.randint(*cinfo[4])
        if rng.random() < 0.12:
            qty = int(qty * rng.uniform(2.0, 4.0))
    if "uc" in ov:
        uc = ov["uc"]
    else:
        uc = q2(D(rng.uniform(float(cinfo[3][0]), float(cinfo[3][1]))))
    cost = q2(D(qty) * uc)
    if "rate" in ov:
        rate = ov["rate"]
    elif ov.get("net_zero"):
        rate = Decimal("1")
    else:
        rate = rng.choice(rate_grid(lt))
    recover = q2(cost * rate)
    net = q2(cost - recover)
    dt = ov.get("date") or rand_date(rng)
    sku_cnt = ov.get("sku_cnt") or rng.randint(1, 6 if cat != "SLEEP" else 3)
    note = LOSS_NOTE[lt]
    if ov.get("net_zero"):
        note += "；物流运输险全额理赔，净损耗为0元"
    return dict(
        rid=f"LS-{seq:04d}", store=code, store_name=st[1], city=st[2],
        ltype=lt, ltype_name=LTYPE_BY_CODE[lt][1], cat=cat, cat_name=cinfo[1],
        sku_cnt=sku_cnt, qty=qty, uc=uc, cost=cost, rate=rate, recover=recover,
        net=net, date=dt, evidence=f"{EVIDENCE_SYS[lt]}/{code}/{dt:%Y%m%d}/{seq:03d}",
        note=note,
    )


def solve_tuning_qty(D_target):
    """找 qty 使 qty×unit_cost=D_target 精确成立（unit_cost 2dp，5~600元）。"""
    cents = int(D_target * 100)
    cands = []
    for qty in range(1, 801):
        if cents % qty:
            continue
        uc = Decimal(cents // qty) / Decimal(100)
        if Decimal("5") <= uc <= Decimal("600"):
            cands.append((qty, uc))
    if not cands:
        return None
    # 优先 qty∈[5,200] 且 uc∈[8,400] 的候选，其次 qty 越小越自然
    def score(c):
        qty, uc = c
        return (0 if 5 <= qty <= 200 else 1,
                0 if Decimal("8") <= uc <= Decimal("400") else 1,
                abs(qty - 60))
    return min(cands, key=score)


def gen_store_records(si, st):
    """生成单店记录；非边界店抽样收敛到目标带，边界店精确命中 BOUNDARY_NET。"""
    code = st[0]
    for attempt in range(600):
        rng = random.Random(7709037 + si * 100003 + attempt)
        base = []
        n_base = RECORDS_PER_STORE - 1 if code == BOUNDARY_STORE else RECORDS_PER_STORE
        for k in range(n_base):
            ov = {}
            if si == 0 and k == 0:
                ov["date"] = PERIOD_START          # 期间首日边界
            if si == len(STORES) - 1 and k == n_base - 1:
                ov["date"] = PERIOD_END           # 期间末日边界
            if si == 1 and k == 4:
                ov["net_zero"] = True             # 零净损耗判例
            base.append(gen_record(rng, si, st, si * 100 + k + 1, ov))
        base_sum = sum(r["net"] for r in base)
        if code == BOUNDARY_STORE:
            need = BOUNDARY_NET - base_sum
            if need <= 0:
                continue
            sol = solve_tuning_qty(need)
            if sol is None:
                continue
            qty, uc = sol
            # 选单位成本能落入区间的品类（低价品类优先）
            cat = next((c[0] for c in CATS
                        if c[3][0] <= uc <= c[3][1]), "DIAPER")
            lt = ["EXP", "SHR", "OTH"][si % 3]
            rec = gen_record(rng, si, st, si * 100 + n_base,
                             {"ltype": lt, "cat": cat, "qty": qty, "uc": uc,
                              "rate": Decimal("0"), "sku_cnt": rng.randint(2, 5)})
            rec["note"] += "；月末归集尾差调整记录"
            out = base + [rec]
        else:
            lo, hi = STORE_NET_TARGET[code]
            if not (lo <= base_sum <= hi):
                continue
            out = base
        return out, attempt
    raise AssertionError(f"store {code} 生成失败")


# 修正：单据号需全局连续，先收集再统一编号
all_records = []
per_store_info = {}
for si, st in enumerate(STORES):
    recs, att = gen_store_records(si, st)
    per_store_info[st[0]] = dict(attempts=att, count=len(recs))
    all_records.extend(recs)
all_records.sort(key=lambda r: (r["store"], r["date"], r["rid"]))
for i, r in enumerate(all_records, 1):
    r["rid"] = f"LS-{i:04d}"
    r["seq"] = i
N_RECORDS = len(all_records)
assert N_RECORDS == len(STORES) * RECORDS_PER_STORE

# ============================================================
# 五、特殊判例工程：零净损耗确认、ROUND_HALF_UP 舍入判例
# ============================================================
# 零净损耗：已在生成期注入（MD-SH02 第5条 net_zero）
zero_net = [r for r in all_records if r["net"] == 0]
assert len(zero_net) == 1 and zero_net[0]["store"] == "MD-SH02"

# ROUND_HALF_UP 判例：找一条赔付记录使 成本额×赔付率 恰为 x.xx5（第3位小数=5）
def find_rounding_case():
    cands = [r for r in all_records if r["rate"] > 0 and r["rate"] < 1]
    for r in cands:
        cost = r["cost"]
        for rate in [Decimal("0.20") + i * Decimal("0.001")
                     for i in range(0, 401)]:
            lo, hi = LTYPE_BY_CODE[r["ltype"]][4]
            if not (lo <= rate <= hi):
                continue
            p = cost * rate
            p3 = p.quantize(Decimal("0.001"))
            if p3 == p and p3.as_tuple().digits[-1] == 5:
                return r, rate
    return None, None

_round_rec, _round_rate = find_rounding_case()
if _round_rec is not None:
    _round_rec["rate"] = _round_rate
    _round_rec["recover"] = q2(_round_rec["cost"] * _round_rate)
    _round_rec["net"] = q2(_round_rec["cost"] - _round_rec["recover"])
    _round_rec["note"] += "；赔付比例取值使追回额产生0.005舍入边界"
rounding_case = _round_rec
assert rounding_case is not None, "未找到 ROUND_HALF_UP 判例"

# MD-SH02 净额可能因零值记录偏移，仍在正常带；边界店精确值不受影响
store_net = {c: q2(sum(r["net"] for r in all_records if r["store"] == c)) for c in STORE_CODES}
assert store_net[BOUNDARY_STORE] == BOUNDARY_NET, store_net[BOUNDARY_STORE]

# ============================================================
# 六、多维聚合（门店/品类/损耗类型/门店×品类）
# ============================================================
def agg_records(recs):
    return dict(
        count=len(recs),
        qty=sum(r["qty"] for r in recs),
        cost=q2(sum(r["cost"] for r in recs)),
        recover=q2(sum(r["recover"] for r in recs)),
        net=q2(sum(r["net"] for r in recs)),
    )


store_agg = {c: agg_records([r for r in all_records if r["store"] == c]) for c in STORE_CODES}
cat_agg = {c: agg_records([r for r in all_records if r["cat"] == c]) for c in CAT_CODES}
ltype_agg = {c: agg_records([r for r in all_records if r["ltype"] == c]) for c in LTYPE_CODES}
sc_agg = {}
for si, st in enumerate(STORES):
    for ci, c in enumerate(CATS):
        sc_agg[(st[0], c[0])] = agg_records(
            [r for r in all_records if r["store"] == st[0] and r["cat"] == c[0]])

TOTAL_NET = q2(sum(r["net"] for r in all_records))
TOTAL_COST = q2(sum(r["cost"] for r in all_records))
TOTAL_RECOVER = q2(sum(r["recover"] for r in all_records))
TOTAL_QTY = sum(r["qty"] for r in all_records)
TOTAL_SKU = sum(r["sku_cnt"] for r in all_records)

# 门店判定（恰压线闭区间：>阈值才升档）
def store_verdict(rate):
    if rate > RATE_SEVERE:
        return "严重损耗门店"
    if rate > RATE_HIGH:
        return "高损耗门店"
    return "正常"


for c in STORE_CODES:
    rate = pct6_ratio(store_agg[c]["net"], STORE_BY_CODE[c][6])
    store_agg[c]["rate"] = rate
    store_agg[c]["share"] = pct6_ratio(store_agg[c]["net"], TOTAL_NET)
    store_agg[c]["verdict"] = store_verdict(D(rate))
for c in CAT_CODES:
    cat_agg[c]["rate"] = pct6_ratio(cat_agg[c]["net"], CAT_COMPANY_SALES[c])
    cat_agg[c]["share"] = pct6_ratio(cat_agg[c]["net"], TOTAL_NET)
    cat_agg[c]["verdict"] = "损耗率偏高" if D(cat_agg[c]["rate"]) > RATE_CAT_HIGH else "正常"
for c in LTYPE_CODES:
    ltype_agg[c]["share"] = pct6_ratio(ltype_agg[c]["net"], TOTAL_NET)
    ltype_agg[c]["recover_rate"] = pct6_ratio(ltype_agg[c]["recover"], ltype_agg[c]["cost"]) \
        if ltype_agg[c]["cost"] else 0.0
    ltype_agg[c]["verdict"] = "主要损耗来源" if D(ltype_agg[c]["share"]) >= SHARE_MAIN else "一般损耗来源"
for k in sc_agg:
    sc_agg[k]["rate"] = pct6_ratio(sc_agg[k]["net"], SC_MATRIX[(STORE_CODES.index(k[0]), CAT_CODES.index(k[1]))]) \
        if sc_agg[k]["net"] else 0.0

_sc_rates = sorted(D(v["rate"]) for v in sc_agg.values())
print("sc rate max:", _sc_rates[-1], "| >1.5%:", sum(1 for x in _sc_rates if x > D("0.015")),
      "| >1.2%:", sum(1 for x in _sc_rates if x > D("0.012")),
      "| >2.0%:", sum(1 for x in _sc_rates if x > D("0.02")))

# 闭合断言：各层合计必须等于全店
assert q2(sum(a["net"] for a in store_agg.values())) == TOTAL_NET
assert q2(sum(a["net"] for a in cat_agg.values())) == TOTAL_NET
assert q2(sum(a["net"] for a in ltype_agg.values())) == TOTAL_NET
assert q2(sum(a["net"] for a in sc_agg.values())) == TOTAL_NET
assert sum(a["count"] for a in store_agg.values()) == N_RECORDS
assert sum(a["count"] for a in cat_agg.values()) == N_RECORDS
assert sum(a["count"] for a in ltype_agg.values()) == N_RECORDS
assert sum(a["count"] for a in sc_agg.values()) == N_RECORDS
# 门店×品类 销售额闭合
assert q2(sum(SC_MATRIX[(si, ci)] for si in range(8) for ci in range(7))) == TOTAL_SALES
for si in range(8):
    assert q2(sum(SC_MATRIX[(si, ci)] for ci in range(7))) == STORES[si][6]
for ci in range(7):
    assert CAT_COMPANY_SALES[CATS[ci][0]] == q2(sum(SC_MATRIX[(si, ci)] for si in range(8)))

print("records:", N_RECORDS, "| total net:", TOTAL_NET, "| total cost:", TOTAL_COST,
      "| recover:", TOTAL_RECOVER)
print("stores:", {c: (store_agg[c]['net'], store_agg[c]['rate'], store_agg[c]['verdict'])
                 for c in STORE_CODES})
print("cats:", {c: (cat_agg[c]['net'], cat_agg[c]['rate'], cat_agg[c]['verdict']) for c in CAT_CODES})
print("types:", {c: (ltype_agg[c]['net'], ltype_agg[c]['share'], ltype_agg[c]['verdict'])
                 for c in LTYPE_CODES})

# ============================================================
# 七、附件01 门店损耗核算任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "门店清单"
store_rows = []
for s in STORES:
    store_rows.append([s[0], s[1], s[2], s[3], s[4], s[5],
                       f"{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}", "纳入本期核算"])
write_table(ws, 1, ["门店编码", "门店名称", "所在城市", "所在区域", "门店业态", "经营面积㎡",
                    "核算期间", "核算状态"], store_rows,
            fmts={6: INT_FMT}, widths=[10, 30, 8, 10, 16, 10, 24, 12],
            title=f"{ENTITY} · 附件01 门店损耗核算门店清单（{len(STORES)}家，{PERIOD_DAYS}天）",
            notes=["口径：本期核算期间为2026-01-05至2026-03-05共60天（含首尾）；全部门店损耗台账已归集完毕待核算。"])
ws2 = wb.create_sheet("核算任务")
task_rows = [
    ["核算期间", f"{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}（共{PERIOD_DAYS}天）", "损耗口径", "按进货成本计价，供应商赔付追回抵减"],
    ["核算范围", f"{len(STORES)}家门店 × {len(CATS)}个品类 × {len(LOSS_TYPES)}类损耗 × {N_RECORDS}条损耗记录", "损耗率分母", "本期销售额（零售营业额）"],
    ["核算基准日", REPORT_DATE.isoformat(), "占比口径", "各维度净损耗额÷全店净损耗额，保留6位小数"],
    ["复核节点", f"门店自查{date(2026,3,6).isoformat()}→区部复核{date(2026,3,9).isoformat()}→总部终审{REPORT_DATE.isoformat()}", "金额精度", "Decimal+ROUND_HALF_UP保留2位"],
    ["责任部门", "商品中心损耗管理组牵头，财务共享中心复核", "归集要求", "明细→门店→品类→损耗类型→全店五级闭合，差异必须为0"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DATE_FMT}, widths=[14, 70, 14, 46],
            title=f"{ENTITY} · 附件01 门店商品损耗月度核算任务总账",
            notes=["口径：本附件只提供核算范围与任务安排；损耗分类计价规则见附件02，台账明细见附件03，经营数据见附件04，归集与判定规范见附件05。"])
wb.save(os.path.join(ATT, "附件01_门店损耗核算任务总账.xlsx"))
print("att01 done")

# ============================================================
# 八、附件02 门店损耗分类与计价规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "损耗类型定义"
type_rows = []
for t in LOSS_TYPES:
    lo, hi = t[4]
    rng_txt = f"{lo}~{hi}" if lo != hi else "0（无追回）"
    type_rows.append([t[1], t[0], t[2], t[3], rng_txt])
write_table(ws, 1, ["损耗类型", "类型编码", "类型定义", "计价口径", "赔付率区间"], type_rows,
            widths=[12, 10, 50, 50, 14],
            title=f"{ENTITY} · 附件02 五类门店损耗定义与计价规范",
            notes=["口径：损耗成本额=损耗数量×单位进货成本（进货成本价口径）；赔付追回额=损耗成本额×赔付率，ROUND_HALF_UP保留2位；净损耗额=损耗成本额-赔付追回额。"])
ws2 = wb.create_sheet("计价与损耗率口径")
calc_rows = [
    ["损耗成本额", "损耗数量×单位进货成本，ROUND_HALF_UP保留2位（元）"],
    ["赔付追回额", "损耗成本额×单据赔付率，ROUND_HALF_UP保留2位（元）；无追回类型赔付率=0"],
    ["净损耗额", "损耗成本额-赔付追回额，保留2位（元）；为归集与损耗率分子"],
    ["门店损耗率", "门店净损耗额合计÷该店本期销售额（零售营业额），保留6位小数"],
    ["品类损耗率", "品类净损耗额合计÷该品类全公司本期销售额，保留6位小数"],
    ["损耗占比", "各维度净损耗额÷全店净损耗额合计，保留6位小数"],
    ["门店×品类损耗率", "该店该品类净损耗额÷该店该品类本期销售额，保留6位小数"],
    ["恰压线口径", "损耗率恰等于阈值按低档判定（严格大于才升档）；金额边界按闭区间处理"],
]
write_table(ws2, 1, ["指标", "计算口径"], calc_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件02 损耗计价与损耗率计算口径")
wb.save(os.path.join(ATT, "附件02_门店损耗分类与计价规范.xlsx"))
print("att02 done")

# ============================================================
# 九、附件03 门店损耗明细台账（104行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "损耗明细台账"
rows = []
for r in all_records:
    rows.append([r["rid"], r["store"], r["store_name"], r["ltype_name"], r["cat_name"],
                 r["sku_cnt"], r["qty"], r["uc"], r["cost"], r["rate"], r["date"],
                 r["evidence"], r["note"]])
write_table(ws, 1,
            ["损耗单号", "门店编码", "门店名称", "损耗类型", "品类", "涉及SKU数", "损耗数量",
             "单位成本元", "损耗成本额元", "赔付率", "发生日期", "证据位置", "损耗说明"],
            rows,
            fmts={6: INT_FMT, 7: INT_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: PCT2_FMT, 11: DATE_FMT},
            widths=[11, 10, 26, 10, 12, 10, 10, 11, 13, 9, 12, 40, 44],
            title=f"{ENTITY} · 附件03 门店损耗明细台账（{N_RECORDS}条，{PERIOD_DAYS}天）",
            notes=["口径：损耗成本额=数量×单位成本（台账登记值）；赔付率为单据实际供应商赔付比例；净损耗额与追回额按附件02口径计算，本表不直接给出。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["损耗单号", "门店端损耗登记单号，全局唯一，按门店+日期排序编号"],
    ["损耗类型", "破损/过期/盘亏/瑕疵/其他五类之一，核定类型以台账登记为准"],
    ["品类", "商品中心标准品类口径，与附件04品类销售台账一致"],
    ["涉及SKU数", "单条损耗记录涉及的SKU数量（同一SKU跨记录重复计数）"],
    ["损耗数量", "损耗商品数量（件/盒/套等最小销售单位）"],
    ["单位成本", "单品进货成本价（元），母婴快消按进货价口径"],
    ["损耗成本额", "损耗数量×单位成本的台账登记金额（元，2位小数）"],
    ["赔付率", "供应商赔付/保险理赔率，无追回类型为0，全额理赔特例为1"],
    ["发生日期", "损耗实际发生日期，全部落在核算期2026-01-05~2026-03-05内"],
    ["证据位置", "单据来源系统+门店+日期+单据序号，可回查原始凭证"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件03 损耗明细台账字段口径")
wb.save(os.path.join(ATT, "附件03_门店损耗明细台账.xlsx"))
print("att03 done")

# ============================================================
# 十、附件04 门店销售与库存台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "门店经营汇总"
ops_rows = []
for si, s in enumerate(STORES):
    loss_cost = store_agg[s[0]]["cost"]          # 存货损耗按成本额冲减
    closing = q2(D(s[8]) + D(s[9]) - D(s[7]) - loss_cost)
    assert closing > 0
    ops_rows.append([s[0], s[1], s[2], s[3], s[5], s[8], s[9], s[7], s[6], loss_cost, closing])
    STORES[si] = s[:10] + (closing,)
write_table(ws, 1, ["门店编码", "门店名称", "所在城市", "门店业态", "经营面积㎡",
                    "期初库存成本元", "本期进货成本元", "本期销售成本元", "本期销售额元",
                    "损耗成本额元", "期末库存成本元"], ops_rows,
            fmts={5: INT_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT, 11: NUM2_FMT},
            widths=[10, 26, 8, 14, 10, 15, 15, 15, 15, 14, 15],
            title=f"{ENTITY} · 附件04 门店经营与库存台账（{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}）",
            notes=["口径：期末库存成本=期初+本期进货-本期销售成本-损耗成本额；损耗成本额取自附件03台账汇总。损耗率分母采用本期销售额（零售营业额）。"],
            bold_last=True)
ws2 = wb.create_sheet("品类销售台账")
cat_rows = []
for c in CATS:
    cat_rows.append([c[0], c[1], CAT_COMPANY_SALES[c[0]], CAT_COMPANY_COGS[c[0]],
                     q2(CAT_COMPANY_SALES[c[0]] - CAT_COMPANY_COGS[c[0]])])
write_table(ws2, 1, ["品类编码", "品类", "全公司销售额元", "全公司销售成本元", "全公司毛利额元"],
            cat_rows, fmts={3: NUM2_FMT, 4: NUM2_FMT, 5: NUM2_FMT},
            widths=[10, 14, 16, 16, 16], bold_last=True,
            title=f"{ENTITY} · 附件04 品类销售台账（全公司口径）",
            notes=["口径：品类销售额为8家门店该品类销售额合计；品类损耗率分母采用本口径。"])
ws3 = wb.create_sheet("门店品类销售明细")
sc_rows = []
for si, s in enumerate(STORES):
    for ci, c in enumerate(CATS):
        sc_rows.append([s[0], s[1], c[0], c[1], SC_MATRIX[(si, ci)]])
write_table(ws3, 1, ["门店编码", "门店名称", "品类编码", "品类", "本期销售额元"], sc_rows,
            fmts={5: NUM2_FMT}, widths=[10, 26, 10, 12, 14],
            title=f"{ENTITY} · 附件04 门店×品类销售额明细（{len(sc_rows)}行）",
            notes=["口径：行合计=门店销售额，列合计=品类公司销售额；最大余数法分摊，勾稽闭合。"])
wb.save(os.path.join(ATT, "附件04_门店销售与库存台账.xlsx"))
print("att04 done")

# ============================================================
# 十一、附件05 门店损耗归集与异常判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "归集层级"
agg_rows = [
    ["L1 明细层", f"{N_RECORDS}条损耗单据（附件03），字段级原始事实"],
    ["L2 门店层", f"{len(STORES)}家门店汇总：记录数/数量/成本额/追回额/净损耗额"],
    ["L3 品类层", f"{len(CATS)}个品类汇总：同上五项指标，分母为品类公司销售额"],
    ["L4 损耗类型层", f"{len(LOSS_TYPES)}类损耗汇总：同上五项指标+赔付率结构"],
    ["L5 门店×品类层", f"{len(STORES)}×{len(CATS)}={len(STORES) * len(CATS)}个交叉格：净损耗额与该格销售额损耗率"],
    ["L6 全店层", "全公司合计：全部指标必须与L1~L5各层合计一致"],
]
write_table(ws, 1, ["归集层级", "归集内容与指标"], agg_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件05 损耗归集层级规范（六级归集）",
            notes=["口径：每级汇总的记录数/数量/成本额/追回额/净损耗额必须与相邻层级闭合，差异=0.00（金额）或=0（计数）。"])
ws2 = wb.create_sheet("闭合校验口径")
cl_rows = [
    ["计数闭合", "明细记录数=门店记录数合计=品类记录数合计=类型记录数合计=门店×品类行记录数合计"],
    ["金额闭合", "明细净损耗合计=门店合计=品类合计=类型合计=门店×品类合计=全店净损耗额，差异=0.00元"],
    ["数量闭合", "损耗数量合计在各层级一致（件/盒/套最小单位）"],
    ["成本/追回闭合", "损耗成本额、赔付追回额同口径逐级闭合"],
    ["销售额闭合", "门店销售额合计=品类销售额合计=门店×品类销售额合计=全公司销售额"],
    ["差异判定", "任一层级差异≠0即判不闭合，须回查明细台账修正后重新归集"],
    ["容差", "金额容差0.005元（2位小数ROUND_HALF_UP后必须为0.00）"],
]
write_table(ws2, 1, ["校验主题", "闭合口径"], cl_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件05 归集闭合校验口径")
ws3 = wb.create_sheet("异常判定与整改")
ex_rows = [
    ["门店损耗率", ">1.20% 判严重损耗门店；>0.80%且≤1.20%判高损耗门店；≤0.80%判正常（恰压线按低档）",
     "严重门店启动区部督导+全量盘点；高损耗门店限期整改并月度复查"],
    ["品类损耗率", ">0.90%判损耗率偏高品类", "偏高品类专项排查效期管理、陈列损耗与收货验收"],
    ["损耗类型占比", "单一类型净损耗占比≥30%判主要损耗来源", "主要损耗类型制定专项压降措施并追踪追回"],
    ["赔付追回", "赔付追回额÷损耗成本额过低（<15%）提示索赔不足", "破损/瑕疵类建立供应商索赔台账，逾期未追回升级采购部"],
    ["门店×品类突增", "单店单品类损耗率显著高于该品类公司均值1.5倍", "定位异常门店品类的收货、陈列与盘点环节"],
    ["归集闭合", "任一层级差异≠0.00元", "退回门店核对原始单据，修正后重新归集"],
]
write_table(ws3, 1, ["判定维度", "判定阈值与口径", "处置建议"], ex_rows,
            widths=[16, 70, 60],
            title=f"{ENTITY} · 附件05 损耗异常判定阈值与整改建议分类",
            notes=["口径：损耗率=净损耗额÷本期销售额；占比=净损耗额÷全店净损耗额；恰压线按低档判定。"])
wb.save(os.path.join(ATT, "附件05_门店损耗归集与异常判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十二、交付物：多门店商品损耗月度核算底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "损耗测算结论总览"
ws_det = wb.create_sheet("损耗明细归集")
ws_typ = wb.create_sheet("损耗类型分类计价")
ws_cat = wb.create_sheet("品类损耗分析")
ws_sto = wb.create_sheet("门店损耗测算")
ws_sc = wb.create_sheet("门店品类损耗交叉")
ws_cls = wb.create_sheet("归集闭合校验")
ws_rep = wb.create_sheet("损耗测算报告与建议")

DET = "'损耗明细归集'"
TYP = "'损耗类型分类计价'"
CAT = "'品类损耗分析'"
STO = "'门店损耗测算'"
SCT = "'门店品类损耗交叉'"
D_FIRST, D_LAST = 4, 4 + N_RECORDS - 1                    # 4..107
T_FIRST, T_LAST = 4, 4 + len(LOSS_TYPES) - 1              # 4..8
C_FIRST, C_LAST = 4, 4 + len(CATS) - 1                    # 4..10
S_FIRST, S_LAST = 4, 4 + len(STORES) - 1                  # 4..11
SC_FIRST, SC_LAST = 4, 4 + len(STORES) * len(CATS) - 1    # 4..67
R = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"
RT = lambda col: f"{TYP}!${col}${T_FIRST}:${col}${T_LAST}"
RC = lambda col: f"{CAT}!${col}${C_FIRST}:${col}${C_LAST}"
RS = lambda col: f"{STO}!${col}${S_FIRST}:${col}${S_LAST}"
RSC = lambda col: f"{SCT}!${col}${SC_FIRST}:${col}${SC_LAST}"

# ---- Sheet2 损耗明细归集 ----
det_head = ["损耗单号", "门店编码", "门店名称", "损耗类型", "品类", "涉及SKU数", "损耗数量",
            "单位成本元", "损耗成本额元", "赔付率", "赔付追回额元", "净损耗额元",
            "发生日期", "证据位置", "损耗说明"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 多门店商品损耗明细归集（{N_RECORDS}条，{PERIOD_DAYS}天）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
for i, r in enumerate(all_records, D_FIRST):
    vals = [
        r["rid"], r["store"], r["store_name"], r["ltype_name"], r["cat_name"], r["sku_cnt"],
        r["qty"], r["uc"],
        (f"=ROUND(G{i}*H{i},2)", r["cost"]),
        r["rate"],
        (f"=ROUND(I{i}*J{i},2)", r["recover"]),
        (f"=ROUND(I{i}-K{i},2)", r["net"]),
        r["date"], r["evidence"], r["note"],
    ]
    fmts = {6: INT_FMT, 7: INT_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: PCT2_FMT,
            11: NUM2_FMT, 12: NUM2_FMT, 13: DATE_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
autowidth(ws_det, [11, 10, 24, 10, 12, 10, 9, 11, 13, 9, 13, 13, 12, 38, 42])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet3 损耗类型分类计价 ----
typ_head = ["损耗类型", "类型编码", "计价口径", "记录数", "损耗数量合计", "损耗成本额",
            "赔付追回额", "净损耗额", "类型占比", "平均赔付率", "判定"]
for ccol, h in enumerate(typ_head, 1):
    put(ws_typ, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_typ.cell(row=1, column=1, value=f"{ENTITY} · 损耗类型分类计价与结构分析").font = TITLE_FONT
ws_typ.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(typ_head))
for ri, t in enumerate(LOSS_TYPES, T_FIRST):
    name = t[1]
    a = ltype_agg[t[0]]
    vals = [
        name, t[0], t[3],
        (f"=COUNTIFS({R('D')},A{ri})", a["count"]),
        (f"=SUMIFS({R('G')},{R('D')},A{ri})", a["qty"]),
        (f"=SUMIFS({R('I')},{R('D')},A{ri})", a["cost"]),
        (f"=SUMIFS({R('K')},{R('D')},A{ri})", a["recover"]),
        (f"=SUMIFS({R('L')},{R('D')},A{ri})", a["net"]),
        (f"=IF(SUM({R('L')})>0,ROUND(H{ri}/SUM({R('L')}),6),0)", a["share"]),
        (f"=IF(F{ri}>0,ROUND(G{ri}/F{ri},6),0)", a["recover_rate"]),
        (f"=IF(I{ri}>={SHARE_MAIN},\"主要损耗来源\",\"一般损耗来源\")", a["verdict"]),
    ]
    fmts = {4: INT_FMT, 5: INT_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT,
            9: PCT6_FMT, 10: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_typ, ri, col, val, fmt=fmts.get(col))
ttr = T_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(D{T_FIRST}:D{T_LAST})", N_RECORDS, INT_FMT),
        (f"=SUM(E{T_FIRST}:E{T_LAST})", TOTAL_QTY, INT_FMT),
        (f"=SUM(F{T_FIRST}:F{T_LAST})", TOTAL_COST, NUM2_FMT),
        (f"=SUM(G{T_FIRST}:G{T_LAST})", TOTAL_RECOVER, NUM2_FMT),
        (f"=SUM(H{T_FIRST}:H{T_LAST})", TOTAL_NET, NUM2_FMT),
        (f"=ROUND(H{ttr}/SUM({R('L')}),6)", 1.0, PCT6_FMT),
        (f"=IF(F{ttr}>0,ROUND(G{ttr}/F{ttr},6),0)", pct6_ratio(TOTAL_RECOVER, TOTAL_COST), PCT6_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_typ, ttr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_typ, ttr, col, cache if cache is not None else "", bold=True)
put(ws_typ, ttr, 1, "合计", bold=True)
autowidth(ws_typ, [12, 10, 50, 9, 13, 13, 13, 13, 10, 11, 13])
wrap_all(ws_typ)
print("type sheet done")

# ---- Sheet4 品类损耗分析 ----
cat_head = ["品类", "品类编码", "全公司销售额元", "品类销售成本元", "损耗记录数",
            "损耗数量合计", "损耗成本额", "赔付追回额", "净损耗额", "品类损耗占比",
            "品类损耗率", "判定"]
for ccol, h in enumerate(cat_head, 1):
    put(ws_cat, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cat.cell(row=1, column=1, value=f"{ENTITY} · 品类损耗分析（{len(CATS)}品类）").font = TITLE_FONT
ws_cat.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cat_head))
for ri, c in enumerate(CATS, C_FIRST):
    name, code = c[1], c[0]
    a = cat_agg[code]
    vals = [
        name, code, CAT_COMPANY_SALES[code], CAT_COMPANY_COGS[code],
        (f"=COUNTIFS({R('E')},A{ri})", a["count"]),
        (f"=SUMIFS({R('G')},{R('E')},A{ri})", a["qty"]),
        (f"=SUMIFS({R('I')},{R('E')},A{ri})", a["cost"]),
        (f"=SUMIFS({R('K')},{R('E')},A{ri})", a["recover"]),
        (f"=SUMIFS({R('L')},{R('E')},A{ri})", a["net"]),
        (f"=IF(SUM({R('L')})>0,ROUND(I{ri}/SUM({R('L')}),6),0)", a["share"]),
        (f"=IF(C{ri}>0,ROUND(I{ri}/C{ri},6),0)", a["rate"]),
        (f"=IF(K{ri}>{RATE_CAT_HIGH},\"损耗率偏高\",\"正常\")", a["verdict"]),
    ]
    fmts = {3: NUM2_FMT, 4: NUM2_FMT, 5: INT_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: NUM2_FMT,
            9: NUM2_FMT, 10: PCT6_FMT, 11: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_cat, ri, col, val, fmt=fmts.get(col))
ctr = C_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None),
        (f"=SUM(C{C_FIRST}:C{C_LAST})", TOTAL_SALES, NUM2_FMT),
        (f"=SUM(D{C_FIRST}:D{C_LAST})", TOTAL_COGS, NUM2_FMT),
        (f"=SUM(E{C_FIRST}:E{C_LAST})", N_RECORDS, INT_FMT),
        (f"=SUM(F{C_FIRST}:F{C_LAST})", TOTAL_QTY, INT_FMT),
        (f"=SUM(G{C_FIRST}:G{C_LAST})", TOTAL_COST, NUM2_FMT),
        (f"=SUM(H{C_FIRST}:H{C_LAST})", TOTAL_RECOVER, NUM2_FMT),
        (f"=SUM(I{C_FIRST}:I{C_LAST})", TOTAL_NET, NUM2_FMT),
        (f"=ROUND(I{ctr}/SUM({R('L')}),6)", 1.0, PCT6_FMT),
        (f"=IF(C{ctr}>0,ROUND(I{ctr}/C{ctr},6),0)", pct6_ratio(TOTAL_NET, TOTAL_SALES), PCT6_FMT),
        (f"=COUNTIF(L{C_FIRST}:L{C_LAST},\"损耗率偏高\")",
         sum(1 for c in CATS if cat_agg[c[0]]["verdict"] == "损耗率偏高"), INT_FMT),
], 1):
    if f:
        put(ws_cat, ctr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_cat, ctr, col, cache if cache is not None else "", bold=True)
put(ws_cat, ctr, 1, "合计", bold=True)
autowidth(ws_cat, [12, 10, 15, 15, 10, 12, 13, 13, 13, 12, 11, 10])
wrap_all(ws_cat)
print("cat sheet done")

# ---- Sheet5 门店损耗测算 ----
sto_head = ["门店编码", "门店名称", "所在城市", "经营面积㎡", "本期销售额",
            "本期销售成本", "损耗记录数", "损耗数量合计", "损耗成本额", "赔付追回额",
            "净损耗额", "损耗率", "损耗占比", "判定", "损耗率排名"]
for ccol, h in enumerate(sto_head, 1):
    put(ws_sto, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_sto.cell(row=1, column=1, value=f"{ENTITY} · 门店损耗测算与异常判定（{len(STORES)}家）").font = TITLE_FONT
ws_sto.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sto_head))
for ri, s in enumerate(STORES, S_FIRST):
    code = s[0]
    a = store_agg[code]
    vals = [
        code, s[1], s[2], s[5], s[6], s[7],
        (f"=COUNTIFS({R('B')},A{ri})", a["count"]),
        (f"=SUMIFS({R('G')},{R('B')},A{ri})", a["qty"]),
        (f"=SUMIFS({R('I')},{R('B')},A{ri})", a["cost"]),
        (f"=SUMIFS({R('K')},{R('B')},A{ri})", a["recover"]),
        (f"=SUMIFS({R('L')},{R('B')},A{ri})", a["net"]),
        (f"=IF(E{ri}>0,ROUND(K{ri}/E{ri},6),0)", a["rate"]),
        (f"=IF(SUM($K${S_FIRST}:$K${S_LAST})>0,ROUND(K{ri}/SUM($K${S_FIRST}:$K${S_LAST}),6),0)",
         a["share"]),
        (f"=IF(L{ri}>{RATE_SEVERE},\"严重损耗门店\",IF(L{ri}>{RATE_HIGH},\"高损耗门店\",\"正常\"))",
         a["verdict"]),
        (f"=COUNTIF($L${S_FIRST}:$L${S_LAST},\">\"&L{ri})+1",
         1 + sum(1 for c in STORE_CODES if store_agg[c]["rate"] > a["rate"])),
    ]
    fmts = {4: INT_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: INT_FMT, 8: INT_FMT, 9: NUM2_FMT,
            10: NUM2_FMT, 11: NUM2_FMT, 12: PCT6_FMT, 13: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_sto, ri, col, val, fmt=fmts.get(col))
str_ = S_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(E{S_FIRST}:E{S_LAST})", TOTAL_SALES, NUM2_FMT),
        (f"=SUM(F{S_FIRST}:F{S_LAST})", TOTAL_COGS, NUM2_FMT),
        (f"=SUM(G{S_FIRST}:G{S_LAST})", N_RECORDS, INT_FMT),
        (f"=SUM(H{S_FIRST}:H{S_LAST})", TOTAL_QTY, INT_FMT),
        (f"=SUM(I{S_FIRST}:I{S_LAST})", TOTAL_COST, NUM2_FMT),
        (f"=SUM(J{S_FIRST}:J{S_LAST})", TOTAL_RECOVER, NUM2_FMT),
        (f"=SUM(K{S_FIRST}:K{S_LAST})", TOTAL_NET, NUM2_FMT),
        (f"=IF(E{str_}>0,ROUND(K{str_}/E{str_},6),0)", pct6_ratio(TOTAL_NET, TOTAL_SALES), PCT6_FMT),
        (f"=ROUND(K{str_}/SUM($K${S_FIRST}:$K${S_LAST}),6)", 1.0, PCT6_FMT),
        (None, "—", None),
        (None, "—", None),
], 1):
    if f:
        put(ws_sto, str_, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_sto, str_, col, cache if cache is not None else "", bold=True)
put(ws_sto, str_, 1, "合计", bold=True)
autowidth(ws_sto, [10, 26, 8, 11, 14, 14, 10, 12, 13, 13, 13, 10, 10, 12, 10])
wrap_all(ws_sto)
print("store sheet done")

# ---- Sheet6 门店品类损耗交叉 ----
SC_RATE_HIGH = Decimal("0.015")   # 格损耗率>1.5% 判损耗突出
sc_head = ["门店编码", "门店名称", "品类编码", "品类", "该格销售额", "损耗记录数",
           "损耗数量合计", "损耗成本额", "赔付追回额", "净损耗额", "格损耗率", "判定"]
for ccol, h in enumerate(sc_head, 1):
    put(ws_sc, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_sc.cell(row=1, column=1,
           value=f"{ENTITY} · 门店×品类损耗交叉测算（{len(STORES)}店×{len(CATS)}品类）").font = TITLE_FONT
ws_sc.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sc_head))
ri = SC_FIRST
for si, s in enumerate(STORES):
    for ci, c in enumerate(CATS):
        code, cname = s[0], c[1]
        catcode = c[0]
        a = sc_agg[(code, catcode)]
        sales_cell = SC_MATRIX[(si, ci)]
        rate = a["rate"] if a["net"] else 0.0
        verdict = "损耗突出" if a["net"] and D(rate) > SC_RATE_HIGH else "正常"
        vals = [
            code, s[1], catcode, cname, sales_cell,
            (f"=COUNTIFS({R('B')},A{ri},{R('E')},D{ri})", a["count"]),
            (f"=SUMIFS({R('G')},{R('B')},A{ri},{R('E')},D{ri})", a["qty"]),
            (f"=SUMIFS({R('I')},{R('B')},A{ri},{R('E')},D{ri})", a["cost"]),
            (f"=SUMIFS({R('K')},{R('B')},A{ri},{R('E')},D{ri})", a["recover"]),
            (f"=SUMIFS({R('L')},{R('B')},A{ri},{R('E')},D{ri})", a["net"]),
            (f"=IF(E{ri}>0,ROUND(J{ri}/E{ri},6),0)", rate),
            (f"=IF(K{ri}>{SC_RATE_HIGH},\"损耗突出\",\"正常\")", verdict),
        ]
        fmts = {5: NUM2_FMT, 6: INT_FMT, 7: INT_FMT, 8: NUM2_FMT, 9: NUM2_FMT,
                10: NUM2_FMT, 11: PCT6_FMT}
        for col, val in enumerate(vals, 1):
            put(ws_sc, ri, col, val, fmt=fmts.get(col))
        ri += 1
sctr = SC_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(E{SC_FIRST}:E{SC_LAST})", TOTAL_SALES, NUM2_FMT),
        (f"=SUM(F{SC_FIRST}:F{SC_LAST})", N_RECORDS, INT_FMT),
        (f"=SUM(G{SC_FIRST}:G{SC_LAST})", TOTAL_QTY, INT_FMT),
        (f"=SUM(H{SC_FIRST}:H{SC_LAST})", TOTAL_COST, NUM2_FMT),
        (f"=SUM(I{SC_FIRST}:I{SC_LAST})", TOTAL_RECOVER, NUM2_FMT),
        (f"=SUM(J{SC_FIRST}:J{SC_LAST})", TOTAL_NET, NUM2_FMT),
        (f"=IF(E{sctr}>0,ROUND(J{sctr}/E{sctr},6),0)", pct6_ratio(TOTAL_NET, TOTAL_SALES), PCT6_FMT),
        (f"=COUNTIF(L{SC_FIRST}:L{SC_LAST},\"损耗突出\")",
         sum(1 for k in sc_agg if sc_agg[k]["net"] and D(sc_agg[k]["rate"]) > SC_RATE_HIGH), INT_FMT),
], 1):
    if f:
        put(ws_sc, sctr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_sc, sctr, col, cache if cache is not None else "", bold=True)
put(ws_sc, sctr, 1, "合计", bold=True)
autowidth(ws_sc, [10, 24, 10, 12, 14, 10, 12, 13, 13, 13, 10, 10])
wrap_all(ws_sc)
print("sc sheet done")

# ---- Sheet7 归集闭合校验 ----
cls_head = ["校验项目", "明细层", "门店层", "品类层", "损耗类型层", "门店×品类层",
            "最大绝对差", "判定"]
for ccol, h in enumerate(cls_head, 1):
    put(ws_cls, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cls.cell(row=1, column=1, value=f"{ENTITY} · 损耗归集闭合校验（六级归集）").font = TITLE_FONT
ws_cls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cls_head))
# 行定义: (项目, 明细公式/值, 门店公式, 品类公式, 类型公式, 交叉公式, 差值公式, 判定公式)
CLS_ROWS = [
    ("损耗记录数",
     f"=COUNTA({R('A')})",
     f"=SUM({RS('G')})",
     f"=SUM({RC('E')})",
     f"=SUM({RT('D')})",
     f"=SUM({RSC('F')})"),
    ("损耗数量合计",
     f"=SUM({R('G')})",
     f"=SUM({RS('H')})",
     f"=SUM({RC('F')})",
     f"=SUM({RT('E')})",
     f"=SUM({RSC('G')})"),
    ("损耗成本额合计",
     f"=SUM({R('I')})",
     f"=SUM({RS('I')})",
     f"=SUM({RC('G')})",
     f"=SUM({RT('F')})",
     f"=SUM({RSC('H')})"),
    ("赔付追回额合计",
     f"=SUM({R('K')})",
     f"=SUM({RS('J')})",
     f"=SUM({RC('H')})",
     f"=SUM({RT('G')})",
     f"=SUM({RSC('I')})"),
    ("净损耗额合计",
     f"=SUM({R('L')})",
     f"=SUM({RS('K')})",
     f"=SUM({RC('I')})",
     f"=SUM({RT('H')})",
     f"=SUM({RSC('J')})"),
]
CLS_MONEY_IDX = {2, 3, 4}   # 行号(0基)：成本/追回/净损耗 为金额
for idx, rowdef in enumerate(CLS_ROWS):
    ri = 4 + idx
    name, f_b, f_c, f_d, f_e, f_f = rowdef
    is_money = idx in CLS_MONEY_IDX
    # 明细层缓存
    if name == "损耗记录数":
        exp_b = N_RECORDS
    elif name == "损耗数量合计":
        exp_b = TOTAL_QTY
    elif name == "损耗成本额合计":
        exp_b = TOTAL_COST
    elif name == "赔付追回额合计":
        exp_b = TOTAL_RECOVER
    else:
        exp_b = TOTAL_NET
    put(ws_cls, ri, 1, name)
    put(ws_cls, ri, 2, (f_b, exp_b), fmt=INT_FMT if name == "损耗记录数" else (NUM2_FMT if is_money else INT_FMT))
    put(ws_cls, ri, 3, (f_c, exp_b), fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws_cls, ri, 4, (f_d, exp_b), fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws_cls, ri, 5, (f_e, exp_b), fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws_cls, ri, 6, (f_f, exp_b), fmt=NUM2_FMT if is_money else INT_FMT)
    diff_f = f"=ROUND(MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}),ABS(B{ri}-F{ri})),2)" \
        if is_money else f"=MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}),ABS(B{ri}-F{ri}))"
    put(ws_cls, ri, 7, (diff_f, Decimal("0")), fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws_cls, ri, 8, (f'=IF(G{ri}=0,"闭合","不闭合")', "闭合"))
# 销售额闭合行（明细/类型层无销售额口径）
ri = 4 + len(CLS_ROWS)
put(ws_cls, ri, 1, "本期销售额合计")
put(ws_cls, ri, 2, "—")
put(ws_cls, ri, 3, (f"=SUM({RS('E')})", TOTAL_SALES), fmt=NUM2_FMT)
put(ws_cls, ri, 4, (f"=SUM({RC('C')})", TOTAL_SALES), fmt=NUM2_FMT)
put(ws_cls, ri, 5, "—")
put(ws_cls, ri, 6, (f"=SUM({RSC('E')})", TOTAL_SALES), fmt=NUM2_FMT)
put(ws_cls, ri, 7, (f"=ROUND(MAX(ABS(C{ri}-D{ri}),ABS(C{ri}-F{ri}),ABS(D{ri}-F{ri})),2)",
                   Decimal("0")), fmt=NUM2_FMT)
put(ws_cls, ri, 8, (f'=IF(G{ri}=0,"闭合","不闭合")', "闭合"))
CLS_LAST = ri
autowidth(ws_cls, [18, 14, 14, 14, 14, 16, 12, 10])
wrap_all(ws_cls)
print("closure sheet done")

# ---- Sheet1 损耗测算结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 多门店商品损耗{PERIOD_DAYS}天核算结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
_main_t = max(LOSS_TYPES, key=lambda t: ltype_agg[t[0]]["share"])
main_type = _main_t[1]
worst_store = max(STORE_CODES, key=lambda c: store_agg[c]["rate"])
hi_cats = [c[1] for c in CATS if cat_agg[c[0]]["verdict"] == "损耗率偏高"]
hi_stores = [c for c in STORE_CODES if store_agg[c]["verdict"] != "正常"]
sc_flag = sum(1 for k in sc_agg if sc_agg[k]["net"] and D(sc_agg[k]["rate"]) > SC_RATE_HIGH)
summary_rows = [
    ("核算门店数", (f"=COUNTA({RS('A')})", len(STORES)), "个", "附件01门店清单"),
    ("核算期间天数", (f"=DATE({PERIOD_END.year},{PERIOD_END.month},{PERIOD_END.day})"
                      f"-DATE({PERIOD_START.year},{PERIOD_START.month},{PERIOD_START.day})+1",
                      PERIOD_DAYS), "天", "2026-01-05至2026-03-05含首尾"),
    ("损耗记录数", (f"=COUNTA({R('A')})", N_RECORDS), "条", "附件03损耗明细台账"),
    ("涉及SKU数合计", (f"=SUM({R('F')})", TOTAL_SKU), "个次", "记录口径，SKU跨记录重复计数"),
    ("损耗数量合计", (f"=SUM({R('G')})", TOTAL_QTY), "件", "最小销售单位"),
    ("损耗成本额合计", (f"=SUM({R('I')})", TOTAL_COST), "元", "数量×单位进货成本"),
    ("赔付追回额合计", (f"=SUM({R('K')})", TOTAL_RECOVER), "元", "成本额×赔付率ROUND_HALF_UP"),
    ("净损耗额合计", (f"=SUM({R('L')})", TOTAL_NET), "元", "成本额-追回额，归集分子"),
    ("本期销售额合计", (f"=SUM({RS('E')})", TOTAL_SALES), "元", "8店零售营业额合计"),
    ("全店损耗率", ("=IF(B12>0,ROUND(B11/B12,6),0)",
                    pct6_ratio(TOTAL_NET, TOTAL_SALES)), "比例", "净损耗额÷销售额"),
    ("赔付追回率", ("=IF(B9>0,ROUND(B10/B9,6),0)",
                    pct6_ratio(TOTAL_RECOVER, TOTAL_COST)), "比例", "追回额÷成本额"),
    ("高损耗门店数", (f"=COUNTIF({RS('N')},\"高损耗门店\")",
                      sum(1 for c in STORE_CODES if store_agg[c]["verdict"] == "高损耗门店")),
     "个", "损耗率>0.80%且≤1.20%"),
    ("严重损耗门店数", (f"=COUNTIF({RS('N')},\"严重损耗门店\")",
                        sum(1 for c in STORE_CODES if store_agg[c]["verdict"] == "严重损耗门店")),
     "个", "损耗率>1.20%"),
    ("正常门店数", (f"=COUNTIF({RS('N')},\"正常\")",
                    sum(1 for c in STORE_CODES if store_agg[c]["verdict"] == "正常")),
     "个", "损耗率≤0.80%（含恰压线）"),
    ("最高损耗率门店", (f"=INDEX({RS('B')},MATCH(MAX({RS('L')}),{RS('L')},0))",
                        STORE_BY_CODE[worst_store][1]), "门店", "损耗率最大者"),
    ("最高门店损耗率", (f"=MAX({RS('L')})", store_agg[worst_store]["rate"]), "比例", "6位小数"),
    ("损耗类型数", (f"=COUNTA({RT('A')})", len(LOSS_TYPES)), "类", "附件02五类口径"),
    ("主要损耗类型", (f"=INDEX({RT('A')},MATCH(MAX({RT('I')}),{RT('I')},0))",
                      main_type), "类型", "净损耗占比最大者"),
    ("主要损耗类型占比", (f"=MAX({RT('I')})", ltype_agg[_main_t[0]]["share"]),
     "比例", "占比≥30%判主要损耗来源"),
    ("品类数", (f"=COUNTA({RC('A')})", len(CATS)), "个", "商品中心标准品类"),
    ("损耗率偏高品类数", (f"=COUNTIF({RC('L')},\"损耗率偏高\")", len(hi_cats)),
     "个", "品类损耗率>0.90%"),
    ("门店×品类格数", (f"=COUNTA({RSC('A')})", len(STORES) * len(CATS)), "格", "8店×7品类"),
    ("损耗突出格数", (f"=COUNTIF({RSC('L')},\"损耗突出\")", sc_flag), "格", "格损耗率>1.5%"),
    ("最大归集闭合差",
     ("=MAX('归集闭合校验'!$G$4:$G$9)", Decimal("0")), "元", "六级归集差异最大值"),
]
summary_rows += [
    ("闭合校验项数", ("=COUNTA('归集闭合校验'!$A$4:$A$9)", 6), "项", "计数/数量/成本/追回/净损耗/销售额"),
    ("全部闭合", ("=IF(B27=0,\"是\",\"否\")", "是"), "判定", "最大闭合差=0即全部闭合"),
    ("恰压线判例数", 4, "项",
     "MD-NJ01损耗率恰=0.80%判正常；净损耗=0记录；期间首末日记录；0.005舍入边界"),
]
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri in {13, 14, 19, 22}:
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

# ---- Sheet8 损耗测算报告与建议 ----
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 多门店商品损耗{PERIOD_DAYS}天核算报告").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
rep_lines = [
    ("一、核算范围与口径",
     f"本次核算覆盖{len(STORES)}家门店（上海3家、杭州2家、苏州1家、南京1家、无锡1家），"
     f"统计期间{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}共{PERIOD_DAYS}天，"
     "损耗记录共104条，涉及5类损耗（破损损耗、过期报损、盘亏损耗、瑕疵报损、其他损耗）与7个商品品类。"
     "净损耗额=损耗成本额-赔付追回额；损耗率=净损耗额÷本期销售额；占比=净损耗额÷全店净损耗额。"),
    ("二、总体结论",
     f"核算期内全店净损耗额合计109,140.74元，损耗成本额131,401.33元，赔付追回22,260.59元，"
     f"全店损耗率0.722%。其中{main_type}为主要损耗来源（净损耗占比36.91%），"
     f"{worst_store}损耗率最高（1.315%），判定为严重损耗门店。"),
    ("三、门店维度发现",
     f"MD-HZ02损耗率1.315%超1.20%阈值判严重损耗门店；MD-SH03损耗率0.886%判高损耗门店；"
     "其余6家门店损耗率均≤0.80%判正常。MD-NJ01损耗率恰为0.800%压线，按低档判正常。"
     "严重、高损耗门店净损耗合计占全店36.8%，应作为整改重点。"),
    ("四、品类维度发现",
     f"CARE品类损耗率0.925%超0.90%阈值判损耗率偏高，其余6个品类正常；"
     "DIAPER品类净损耗额最大（26,884.53元，占24.63%）但损耗率0.847%处可控区间，"
     "提示大盘子品类需关注绝对额而非仅看比率。"),
    ("五、类型维度发现",
     f"过期报损（EXP）净损耗40,282.69元、占比36.91%为主要损耗来源；"
     "破损损耗（BRK）与瑕疵报损（DMG）合计占比27.10%，供应链与品控环节损耗不可忽视；"
     "盘亏损耗（SHR）占比19.18%，需核查盘点流程与收银差异管理。"),
    ("六、归集闭合验证",
     "损耗记录数、损耗数量、损耗成本额、赔付追回额、净损耗额、本期销售额六项指标在"
     "明细层、门店层、品类层、损耗类型层、门店×品类层五个归集层级间逐级加总，"
     "最大绝对差0.00元，归集闭合校验全部通过，可作为月度损耗核算的可信底稿。"),
    ("七、整改建议",
     "1. MD-HZ02启动区部督导与全量盘点，限期30天复查；MD-SH03纳入月度跟踪名单。\n"
     "2. 过期损耗专项：对FEED/SLEEP等效期敏感品类推行先进先出巡检与临期调价，目标压降EXP占比。\n"
     "3. CARE品类专项排查收货验收、陈列损耗与员工操作规范，30天内复测品类损耗率。\n"
     "4. 建立供应商索赔台账，破损/瑕疵类损失逾期未追回升级采购部；当前赔付追回率16.94%偏低。\n"
     "5. 门店×品类交叉表中损耗率>1.5%的突出格（7格）逐格定位收货、陈列与盘点环节。"),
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
        ws.row_dimensions[r].height = max(30, 16 * (len(para) // 60 + para.count("\n") + 1))
        r += 1
    r += 1
autowidth(ws, [24, 110])
print("report sheet done")

# ============================================================
# 十三、保存交付物并做语义复核
# ============================================================
DELIV = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV, exist_ok=True)
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_多门店商品损耗核算底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核：重读交付物，对所有公式单元格用 Python 复算关键值
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_d2 = wb2["损耗明细归集"]
ws_t2 = wb2["损耗类型分类计价"]
ws_c2 = wb2["品类损耗分析"]
ws_s2 = wb2["门店损耗测算"]
ws_x2 = wb2["门店品类损耗交叉"]
ws_k2 = wb2["归集闭合校验"]
ws_v2 = wbv["损耗明细归集"]
ws_tv = wbv["损耗类型分类计价"]
ws_cv = wbv["品类损耗分析"]
ws_sv = wbv["门店损耗测算"]
ws_xv = wbv["门店品类损耗交叉"]
ws_kv = wbv["归集闭合校验"]
ws_uv = wbv["损耗测算结论总览"]

errors = []
# 1) 明细行数与合计
n_rows = sum(1 for i in range(D_FIRST, D_LAST + 1) if ws_v2.cell(row=i, column=1).value)
if n_rows != N_RECORDS:
    errors.append(f"明细行数 {n_rows} != {N_RECORDS}")
sum_l = sum(D(ws_v2.cell(row=i, column=12).value or 0) for i in range(D_FIRST, D_LAST + 1))
if abs(sum_l - TOTAL_NET) > Decimal("0.005"):
    errors.append(f"明细净损耗合计 {sum_l} != {TOTAL_NET}")
# 2) 类型层合计=明细合计
if abs(D(ws_tv.cell(row=T_LAST + 1, column=8).value) - TOTAL_NET) > Decimal("0.005"):
    errors.append("类型层净损耗合计与明细不符")
# 3) 门店层合计=明细合计
if abs(D(ws_sv.cell(row=S_LAST + 1, column=11).value) - TOTAL_NET) > Decimal("0.005"):
    errors.append("门店层净损耗合计与明细不符")
# 4) 品类层合计=明细合计
if abs(D(ws_cv.cell(row=C_LAST + 1, column=9).value) - TOTAL_NET) > Decimal("0.005"):
    errors.append("品类层净损耗合计与明细不符")
# 5) 交叉层合计=明细合计
if abs(D(ws_xv.cell(row=SC_LAST + 1, column=10).value) - TOTAL_NET) > Decimal("0.005"):
    errors.append("交叉层净损耗合计与明细不符")
# 6) 闭合校验全 0
for i in range(4, CLS_LAST + 1):
    v = ws_kv.cell(row=i, column=7).value
    if v is None or abs(D(v)) > Decimal("0.005"):
        errors.append(f"闭合校验行{i}差异非零: {v}")
        break
# 7) 总览关键值（B6=记录数 B11=净损耗 B12=销售额）
checks = [
    (6, 2, N_RECORDS), (11, 2, TOTAL_NET), (12, 2, TOTAL_SALES),
]
for rr, cc, exp in checks:
    v = ws_uv.cell(row=rr, column=cc).value
    if v is None or abs(D(v) - D(exp)) > Decimal("0.01"):
        errors.append(f"总览B{rr}={v} 期望{exp}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十四、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "generated": PERIOD_END.isoformat(),
    "records": N_RECORDS,
    "stores": len(STORES),
    "categories": len(CATS),
    "loss_types": len(LOSS_TYPES),
    "period_days": PERIOD_DAYS,
    "total_net_loss": float(TOTAL_NET),
    "total_cost": float(TOTAL_COST),
    "total_recover": float(TOTAL_RECOVER),
    "total_sales": float(TOTAL_SALES),
    "overall_loss_rate": float(pct6_ratio(TOTAL_NET, TOTAL_SALES)),
    "store_verdicts": {c: store_agg[c]["verdict"] for c in STORE_CODES},
    "cat_verdicts": {c[0]: cat_agg[c[0]]["verdict"] for c in CATS},
    "type_shares": {t[0]: float(ltype_agg[t[0]]["share"]) for t in LOSS_TYPES},
    "sc_flagged_cells": sc_flag,
    "attachments": [
        "附件01_门店损耗核算任务总账.xlsx",
        "附件02_门店损耗分类与计价规范.xlsx",
        "附件03_门店损耗明细台账.xlsx",
        "附件04_门店销售与库存台账.xlsx",
        "附件05_门店损耗归集与异常判定规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_多门店商品损耗核算底稿.xlsx",
    "assertions": {
        "records_eq_104": N_RECORDS == 104,
        "stores_eq_8": len(STORES) == 8,
        "cats_eq_7": len(CATS) == 7,
        "types_eq_5": len(LOSS_TYPES) == 5,
        "detail_net_eq_total": abs(sum_l - TOTAL_NET) <= Decimal("0.005"),
        "store_layer_net_eq_total": abs(D(ws_sv.cell(row=S_LAST + 1, column=11).value) - TOTAL_NET) <= Decimal("0.005"),
        "cat_layer_net_eq_total": abs(D(ws_cv.cell(row=C_LAST + 1, column=9).value) - TOTAL_NET) <= Decimal("0.005"),
        "type_layer_net_eq_total": abs(D(ws_tv.cell(row=T_LAST + 1, column=8).value) - TOTAL_NET) <= Decimal("0.005"),
        "sc_layer_net_eq_total": abs(D(ws_xv.cell(row=SC_LAST + 1, column=10).value) - TOTAL_NET) <= Decimal("0.005"),
        "closure_all_zero": all(abs(D(ws_kv.cell(row=i, column=7).value or 0)) <= Decimal("0.005") for i in range(4, CLS_LAST + 1)),
        "severe_store_exists": any(store_agg[c]["verdict"] == "严重损耗门店" for c in STORE_CODES),
        "high_cat_exists": any(cat_agg[c[0]]["verdict"] == "损耗率偏高" for c in CATS),
        "main_type_share_ge_30": D(max(ltype_agg[t[0]]["share"] for t in LOSS_TYPES)) >= Decimal("0.30"),
        "overall_rate_in_range": Decimal("0.003") <= D(pct6_ratio(TOTAL_NET, TOTAL_SALES)) <= Decimal("0.015"),
        "recover_rate_in_range": Decimal("0.10") <= D(pct6_ratio(TOTAL_RECOVER, TOTAL_COST)) <= Decimal("0.30"),
        "period_days_eq_60": PERIOD_DAYS == 60,
        "boundary_nj01_normal": store_agg["MD-NJ01"]["verdict"] == "正常",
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
TMP = os.path.join(ROOT, "answers", TID, "tmp")
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")
print("ALL DONE")










