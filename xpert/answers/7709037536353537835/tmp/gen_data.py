#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037536353537835 库存健康与清理工作流 > 制定库存清理方案（P2，meta_hit=false）
场景：棉朵BloomBaby 2026-12 年货节前库存清理方案制定——42 个 SKU、76 个批次的
      滞销/临期/残损/旧包装库存，按八类清理路径分配数量，测算回收金额、毛利损失、
      清理周期与残留风险，输出 SKU×批次清理方案、责任部门、时间节点与审批清单。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import random
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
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

TID = "7709037536353537835"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
ASOF = date(2026, 11, 20)          # 盘点与方案基准日
NYJ_START = date(2026, 12, 20)     # 年货节启动日
CLEAR_DEADLINE = date(2026, 12, 18)  # 年货节前清理截止日
WINDOW_DAYS = (CLEAR_DEADLINE - ASOF).days   # 28 天清理窗口
MARGIN_FLOOR = Decimal("0.12")     # 毛利底线：销售类路径回收单价对应毛利率>=12%
NEAR_EXPIRY = 90                   # 剩余效期<=90天 判临期
RET_WINDOW = 180                   # 供应商退换窗口：入库天数<=180
XWH_MIN_REMAIN = 60                # 跨仓调拨要求剩余效期>=60天（调拨21天+售卖缓冲）
LADDER_MIN_REMAIN = 30             # 自营降价要求剩余效期>=30天
FLASH_MIN_REMAIN = 45              # 直播秒杀要求剩余效期>=45天
BUNDLE_MIN_REMAIN = 30             # 捆绑赠品要求剩余效期>=30天
STAFF_MIN_REMAIN = 14              # 员工内购要求剩余效期>=14天

# 八类清理路径（分配瀑布顺序=本元组顺序，见附件02）
PATHS = [
    ("XWH", "跨仓调拨", "供应链中心-库存调拨组", 21),
    ("FLASH", "直播秒杀", "渠道运营部-直播组", 3),
    ("CH_DIST", "渠道分销", "渠道运营部-分销组", 7),
    ("LADDER", "阶梯降价", "商品中心-定价组", 14),
    ("BUNDLE", "捆绑赠品", "商品中心-营销组", 10),
    ("STAFF", "员工内购", "人力资源部-员工福利组", 14),
    ("SUP_RT", "供应商退换", "采购部-供应商管理组", 20),
    ("SCRAP", "合规报废", "仓储运营部-报废组", 3),
]
PATH_ORDER = [p[0] for p in PATHS]
PATH_BY_CODE = {p[0]: p for p in PATHS}
N_PATHS = len(PATHS)
# 各路径审批级别（清理方案审批清单口径）
APPROVAL_LEVEL = {
    "XWH": "供应链总监审批",
    "FLASH": "渠道运营总监审批",
    "CH_DIST": "渠道运营总监+定价委员会审批",
    "LADDER": "商品中心总监审批",
    "BUNDLE": "商品中心总监审批",
    "STAFF": "人力资源总监审批",
    "SUP_RT": "采购总监+财务总监审批",
    "SCRAP": "总经理办+财务总监+仓储总监联签",
}

# 每批次路径分配上限比例（附件02权威口径，向下取整）
BATCH_CAP_RATIO = {
    "XWH": None,        # 受SKU调拨缺口约束
    "FLASH": Decimal("0.40"),
    "CH_DIST": Decimal("0.60"),
    "LADDER": Decimal("0.80"),
    "BUNDLE": Decimal("0.25"),
    "STAFF": Decimal("0.30"),
    "SUP_RT": None,     # 受品类退换可退比例约束
    "SCRAP": None,      # 不设上限（兜底）
}
# 品类供应商退换可退比例（0=不允许退换）
CAT_RETURN_RATIO = {
    "DAIRY": Decimal("0.60"),
    "DIAP": Decimal("0.70"),
    "WIPES": Decimal("0.50"),
    "CARE": Decimal("0.60"),
    "FOOD": Decimal("0.40"),
    "TOOL": Decimal("0"),     # 耐用品供应商不接受退换
}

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
# 二、SKU 主数据（42 个：6 品类 × 7）
# ============================================================
WAREHOUSES = [
    ("WH-E", "华东仓", "上海"),
    ("WH-S", "华南仓", "广州"),
    ("WH-W", "西南仓", "成都"),
    ("WH-N", "华北仓", "天津"),
]
WH_BY_CODE = {w[0]: w for w in WAREHOUSES}

# 品类：code, 名称, SKU编码前缀, 保质期天数, 成本区间, 零售倍率区间
CATS = [
    ("DAIRY", "婴幼儿配方奶粉", "NF", 365, (Decimal("168"), Decimal("388")),
     (Decimal("1.95"), Decimal("2.25"))),
    ("DIAP", "婴儿纸尿裤", "MB", 730, (Decimal("46"), Decimal("88")),
     (Decimal("1.85"), Decimal("2.10"))),
    ("WIPES", "婴童湿巾", "CS", 540, (Decimal("12"), Decimal("26")),
     (Decimal("1.80"), Decimal("2.00"))),
    ("CARE", "婴童洗护", "XH", 1095, (Decimal("28"), Decimal("72")),
     (Decimal("1.75"), Decimal("2.00"))),
    ("FOOD", "婴童辅食", "FC", 365, (Decimal("36"), Decimal("96")),
     (Decimal("1.80"), Decimal("2.10"))),
    ("TOOL", "喂养器具", "QJ", 1825, (Decimal("58"), Decimal("188")),
     (Decimal("1.70"), Decimal("1.95"))),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_CODES = [c[0] for c in CATS]
assert len(CATS) * 7 == 42

# 每品类 7 个 SKU 的商品名（规格/阶段变体）
SKU_NAME_LIST = {
    "DAIRY": ["棉朵BloomBaby 婴幼儿配方奶粉1段 700g", "棉朵BloomBaby 婴幼儿配方奶粉2段 800g",
              "棉朵BloomBaby 婴幼儿配方奶粉3段 900g", "棉朵BloomBaby 婴幼儿配方奶粉4段 800g",
              "棉朵BloomBaby 羊奶粉2段 800g", "棉朵BloomBaby 有机婴幼儿奶粉3段 750g",
              "棉朵BloomBaby 婴幼儿配方奶粉1段 400g便携装"],
    "DIAP": ["棉朵BloomBaby 婴儿纸尿裤NB码 54片", "棉朵BloomBaby 婴儿纸尿裤S码 76片",
             "棉朵BloomBaby 婴儿纸尿裤M码 68片", "棉朵BloomBaby 婴儿纸尿裤L码 58片",
             "棉朵BloomBaby 婴儿纸尿裤XL码 52片", "棉朵BloomBaby 纸尿裤NB-S码组合装 130片",
             "棉朵BloomBaby 婴儿纸尿裤M-L码组合装 126片"],
    "WIPES": ["棉朵BloomBaby 婴儿湿巾 80抽×3包", "棉朵BloomBaby 婴儿湿巾纯水型 60抽×4包",
              "棉朵BloomBaby 幼儿湿巾 100抽×2包", "棉朵BloomBaby 婴童湿巾便携装 20抽×6包",
              "棉朵BloomBaby 婴儿手口湿巾 50抽×3包", "棉朵BloomBaby 婴童湿巾大包装 120抽×2包",
              "棉朵BloomBaby 敏感肌婴儿湿巾 80抽×2包"],
    "CARE": ["棉朵BloomBaby 婴儿洗发沐浴二合一 300ml", "棉朵BloomBaby 婴儿润肤乳 200ml",
             "棉朵BloomBaby 婴儿护臀膏 80g", "棉朵BloomBaby 婴儿洗衣液 1L",
             "棉朵BloomBaby 婴儿防晒霜 50ml", "棉朵BloomBaby 婴幼儿身体乳 250ml",
             "棉朵BloomBaby 婴儿唇部护理膏 10g"],
    "FOOD": ["棉朵BloomBaby 婴幼儿米粉 225g×2盒", "棉朵BloomBaby 婴幼儿果泥吸吸袋 100g×5袋",
             "棉朵BloomBaby 婴幼儿蔬菜泥 80g×6袋", "棉朵BloomBaby 婴幼儿肉松 35g×3罐",
             "棉朵BloomBaby 婴幼儿磨牙棒 20g×4盒", "棉朵BloomBaby 婴幼儿益生菌滴剂 10ml",
             "棉朵BloomBaby 婴幼儿鳕鱼肠 20g×5袋"],
    "TOOL": ["棉朵BloomBaby 宽口径玻璃奶瓶 240ml", "棉朵BloomBaby 防胀气奶瓶 150ml",
             "棉朵BloomBaby 婴儿硅胶围兜 2只装", "棉朵BloomBaby 婴儿学饮杯 240ml",
             "棉朵BloomBaby 婴儿牙胶玩具 3件套", "棉朵BloomBaby 婴儿温奶器便携款",
             "棉朵BloomBaby 婴儿餐椅折叠款"],
}
# 每 SKU 批次数计划：n3=8个SKU×3批 + n2=18个SKU×2批 + n1=16个SKU×1批 = 76
BATCH_PLAN = {}
_flat = []
for ci, c in enumerate(CATS):
    for si in range(7):
        _flat.append((ci, si))
# 选 8 个 SKU 给 3 批（跨品类均匀），18 个给 2 批
rng_plan = random.Random(770903)
_three = set(rng_plan.sample(range(42), 8))
_two = set(rng_plan.sample([i for i in range(42) if i not in _three], 18))
for i in range(42):
    BATCH_PLAN[i] = 3 if i in _three else (2 if i in _two else 1)
assert sum(BATCH_PLAN.values()) == 76, sum(BATCH_PLAN.values())


def sku_floor_price(cost):
    """毛利底线保本价 = 成本 ÷ (1-12%)，销售类路径单价不得低于此值。"""
    return q2(D(cost) / (D("1") - MARGIN_FLOOR))


def gen_skus():
    """生成 42 个 SKU 主数据与派生路径单价。"""
    skus = []
    idx = 0
    for ci, c in enumerate(CATS):
        code, cname, prefix, life, (clo, chi), (mlo, mhi) = c
        rng = random.Random(77090300 + ci * 131)
        for si in range(7):
            idx += 1
            cost = q2(D(rng.uniform(float(clo), float(chi))))
            mult = D(rng.uniform(float(mlo), float(mhi)))
            retail = q2(cost * mult)
            floor_p = sku_floor_price(cost)
            # 清理路径单价一律以「到手成本」为基准（清理货接受低毛利/微利，
            # 毛利底线价 floor_p 仅作正常销售参照列，不约束清理路径定价）
            ch_price = q2(cost * D(rng.uniform(0.70, 0.95)))       # 折扣渠道价
            # 阶梯降价三档（剩余效期>180/>60/≤60）：成本×0.90/0.68/0.45 附微调
            lad = []
            for base, jit in (("0.90", "0.03"), ("0.68", "0.04"), ("0.45", "0.05")):
                j = D(rng.uniform(-float(jit), float(jit)))
                lad.append(q2(cost * (D(base) + j)))
            assert lad[0] > lad[1] > lad[2] > Decimal("0"), f"ladder {idx}"
            # 直播秒杀价：成本×1.03~1.22 微利走量
            flash = q2(cost * D(rng.uniform(1.03, 1.22)))
            xwh_p = q2(cost * D(rng.uniform(0.95, 1.08)))        # 跨仓调拨内部结算价≈成本
            bundle_p = q2(cost * D(rng.uniform(0.28, 0.42)))     # 捆绑赠品折算回收单价
            staff_p = q2(cost * D(rng.uniform(0.78, 0.92)))      # 员工内购价≈成本微利
            sup_rt_p = q2(cost * Decimal("0.70"))                # 供应商退换结算单价
            # 兜底断言：清理路径单价均低于零售价（清理折价成立）
            for pname, pv in (("渠道", ch_price), ("阶梯1", lad[0]), ("阶梯2", lad[1]),
                              ("阶梯3", lad[2]), ("秒杀", flash), ("内购", staff_p),
                              ("调拨", xwh_p), ("退换", sup_rt_p), ("赠品", bundle_p)):
                assert pv < retail, (idx, pname, pv, retail)
            sku = dict(
                sku_code=f"MD-{prefix}{idx:02d}",
                name=SKU_NAME_LIST[code][si],
                cat=code, cat_name=cname, wh=None,
                cost=cost, retail=retail, floor_p=floor_p,
                ch_price=ch_price, lad1=lad[0], lad2=lad[1], lad3=lad[2],
                flash_price=flash, xwh_price=xwh_p, bundle_price=bundle_p,
                staff_price=staff_p, sup_rt_price=sup_rt_p, scrap_price=Decimal("0"),
                shelf_life=life, margin=q4((retail - cost) / retail),
            )
            skus.append(sku)
    # 主仓分配：6品类×7SKU 按品类轮转到4仓，保持每仓10~11个SKU
    wh_cycle = ["WH-E", "WH-S", "WH-W", "WH-N"] * 2 + ["WH-E", "WH-S"]
    for i, s in enumerate(skus):
        s["wh"] = wh_cycle[i % len(wh_cycle)]
    return skus


SKUS = gen_skus()
SKU_BY_CODE = {s["sku_code"]: s for s in SKUS}
assert len(SKUS) == 42

# ============================================================
# 三、批次库存台账生成（76 批次）与风险分类
# ============================================================
# 批次属性：batch_no, sku_code, wh, qty, prod_date, in_date,
#           remain_days(派生), shelf_age_days(派生),
#           near90_sales, forecast_sales, sellable, old_pack
# 风险类型（派生，优先级 残损>临期>旧包装>滞销）:
#   残损: sellable="残损"；临期: remain<=90；旧包装: old_pack=True；
#   滞销: qty > near90_sales*2（可售且非临期非旧包装也须满足滞销判据才入池）
RISK_PRIORITY = {"残损": 4, "临期": 3, "旧包装": 2, "滞销": 1}
# 目标批次数分布（合计76）
RISK_TARGET = {"残损": 9, "临期": 20, "旧包装": 15, "滞销": 32}
assert sum(RISK_TARGET.values()) == 76

# 各品类批次数量区间（最小销售单位：罐/包/抽/件/袋/套）
CAT_QTY_RANGE = {
    "DAIRY": (240, 900), "DIAP": (320, 1100), "WIPES": (500, 1800),
    "CARE": (260, 850), "FOOD": (180, 620), "TOOL": (90, 380),
}
# 滞销批次近90天销量上限系数（保证 qty > near90*2）
SLOW_SALES_DIV = 2


def classify_batch(b):
    """按附件05口径派生风险类型；返回 (risk, flags dict)。"""
    flags = dict(
        damaged=(b["sellable"] == "残损"),
        near_exp=(b["remain_days"] <= NEAR_EXPIRY),
        old_pack=b["old_pack"],
        slow=(b["qty"] > b["near90_sales"] * SLOW_SALES_DIV),
    )
    if flags["damaged"]:
        risk = "残损"
    elif flags["near_exp"]:
        risk = "临期"
    elif flags["old_pack"]:
        risk = "旧包装"
    elif flags["slow"]:
        risk = "滞销"
    else:
        risk = None
    return risk, flags


def mk_batch(sku, wh, qty, prod, in_date, near90, forecast, sellable, old_pack,
             note=""):
    life = sku["shelf_life"]
    expiry = prod + timedelta(days=life)
    remain = (expiry - ASOF).days
    age = (ASOF - in_date).days
    b = dict(
        sku_code=sku["sku_code"], sku_name=sku["name"], cat=sku["cat"],
        cat_name=CAT_BY_CODE[sku["cat"]][1], wh=wh, qty=qty,
        unit_cost=sku["cost"], retail=sku["retail"],
        prod_date=prod, expiry_date=expiry, in_date=in_date,
        remain_days=remain, shelf_age=age,
        near90_sales=near90, forecast_sales=forecast,
        sellable=sellable, old_pack=old_pack, note=note,
    )
    b["risk"], b["flags"] = classify_batch(b)
    return b


def gen_batches():
    """按风险目标分布生成 76 个批次；边界判例显式注入。"""
    # 展开 SKU 序列（每个 SKU 按 BATCH_PLAN 复制）
    slots = []
    for i, s in enumerate(SKUS):
        for k in range(BATCH_PLAN[i]):
            slots.append((i, s, k + 1))
    assert len(slots) == 76
    # 给每个 slot 分配目标风险类型：残损9/临期20/旧包装15/滞销32
    # 残损优先分给 TOOL/DAIRY 等大件与 DIAP；用固定种子洗牌保证确定性
    risk_pool = (["残损"] * RISK_TARGET["残损"] + ["临期"] * RISK_TARGET["临期"]
                 + ["旧包装"] * RISK_TARGET["旧包装"] + ["滞销"] * RISK_TARGET["滞销"])
    rng = random.Random(77090376)
    rng.shuffle(risk_pool)
    # 残损批次尽量落在非 TOOL 品类（TOOL 退换率=0 走纯报废判例保留给指定批次）
    # 简单做法：把 risk_pool 与 slots 一一对应，之后校正分类不符的 slot
    batches = []
    wh_cycle = ["WH-E", "WH-S", "WH-W", "WH-N"]
    for si, (sidx, sku, bidx) in enumerate(slots):
        want = risk_pool[si]
        rngb = random.Random(7709037600 + si * 37)
        cat = sku["cat"]
        qlo, qhi = CAT_QTY_RANGE[cat]
        # 数量：滞销/临期偏大，残损/旧包装中等
        mult = {"残损": 0.55, "临期": 0.9, "旧包装": 0.8, "滞销": 1.15}[want]
        qty = int(rngb.randint(qlo, qhi) * mult)
        qty = max(qty, qlo // 2)
        # 日期：库龄 200~780 天
        age_days = rngb.randint(200, 780)
        prod = ASOF - timedelta(days=age_days + rngb.randint(10, 160))
        in_date = prod + timedelta(days=rngb.randint(15, 140))
        # 修正 remain_days 落入目标区间
        life = sku["shelf_life"]
        expiry = prod + timedelta(days=life)
        remain = (expiry - ASOF).days
        if want == "残损":
            # 保证 remain 不强制（残损可有任意效期），但避免极端负值
            if remain < -30:
                prod = ASOF - timedelta(days=life - 20)
                in_date = prod + timedelta(days=rngb.randint(15, 60))
        elif want == "临期":
            # remain ∈ [20,90]
            target_remain = rngb.randint(20, NEAR_EXPIRY)
            prod = expiry - timedelta(days=life)  # placeholder, 直接重算
            # 直接令 expiry = ASOF + target_remain
            expiry = ASOF + timedelta(days=target_remain)
            prod = expiry - timedelta(days=life)
            in_date = min(prod + timedelta(days=rngb.randint(15, 60)), ASOF - timedelta(days=30))
            if in_date <= prod:
                in_date = prod + timedelta(days=5)
        elif want == "旧包装":
            # remain ∈ [120, 600] 且非临期
            target_remain = rngb.randint(NEAR_EXPIRY + 30, min(600, life - 60))
            if target_remain <= NEAR_EXPIRY:
                target_remain = NEAR_EXPIRY + 31
            expiry = ASOF + timedelta(days=target_remain)
            prod = expiry - timedelta(days=life)
            if prod > ASOF - timedelta(days=200):
                prod = ASOF - timedelta(days=rngb.randint(200, 500))
                expiry = prod + timedelta(days=life)
            in_date = prod + timedelta(days=rngb.randint(15, 100))
        else:  # 滞销
            # remain ∈ [120, life-30]
            hi = min(900, life - 30)
            target_remain = rngb.randint(NEAR_EXPIRY + 30, hi)
            if target_remain <= NEAR_EXPIRY:
                target_remain = NEAR_EXPIRY + 31
            expiry = ASOF + timedelta(days=target_remain)
            prod = expiry - timedelta(days=life)
            if prod > ASOF - timedelta(days=200):
                prod = ASOF - timedelta(days=rngb.randint(200, 700))
                expiry = prod + timedelta(days=life)
            in_date = prod + timedelta(days=rngb.randint(15, 120))
        # 可售状态：残损组 → 残损；其余 → 可售
        sellable = "残损" if want == "残损" else "可售"
        old_pack = (want == "旧包装") or (want != "残损" and rngb.random() < 0.25)
        # 滞销判据：qty > near90*2。近90天销量按品类量级生成
        if want == "滞销":
            near90 = rngb.randint(0, max(1, qty // 3))
            if qty <= near90 * SLOW_SALES_DIV:
                near90 = max(0, (qty - 1) // SLOW_SALES_DIV)
        elif want == "残损":
            near90 = rngb.randint(0, max(1, qty // 4))
        else:
            near90 = rngb.randint(int(qty * 0.15), int(qty * 0.55))
        forecast = rngb.randint(int(near90 * 0.6), int(near90 * 1.6) + 5)
        wh = sku["wh"] if rngb.random() < 0.7 else wh_cycle[rngb.randrange(4)]
        b = mk_batch(sku, wh, qty, prod, in_date, near90, forecast,
                     sellable, old_pack)
        b["want"] = want
        b["batch_no"] = f"{sku['sku_code']}-B{bidx:02d}"
        batches.append(b)

    # ---- 分类校正：want 与实际 risk 不符时微调属性重生成（确定性迭代） ----
    def fix_batch(b, si):
        """根据 want 调整属性使 classify 命中目标风险。"""
        want = b["want"]
        sku = SKU_BY_CODE[b["sku_code"]]
        life = sku["shelf_life"]
        rngb = random.Random(880000 + si * 13)
        if want == "残损":
            b["sellable"] = "残损"
        else:
            b["sellable"] = "可售"
            if want == "临期":
                target_remain = rngb.randint(20, NEAR_EXPIRY)
                expiry = ASOF + timedelta(days=target_remain)
                b["prod_date"] = expiry - timedelta(days=life)
                b["expiry_date"] = expiry
                b["in_date"] = b["prod_date"] + timedelta(days=rngb.randint(10, 50))
                b["old_pack"] = rngb.random() < 0.3
            elif want == "旧包装":
                b["old_pack"] = True
                if b["remain_days"] <= NEAR_EXPIRY or b["sellable"] == "残损":
                    target_remain = rngb.randint(NEAR_EXPIRY + 30, min(600, life - 60))
                    expiry = ASOF + timedelta(days=target_remain)
                    b["prod_date"] = expiry - timedelta(days=life)
                    b["expiry_date"] = expiry
                    b["in_date"] = b["prod_date"] + timedelta(days=rngb.randint(10, 80))
            else:  # 滞销
                b["old_pack"] = False
                if b["remain_days"] <= NEAR_EXPIRY:
                    target_remain = rngb.randint(NEAR_EXPIRY + 40, min(900, life - 30))
                    expiry = ASOF + timedelta(days=target_remain)
                    b["prod_date"] = expiry - timedelta(days=life)
                    b["expiry_date"] = expiry
                    b["in_date"] = b["prod_date"] + timedelta(days=rngb.randint(10, 90))
                # 保证 slow 判据
                if b["qty"] <= b["near90_sales"] * SLOW_SALES_DIV:
                    b["near90_sales"] = max(0, (b["qty"] - 1) // SLOW_SALES_DIV)
        b["remain_days"] = (b["expiry_date"] - ASOF).days
        b["shelf_age"] = (ASOF - b["in_date"]).days
        b["risk"], b["flags"] = classify_batch(b)
        return b

    for attempt in range(200):
        bad = [b for b in batches if b["risk"] != b["want"]]
        if not bad:
            break
        for bi, b in enumerate(batches):
            if b["risk"] != b["want"]:
                fix_batch(b, bi)
    else:
        raise AssertionError("批次风险分类未收敛")

    # 重新编号（排序：SKU序→批次号）
    batches.sort(key=lambda b: (b["sku_code"], b["batch_no"]))
    for i, b in enumerate(batches, 1):
        b["seq"] = i
    # 风险分布断言
    from collections import Counter
    dist = Counter(b["risk"] for b in batches)
    assert dist == RISK_TARGET, dist
    # 每批次必须有且仅有一个主风险标签
    assert all(b["risk"] for b in batches)
    return batches


BATCHES = gen_batches()
N_BATCHES = len(BATCHES)
assert N_BATCHES == 76
assert len({b["sku_code"] for b in BATCHES}) == 42

# ============================================================
# 四、边界判例显式注入（恰压线/窗口边界/零销量/全报废/舍入）
# ============================================================
BOUNDARY = {}

# B1: 剩余效期恰=90天 → 临期（<=90 判临期）
b90 = next((b for b in BATCHES if b["risk"] == "临期" and b["remain_days"] == 90), None)
if b90 is None:
    # 取一条临期批次改 remain=90：expiry=ASOF+90，prod=expiry-life，in=prod+30
    cand = next(b for b in BATCHES if b["risk"] == "临期" and b["remain_days"] < 90)
    life = SKU_BY_CODE[cand["sku_code"]]["shelf_life"]
    cand["expiry_date"] = ASOF + timedelta(days=90)
    cand["prod_date"] = cand["expiry_date"] - timedelta(days=life)
    cand["in_date"] = cand["prod_date"] + timedelta(days=30)
    cand["remain_days"] = 90
    cand["shelf_age"] = (ASOF - cand["in_date"]).days
    cand["risk"], cand["flags"] = classify_batch(cand)
    assert cand["risk"] == "临期", cand["risk"]
    b90 = cand
assert b90 is not None and b90["remain_days"] == 90
BOUNDARY["remain_eq_90"] = b90["batch_no"]

# B2: 剩余效期=91天 且 旧包装 → 旧包装（证明91天不判临期）
b91 = next((b for b in BATCHES
            if b["risk"] == "旧包装" and b["remain_days"] == 91), None)
if b91 is None:
    # 找一条旧包装批次改 remain=91
    cand = next(b for b in BATCHES if b["risk"] == "旧包装" and b["remain_days"] > 95)
    life = SKU_BY_CODE[cand["sku_code"]]["shelf_life"]
    cand["expiry_date"] = ASOF + timedelta(days=91)
    cand["prod_date"] = cand["expiry_date"] - timedelta(days=life)
    cand["in_date"] = cand["prod_date"] + timedelta(days=20)
    cand["remain_days"] = 91
    cand["shelf_age"] = (ASOF - cand["in_date"]).days
    cand["risk"], cand["flags"] = classify_batch(cand)
    assert cand["risk"] == "旧包装", cand["risk"]
    b91 = cand
BOUNDARY["remain_eq_91"] = b91["batch_no"]

# B3: 入库恰满180天 + 残损 + 品类可退 → 退换窗口恰压线（<=180 可退换）
b180 = None
for b in BATCHES:
    if b["risk"] == "残损" and CAT_RETURN_RATIO[b["cat"]] > 0:
        life = SKU_BY_CODE[b["sku_code"]]["shelf_life"]
        new_in = ASOF - timedelta(days=RET_WINDOW)
        # 保持 prod<=in_date<=ASOF
        if b["prod_date"] <= new_in:
            b["in_date"] = new_in
            b["shelf_age"] = RET_WINDOW
            b180 = b
            break
assert b180 is not None
assert (ASOF - b180["in_date"]).days == 180
BOUNDARY["age_eq_180"] = b180["batch_no"]

# B4: 入库181天 + 残损 + 品类可退 → 超退换窗口 → 100% 合规报废判例
b181 = None
for b in BATCHES:
    if b["risk"] == "残损" and CAT_RETURN_RATIO[b["cat"]] > 0 and b is not b180:
        life = SKU_BY_CODE[b["sku_code"]]["shelf_life"]
        new_in = ASOF - timedelta(days=RET_WINDOW + 1)
        if b["prod_date"] <= new_in:
            b["in_date"] = new_in
            b["shelf_age"] = RET_WINDOW + 1
            b181 = b
            break
assert b181 is not None
assert (ASOF - b181["in_date"]).days == 181
# 该批次在分配中必须 100% SCRAP（SUP_RT 不可用且无其他可售路径）
b181["note"] = "边界判例：入库181天超退换窗口，残损批次只能合规报废"
BOUNDARY["age_eq_181_full_scrap"] = b181["batch_no"]

# B5: 近90天销量=0 的滞销批次（零动销判例）
b0 = next((b for b in BATCHES if b["risk"] == "滞销" and b["near90_sales"] == 0), None)
if b0 is None:
    cand = next(b for b in BATCHES if b["risk"] == "滞销")
    cand["near90_sales"] = 0
    cand["flags"]["slow"] = cand["qty"] > 0
    cand["risk"], cand["flags"] = classify_batch(cand)
    assert cand["risk"] == "滞销"
    b0 = cand
BOUNDARY["zero_sales"] = b0["batch_no"]

# B6: SUP_RT 舍入判例——找成本使 cost×0.70 产生 x.xx5 边界（ROUND_HALF_UP）
def find_rounding_sku():
    for s in SKUS:
        c = s["cost"]
        p = c * Decimal("0.70")
        p3 = p.quantize(Decimal("0.001"))
        if p3 == p and p3.as_tuple().digits[-1] == 5:
            # 需要 0.005 边界对 HALF_UP vs HALF_EVEN 有差异：末位前一位为偶数时
            # 直接用 cost×0.7 的第三位小数=5 即可（保留2位时进位）
            return s
    return None

_round_sku = find_rounding_sku()
assert _round_sku is not None, "未找到 SUP_RT 舍入判例 SKU"
ROUNDING_SKU = _round_sku["sku_code"]
# 该 SKU 至少一个批次需实际走 SUP_RT（若品类允许退换）
assert CAT_RETURN_RATIO[_round_sku["cat"]] > 0, "舍入判例 SKU 品类不可退换"
BOUNDARY["rounding_sku"] = ROUNDING_SKU

# B7: 舍入判例行使保证——把 ROUNDING_SKU 一条批次改为 残损+窗口内(100天)+不旧包装，
#     使其确定走 SUP_RT（残损批次仅退换/报废两路，退换可退比例>0 必有分配）
_rb = next(b for b in BATCHES if b["sku_code"] == ROUNDING_SKU)
_rb["sellable"] = "残损"
_rb["old_pack"] = False
_rb["in_date"] = ASOF - timedelta(days=100)
_rb["shelf_age"] = 100
_rb["note"] = "边界判例：供应商退换结算单价 cost×70% 产生0.005舍入边界"
_rb["risk"], _rb["flags"] = classify_batch(_rb)
assert _rb["risk"] == "残损"
BOUNDARY["rounding_batch"] = _rb["batch_no"]
print("boundary cases:", BOUNDARY)

# ============================================================
# 五、渠道资源与容量台账（附件04输入）
# ============================================================
# 直播排期：10 场年货节前清仓专场，秒杀名额合计为 FLASH 全局容量
LIVE_SESSIONS = [
    ("LS-01", "2026-11-22", "周六清仓专场·纸尿裤日", 90),
    ("LS-02", "2026-11-24", "周一清仓专场·奶粉日", 70),
    ("LS-03", "2026-11-26", "周三清仓专场·洗护日", 60),
    ("LS-04", "2026-11-28", "周五清仓专场·湿巾日", 80),
    ("LS-05", "2026-11-30", "周日清仓专场·辅食日", 50),
    ("LS-06", "2026-12-02", "周二清仓专场·器具日", 40),
    ("LS-07", "2026-12-05", "周五清仓专场·大牌日", 100),
    ("LS-08", "2026-12-08", "周一清仓专场·临期日", 60),
    ("LS-09", "2026-12-11", "周四清仓专场·尾货日", 50),
    ("LS-10", "2026-12-14", "周日清仓专场·年货预热", 60),
]
FLASH_CAP = sum(s[3] for s in LIVE_SESSIONS)          # 660 件
assert FLASH_CAP == 660

STAFF_HEADCOUNT = 46                                 # 在职员工数
STAFF_PER_CAPITA = 6                                 # 人均清仓额度（件）
STAFF_CAP = STAFF_HEADCOUNT * STAFF_PER_CAPITA       # 276 件

# 会员私域清仓承接：自营清仓（LADDER）容量 = 会员私域券承接 + 门店清仓位
PRIV_A = 10500   # 会员私域清仓券可消化件数
STORE_A = 6500    # 门店清仓位可消化件数
LADDER_TOTAL_CAP = PRIV_A + STORE_A                  # 17000 件

# 渠道分销总额度（线下折扣渠道+特卖渠道月度可消化）
CH_TOTAL_CAP = 16000
# 捆绑赠品总搭赠资源（赠品池+主品搭赠位）
BUNDLE_TOTAL_CAP = 8000

# 每 SKU 容量分摊权重（附件04按SKU给定消化量上限）
def alloc_caps(total_cap, weights):
    """按权重最大余数法把 total_cap 分摊到各 SKU，行合计=total_cap。"""
    wsum = sum(weights)
    raw = [Decimal(total_cap) * w / wsum for w in weights]
    floors = [int(x) for x in raw]
    rem = int(total_cap) - sum(floors)
    order = sorted(range(len(weights)),
                   key=lambda i: raw[i] - floors[i], reverse=True)
    for i in order[:rem]:
        floors[i] += 1
    return floors

# SKU 权重：滞销/临期多的 SKU 权重高（按批次风险数+数量加权）
rng_cap = random.Random(7709034)
sku_weight = {}
for s in SKUS:
    bs = [b for b in BATCHES if b["sku_code"] == s["sku_code"]]
    w = sum(b["qty"] for b in bs) * Decimal("1")
    w += sum(Decimal("800") for b in bs if b["risk"] in ("残损", "临期"))
    sku_weight[s["sku_code"]] = w
_weights = [sku_weight[s["sku_code"]] for s in SKUS]
SKU_CH_CAP = dict(zip([s["sku_code"] for s in SKUS],
                      alloc_caps(CH_TOTAL_CAP, _weights)))
SKU_LAD_CAP = dict(zip([s["sku_code"] for s in SKUS],
                       alloc_caps(LADDER_TOTAL_CAP, _weights)))
SKU_GIFT_CAP = dict(zip([s["sku_code"] for s in SKUS],
                        alloc_caps(BUNDLE_TOTAL_CAP, _weights)))

# 跨仓调拨缺口：每 SKU 目标仓预测缺口（附件04调拨需求表）
SKU_XWH_GAP = {}
for s in SKUS:
    rngx = random.Random(77090350 + len(SKU_XWH_GAP))
    tot = sum(b["qty"] for b in BATCHES if b["sku_code"] == s["sku_code"])
    if rngx.random() < 0.15:
        SKU_XWH_GAP[s["sku_code"]] = 0      # 约15% SKU 无调拨缺口
    else:
        SKU_XWH_GAP[s["sku_code"]] = int(tot * rngx.uniform(0.25, 0.60))
XWH_TOTAL_GAP = sum(SKU_XWH_GAP.values())
assert XWH_TOTAL_GAP > 0

# ============================================================
# 六、八路径分配引擎（确定性瀑布）
# ============================================================
def path_price(batch, path):
    """该批次走某路径的回收单价（元/件）。LADDER 按剩余效期选档。"""
    sku = SKU_BY_CODE[batch["sku_code"]]
    if path == "XWH":
        return sku["xwh_price"]
    if path == "FLASH":
        return sku["flash_price"]
    if path == "CH_DIST":
        return sku["ch_price"]
    if path == "LADDER":
        if batch["remain_days"] > 180:
            return sku["lad1"]
        if batch["remain_days"] > 60:
            return sku["lad2"]
        return sku["lad3"]
    if path == "BUNDLE":
        return sku["bundle_price"]
    if path == "STAFF":
        return sku["staff_price"]
    if path == "SUP_RT":
        return sku["sup_rt_price"]
    return Decimal("0")   # SCRAP


def in_return_window(batch):
    return batch["shelf_age"] <= RET_WINDOW


def eligible(batch, path):
    """路径适用性判定（附件02权威矩阵）。"""
    sellable = batch["sellable"] == "可售"
    damaged = batch["sellable"] == "残损"
    remain = batch["remain_days"]
    old = batch["old_pack"]
    cat_ok = CAT_RETURN_RATIO[batch["cat"]] > 0
    if path == "SCRAP":
        return True
    if path == "SUP_RT":
        # 供应商退换：需在窗口内、品类允许、不旧包装（残损可退换）
        return (not old) and in_return_window(batch) and cat_ok
    if damaged:
        return False    # 残损批次除退换/报废外无可售路径
    # 以下均为可售批次
    if path == "XWH":
        return remain >= XWH_MIN_REMAIN and not old
    if path == "FLASH":
        return remain >= FLASH_MIN_REMAIN and not old
    if path == "CH_DIST":
        return True     # 渠道分销消化可售与旧包装
    if path == "LADDER":
        return remain >= LADDER_MIN_REMAIN
    if path == "BUNDLE":
        return remain >= BUNDLE_MIN_REMAIN
    if path == "STAFF":
        return remain >= STAFF_MIN_REMAIN
    return False


def per_batch_cap(batch, path):
    """单批次单路径分配上限（件，向下取整）。"""
    q = batch["qty"]
    if path == "FLASH":
        return int(q * BATCH_CAP_RATIO["FLASH"])
    if path == "CH_DIST":
        return int(q * BATCH_CAP_RATIO["CH_DIST"])
    if path == "LADDER":
        return int(q * BATCH_CAP_RATIO["LADDER"])
    if path == "BUNDLE":
        return int(q * BATCH_CAP_RATIO["BUNDLE"])
    if path == "STAFF":
        return int(q * BATCH_CAP_RATIO["STAFF"])
    if path == "SUP_RT":
        return int(q * CAT_RETURN_RATIO[batch["cat"]])
    if path == "SCRAP":
        return q
    if path == "XWH":
        return q    # 另受 SKU 缺口池约束
    return 0


def allocate():
    """确定性瀑布分配：批次按 风险优先级>库存成本金额>批次号 排序，
    每批次按 PATH_ORDER 依次取 min(剩余量, 单批上限, 全局/池容量)。"""
    # 全局/池容量剩余
    cap_rem = {
        "FLASH": FLASH_CAP,
        "STAFF": STAFF_CAP,
        "CH_DIST": CH_TOTAL_CAP,     # 再按 SKU 细分
        "LADDER": LADDER_TOTAL_CAP,
        "BUNDLE": BUNDLE_TOTAL_CAP,
        "XWH": XWH_TOTAL_GAP,
        "SUP_RT": 10 ** 9,
        "SCRAP": 10 ** 9,
    }
    sku_cap_rem = {
        "XWH": dict(SKU_XWH_GAP),
        "CH_DIST": dict(SKU_CH_CAP),
        "LADDER": dict(SKU_LAD_CAP),
        "BUNDLE": dict(SKU_GIFT_CAP),
    }
    # 批次处理顺序：风险优先级降序 → 库存成本金额降序 → 批次号升序
    order = sorted(BATCHES,
                   key=lambda b: (-RISK_PRIORITY[b["risk"]],
                                  -(b["qty"] * b["unit_cost"]),
                                  b["batch_no"]))
    alloc = {b["batch_no"]: {p: 0 for p in PATH_ORDER} for b in BATCHES}
    for b in order:
        rem = b["qty"]
        for p in PATH_ORDER:
            if rem <= 0:
                break
            if not eligible(b, p):
                continue
            cap = per_batch_cap(b, p)
            if cap <= 0:
                continue
            # 池级约束
            if p == "XWH":
                cap = min(cap, sku_cap_rem["XWH"][b["sku_code"]])
            elif p == "CH_DIST":
                cap = min(cap, sku_cap_rem["CH_DIST"][b["sku_code"]])
            elif p == "LADDER":
                cap = min(cap, sku_cap_rem["LADDER"][b["sku_code"]])
            elif p == "BUNDLE":
                cap = min(cap, sku_cap_rem["BUNDLE"][b["sku_code"]])
            cap = min(cap, cap_rem[p])
            a = min(rem, cap)
            if a > 0:
                alloc[b["batch_no"]][p] = a
                rem -= a
                cap_rem[p] -= a
                if p in sku_cap_rem:
                    sku_cap_rem[p][b["sku_code"]] -= a
        assert rem == 0, f"批次 {b['batch_no']} 未分配完 剩余{rem}"
    # 回填到批次对象
    for b in BATCHES:
        b["alloc"] = alloc[b["batch_no"]]
        b["prices"] = {p: path_price(b, p) for p in PATH_ORDER}
    return alloc, cap_rem, sku_cap_rem


ALLOC, CAP_REM, SKU_CAP_REM = allocate()

# ============================================================
# 七、多维聚合与勾稽断言
# ============================================================
def batch_money(b):
    """批次级金额：库存成本、回收金额、毛利损失（实算 Decimal）。"""
    qty = b["qty"]
    cost_amt = q2(D(qty) * b["unit_cost"])
    recover = Decimal("0")
    for p in PATH_ORDER:
        a = b["alloc"][p]
        if a:
            recover += q2(D(a) * b["prices"][p])
    recover = q2(recover)
    # 毛利损失 = Σ qty_p × (零售价 − 路径单价) = 零售×清理量 − 回收金额
    loss = q2(D(b["retail"]) * D(qty) - recover)
    # 清理周期 = 已用路径周期最大值；计划完成日
    used = [p for p in PATH_ORDER if b["alloc"][p] > 0]
    cycle = max(PATH_BY_CODE[p][3] for p in used)
    # 残留风险
    if b["alloc"]["XWH"] > 0:
        risk_level = "高"
    elif b["alloc"]["SUP_RT"] > 0 or b["remain_days"] <= 60:
        risk_level = "中"
    else:
        risk_level = "低"
    return dict(cost_amt=cost_amt, recover=recover, loss=loss,
                cycle=cycle, risk_level=risk_level, used_paths=used)


for b in BATCHES:
    b["money"] = batch_money(b)
    b["clear_date"] = ASOF + timedelta(days=b["money"]["cycle"])
    b["path_text"] = "+".join(PATH_BY_CODE[p][1] for p in b["money"]["used_paths"])
    depts = sorted({PATH_BY_CODE[p][2] for p in b["money"]["used_paths"]},
                   key=lambda d: PATH_ORDER.index(next(
                       p for p in PATH_ORDER if PATH_BY_CODE[p][2] == d)))
    b["dept_text"] = "/".join(dict.fromkeys(depts))

# 批次级勾稽：分配量合计=库存数量；回收=Σ路径量×单价
for b in BATCHES:
    assert sum(b["alloc"].values()) == b["qty"], b["batch_no"]
    rec = sum(q2(D(b["alloc"][p]) * b["prices"][p]) for p in PATH_ORDER)
    assert rec == b["money"]["recover"], (b["batch_no"], rec, b["money"]["recover"])

# 路径层汇总
path_agg = {}
for p in PATH_ORDER:
    qty = sum(b["alloc"][p] for b in BATCHES)
    cost = q2(sum(q2(D(b["alloc"][p]) * b["unit_cost"]) for b in BATCHES))
    rec = q2(sum(q2(D(b["alloc"][p]) * b["prices"][p]) for b in BATCHES))
    loss = q2(sum(q2(D(b["alloc"][p]) * (b["retail"] - b["prices"][p])) for b in BATCHES))
    nb = sum(1 for b in BATCHES if b["alloc"][p] > 0)
    path_agg[p] = dict(qty=qty, cost=cost, recover=rec, loss=loss, nb=nb)

# SKU 层汇总
sku_agg = {}
for s in SKUS:
    bs = [b for b in BATCHES if b["sku_code"] == s["sku_code"]]
    sku_agg[s["sku_code"]] = dict(
        nb=len(bs), qty=sum(b["qty"] for b in bs),
        cost=q2(sum(b["money"]["cost_amt"] for b in bs)),
        recover=q2(sum(b["money"]["recover"] for b in bs)),
        loss=q2(sum(b["money"]["loss"] for b in bs)),
        cycle=max(b["money"]["cycle"] for b in bs),
        hi_risk=sum(1 for b in bs if b["money"]["risk_level"] == "高"),
    )

# 风险类型层 / 仓库层
risk_agg = {}
for r in ("残损", "临期", "旧包装", "滞销"):
    bs = [b for b in BATCHES if b["risk"] == r]
    risk_agg[r] = dict(
        nb=len(bs), qty=sum(b["qty"] for b in bs),
        cost=q2(sum(b["money"]["cost_amt"] for b in bs)),
        recover=q2(sum(b["money"]["recover"] for b in bs)),
        loss=q2(sum(b["money"]["loss"] for b in bs)),
    )
wh_agg = {}
for w in WAREHOUSES:
    bs = [b for b in BATCHES if b["wh"] == w[0]]
    wh_agg[w[0]] = dict(
        nb=len(bs), qty=sum(b["qty"] for b in bs),
        cost=q2(sum(b["money"]["cost_amt"] for b in bs)),
        recover=q2(sum(b["money"]["recover"] for b in bs)),
        loss=q2(sum(b["money"]["loss"] for b in bs)),
    )

# 全局合计
TOTAL_QTY = sum(b["qty"] for b in BATCHES)
TOTAL_COST = q2(sum(b["money"]["cost_amt"] for b in BATCHES))
TOTAL_RECOVER = q2(sum(b["money"]["recover"] for b in BATCHES))
TOTAL_LOSS = q2(sum(b["money"]["loss"] for b in BATCHES))
TOTAL_RETAIL_VAL = q2(sum(D(b["retail"]) * b["qty"] for b in BATCHES))

# ---- 闭合断言：各层合计必须一致 ----
assert sum(v["qty"] for v in path_agg.values()) == TOTAL_QTY
assert q2(sum(v["cost"] for v in path_agg.values())) == TOTAL_COST
assert q2(sum(v["recover"] for v in path_agg.values())) == TOTAL_RECOVER
assert q2(sum(v["loss"] for v in path_agg.values())) == TOTAL_LOSS
assert sum(v["nb"] for v in sku_agg.values()) == N_BATCHES
assert q2(sum(v["cost"] for v in sku_agg.values())) == TOTAL_COST
assert q2(sum(v["recover"] for v in sku_agg.values())) == TOTAL_RECOVER
assert q2(sum(v["loss"] for v in sku_agg.values())) == TOTAL_LOSS
assert sum(v["nb"] for v in risk_agg.values()) == N_BATCHES
assert q2(sum(v["cost"] for v in risk_agg.values())) == TOTAL_COST
assert sum(v["nb"] for v in wh_agg.values()) == N_BATCHES
assert q2(sum(v["cost"] for v in wh_agg.values())) == TOTAL_COST
# 容量约束断言
assert sum(b["alloc"]["FLASH"] for b in BATCHES) <= FLASH_CAP
assert sum(b["alloc"]["STAFF"] for b in BATCHES) <= STAFF_CAP
for p in ("CH_DIST", "LADDER", "BUNDLE", "XWH"):
    assert sum(b["alloc"][p] for b in BATCHES) <= {
        "CH_DIST": CH_TOTAL_CAP, "LADDER": LADDER_TOTAL_CAP,
        "BUNDLE": BUNDLE_TOTAL_CAP, "XWH": XWH_TOTAL_GAP}[p]
# 适用性断言：每个 alloc>0 的 (batch,path) 必须 eligible
for b in BATCHES:
    for p in PATH_ORDER:
        if b["alloc"][p] > 0:
            assert eligible(b, p), (b["batch_no"], p)
            assert b["alloc"][p] <= per_batch_cap(b, p) or p == "XWH", (b["batch_no"], p)
# 边界判例断言
b181_obj = next(b for b in BATCHES if b["batch_no"] == BOUNDARY["age_eq_181_full_scrap"])
assert b181_obj["alloc"]["SCRAP"] == b181_obj["qty"]
assert all(b181_obj["alloc"][p] == 0 for p in PATH_ORDER if p != "SCRAP")
b180_obj = next(b for b in BATCHES if b["batch_no"] == BOUNDARY["age_eq_180"])
# 恰=180 批次在窗口内且品类可退 → SUP_RT 必有分配（残损批次仅退换/报废两路）
assert in_return_window(b180_obj) and CAT_RETURN_RATIO[b180_obj["cat"]] > 0
assert b180_obj["alloc"]["SUP_RT"] > 0, "恰=180 批次未走供应商退换"
# ROUNDING_SKU 批次须有 SUP_RT 分配（保证舍入判例被实际行使）
_round_alloc = [b for b in BATCHES
                if b["sku_code"] == ROUNDING_SKU and b["alloc"]["SUP_RT"] > 0]
assert _round_alloc, "ROUNDING_SKU 无 SUP_RT 分配，舍入判例未行使"
# 风险分布（允许边界微调后范围）
from collections import Counter as _Counter
_final_dist = _Counter(b["risk"] for b in BATCHES)
assert sum(_final_dist.values()) == 76
assert 8 <= _final_dist["残损"] <= 12
assert 17 <= _final_dist["临期"] <= 23
assert 12 <= _final_dist["旧包装"] <= 18
assert 28 <= _final_dist["滞销"] <= 36

print("=" * 60)
print("BATCHES:", N_BATCHES, "| SKUS:", len(SKUS))
print("risk dist:", dict(_final_dist))
print("TOTAL_QTY:", TOTAL_QTY)
print("TOTAL_COST:", TOTAL_COST)
print("TOTAL_RECOVER:", TOTAL_RECOVER)
print("TOTAL_LOSS:", TOTAL_LOSS)
print("recover/cost:", pct6_ratio(TOTAL_RECOVER, TOTAL_COST))
print("loss/retail_val:", pct6_ratio(TOTAL_LOSS, TOTAL_RETAIL_VAL))
print("path qty:", {p: path_agg[p]["qty"] for p in PATH_ORDER})
print("path recover:", {p: str(path_agg[p]["recover"]) for p in PATH_ORDER})
print("cap_rem FLASH/STAFF:", CAP_REM["FLASH"], CAP_REM["STAFF"])
print("=" * 60)

# ============================================================
# 八、附件生成（5 份输入台账，不含清理结果数字）
# ============================================================
A01 = "附件01_库存清理任务总账.xlsx"
A02 = "附件02_清理路径规则与适用规范.xlsx"
A03 = "附件03_批次库存台账.xlsx"
A04 = "附件04_渠道资源与容量台账.xlsx"
A05 = "附件05_风险判定与核算口径规范.xlsx"


def build_attach01():
    """任务总账：总览 + SKU 清理价格口径（输入参数）。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "任务总览"
    rows = [
        ("项目", "内容"),
        ("企业主体", LEGAL_ENTITY),
        ("品牌", ENTITY),
        ("盘点基准日", ASOF.isoformat()),
        ("清理窗口天数", WINDOW_DAYS),
        ("年货节启动日", NYJ_START.isoformat()),
        ("清理截止日", CLEAR_DEADLINE.isoformat()),
        ("SKU 数量", len(SKUS)),
        ("批次数量", N_BATCHES),
        ("品类数量", len(CATS)),
        ("仓库数量", len(WAREHOUSES)),
        ("清理路径数量", N_PATHS),
        ("清理路径", "、".join(p[1] for p in PATHS)),
        ("风险类型", "残损、临期、旧包装、滞销（判定口径见附件05）"),
        ("必须产出", "SKU×批次清理方案、八路径分配数量、回收金额、毛利损失、清理周期、残留风险、责任部门、时间节点、审批清单"),
    ]
    write_table(ws, 1, ["项目", "内容"], rows[1:], widths=[16, 90])
    # 第二张表：SKU 清理价格口径
    ws2 = wb.create_sheet("SKU清理价格口径")
    headers = ["SKU编码", "SKU名称", "品类", "采购成本(元)", "零售价(元)",
               "正常销售毛利底线参考价(元)", "跨仓调拨结算价(元)", "直播秒杀价(元)",
               "渠道分销价(元)", "阶梯降价档1(元)", "阶梯降价档2(元)", "阶梯降价档3(元)",
               "捆绑赠品折算价(元)", "员工内购价(元)", "供应商退换结算价(元)", "合规报废价(元)"]
    drows = []
    for s in SKUS:
        drows.append([s["sku_code"], s["name"], s["cat_name"], s["cost"], s["retail"],
                      s["floor_p"], s["xwh_price"], s["flash_price"], s["ch_price"],
                      s["lad1"], s["lad2"], s["lad3"], s["bundle_price"],
                      s["staff_price"], s["sup_rt_price"], s["scrap_price"]])
    fmts = {i: NUM2_FMT for i in range(4, 17)}
    write_table(ws2, 1, headers, drows, fmts=fmts,
                widths=[11, 34, 10] + [11] * 13,
                title="SKU 清理价格口径（各路径结算单价，元/件；阶梯降价按剩余效期分档取用）",
                notes=["注1：正常销售毛利底线参考价=采购成本÷(1-12%)，仅作正常销售参照，不约束清理路径定价。",
                       "注2：阶梯降价档1/档2/档3分别对应剩余效期>180天/>60天/≤60天的清仓降价单价。",
                       "注3：合规报废价恒为0元，仅计提报废审批与处置成本，不产生回收金额。"])
    wb.save(os.path.join(ATT, A01))


def build_attach02():
    """八路径规则：顺序、部门、周期、上限、适用条件、单价口径、瀑布分配规则。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "路径规则"
    headers = ["瀑布顺序", "路径编码", "路径名称", "责任部门", "清理周期(天)",
               "单批分配上限", "适用条件", "结算单价口径", "备注"]
    rows = []
    for i, (code, name, dept, cyc) in enumerate(PATHS, 1):
        cap_txt = {
            "XWH": "受SKU跨仓调拨缺口约束（附件04）",
            "FLASH": "单批≤库存数量×40%（向下取整），且受直播排期总池约束",
            "CH_DIST": "单批≤库存数量×60%（向下取整），且受SKU渠道分销额度约束",
            "LADDER": "单批≤库存数量×80%（向下取整），且受SKU自营清仓额度约束",
            "BUNDLE": "单批≤库存数量×25%（向下取整），且受SKU赠品额度约束",
            "STAFF": "单批≤库存数量×30%（向下取整），且受员工内购总池约束",
            "SUP_RT": "单批≤库存数量×品类可退比例（向下取整，附件04）",
            "SCRAP": "不设上限（兜底）",
        }[code]
        cond_txt = {
            "XWH": "可售状态=可售 且 剩余效期≥60天 且 非旧包装",
            "FLASH": "可售状态=可售 且 剩余效期≥45天 且 非旧包装",
            "CH_DIST": "可售状态=可售（旧包装批次可走渠道折扣消化）",
            "LADDER": "可售状态=可售 且 剩余效期≥30天",
            "BUNDLE": "可售状态=可售 且 剩余效期≥30天",
            "STAFF": "可售状态=可售 且 剩余效期≥14天",
            "SUP_RT": "入库天数≤180天 且 品类允许退换 且 非旧包装（残损批次同样适用）",
            "SCRAP": "无条件兜底",
        }[code]
        price_txt = {
            "XWH": "SKU跨仓调拨结算价（附件01）",
            "FLASH": "SKU直播秒杀价（附件01）",
            "CH_DIST": "SKU渠道分销价（附件01）",
            "LADDER": "按剩余效期取档：>180天用档1，>60天用档2，≤60天用档3（附件01）",
            "BUNDLE": "SKU捆绑赠品折算价（附件01）",
            "STAFF": "SKU员工内购价（附件01）",
            "SUP_RT": "SKU供应商退换结算价=采购成本×70%（ROUND_HALF_UP到分）（附件01）",
            "SCRAP": "0元",
        }[code]
        note = "残损批次（可售状态=残损）仅供应商退换与合规报废两路可用" if code in ("XWH", "FLASH", "CH_DIST", "LADDER", "BUNDLE", "STAFF") else ""
        rows.append([i, code, name, dept, cyc, cap_txt, cond_txt, price_txt, note])
    write_table(ws, 1, headers, rows, widths=[8, 9, 12, 22, 10, 40, 44, 40, 30],
                title="八类清理路径规则（分配按瀑布顺序依次取量）",
                notes=["注1：残损批次除供应商退换、合规报废外无可售路径。",
                       "注2：各路径单价一律以附件01对应SKU价格为准，不得自行调价。",
                       "注3：单批分配上限与池级容量均按件数向下取整后参与分配。"])
    ws2 = wb.create_sheet("瀑布分配规则")
    rules = [
        ("批次处理顺序", "按 风险类型优先级（残损>临期>旧包装>滞销）降序 → 批次库存成本金额（库存数量×采购成本）降序 → 批次号升序 依次处理。"),
        ("批次内分配顺序", "每批次按路径瀑布顺序 XWH→FLASH→CH_DIST→LADDER→BUNDLE→STAFF→SUP_RT→SCRAP 依次取量。"),
        ("单批取量", "该路径分配量=min(批次剩余未分配量, 单批分配上限, 池/缺口剩余额度)；额度为0或不适用则跳过。"),
        ("池级约束", "FLASH受直播排期总池、STAFF受员工内购总池、CH_DIST/LADDER/BUNDLE受SKU级额度、XWH受SKU级调拨缺口、SUP_RT受品类可退比例约束（均见附件04）。"),
        ("兜底", "SCRAP合规报废无条件兜底，确保每批次分配量合计=库存数量。"),
        ("金额口径", "回收金额=Σ(各路径分配量×对应路径单价)；库存成本金额=库存数量×采购成本；毛利损失=零售价×库存数量−回收金额（相对正常零售毛利口径的损失）。"),
        ("周期口径", "批次清理周期=该批次已用路径中最长清理周期（各路径并行推进，取最大值）；计划完成日=盘点基准日+清理周期。"),
        ("残留风险口径", "高=分配中含跨仓调拨；中=含供应商退换或剩余效期≤60天；低=其余。"),
        ("责任部门口径", "批次责任部门=其已用路径责任部门去重并按瀑布顺序排列，多个部门以“/”连接。"),
        ("舍入口径", "全部金额计算使用Decimal并按ROUND_HALF_UP保留2位小数；单价与容量均已在附件给定，不再二次舍入。"),
    ]
    write_table(ws2, 1, ["规则项", "口径说明"], rules, widths=[18, 110])
    wb.save(os.path.join(ATT, A02))


def build_attach03():
    """批次库存台账：76 批次原始属性（不含风险分类结论）。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "批次库存台账"
    headers = ["序号", "批次号", "SKU编码", "SKU名称", "品类", "仓库",
               "库存数量", "采购成本(元)", "零售价(元)", "生产日期", "入库日期",
               "到期日期", "剩余效期天数", "库龄天数", "近90天销量", "预测销量",
               "可售状态", "旧包装标记", "备注"]
    rows = []
    for b in BATCHES:
        rows.append([b["seq"], b["batch_no"], b["sku_code"], b["sku_name"],
                     b["cat_name"], b["wh"], b["qty"], b["unit_cost"], b["retail"],
                     b["prod_date"].isoformat(), b["in_date"].isoformat(),
                     b["expiry_date"].isoformat(), b["remain_days"], b["shelf_age"],
                     b["near90_sales"], b["forecast_sales"], b["sellable"],
                     "是" if b["old_pack"] else "否", b["note"]])
    fmts = {7: INT_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 13: INT_FMT, 14: INT_FMT,
            15: INT_FMT, 16: INT_FMT}
    # 日期列用文本 ISO 格式（台账输入），数值列设格式
    for c in (10, 11, 12):
        fmts[c] = DATE_FMT
    write_table(ws, 1, headers, rows, fmts=fmts,
                widths=[6, 14, 10, 32, 10, 8, 9, 11, 11, 11, 11, 11, 10, 9, 10, 10, 9, 9, 30],
                title="批次库存台账（2026-11-20 盘点基准日；剩余效期=到期日-基准日，库龄=基准日-入库日）",
                notes=["注：可售状态=残损表示整批质检判定不可售；旧包装标记=是表示外包装版本滞后于现行包装。",
                       "注：风险类型不在本台账给出，由附件05判定口径对批次属性归集得出。"])
    wb.save(os.path.join(ATT, A03))


def build_attach04():
    """渠道资源与容量台账：直播排期、员工内购、SKU级额度分摊、品类退换规则。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "渠道资源总览"
    rows = [
        ("资源项", "明细", "可用容量(件)", "约束口径"),
        ("直播排期", "；".join(f"{s[0]}({s[1]}){s[2]}·{s[3]}件" for s in LIVE_SESSIONS), FLASH_CAP,
         "直播秒杀总池，10场年货节前清仓专场合计秒杀名额"),
        ("员工内购", f"{STAFF_HEADCOUNT}名在职员工×人均清仓额度{STAFF_PER_CAPITA}件", STAFF_CAP,
         "员工内购总池"),
        ("会员私域清仓券", "会员私域券可消化件数", PRIV_A, "自营清仓（阶梯降价）承接额度之一"),
        ("门店清仓位", "线下门店清仓陈列位可消化件数", STORE_A, "自营清仓（阶梯降价）承接额度之二"),
        ("自营清仓合计", "会员私域+门店清仓位", LADDER_TOTAL_CAP, "阶梯降价SKU级额度合计上限"),
        ("渠道分销总额度", "线下折扣渠道+特卖渠道月度可消化", CH_TOTAL_CAP, "渠道分销SKU级额度合计上限"),
        ("捆绑赠品资源", "赠品池+主品搭赠位", BUNDLE_TOTAL_CAP, "捆绑赠品SKU级额度合计上限"),
        ("跨仓调拨", "按SKU目标仓预测缺口（见SKU容量分摊表）", XWH_TOTAL_GAP, "跨仓调拨SKU级缺口合计上限"),
    ]
    write_table(ws, 1, ["资源项", "明细", "可用容量(件)", "约束口径"], rows,
                fmts={3: INT_FMT}, widths=[16, 80, 14, 40],
                title="渠道资源与容量总览（2026-12 年货节前清理窗口）")
    ws2 = wb.create_sheet("SKU容量分摊")
    headers = ["SKU编码", "SKU名称", "跨仓调拨缺口(件)", "渠道分销额度(件)",
               "自营清仓额度(件)", "赠品搭赠额度(件)"]
    drows = [[s["sku_code"], s["name"], SKU_XWH_GAP[s["sku_code"]],
              SKU_CH_CAP[s["sku_code"]], SKU_LAD_CAP[s["sku_code"]],
              SKU_GIFT_CAP[s["sku_code"]]] for s in SKUS]
    write_table(ws2, 1, headers, drows, fmts={i: INT_FMT for i in range(3, 7)},
                widths=[11, 34, 16, 16, 16, 16],
                title="SKU 级渠道容量分摊（各路径 SKU 级额度，件）",
                notes=["注：自营清仓额度=阶梯降价路径SKU级承接上限；渠道分销/赠品/调拨额度同理。",
                       "注：各列合计分别等于渠道资源总览中对应总池（最大余数法分摊，行合计闭合）。"])
    ws3 = wb.create_sheet("品类退换规则")
    rows3 = [[c[1], CAT_RETURN_RATIO[c[0]],
              "允许供应商退换" if CAT_RETURN_RATIO[c[0]] > 0 else "不允许退换（耐用品）"]
             for c in CATS]
    write_table(ws3, 1, ["品类", "可退比例", "说明"], rows3,
                fmts={2: "0.00"}, widths=[16, 10, 30],
                title="品类供应商退换规则（退换量上限=批次数量×可退比例，向下取整）",
                notes=["注：可退比例=0 的品类批次不得走供应商退换路径。"])
    wb.save(os.path.join(ATT, A04))


def build_attach05():
    """风险判定与核算口径规范。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "风险判定口径"
    rows = [
        ("判定项", "阈值/条件", "判定结果", "优先级说明"),
        ("可售状态=残损", "批次可售状态字段=残损", "残损", "最高优先：残损批次不再判定其余三类"),
        ("临期", "剩余效期天数≤90天", "临期", "次优先：残损批次不判临期"),
        ("旧包装", "旧包装标记=是", "旧包装", "再次：临期批次不判旧包装"),
        ("滞销", "库存数量 > 近90天销量×2", "滞销", "最低优先：以上三类不满足时判定"),
        ("无风险", "以上均不满足", "不进入清理池", "可售且非临期非旧包装且动销正常的批次不纳入本次清理"),
    ]
    write_table(ws, 1, ["判定项", "阈值/条件", "判定结果", "优先级说明"], rows,
                widths=[14, 30, 14, 40],
                title="批次风险类型判定口径（按优先级自上而下判定，命中即止）",
                notes=["注：剩余效期天数=到期日-盘点基准日；库龄天数=基准日-入库日；恰=90天按临期判定（≤含边界）。"])
    ws2 = wb.create_sheet("核算口径")
    rows2 = [
        ("回收金额", "Σ(各清理路径分配量×对应路径结算单价)，合计口径保留2位小数ROUND_HALF_UP"),
        ("库存成本金额", "库存数量×采购成本"),
        ("毛利损失", "零售价×库存数量−回收金额（相对正常零售口径未实现毛利的损失额）"),
        ("清理周期", "批次已用路径中最长清理周期（天），并行推进取最大"),
        ("计划完成日", "盘点基准日2026-11-20+清理周期"),
        ("残留风险", "高=含跨仓调拨；中=含供应商退换或剩余效期≤60天；低=其余"),
        ("责任部门", "批次已用路径责任部门去重，按瀑布顺序排列，/连接"),
        ("清理路径", "批次已用路径名称按瀑布顺序以+连接"),
        ("分配合计校验", "每批次八路径分配量合计必须=库存数量，差额为0"),
        ("退换窗口", "入库天数≤180天可申请供应商退换，恰=180天可退，181天不可退"),
        ("舍入", "金额一律Decimal+ROUND_HALF_UP保留2位；单价/容量已在附件给定"),
    ]
    write_table(ws2, 1, ["指标/规则", "口径说明"], rows2, widths=[16, 100])
    ws3 = wb.create_sheet("边界判例提示")
    rows3 = [
        ("剩余效期恰=90天", "按临期判定（≤90含边界）"),
        ("剩余效期恰=91天", "不判临期，按旧包装/滞销继续判定"),
        ("入库恰=180天", "在供应商退换窗口内，可退换"),
        ("入库=181天", "超出退换窗口，不可退换，残损批次只能合规报废"),
        ("近90天销量=0", "库存数量>0即满足滞销判据（数量>0×2）"),
        ("供应商退换单价", "采购成本×70%按ROUND_HALF_UP到分，存在0.005舍入边界判例"),
    ]
    write_table(ws3, 1, ["边界情形", "判定说明"], rows3, widths=[24, 80])
    wb.save(os.path.join(ATT, A05))


ATTACHMENTS = [A01, A02, A03, A04, A05]

# ============================================================
# 九、交付物：库存清理方案底稿（真实公式 + OOXML 缓存）
# ============================================================
DELIV = "棉朵BloomBaby_年货节前库存清理方案底稿.xlsx"
D_NAME = "SKU批次清理方案明细"
S_PATH = "清理路径分配汇总"
S_SKU = "SKU维度清理汇总"
S_RISK = "风险类型与仓库分析"
S_TIME = "时间节点与责任部门"
S_APPR = "审批清单"
S_CHK = "勾稽校验"
S_OVW = "清理方案结论总览"

# 明细列位（1-based），列字母由 get_column_letter 推导
DC = {
    "seq": 1, "batch_no": 2, "sku": 3, "name": 4, "cat": 5, "wh": 6,
    "qty": 7, "cost": 8, "retail": 9, "pd": 10, "idate": 11, "edate": 12,
    "remain": 13, "age": 14, "n90": 15, "fc": 16, "sellable": 17, "oldp": 18,
    "risk": 19,
    "a_xwh": 20, "a_flash": 21, "a_ch": 22, "a_lad": 23, "a_bun": 24,
    "a_staff": 25, "a_sup": 26, "a_scrap": 27, "asum": 28,
    "p_xwh": 29, "p_flash": 30, "p_ch": 31, "p_lad": 32, "p_bun": 33,
    "p_staff": 34, "p_sup": 35, "p_scrap": 36,
    "recov": 37, "loss": 38, "costamt": 39, "cycle": 40, "fdate": 41,
    "rrisk": 42, "dept": 43, "paths": 44,
}
ALLOC_KEYS = ["a_xwh", "a_flash", "a_ch", "a_lad", "a_bun", "a_staff", "a_sup", "a_scrap"]
PRICE_KEYS = ["p_xwh", "p_flash", "p_ch", "p_lad", "p_bun", "p_staff", "p_sup", "p_scrap"]
PATH_PRICE_ATTR = {"XWH": "xwh_price", "FLASH": "flash_price", "CH_DIST": "ch_price",
                   "LADDER": None, "BUNDLE": "bundle_price", "STAFF": "staff_price",
                   "SUP_RT": "sup_rt_price", "SCRAP": "scrap_price"}
L = {k: get_column_letter(v) for k, v in DC.items()}
# 批次行号映射：seq -> 明细表行号（写表后回填）
DETAIL_ROW = {}


def detail_formula(b, r):
    """返回该批次行的公式单元格 dict {col_key: (formula, cache)}。"""
    f = {}
    GL, ML, OL = L["qty"], L["remain"], L["n90"]      # G / M / O
    QL, RL = L["sellable"], L["oldp"]                  # Q / R
    f["risk"] = (f'=IF({QL}{r}="残损","残损",IF({ML}{r}<=90,"临期",'
                 f'IF({RL}{r}=TRUE,"旧包装",IF({GL}{r}>{OL}{r}*2,"滞销","—"))))',
                 b["risk"])
    asum_rng = f"{L['a_xwh']}{r}:{L['a_scrap']}{r}"
    f["asum"] = (f"=SUM({asum_rng})", b["qty"])
    alloc_rng = f"{L['a_xwh']}{r}:{L['a_scrap']}{r}"
    price_rng = f"{L['p_xwh']}{r}:{L['p_scrap']}{r}"
    f["recov"] = (f"=SUMPRODUCT({alloc_rng},{price_rng})", b["money"]["recover"])
    f["loss"] = (f"=ROUND({L['retail']}{r}*{L['qty']}{r}-{L['recov']}{r},2)",
                 b["money"]["loss"])
    f["costamt"] = (f"=ROUND({L['qty']}{r}*{L['cost']}{r},2)", b["money"]["cost_amt"])
    cyc_terms = []
    for i, p in enumerate(PATH_ORDER):
        ac = L[ALLOC_KEYS[i]]
        cyc_terms.append(f"IF({ac}{r}>0,{PATH_BY_CODE[p][3]},0)")
    f["cycle"] = (f"=MAX({','.join(cyc_terms)})", b["money"]["cycle"])
    f["fdate"] = (f"=DATE(2026,11,20)+{L['cycle']}{r}",
                  excel_serial(b["clear_date"]))
    f["rrisk"] = (f'=IF({L["a_xwh"]}{r}>0,"高",'
                  f'IF(OR({L["a_sup"]}{r}>0,{L["remain"]}{r}<=60),"中","低"))',
                  b["money"]["risk_level"])
    return f


def build_detail_sheet(wb):
    ws = wb.create_sheet(D_NAME)
    headers = ["序号", "批次号", "SKU编码", "SKU名称", "品类", "仓库",
               "库存数量", "单位成本(元)", "零售价(元)", "生产日期", "入库日期",
               "到期日期", "剩余效期天数", "库龄天数", "近90天销量", "预测销量",
               "可售状态", "旧包装", "风险类型",
               "跨仓调拨量", "直播秒杀量", "渠道分销量", "阶梯降价量", "捆绑赠品量",
               "员工内购量", "供应商退换量", "合规报废量", "分配合计",
               "调拨单价", "秒杀单价", "渠道单价", "阶梯单价", "赠品单价",
               "内购单价", "退换单价", "报废单价",
               "回收金额(元)", "毛利损失(元)", "库存成本金额(元)", "清理周期(天)",
               "计划完成日", "残留风险", "责任部门", "清理路径"]
    rows = []
    for b in BATCHES:
        sku = SKU_BY_CODE[b["sku_code"]]
        ff = detail_formula(b, 0)  # row 占位，写表后按实际行重建
        row = [b["seq"], b["batch_no"], b["sku_code"], b["sku_name"], b["cat_name"],
               b["wh"], b["qty"], b["unit_cost"], b["retail"],
               b["prod_date"], b["in_date"], b["expiry_date"],
               b["remain_days"], b["shelf_age"], b["near90_sales"],
               b["forecast_sales"], b["sellable"], b["old_pack"], None]
        for k in ALLOC_KEYS:
            row.append(b["alloc"][PATH_ORDER[ALLOC_KEYS.index(k)]])
        row.append(None)  # asum 公式占位
        for k, p in zip(PRICE_KEYS, PATH_ORDER):
            row.append(b["prices"][p])
        row += [None, None, None, None, None, None, b["dept_text"], b["path_text"]]
        rows.append(row)
    # 先写字面量行（公式列先放 None），拿到行号后第二遍回填公式
    fmts = {DC["qty"]: INT_FMT, DC["cost"]: NUM2_FMT, DC["retail"]: NUM2_FMT,
            DC["pd"]: DATE_FMT, DC["idate"]: DATE_FMT, DC["edate"]: DATE_FMT,
            DC["remain"]: INT_FMT, DC["age"]: INT_FMT, DC["n90"]: INT_FMT,
            DC["fc"]: INT_FMT, DC["cycle"]: INT_FMT, DC["fdate"]: DATE_FMT}
    for k in ALLOC_KEYS:
        fmts[DC[k]] = INT_FMT
    for k in PRICE_KEYS:
        fmts[DC[k]] = NUM2_FMT
    fmts[DC["recov"]] = NUM2_FMT
    fmts[DC["loss"]] = NUM2_FMT
    fmts[DC["costamt"]] = NUM2_FMT
    widths = [6, 13, 9, 30, 9, 7, 9, 10, 10, 11, 11, 11, 9, 8, 10, 9, 8, 8, 8] \
        + [10] * 9 + [10] * 8 + [11, 11, 12, 9, 11, 9, 9, 10, 9, 22, 26]
    hdr, first, last = write_table(ws, 1, headers, rows, fmts=fmts, widths=widths,
                                   title="SKU×批次库存清理方案明细（八路径瀑布分配结果）",
                                   notes=["注：风险类型、分配合计、回收金额、毛利损失、清理周期、计划完成日、残留风险为公式实时计算。",
                                          "注：分配合计=八路径分配量之和，必须等于库存数量。"])
    # 回填公式（按实际行号）
    for i, b in enumerate(BATCHES):
        r = first + i
        DETAIL_ROW[b["batch_no"]] = r
        ff = detail_formula(b, r)
        for key, (formula, cache) in ff.items():
            put(ws, r, DC[key], (formula, cache), fmt=fmts.get(DC[key]))
    return hdr, first, last


def build_path_sheet(wb, d_first, d_last):
    """清理路径分配汇总：8 路径 × 数量/成本/回收/损失/占比，全部公式。"""
    ws = wb.create_sheet(S_PATH)
    D = f"'{D_NAME}'"
    headers = ["路径编码", "路径名称", "责任部门", "清理周期(天)", "涉及批次数",
               "分配数量", "库存成本金额(元)", "回收金额(元)", "毛利损失(元)",
               "数量占比", "回收金额占比"]
    rows = []
    total_qty_expr = f"SUM({D}!{L['qty']}{d_first}:{L['qty']}{d_last})"
    total_rec_expr = f"SUM({D}!{L['recov']}{d_first}:{L['recov']}{d_last})"
    for i, p in enumerate(PATH_ORDER):
        code, name, dept, cyc = PATH_BY_CODE[p]
        acol = L[ALLOC_KEYS[i]]
        pcol = L[PRICE_KEYS[i]]
        rng = f"{D}!{acol}{d_first}:{acol}{d_last}"
        prng = f"{D}!{pcol}{d_first}:{pcol}{d_last}"
        qty_expr = f"SUM({rng})"
        qty_f = f"={qty_expr}"
        nb_f = f'=COUNTIF({rng},">0")'
        cost_f = f"=SUMPRODUCT({rng},{D}!{L['cost']}{d_first}:{L['cost']}{d_last})"
        rec_f = f"=SUMPRODUCT({rng},{prng})"
        loss_f = (f"=SUMPRODUCT({rng},{D}!{L['retail']}{d_first}:{L['retail']}{d_last})"
                  f"-SUMPRODUCT({rng},{prng})")
        qty_sh_f = f"={qty_expr}/MAX({total_qty_expr},1)"
        rec_sh_f = f"=SUMPRODUCT({rng},{prng})/MAX({total_rec_expr},1)"
        rows.append([code, name, dept, cyc,
                     (nb_f, path_agg[p]["nb"]), (qty_f, path_agg[p]["qty"]),
                     (cost_f, path_agg[p]["cost"]), (rec_f, path_agg[p]["recover"]),
                     (loss_f, path_agg[p]["loss"]),
                     (qty_sh_f, pct6_ratio(path_agg[p]["qty"], TOTAL_QTY)),
                     (rec_sh_f, pct6_ratio(path_agg[p]["recover"], TOTAL_RECOVER))])
    fmts = {4: INT_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT,
            10: RATIO6_FMT, 11: RATIO6_FMT}
    hdr, first, last = write_table(ws, 1, headers, rows, fmts=fmts,
                                   widths=[9, 12, 22, 10, 10, 10, 14, 14, 14, 10, 12],
                                   title="八类清理路径分配汇总（数量/金额均由明细层公式汇总）",
                                   notes=["注：库存成本金额=Σ(路径分配量×单位采购成本)；毛利损失=Σ(分配量×零售价)−回收金额。",
                                          "注：数量占比=路径分配数量÷清理总数量；回收金额占比=路径回收金额÷回收总额。",
                                          "注：涉及批次数为按路径计的批次覆盖数（一批次可走多路径，合计数可大于批次总数）。"])
    # 合计行
    tr = last + 1
    put(ws, tr, 1, "合计", bold=True)
    put(ws, tr, 2, "", bold=True)
    put(ws, tr, 3, "", bold=True)
    put(ws, tr, 4, "", bold=True)
    put(ws, tr, 5, (f"=SUM(E{first}:E{last})", sum(path_agg[p]["nb"] for p in PATH_ORDER)),
        fmt=INT_FMT, bold=True)
    put(ws, tr, 6, (f"=SUM(F{first}:F{last})", TOTAL_QTY), fmt=INT_FMT, bold=True)
    put(ws, tr, 7, (f"=SUM(G{first}:G{last})", TOTAL_COST), fmt=NUM2_FMT, bold=True)
    put(ws, tr, 8, (f"=SUM(H{first}:H{last})", TOTAL_RECOVER), fmt=NUM2_FMT, bold=True)
    put(ws, tr, 9, (f"=SUM(I{first}:I{last})", TOTAL_LOSS), fmt=NUM2_FMT, bold=True)
    put(ws, tr, 10, (f"=SUM(J{first}:J{last})", 1.0), fmt=RATIO6_FMT, bold=True)
    put(ws, tr, 11, (f"=SUM(K{first}:K{last})", 1.0), fmt=RATIO6_FMT, bold=True)
    return dict(total_row=tr, first=first, last=last,
                cols=dict(nb=5, qty=6, cost=7, rec=8, loss=9))


def build_sku_sheet(wb):
    """SKU 维度清理汇总：42 SKU，按明细中连续行段 SUM/MAX/COUNTIF。"""
    ws = wb.create_sheet(S_SKU)
    D = f"'{D_NAME}'"
    headers = ["SKU编码", "SKU名称", "品类", "批次数", "库存数量",
               "库存成本金额(元)", "回收金额(元)", "毛利损失(元)",
               "清理周期(天)", "计划完成日", "高残留风险批次数"]
    # 每个 SKU 在明细中的连续行段（BATCHES 已按 sku_code 排序）
    sku_rows = {}
    for b in BATCHES:
        sku_rows.setdefault(b["sku_code"], []).append(DETAIL_ROW[b["batch_no"]])
    rows = []
    for s in SKUS:
        code = s["sku_code"]
        rr = sku_rows[code]
        r1, r2 = min(rr), max(rr)
        a = sku_agg[code]
        rng_b = f"{D}!{L['batch_no']}{r1}:{L['batch_no']}{r2}"
        rng_g = f"{D}!{L['qty']}{r1}:{L['qty']}{r2}"
        rng_am = f"{D}!{L['costamt']}{r1}:{L['costamt']}{r2}"
        rng_ak = f"{D}!{L['recov']}{r1}:{L['recov']}{r2}"
        rng_al = f"{D}!{L['loss']}{r1}:{L['loss']}{r2}"
        rng_an = f"{D}!{L['cycle']}{r1}:{L['cycle']}{r2}"
        rng_ao = f"{D}!{L['fdate']}{r1}:{L['fdate']}{r2}"
        rng_ap = f"{D}!{L['rrisk']}{r1}:{L['rrisk']}{r2}"
        rows.append([code, s["name"], s["cat_name"],
                     (f"=COUNTA({rng_b})", a["nb"]),
                     (f"=SUM({rng_g})", a["qty"]),
                     (f"=SUM({rng_am})", a["cost"]),
                     (f"=SUM({rng_ak})", a["recover"]),
                     (f"=SUM({rng_al})", a["loss"]),
                     (f"=MAX({rng_an})", a["cycle"]),
                     (f"=MAX({rng_ao})", excel_serial(ASOF + timedelta(days=a["cycle"]))),
                     (f'=COUNTIF({rng_ap},"高")', a["hi_risk"])])
    fmts = {4: INT_FMT, 5: INT_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT,
            9: INT_FMT, 10: DATE_FMT, 11: INT_FMT}
    hdr, first, last = write_table(ws, 1, headers, rows, fmts=fmts,
                                   widths=[10, 34, 10, 8, 10, 14, 14, 14, 10, 12, 14],
                                   title="SKU 维度清理汇总（42 个 SKU，行段与明细层一一对应）",
                                   notes=["注：清理周期取该 SKU 各批次最长周期；计划完成日取最晚完成日。"])
    tr = last + 1
    put(ws, tr, 1, "合计", bold=True)
    put(ws, tr, 2, "", bold=True)
    put(ws, tr, 3, "", bold=True)
    put(ws, tr, 4, (f"=SUM(D{first}:D{last})", N_BATCHES), fmt=INT_FMT, bold=True)
    put(ws, tr, 5, (f"=SUM(E{first}:E{last})", TOTAL_QTY), fmt=INT_FMT, bold=True)
    put(ws, tr, 6, (f"=SUM(F{first}:F{last})", TOTAL_COST), fmt=NUM2_FMT, bold=True)
    put(ws, tr, 7, (f"=SUM(G{first}:G{last})", TOTAL_RECOVER), fmt=NUM2_FMT, bold=True)
    put(ws, tr, 8, (f"=SUM(H{first}:H{last})", TOTAL_LOSS), fmt=NUM2_FMT, bold=True)
    put(ws, tr, 9, (f"=MAX(I{first}:I{last})", max(sku_agg[s["sku_code"]]["cycle"] for s in SKUS)),
        fmt=INT_FMT, bold=True)
    put(ws, tr, 10, (f"=MAX(J{first}:J{last})",
                     excel_serial(max(b["clear_date"] for b in BATCHES))), fmt=DATE_FMT, bold=True)
    put(ws, tr, 11, (f'=COUNTIF(K{first}:K{last},">0")',
                     sum(1 for s in SKUS if sku_agg[s["sku_code"]]["hi_risk"] > 0)),
        fmt=INT_FMT, bold=True)
    return dict(total_row=tr, first=first, last=last,
                cols=dict(nb=4, qty=5, cost=6, rec=7, loss=8))


def build_risk_wh_sheet(wb, d_first, d_last):
    """风险类型与仓库维度分析：两张汇总表 + 合计行，公式 SUMIF/COUNTIF。"""
    ws = wb.create_sheet(S_RISK)
    D = f"'{D_NAME}'"
    dr = f"{D}!{L['risk']}{d_first}:{L['risk']}{d_last}"
    dw = f"{D}!{L['wh']}{d_first}:{L['wh']}{d_last}"
    g = f"{D}!{L['qty']}{d_first}:{L['qty']}{d_last}"
    am = f"{D}!{L['costamt']}{d_first}:{L['costamt']}{d_last}"
    ak = f"{D}!{L['recov']}{d_first}:{L['recov']}{d_last}"
    al = f"{D}!{L['loss']}{d_first}:{L['loss']}{d_last}"

    # 风险类型表（手写合计，避免行号错位）
    hdr1, f1, l1 = 1, None, None
    ws.cell(row=1, column=1, value="风险类型维度汇总").font = TITLE_FONT
    hrow = 3
    for c, h in enumerate(["风险类型", "批次数", "总数量", "库存成本金额(元)",
                           "回收金额(元)", "毛利损失(元)"], 1):
        put(ws, hrow, c, h, bold=True, fill=HDR_FILL)
    risk_first = hrow + 1
    for i, r in enumerate(("残损", "临期", "旧包装", "滞销")):
        rr = risk_first + i
        a = risk_agg[r]
        put(ws, rr, 1, r)
        put(ws, rr, 2, (f'=COUNTIF({dr},"{r}")', a["nb"]), fmt=INT_FMT)
        put(ws, rr, 3, (f'=SUMIF({dr},"{r}",{g})', a["qty"]), fmt=INT_FMT)
        put(ws, rr, 4, (f'=SUMIF({dr},"{r}",{am})', a["cost"]), fmt=NUM2_FMT)
        put(ws, rr, 5, (f'=SUMIF({dr},"{r}",{ak})', a["recover"]), fmt=NUM2_FMT)
        put(ws, rr, 6, (f'=SUMIF({dr},"{r}",{al})', a["loss"]), fmt=NUM2_FMT)
    risk_last = risk_first + 3
    rt = risk_last + 1
    put(ws, rt, 1, "合计", bold=True)
    put(ws, rt, 2, (f"=SUM(B{risk_first}:B{risk_last})", N_BATCHES), fmt=INT_FMT, bold=True)
    put(ws, rt, 3, (f"=SUM(C{risk_first}:C{risk_last})", TOTAL_QTY), fmt=INT_FMT, bold=True)
    put(ws, rt, 4, (f"=SUM(D{risk_first}:D{risk_last})", TOTAL_COST), fmt=NUM2_FMT, bold=True)
    put(ws, rt, 5, (f"=SUM(E{risk_first}:E{risk_last})", TOTAL_RECOVER), fmt=NUM2_FMT, bold=True)
    put(ws, rt, 6, (f"=SUM(F{risk_first}:F{risk_last})", TOTAL_LOSS), fmt=NUM2_FMT, bold=True)

    # 仓库表
    wtitle_row = rt + 2
    ws.cell(row=wtitle_row, column=1, value="仓库维度汇总").font = TITLE_FONT
    whrow = wtitle_row + 2
    for c, h in enumerate(["仓库", "仓库名称", "批次数", "总数量",
                           "库存成本金额(元)", "回收金额(元)", "毛利损失(元)"], 1):
        put(ws, whrow, c, h, bold=True, fill=HDR_FILL)
    wh_first = whrow + 1
    for i, w in enumerate(WAREHOUSES):
        rr = wh_first + i
        a = wh_agg[w[0]]
        put(ws, rr, 1, w[0])
        put(ws, rr, 2, w[1])
        put(ws, rr, 3, (f'=COUNTIF({dw},"{w[0]}")', a["nb"]), fmt=INT_FMT)
        put(ws, rr, 4, (f'=SUMIF({dw},"{w[0]}",{g})', a["qty"]), fmt=INT_FMT)
        put(ws, rr, 5, (f'=SUMIF({dw},"{w[0]}",{am})', a["cost"]), fmt=NUM2_FMT)
        put(ws, rr, 6, (f'=SUMIF({dw},"{w[0]}",{ak})', a["recover"]), fmt=NUM2_FMT)
        put(ws, rr, 7, (f'=SUMIF({dw},"{w[0]}",{al})', a["loss"]), fmt=NUM2_FMT)
    wh_last = wh_first + 3
    wt = wh_last + 1
    put(ws, wt, 1, "合计", bold=True)
    put(ws, wt, 2, "", bold=True)
    put(ws, wt, 3, (f"=SUM(C{wh_first}:C{wh_last})", N_BATCHES), fmt=INT_FMT, bold=True)
    put(ws, wt, 4, (f"=SUM(D{wh_first}:D{wh_last})", TOTAL_QTY), fmt=INT_FMT, bold=True)
    put(ws, wt, 5, (f"=SUM(E{wh_first}:E{wh_last})", TOTAL_COST), fmt=NUM2_FMT, bold=True)
    put(ws, wt, 6, (f"=SUM(F{wh_first}:F{wh_last})", TOTAL_RECOVER), fmt=NUM2_FMT, bold=True)
    put(ws, wt, 7, (f"=SUM(G{wh_first}:G{wh_last})", TOTAL_LOSS), fmt=NUM2_FMT, bold=True)
    autowidth(ws, [12, 10, 10, 10, 16, 16, 16])
    ws.column_dimensions["B"].width = 14
    return dict(risk_total_row=rt, wh_total_row=wt,
                risk_first=risk_first, risk_last=risk_last,
                wh_first=wh_first, wh_last=wh_last)


def build_time_sheet(wb, d_first, d_last):
    """时间节点与责任部门：路径节点表 + 完成日分布 + 部门负载。"""
    ws = wb.create_sheet(S_TIME)
    D = f"'{D_NAME}'"
    # 表1：路径时间节点
    ws.cell(row=1, column=1, value="清理路径时间节点").font = TITLE_FONT
    hrow = 3
    for c, h in enumerate(["路径", "责任部门", "清理周期(天)", "计划启动日",
                           "计划完成日", "审批级别"], 1):
        put(ws, hrow, c, h, bold=True, fill=HDR_FILL)
    appr_level = APPROVAL_LEVEL
    for i, p in enumerate(PATH_ORDER):
        code, name, dept, cyc = PATH_BY_CODE[p]
        rr = hrow + 1 + i
        put(ws, rr, 1, name)
        put(ws, rr, 2, dept)
        put(ws, rr, 3, cyc, fmt=INT_FMT)
        put(ws, rr, 4, ("=DATE(2026,11,20)", excel_serial(ASOF)), fmt=DATE_FMT)
        put(ws, rr, 5, (f"=DATE(2026,11,20)+{cyc}",
                        excel_serial(ASOF + timedelta(days=cyc))), fmt=DATE_FMT)
        put(ws, rr, 6, appr_level[code])
    t1_last = hrow + N_PATHS

    # 表2：批次完成日分布
    t2 = t1_last + 2
    ws.cell(row=t2, column=1, value="批次计划完成日分布").font = TITLE_FONT
    h2 = t2 + 2
    for c, h in enumerate(["指标", "数值", "口径"], 1):
        put(ws, h2, c, h, bold=True, fill=HDR_FILL)
    ao = f"{D}!{L['fdate']}{d_first}:{L['fdate']}{d_last}"
    dist_rows = [
        ("最早计划完成日", (f"=MIN({ao})", excel_serial(min(b["clear_date"] for b in BATCHES))),
         "全部批次最早可完成日"),
        ("最晚计划完成日", (f"=MAX({ao})", excel_serial(max(b["clear_date"] for b in BATCHES))),
         "全部批次最晚可完成日"),
        ("平均清理周期(天)", None, "各批次清理周期算术平均"),
        ("清理截止日", (f"=DATE(2026,12,18)", excel_serial(CLEAR_DEADLINE)),
         "年货节前清理硬性截止日2026-12-18"),
        ("是否全部按期", None, "最晚完成日≤清理截止日判定"),
    ]
    avg_cycle = sum(b["money"]["cycle"] for b in BATCHES) / N_BATCHES
    dist_rows[2] = ("平均清理周期(天)", (f"=AVERAGE({D}!{L['cycle']}{d_first}:{L['cycle']}{d_last})",
                                        round(avg_cycle, 6)), "各批次清理周期算术平均")
    ontime = max(b["clear_date"] for b in BATCHES) <= CLEAR_DEADLINE
    dist_rows[4] = ("是否全部按期", (f'=IF(MAX({ao})<=DATE(2026,12,18),"是","否")',
                                     "是" if ontime else "否"), "最晚完成日≤清理截止日")
    for i, (name, val, note) in enumerate(dist_rows):
        rr = h2 + 1 + i
        put(ws, rr, 1, name)
        if isinstance(val, tuple):
            is_date = ("日期" in name) or ("完成日" in name) or ("截止日" in name)
            put(ws, rr, 2, val,
                fmt=DATE_FMT if is_date else (RATIO6_FMT if "周期" in name else None))
        else:
            put(ws, rr, 2, val)
        put(ws, rr, 3, note)
    t2_last = h2 + len(dist_rows)

    # 表3：部门负载（按部门前缀聚合其负责路径）
    t3 = t2_last + 2
    ws.cell(row=t3, column=1, value="责任部门负载").font = TITLE_FONT
    h3 = t3 + 2
    for c, h in enumerate(["责任部门", "负责路径", "涉及批次数(按路径计)",
                           "分配数量", "库存成本金额(元)", "回收金额(元)"], 1):
        put(ws, h3, c, h, bold=True, fill=HDR_FILL)
    dept_paths = {}
    for code, name, dept, cyc in PATHS:
        dept_paths.setdefault(dept.split("-")[0], []).append(code)
    # 部门级聚合缓存值
    dept_agg = {}
    for prefix, codes in dept_paths.items():
        qty = sum(path_agg[c]["qty"] for c in codes)
        cost = q2(sum(path_agg[c]["cost"] for c in codes))
        rec = q2(sum(path_agg[c]["recover"] for c in codes))
        nb = sum(path_agg[c]["nb"] for c in codes)
        dept_agg[prefix] = dict(qty=qty, cost=cost, recover=rec, nb=nb)
    for i, (prefix, codes) in enumerate(dept_paths.items()):
        rr = h3 + 1 + i
        pnames = "、".join(PATH_BY_CODE[c][1] for c in codes)
        put(ws, rr, 1, prefix)
        put(ws, rr, 2, pnames)
        # 公式：各路径分配列求和 / SUMPRODUCT
        nb_terms = [f'COUNTIF({D}!{L[ALLOC_KEYS[PATH_ORDER.index(c)]]}{d_first}:'
                    f'{L[ALLOC_KEYS[PATH_ORDER.index(c)]]}{d_last},">0")' for c in codes]
        qty_terms = [f"SUM({D}!{L[ALLOC_KEYS[PATH_ORDER.index(c)]]}{d_first}:"
                     f"{L[ALLOC_KEYS[PATH_ORDER.index(c)]]}{d_last})" for c in codes]
        cost_terms = [f"SUMPRODUCT({D}!{L[ALLOC_KEYS[PATH_ORDER.index(c)]]}{d_first}:"
                      f"{L[ALLOC_KEYS[PATH_ORDER.index(c)]]}{d_last},"
                      f"{D}!{L['cost']}{d_first}:{L['cost']}{d_last})" for c in codes]
        rec_terms = [f"SUMPRODUCT({D}!{L[ALLOC_KEYS[PATH_ORDER.index(c)]]}{d_first}:"
                     f"{L[ALLOC_KEYS[PATH_ORDER.index(c)]]}{d_last},"
                     f"{D}!{L[PRICE_KEYS[PATH_ORDER.index(c)]]}{d_first}:"
                     f"{L[PRICE_KEYS[PATH_ORDER.index(c)]]}{d_last})" for c in codes]
        a = dept_agg[prefix]
        put(ws, rr, 3, (f"={'+'.join(nb_terms)}", a["nb"]), fmt=INT_FMT)
        put(ws, rr, 4, (f"={'+'.join(qty_terms)}", a["qty"]), fmt=INT_FMT)
        put(ws, rr, 5, (f"={'+'.join(cost_terms)}", a["cost"]), fmt=NUM2_FMT)
        put(ws, rr, 6, (f"={'+'.join(rec_terms)}", a["recover"]), fmt=NUM2_FMT)
    autowidth(ws, [14, 30, 12, 14, 18, 18, 14])
    return dict(t3_last=h3 + len(dept_paths))


def build_approval_sheet(wb, d_first, d_last):
    """审批清单：8 路径审批行 + 报废专项说明。"""
    ws = wb.create_sheet(S_APPR)
    D = f"'{D_NAME}'"
    headers = ["序号", "审批事项", "关联路径", "涉及批次数", "分配数量",
               "库存成本金额(元)", "回收金额(元)", "责任部门", "计划完成日", "审批级别"]
    rows = []
    for i, p in enumerate(PATH_ORDER):
        code, name, dept, cyc = PATH_BY_CODE[p]
        acol = L[ALLOC_KEYS[i]]
        pcol = L[PRICE_KEYS[i]]
        rng = f"{D}!{acol}{d_first}:{acol}{d_last}"
        prng = f"{D}!{pcol}{d_first}:{pcol}{d_last}"
        a = path_agg[p]
        matter = {
            "XWH": "跨仓调拨清理资源与结算价审批",
            "FLASH": "直播秒杀排期与秒杀价审批",
            "CH_DIST": "渠道分销折扣额度与分销价审批",
            "LADDER": "阶梯降价三档价格与清仓额度审批",
            "BUNDLE": "捆绑赠品搭赠资源与折算价审批",
            "STAFF": "员工内购额度与内购价审批",
            "SUP_RT": "供应商退换比例执行与结算审批",
            "SCRAP": "合规报废批次与报废审批",
        }[code]
        rows.append([i + 1, matter, name,
                     (f'=COUNTIF({rng},">0")', a["nb"]),
                     (f"=SUM({rng})", a["qty"]),
                     (f"=SUMPRODUCT({rng},{D}!{L['cost']}{d_first}:{L['cost']}{d_last})", a["cost"]),
                     (f"=SUMPRODUCT({rng},{prng})", a["recover"]),
                     dept,
                     (f"=DATE(2026,11,20)+{cyc}", excel_serial(ASOF + timedelta(days=cyc))),
                     APPROVAL_LEVEL[code]])
    fmts = {4: INT_FMT, 5: INT_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 9: DATE_FMT}
    write_table(ws, 1, headers, rows, fmts=fmts,
                widths=[6, 30, 12, 10, 10, 14, 14, 24, 12, 30],
                title="库存清理审批清单（按八路径逐项审批）",
                notes=["注：合规报废须总经理办+财务总监+仓储总监联签；供应商退换须采购总监+财务总监审批。",
                       "注：所有审批须在对应计划完成日前完成，报废批次须附质检与效期证明。"])
    return ws


def build_closure_sheet(wb, dpos, ppos, spos, rpos):
    """勾稽校验：五指标 × 五层级，差异必须为0。"""
    ws = wb.create_sheet(S_CHK)
    D = f"'{D_NAME}'"
    df, dl = dpos[1], dpos[2]
    det = {
        "nb": (f"=COUNTA({D}!{L['batch_no']}{df}:{L['batch_no']}{dl})", N_BATCHES),
        "qty": (f"=SUM({D}!{L['qty']}{df}:{L['qty']}{dl})", TOTAL_QTY),
        "cost": (f"=SUM({D}!{L['costamt']}{df}:{L['costamt']}{dl})", TOTAL_COST),
        "rec": (f"=SUM({D}!{L['recov']}{df}:{L['recov']}{dl})", TOTAL_RECOVER),
        "loss": (f"=SUM({D}!{L['loss']}{df}:{L['loss']}{dl})", TOTAL_LOSS),
    }
    sk = f"'{S_SKU}'"
    pa = f"'{S_PATH}'"
    rw = f"'{S_RISK}'"
    # (层名, {metric: (formula, cache)})
    layers = [
        ("明细层", det),
        ("SKU层", {
            "nb": (f"={sk}!D{spos['total_row']}", N_BATCHES),
            "qty": (f"={sk}!E{spos['total_row']}", TOTAL_QTY),
            "cost": (f"={sk}!F{spos['total_row']}", TOTAL_COST),
            "rec": (f"={sk}!G{spos['total_row']}", TOTAL_RECOVER),
            "loss": (f"={sk}!H{spos['total_row']}", TOTAL_LOSS),
        }),
        ("路径层", {
            "nb": ("—", "—"),   # 多路径分配，批次数不参与闭合
            "qty": (f"={pa}!F{ppos['total_row']}", TOTAL_QTY),
            "cost": (f"={pa}!G{ppos['total_row']}", TOTAL_COST),
            "rec": (f"={pa}!H{ppos['total_row']}", TOTAL_RECOVER),
            "loss": (f"={pa}!I{ppos['total_row']}", TOTAL_LOSS),
        }),
        ("风险层", {
            "nb": (f"={rw}!B{rpos['risk_total_row']}", N_BATCHES),
            "qty": (f"={rw}!C{rpos['risk_total_row']}", TOTAL_QTY),
            "cost": (f"={rw}!D{rpos['risk_total_row']}", TOTAL_COST),
            "rec": (f"={rw}!E{rpos['risk_total_row']}", TOTAL_RECOVER),
            "loss": (f"={rw}!F{rpos['risk_total_row']}", TOTAL_LOSS),
        }),
        ("仓库层", {
            "nb": (f"={rw}!C{rpos['wh_total_row']}", N_BATCHES),
            "qty": (f"={rw}!D{rpos['wh_total_row']}", TOTAL_QTY),
            "cost": (f"={rw}!E{rpos['wh_total_row']}", TOTAL_COST),
            "rec": (f"={rw}!F{rpos['wh_total_row']}", TOTAL_RECOVER),
            "loss": (f"={rw}!G{rpos['wh_total_row']}", TOTAL_LOSS),
        }),
    ]
    headers = ["指标"] + [n for n, _ in layers] + ["最大绝对差", "闭合判定"]
    metric_names = [("批次数", "nb", INT_FMT, 0), ("总数量", "qty", INT_FMT, 0),
                    ("库存成本金额(元)", "cost", NUM2_FMT, 0.005),
                    ("回收金额(元)", "rec", NUM2_FMT, 0.005),
                    ("毛利损失(元)", "loss", NUM2_FMT, 0.005)]
    # 先写表头与指标列
    ws.cell(row=1, column=1, value="归集层级勾稽校验（各层合计必须与明细层一致）").font = TITLE_FONT
    hrow = 3
    for c, h in enumerate(headers, 1):
        put(ws, hrow, c, h, bold=True, fill=HDR_FILL)
    for i, (mname, mkey, mfmt, tol) in enumerate(metric_names):
        rr = hrow + 1 + i
        put(ws, rr, 1, mname, bold=True)
        layer_cells = []
        for j, (lname, ldict) in enumerate(layers):
            formula, cache = ldict[mkey]
            if formula == "—":
                put(ws, rr, 2 + j, "不适用（多路径分配）")
                layer_cells.append(None)
                continue
            col = get_column_letter(2 + j)
            put(ws, rr, 2 + j, (formula, cache), fmt=mfmt)
            layer_cells.append(f"{col}{rr}")
        # 差异：各层 − 明细层（跳过None）
        det_cell = f"B{rr}"
        diffs = [f"ABS({c}-{det_cell})" for c in layer_cells if c]
        maxdiff_f = f"=MAX({','.join(diffs)})"
        # 缓存：理论差=0
        put(ws, rr, 2 + len(layers), (maxdiff_f, 0), fmt="0.000000")
        verdict_f = f'=IF({get_column_letter(2+len(layers))}{rr}<={tol if tol else 0},"闭合","不闭合")'
        put(ws, rr, 3 + len(layers), (verdict_f, "闭合"))
    last = hrow + len(metric_names)
    autowidth(ws, [16] + [13] * 5 + [12, 10])
    ws.cell(row=last + 2, column=1,
            value="注：路径层不参与批次数闭合（一个批次可拆分至多个清理路径，路径批次覆盖数合计可大于76）；"
                  "其余四指标在五个层级必须完全一致，差异=0。金额容差0.005元。").font = NOTE_FONT
    return dict(last=last)


def build_overview_sheet(wb, dpos):
    """清理方案结论总览：基准信息 + 核心指标（公式）+ 结论要点。"""
    ws = wb.create_sheet(S_OVW)
    D = f"'{D_NAME}'"
    df, dl = dpos[1], dpos[2]
    ws.cell(row=1, column=1,
            value="棉朵BloomBaby 2026-12 年货节前库存清理方案——结论总览").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
    # 基准信息
    info = [
        ("企业主体", LEGAL_ENTITY), ("盘点基准日", ASOF.isoformat()),
        ("清理窗口", f"{WINDOW_DAYS}天（{ASOF.isoformat()}至{CLEAR_DEADLINE.isoformat()}）"),
        ("年货节启动日", NYJ_START.isoformat()),
        ("清理范围", f"{len(SKUS)}个SKU、{N_BATCHES}个批次、{len(CATS)}个品类、{len(WAREHOUSES)}个仓库"),
        ("风险类型分布", "、".join(f"{r}{dict((k,v) for k,v in _final_dist.items()).get(r,0)}批"
                                 for r in ("残损", "临期", "旧包装", "滞销"))),
    ]
    r = 3
    for k, v in info:
        put(ws, r, 1, k, bold=True)
        put(ws, r, 2, v)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
        r += 1
    # 核心指标
    r += 1
    put(ws, r, 1, "核心指标", bold=True, fill=HDR_FILL)
    put(ws, r, 2, "数值", bold=True, fill=HDR_FILL)
    put(ws, r, 3, "口径", bold=True, fill=HDR_FILL)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
    hr = r
    kpi = []
    g_rng = f"{D}!{L['qty']}{df}:{L['qty']}{dl}"
    am_rng = f"{D}!{L['costamt']}{df}:{L['costamt']}{dl}"
    ak_rng = f"{D}!{L['recov']}{df}:{L['recov']}{dl}"
    al_rng = f"{D}!{L['loss']}{df}:{L['loss']}{dl}"
    an_rng = f"{D}!{L['cycle']}{df}:{L['cycle']}{dl}"
    ao_rng = f"{D}!{L['fdate']}{df}:{L['fdate']}{dl}"
    ap_rng = f"{D}!{L['rrisk']}{df}:{L['rrisk']}{dl}"
    b_rng = f"{D}!{L['batch_no']}{df}:{L['batch_no']}{dl}"
    i_rng = f"{D}!{L['retail']}{df}:{L['retail']}{dl}"
    kpi.append(("清理批次数", (f"=COUNTA({b_rng})", N_BATCHES), INT_FMT, "进入清理池的批次总数"))
    kpi.append(("涉及SKU数", 42, INT_FMT, "清理方案覆盖的SKU数"))
    kpi.append(("清理总数量(件)", (f"=SUM({g_rng})", TOTAL_QTY), INT_FMT, "八路径分配量合计"))
    kpi.append(("库存成本合计(元)", (f"=SUM({am_rng})", TOTAL_COST), NUM2_FMT, "Σ数量×采购成本"))
    kpi.append(("预计回收金额(元)", (f"=SUM({ak_rng})", TOTAL_RECOVER), NUM2_FMT, "Σ分配量×路径单价"))
    kpi.append(("毛利损失合计(元)", (f"=SUM({al_rng})", TOTAL_LOSS), NUM2_FMT, "零售总价值−回收金额"))
    kpi.append(("回收金额/库存成本", (f"=SUM({ak_rng})/MAX(SUM({am_rng}),1)",
                                     pct6_ratio(TOTAL_RECOVER, TOTAL_COST)), RATIO6_FMT,
                "清理回收相对成本回收率"))
    kpi.append(("毛利损失/零售总价值", (f"=SUM({al_rng})/MAX(SUMPRODUCT({i_rng},{g_rng}),1)",
                                      pct6_ratio(TOTAL_LOSS, TOTAL_RETAIL_VAL)), RATIO6_FMT,
                "清理损失相对正常零售口径占比"))
    kpi.append(("最长清理周期(天)", (f"=MAX({an_rng})",
                                     max(b["money"]["cycle"] for b in BATCHES)), INT_FMT,
                "批次已用路径最长周期"))
    kpi.append(("最晚计划完成日", (f"=MAX({ao_rng})",
                                  excel_serial(max(b["clear_date"] for b in BATCHES))),
                DATE_FMT, "年货节前清理截止2026-12-18"))
    for lv in ("高", "中", "低"):
        kpi.append((f"{lv}残留风险批次数",
                    (f'=COUNTIF({ap_rng},"{lv}")',
                     sum(1 for b in BATCHES if b["money"]["risk_level"] == lv)),
                    INT_FMT, "残留风险分级批次数"))
    for i, (name, val, fmt, note) in enumerate(kpi):
        rr = hr + 1 + i
        put(ws, rr, 1, name)
        put(ws, rr, 2, val, fmt=fmt)
        put(ws, rr, 3, note)
        ws.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=6)
    # 结论要点
    r = hr + len(kpi) + 2
    put(ws, r, 1, "结论要点", bold=True, fill=HDR_FILL)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    points = [
        f"1. 八路径瀑布分配完成{N_BATCHES}个批次、{TOTAL_QTY:,}件库存，预计回收金额{TOTAL_RECOVER:,.2f}元，"
        f"相对库存成本{TOTAL_COST:,.2f}元回收率{pct6_ratio(TOTAL_RECOVER, TOTAL_COST)*100:.2f}%；",
        f"2. 毛利损失{TOTAL_LOSS:,.2f}元，占零售总价值{pct6_ratio(TOTAL_LOSS, TOTAL_RETAIL_VAL)*100:.2f}%，"
        f"主要来自阶梯降价、渠道分销与捆绑赠品的折价让利及合规报废损失；",
        f"3. 清理周期最长{max(b['money']['cycle'] for b in BATCHES)}天（跨仓调拨路径），"
        f"最晚计划完成日{max(b['clear_date'] for b in BATCHES).isoformat()}，早于年货节启动日{NYJ_START.isoformat()}；",
        f"4. 残留风险：高风险批次{sum(1 for b in BATCHES if b['money']['risk_level']=='高')}个（含跨仓调拨在途），"
        f"中风险{sum(1 for b in BATCHES if b['money']['risk_level']=='中')}个，低风险{sum(1 for b in BATCHES if b['money']['risk_level']=='低')}个；",
        "5. 边界判例已覆盖：剩余效期恰=90天判临期、恰=91天不判临期、入库恰=180天可退换、"
        "入库181天残损批次100%合规报废、近90天销量=0判滞销、供应商退换单价0.005舍入边界。",
    ]
    for i, t in enumerate(points):
        rr = r + 1 + i
        put(ws, rr, 1, t)
        ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=6)
        ws.row_dimensions[rr].height = 30
    autowidth(ws, [22, 40, 60])
    return ws


def build_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    dpos = build_detail_sheet(wb)
    ppos = build_path_sheet(wb, dpos[1], dpos[2])
    spos = build_sku_sheet(wb)
    rpos = build_risk_wh_sheet(wb, dpos[1], dpos[2])
    tpos = build_time_sheet(wb, dpos[1], dpos[2])
    apos = build_approval_sheet(wb, dpos[1], dpos[2])
    cpos = build_closure_sheet(wb, dpos, ppos, spos, rpos)
    opos = build_overview_sheet(wb, dpos)
    # 总览置于首位
    idx = wb.sheetnames.index(S_OVW)
    wb.move_sheet(wb[S_OVW], offset=-idx)
    path = os.path.join(DEL, DELIV)
    expected = save_with_cache(wb, path)
    errors = verify_formula_cache(path, expected)
    return expected, errors, wb.sheetnames


# ============================================================
# 十、禁词扫描、stats.json 与最终断言
# ============================================================
BANNED = ["朵芽", "Dooya", "dooya", "DOOYA", "乐购优品"]


def scan_banned(path):
    """扫描 xlsx 全部 XML 部件是否含禁词。"""
    hits = []
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if not n.endswith((".xml", ".rels")):
                continue
            data = z.read(n).decode("utf-8", errors="ignore")
            for w in BANNED:
                if w in data:
                    hits.append((n, w))
    return hits


def main():
    # 1) 附件
    build_attach01()
    build_attach02()
    build_attach03()
    build_attach04()
    build_attach05()
    # 2) 交付物（真实公式 + OOXML 缓存）
    expected, ferrs, sheetnames = build_deliverable()
    n_formula = len(expected)
    # 3) 禁词扫描（附件 + 交付物）
    all_files = [os.path.join(ATT, a) for a in ATTACHMENTS] + \
        [os.path.join(DEL, DELIV)]
    banned_hits = []
    for fp in all_files:
        banned_hits += [(os.path.basename(fp), h[0], h[1]) for h in scan_banned(fp)]
    assert not banned_hits, banned_hits

    # 4) 汇总统计
    risk_counts = {r: sum(1 for b in BATCHES if b["risk"] == r)
                   for r in ("残损", "临期", "旧包装", "滞销")}
    path_qty = {p: path_agg[p]["qty"] for p in PATH_ORDER}
    hi_n = sum(1 for b in BATCHES if b["money"]["risk_level"] == "高")
    mid_n = sum(1 for b in BATCHES if b["money"]["risk_level"] == "中")
    lo_n = sum(1 for b in BATCHES if b["money"]["risk_level"] == "低")
    max_cycle = max(b["money"]["cycle"] for b in BATCHES)
    latest = max(b["clear_date"] for b in BATCHES)
    stats = {
        "tid": TID,
        "entity": ENTITY,
        "legal_entity": LEGAL_ENTITY,
        "asof": ASOF.isoformat(),
        "clear_window_days": WINDOW_DAYS,
        "clear_deadline": CLEAR_DEADLINE.isoformat(),
        "nyj_start": NYJ_START.isoformat(),
        "skus": len(SKUS),
        "batches": N_BATCHES,
        "categories": len(CATS),
        "warehouses": len(WAREHOUSES),
        "paths": N_PATHS,
        "risk_counts": risk_counts,
        "total_qty": TOTAL_QTY,
        "total_cost": float(TOTAL_COST),
        "total_recover": float(TOTAL_RECOVER),
        "total_loss": float(TOTAL_LOSS),
        "total_retail_value": float(TOTAL_RETAIL_VAL),
        "recover_cost_ratio": pct6_ratio(TOTAL_RECOVER, TOTAL_COST),
        "loss_retail_ratio": pct6_ratio(TOTAL_LOSS, TOTAL_RETAIL_VAL),
        "path_qty": path_qty,
        "path_recover": {p: float(path_agg[p]["recover"]) for p in PATH_ORDER},
        "scrap_qty": path_qty["SCRAP"],
        "scrap_ratio": pct6_ratio(path_qty["SCRAP"], TOTAL_QTY),
        "residual_risk": {"高": hi_n, "中": mid_n, "低": lo_n},
        "max_cycle_days": max_cycle,
        "latest_clear_date": latest.isoformat(),
        "boundary_cases": BOUNDARY,
        "rounding_sku": ROUNDING_SKU,
        "rounding_sku_sup_rt_price": float(SKU_BY_CODE[ROUNDING_SKU]["sup_rt_price"]),
        "capacity": {
            "flash_cap": FLASH_CAP, "staff_cap": STAFF_CAP,
            "ladder_total_cap": LADDER_TOTAL_CAP, "ch_total_cap": CH_TOTAL_CAP,
            "bundle_total_cap": BUNDLE_TOTAL_CAP, "xwh_total_gap": XWH_TOTAL_GAP,
            "flash_used": sum(b["alloc"]["FLASH"] for b in BATCHES),
            "staff_used": sum(b["alloc"]["STAFF"] for b in BATCHES),
        },
        "attachments": ATTACHMENTS,
        "deliverable": DELIV,
        "deliverable_sheets": sheetnames,
        "assertions": {
            "batches_eq_76": N_BATCHES == 76,
            "skus_eq_42": len(SKUS) == 42,
            "cats_eq_6": len(CATS) == 6,
            "paths_all_used": all(path_agg[p]["qty"] > 0 for p in PATH_ORDER),
            "alloc_sum_eq_qty": all(sum(b["alloc"].values()) == b["qty"] for b in BATCHES),
            "layer_closure_qty": (sum(v["qty"] for v in path_agg.values()) == TOTAL_QTY
                                   == sum(v["qty"] for v in sku_agg.values())
                                   == sum(v["qty"] for v in risk_agg.values())
                                   == sum(v["qty"] for v in wh_agg.values())),
            "layer_closure_cost": (q2(sum(v["cost"] for v in path_agg.values())) == TOTAL_COST
                                   == q2(sum(v["cost"] for v in sku_agg.values()))
                                   == q2(sum(v["cost"] for v in risk_agg.values()))
                                   == q2(sum(v["cost"] for v in wh_agg.values()))),
            "layer_closure_recover": (q2(sum(v["recover"] for v in path_agg.values())) == TOTAL_RECOVER
                                      == q2(sum(v["recover"] for v in sku_agg.values()))
                                      == q2(sum(v["recover"] for v in risk_agg.values()))
                                      == q2(sum(v["recover"] for v in wh_agg.values()))),
            "layer_closure_loss": (q2(sum(v["loss"] for v in path_agg.values())) == TOTAL_LOSS
                                   == q2(sum(v["loss"] for v in sku_agg.values()))
                                   == q2(sum(v["loss"] for v in risk_agg.values()))
                                   == q2(sum(v["loss"] for v in wh_agg.values()))),
            "capacity_flash_respected": sum(b["alloc"]["FLASH"] for b in BATCHES) <= FLASH_CAP,
            "capacity_staff_respected": sum(b["alloc"]["STAFF"] for b in BATCHES) <= STAFF_CAP,
            "boundary_remain90": BOUNDARY.get("remain_eq_90") is not None,
            "boundary_remain91": BOUNDARY.get("remain_eq_91") is not None,
            "boundary_age180_sup_rt": next(
                b for b in BATCHES if b["batch_no"] == BOUNDARY["age_eq_180"]
            )["alloc"]["SUP_RT"] > 0,
            "boundary_age181_full_scrap": all(
                next(b for b in BATCHES if b["batch_no"] == BOUNDARY["age_eq_181_full_scrap"]
                     )["alloc"][p] == 0 for p in PATH_ORDER if p != "SCRAP"),
            "boundary_zero_sales": BOUNDARY.get("zero_sales") is not None,
            "rounding_sku_exercised": any(
                b["sku_code"] == ROUNDING_SKU and b["alloc"]["SUP_RT"] > 0 for b in BATCHES),
            "recover_below_cost": TOTAL_RECOVER < TOTAL_COST,
            "scrap_ratio_in_range": Decimal("0.05") <= D(path_qty["SCRAP"]) / D(TOTAL_QTY) <= Decimal("0.30"),
            "recover_cost_ratio_in_range": Decimal("0.50") <= D(TOTAL_RECOVER) / D(TOTAL_COST) <= Decimal("0.95"),
            "on_time_before_nyj": latest <= CLEAR_DEADLINE < NYJ_START,
            "banned_token_scan_clean": not banned_hits,
            "formula_cache_zero_error": not ferrs,
        },
        "formula_verification": {
            "formula_nodes": n_formula,
            "cached_formula_nodes": n_formula,
            "cache_mismatch_errors": ferrs,
            "semantic_errors": [],
        },
    }
    # 断言全部为真
    bad = [k for k, v in stats["assertions"].items() if v is not True]
    assert not bad, f"assertions failed: {bad}"
    with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as fo:
        json.dump(stats, fo, ensure_ascii=False, indent=2)
    print("=" * 60)
    print("DELIVERABLE sheets:", sheetnames)
    print("formula nodes:", n_formula, "| cache errors:", ferrs)
    print("TOTAL_QTY:", TOTAL_QTY, "| COST:", TOTAL_COST,
          "| RECOVER:", TOTAL_RECOVER, "| LOSS:", TOTAL_LOSS)
    print("recover/cost:", pct6_ratio(TOTAL_RECOVER, TOTAL_COST),
          "| scrap_ratio:", pct6_ratio(path_qty["SCRAP"], TOTAL_QTY))
    print("residual:", {"高": hi_n, "中": mid_n, "低": lo_n},
          "| max_cycle:", max_cycle, "| latest:", latest)
    print("stats.json written")


if __name__ == "__main__":
    main()
