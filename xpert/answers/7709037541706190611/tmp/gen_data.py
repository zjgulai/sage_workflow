#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037541706190611 销售与运营计划工作流 > 评估供需方案财务影响（P2，meta_hit=false）
场景：棉朵BloomBaby 母婴快消 2026-06 单月供需平衡方案财务影响评估，
      覆盖方案成本三段测算（采购/产能/物流）、增量毛利影响测算、
      现金流占用测算（付款/回款/期末占用）、财务风险分级与整改建议。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import random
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

TID = "7709037541706190611"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PLAN_MONTH = "2026-06"
MONTH_DAYS = 30
ORDER_DAY = 3                      # 方案采购统一下单日（6月3日）
CREDIT_PAY_MAX_DAY = 30            # 账期到期日<=30 视为本月支付
REPORT_DATE = date(2026, 6, 8)
REVIEW_DATE = date(2026, 6, 22)

# 风险分级阈值（附件05口径，恰压线按低档/不触发）
RISK_NEG_MARGIN = Decimal("0")     # F1 净财务影响<0
RISK_OVER_RATIO = Decimal("0.20")  # F2 期末结余率>20%
RISK_COVER_MIN = Decimal("0.90")   # F3 需求满足率<90%
RISK_CAP_RATIO = Decimal("0.50")   # F4 期末净资金占用率>50%
RISK_OVER_SEVERE = Decimal("0.35") # 严重超配：结余率>35% 直接高风险
RISK_COVER_SEVERE = Decimal("0.80")  # 严重缺口：满足率<80% 直接高风险
RISK_GRADE_HIGH_SCORE = 3          # 得分>=3 或严重触发判高
RISK_GRADE_MID_SCORE = 2           # 得分=2 判中，<=1 判低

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
NUM4_FMT = "#,##0.0000"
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


def ratio6(a, b):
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
        elif isinstance(exp, (int, float)) and isinstance(cval, (datetime, date)):
            cdate = cval.date() if isinstance(cval, datetime) else cval
            if (cdate - date(1899, 12, 30)).days != exp:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != Excel serial {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors

# ============================================================
# 二、品类、SKU、供给渠道与销售渠道定义
# ============================================================
# 品类: code, 名称, 销售单价区间, 单位销售成本/售价区间, 月需求区间,
#       期初库存/需求区间, 常规在途供给/需求区间
CATS = [
    ("DP", "纸尿裤与湿巾", (Decimal("89.00"), Decimal("199.00")),
     (Decimal("0.55"), Decimal("0.62")), (2000, 5200),
     (Decimal("0.10"), Decimal("0.20")), (Decimal("0.10"), Decimal("0.26"))),
    ("CR", "婴童洗护", (Decimal("39.00"), Decimal("129.00")),
     (Decimal("0.50"), Decimal("0.58")), (2400, 6200),
     (Decimal("0.10"), Decimal("0.22")), (Decimal("0.10"), Decimal("0.28"))),
    ("FD", "喂养用品", (Decimal("45.00"), Decimal("189.00")),
     (Decimal("0.52"), Decimal("0.60")), (1100, 3400),
     (Decimal("0.10"), Decimal("0.20")), (Decimal("0.10"), Decimal("0.26"))),
    ("SL", "寝居用品", (Decimal("99.00"), Decimal("269.00")),
     (Decimal("0.55"), Decimal("0.63")), (800, 2300),
     (Decimal("0.10"), Decimal("0.22")), (Decimal("0.10"), Decimal("0.28"))),
    ("AP", "棉品服饰", (Decimal("59.00"), Decimal("159.00")),
     (Decimal("0.50"), Decimal("0.57")), (1000, 2900),
     (Decimal("0.10"), Decimal("0.20")), (Decimal("0.10"), Decimal("0.26"))),
    ("MT", "孕产用品", (Decimal("49.00"), Decimal("139.00")),
     (Decimal("0.52"), Decimal("0.60")), (900, 2500),
     (Decimal("0.10"), Decimal("0.20")), (Decimal("0.10"), Decimal("0.26"))),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_CODES = [c[0] for c in CATS]
assert len(CATS) == 6

# 供给渠道: code, 名称, 渠道属性, 结算口径
SUPPLY_CHANNELS = [
    ("SELF", "自有产能", "自产", "加工费月结，次月5日前支付"),
    ("OUT", "外协产能", "外协", "外协加工费交付付清"),
    ("PUR", "外部采购", "采购", "预付比例+账期货款"),
]
SCH_BY_CODE = {c[0]: c for c in SUPPLY_CHANNELS}
SCH_CODES = [c[0] for c in SUPPLY_CHANNELS]

# 销售渠道 -> 回款账期（天）；回款比例=(30-账期)/30，销量月内均匀分布口径
SALES_CHANNELS = [
    ("TMALL", "天猫", 15),
    ("JD", "京东", 30),
    ("DOUYIN", "抖音", 15),
    ("PRIVATE", "私域/门店", 0),
    ("CROSS", "跨境", 30),
]
SAL_BY_CODE = {c[0]: c for c in SALES_CHANNELS}
SAL_CODES = [c[0] for c in SALES_CHANNELS]

# SKU 名称池（每类取前4个）与计量单位
SKU_NAMES = {
    "DP": ["云柔纸尿裤 NB码 76片装", "云柔纸尿裤 S码 88片装",
           "云感超薄纸尿裤 M码 76片装", "云柔纸尿裤 L码 68片装",
           "纯棉柔湿巾 80抽×3包", "云睡安抚纸尿裤 NB码 64片装"],
    "CR": ["婴儿草本洗发沐浴二合一 300ml", "婴童滋润霜 200g",
           "云朵婴儿润肤乳 180ml", "婴童洗衣液 1L",
           "婴儿护臀膏 40g", "云感婴童洗发水 400ml"],
    "FD": ["宽口径防胀气奶瓶 240ml", "食品级硅胶奶嘴 Y型口",
           "婴儿学饮杯 200ml", "婴儿辅食吸吸乐",
           "储奶袋 180ml×10只", "宝宝餐具套装 6件"],
    "SL": ["婴儿纯棉连体睡袋 0-6月", "新生儿襁褓包被",
           "婴儿防撞护头枕", "婴儿纯棉小被子",
           "四季棉睡袋 6-12月", "婴儿安抚巾 3条装"],
    "AP": ["新生儿纯棉包屁衣 3件装", "婴儿纱布连体衣",
           "纯棉口水巾 5条装", "婴儿连体衣 长袖",
           "纯棉小袜子 3双装", "婴儿纯棉帽子"],
    "MT": ["孕妇托腹裤 孕中期", "孕妇哺乳文胸 无钢圈",
           "待产包 入院全套", "孕妇托腹带",
           "产后收腹带", "哺乳枕 纯棉"],
}
SKU_UNIT = {"DP": "盒", "CR": "支", "FD": "个", "SL": "件", "AP": "件", "MT": "件"}

# 24 个 SKU 的供给渠道组合（按品类分组，每 SKU 1~3 渠道）
SKU_CHANNELS = [
    # DP
    ("SELF", "PUR"), ("SELF", "OUT", "PUR"), ("SELF", "OUT"), ("OUT", "PUR"),
    # CR
    ("OUT", "PUR"), ("OUT",), ("OUT", "PUR"), ("OUT", "PUR"),
    # FD
    ("SELF", "PUR"), ("PUR",), ("SELF", "OUT"), ("SELF", "PUR"),
    # SL
    ("OUT",), ("OUT", "SELF"), ("OUT", "PUR"), ("OUT", "PUR"),
    # AP
    ("OUT", "PUR"), ("PUR",), ("OUT", "SELF"), ("OUT", "PUR"),
    # MT
    ("PUR", "SELF"), ("SELF", "PUR"), ("OUT", "PUR"), ("PUR", "SELF"),
]
assert len(SKU_CHANNELS) == 24

# 物流单价（元/件）：供给渠道 × 品类
LOGI_RATES = {
    ("SELF", "DP"): Decimal("3.40"), ("SELF", "CR"): Decimal("2.50"),
    ("SELF", "FD"): Decimal("3.10"), ("SELF", "SL"): Decimal("4.60"),
    ("SELF", "AP"): Decimal("2.90"), ("SELF", "MT"): Decimal("2.70"),
    ("OUT", "DP"): Decimal("3.70"), ("OUT", "CR"): Decimal("2.80"),
    ("OUT", "FD"): Decimal("3.40"), ("OUT", "SL"): Decimal("4.90"),
    ("OUT", "AP"): Decimal("3.20"), ("OUT", "MT"): Decimal("3.00"),
    ("PUR", "DP"): Decimal("2.30"), ("PUR", "CR"): Decimal("1.80"),
    ("PUR", "FD"): Decimal("2.10"), ("PUR", "SL"): Decimal("3.10"),
    ("PUR", "AP"): Decimal("2.00"), ("PUR", "MT"): Decimal("1.90"),
}
assert len(LOGI_RATES) == 18

# 供给渠道单位成本系数（相对单位销售成本）：自有≈标准、外协溢价、采购波动
COST_FACTOR = {
    "SELF": (Decimal("0.94"), Decimal("1.06")),
    "OUT": (Decimal("1.06"), Decimal("1.20")),
    "PUR": (Decimal("1.04"), Decimal("1.24")),
}

# 特殊 SKU 工程标记
SPECIAL = {
    "DP-02": "exact",     # 期初+常规+方案=D，恰好满足，期末结余=0
    "CR-03": "cover90",   # 满足率恰=90%（恰压线不触发）
    "FD-01": "over20",    # 期末结余率恰=20%（恰压线不触发）+ 回款账期30天本月零回款
    "SL-02": "under",     # 需求满足率约82%（缺口判例）
    "AP-01": "negmargin", # 方案单位成本>销售单价，净财务影响<0
    "MT-01": "noinc",     # 期初+常规>=需求，方案供给全部沉淀为库存，增量销量=0
    "DP-04": "moq",       # 采购量恰=MOQ + 账期27天恰好月内到期
    "AP-04": "over35",    # 期末结余率>35% 严重超配 → 高风险
    "FD-04": "under80",   # 需求满足率<80% 严重缺口 → 高风险
    "CR-02": "overmid",   # 期末结余率约25% → F2超配（配F4成中风险）
    "SL-03": "overmid",   # 期末结余率约25% → F2超配
}

# ============================================================
# 三、SKU 主数据与方案供给量生成
# ============================================================
SKU_POOLS = []   # 每 SKU 一个 dict


def split_qty(Q, channels, moq_pur):
    """把 Q 按渠道权重拆分；PUR 行量不足 MOQ 时抬到 MOQ 并从其他渠道扣减。"""
    n = len(channels)
    if n == 1:
        return {channels[0]: Q}
    if n == 2:
        weights = {channels[0]: Decimal("0.60"), channels[1]: Decimal("0.40")}
    else:
        weights = {channels[0]: Decimal("0.50"), channels[1]: Decimal("0.30"),
                   channels[2]: Decimal("0.20")}
    wsum = sum(weights.values())
    qty = {}
    acc = 0
    for i, c in enumerate(channels):
        if i == n - 1:
            qty[c] = Q - acc
        else:
            v = int((D(Q) * weights[c] / wsum).to_integral_value())
            qty[c] = v
            acc += v
    assert sum(qty.values()) == Q and all(v > 0 for v in qty.values())
    if "PUR" in qty and moq_pur and qty["PUR"] < moq_pur:
        diff = moq_pur - qty["PUR"]
        qty["PUR"] = moq_pur
        for c in sorted((c for c in channels if c != "PUR"), key=lambda c: -qty[c]):
            take = min(diff, qty[c])
            qty[c] -= take
            diff -= take
            if diff == 0:
                break
        # 极端情形其他渠道扣不完：PUR 保持 MOQ，总供给量允许上浮（由调用方记录）
    return {c: v for c, v in qty.items() if v > 0}


def gen_skus():
    skus = []
    flat_i = 0
    for ci, cat in enumerate(CATS):
        ccode, cname = cat[0], cat[1]
        prange, crange, drange, orange, brange = cat[2], cat[3], cat[4], cat[5], cat[6]
        for si in range(4):
            sku_code = f"{ccode}-{si + 1:02d}"
            kind = SPECIAL.get(sku_code)
            rng = random.Random(7709037 + flat_i * 131 + 17)
            # 需求：cover90/over20 需整除，取10的倍数
            if kind in ("cover90", "over20"):
                d_lo, d_hi = drange[0] // 10, drange[1] // 10
                demand = rng.randint(d_lo, d_hi) * 10
            else:
                demand = rng.randint(*drange)
            opening = int(demand * rng.uniform(float(orange[0]), float(orange[1])))
            baseline = int(demand * rng.uniform(float(brange[0]), float(brange[1])))
            if kind == "noinc":
                # 期初+常规供给覆盖全部需求（滞销/需求下滑判例）
                opening = int(demand * 0.45)
                baseline = demand - opening + int(demand * 0.05)
            price = q2(D(rng.uniform(float(prange[0]), float(prange[1]))))
            if kind == "moq" and int(price * 100) % 2:
                # DP-04账期15天回款比例0.5；售价分位取偶，避免回款额落在0.005二进制舍入歧义点
                price = q2(price + Decimal("0.01"))
            cogs = q2(price * D(rng.uniform(float(crange[0]), float(crange[1]))))
            inv_cost = q2(cogs * D(rng.uniform(0.97, 1.03)))
            sal = rng.choice(SAL_CODES)
            sal_days = SAL_BY_CODE[sal][2]
            if kind == "over20":
                sal, sal_days = "JD", 30      # 恰好本月零回款判例
            if kind == "moq":
                sal, sal_days = "TMALL", 15   # 保留采购款恰月末到期判例，避免被零回款提示覆盖
            if kind == "overmid":
                # 账期30天→本月零回款、应收全额挂账，配合OUT付清渠道抬高占用率
                sal, sal_days = ("JD" if flat_i % 2 else "CROSS"), 30
            channels = SKU_CHANNELS[flat_i]
            # 渠道单位成本
            costs = {}
            for ch in channels:
                flo, fhi = COST_FACTOR[ch]
                costs[ch] = q2(cogs * D(rng.uniform(float(flo), float(fhi))))
            if kind == "negmargin":
                # 供给成本显著高于售价：采购/外协倒挂判例
                price = Decimal("79.00")
                cogs = Decimal("46.60")
                inv_cost = Decimal("47.80")
                costs = {"OUT": Decimal("88.00"), "PUR": Decimal("84.00")}
            # 采购参数（仅 PUR 渠道）
            pur = {}
            if "PUR" in channels:
                moq = max(50, int(demand * rng.uniform(0.03, 0.08) / 50) * 50)
                prepay = q2(rng.uniform(0.20, 0.40))
                terms = rng.choice([15, 27, 30, 45])
                if kind == "moq":
                    terms = 27                # 账期27天：6-03+27=6-30 恰好月内
                if kind == "overmid":
                    terms = 15                # 账期15天→本月付清→无期末采购应付
                pur = dict(moq=moq, prepay=prepay, terms=terms,
                           supplier=f"供应商-{ccode}{si + 1:02d}")
            skus.append(dict(
                idx=flat_i, code=sku_code, name=SKU_NAMES[ccode][si],
                cat=ccode, cat_name=cname, unit=SKU_UNIT[ccode],
                kind=kind or "normal",
                demand=demand, opening=opening, baseline=baseline,
                price=price, cogs=cogs, inv_cost=inv_cost,
                sales_channel=sal, coll_days=sal_days,
                channels=list(channels), costs=costs, pur=pur,
                qty={}, lines=[],
            ))
            flat_i += 1
    assert len(skus) == 24
    return skus


SKUS = gen_skus()
SKU_BY_CODE = {s["code"]: s for s in SKUS}

# ============================================================
# 四、方案供给量确定（含边界判例工程）
# ============================================================
for s in SKUS:
    D_, O_, B_ = s["demand"], s["opening"], s["baseline"]
    gap = D_ - O_ - B_
    kind = s["kind"]
    if kind == "exact":
        Q = gap                       # O+B+Q=D 恰好满足
    elif kind == "cover90":
        Q = D_ * 9 // 10 - O_ - B_     # O+B+Q=0.9D，满足率恰90%
    elif kind == "over20":
        Q = D_ + D_ // 5 - O_ - B_     # E=O+B+Q-D=0.2D，结余率恰20%
    elif kind == "over35":
        Q = D_ + int(D_ * 0.42) - O_ - B_   # E≈0.42D，结余率>35%严重超配
    elif kind == "overmid":
        Q = D_ + int(D_ * 0.25) - O_ - B_   # E≈0.25D，结余率>20%超配
    elif kind == "under":
        target = int(D_ * 0.82)
        Q = target - O_ - B_           # V=0.82D，满足率<90%
    elif kind == "under80":
        target = int(D_ * 0.75)
        Q = target - O_ - B_           # V=0.75D，满足率<80%严重缺口
    elif kind == "noinc":
        Q = int(D_ * 0.32)             # 全部沉淀库存，结余率>35%严重超配
    else:
        coverage = random.Random(880001 + s["idx"]).uniform(0.94, 1.06)
        Q = max(1, int(round(gap * coverage))) if gap > 0 else max(1, int(D_ * 0.08))
    assert Q > 0, (s["code"], kind, Q)
    # MOQ 边界：DP-04 采购量恰=MOQ
    moq_pur = s["pur"].get("moq") if s["pur"] else 0
    qty = split_qty(Q, s["channels"], moq_pur)
    if kind == "moq" and "PUR" in qty:
        # 强制 PUR=MOQ，其余渠道分摊 Q-MOQ
        rest = Q - moq_pur
        others = [c for c in s["channels"] if c != "PUR"]
        assert rest > 0 and others
        w = {c: Decimal("0.5") for c in others}
        acc = 0
        for i, c in enumerate(others):
            if i == len(others) - 1:
                qty[c] = rest - acc
            else:
                v = int(rest * w[c] / sum(w.values()))
                qty[c] = v
                acc += v
        qty["PUR"] = moq_pur
    s["qty"] = qty
    s["Q_total"] = sum(qty.values())
    # 方案行
    for ch in s["channels"]:
        if ch in qty and qty[ch] > 0:
            s["lines"].append((ch, qty[ch]))

PLAN_LINES = []
for s in SKUS:
    for ch, qty in s["lines"]:
        PLAN_LINES.append((s, ch, qty))
N_PLAN_LINES = len(PLAN_LINES)
assert 40 <= N_PLAN_LINES <= 70, N_PLAN_LINES
print("plan lines:", N_PLAN_LINES)
for s in SKUS:
    print(s["code"], s["kind"], "D", s["demand"], "O", s["opening"], "B", s["baseline"],
          "Q", s["Q_total"], "ch", s["qty"])

# ============================================================
# 五、逐 SKU 财务指标实算（与交付物公式同口径）
# ============================================================
def collect_frac(days):
    """销量月内均匀分布、回款日=销售日+账期：本月回款比例=(30-账期)/30。"""
    return q6(max(Decimal("0"), Decimal(MONTH_DAYS - days)) / Decimal(MONTH_DAYS))


for s in SKUS:
    cat = s["cat"]
    # ---- 行级成本 ----
    line_costs = []
    for ch, qty in s["lines"]:
        unit = s["costs"][ch]
        supply = q2(D(qty) * unit)
        logi = q2(D(qty) * LOGI_RATES[(ch, cat)])
        line_costs.append(dict(ch=ch, qty=qty, unit=unit, supply=supply, logi=logi,
                               total=q2(supply + logi)))
    s["line_costs"] = line_costs
    purchase_cost = q2(sum(l["supply"] for l in line_costs if l["ch"] == "PUR"))
    self_cost = q2(sum(l["supply"] for l in line_costs if l["ch"] == "SELF"))
    out_cost = q2(sum(l["supply"] for l in line_costs if l["ch"] == "OUT"))
    logi_cost = q2(sum(l["logi"] for l in line_costs))
    plan_cost = q2(purchase_cost + self_cost + out_cost + logi_cost)
    s.update(purchase_cost=purchase_cost, self_cost=self_cost, out_cost=out_cost,
             logi_cost=logi_cost, plan_cost=plan_cost)
    # ---- 供需与销量 ----
    D_, O_, B_, Q_ = s["demand"], s["opening"], s["baseline"], s["Q_total"]
    avail = O_ + B_ + Q_
    V = min(D_, avail)
    V0 = min(D_, O_ + B_)
    dV = V - V0
    E = avail - V
    dE = Q_ - dV                       # 增量期末库存（件）= 方案供给-增量销量
    s.update(avail=avail, sales=V, base_sales=V0, d_qty=dV, end_inv=E, d_inv=dE)
    # ---- 毛利影响 ----
    price, cogs = s["price"], s["cogs"]
    plan_unit_cost = q4(plan_cost / D(Q_)) if Q_ else Decimal("0")
    dR = q2(D(dV) * price)
    std_gp = q2(D(dV) * (price - cogs))
    cost_diff = q2(D(dV) * (plan_unit_cost - cogs))
    net_impact = q2(D(dV) * (price - plan_unit_cost))
    net_rate = ratio6(net_impact, dR) if dR else 0.0
    s.update(plan_unit_cost=plan_unit_cost, incr_rev=dR, std_gp=std_gp,
             cost_diff=cost_diff, net_impact=net_impact, net_rate=net_rate)
    # ---- 现金流占用 ----
    prepay = s["pur"].get("prepay") if s["pur"] else Decimal("0")
    terms = s["pur"].get("terms") if s["pur"] else 0
    prepay_amt = q2(purchase_cost * prepay)
    in_month = 1 if (ORDER_DAY + terms <= MONTH_DAYS) else 0
    credit_paid = q2(purchase_cost * (D("1") - prepay) * in_month)
    purchase_unpaid = q2(purchase_cost * (D("1") - prepay) * (1 - in_month))
    # 本月流出：采购预付+本月到期采购款+外协产能费+物流费；自有产能费月结次月付
    outflow = q2(prepay_amt + credit_paid + out_cost + logi_cost)
    frac = collect_frac(s["coll_days"])
    inflow = q2(dR * frac)
    recv = q2(dR - inflow)
    payable = q2(purchase_unpaid + self_cost)
    inv_amt = q2(D(dE) * s["inv_cost"])
    net_cap = q2(inv_amt + recv - payable)
    month_net_cash = q2(outflow - inflow)
    sales_amt = q2(D(V) * price)
    cap_ratio = ratio6(net_cap, sales_amt)
    cover_rate = ratio6(V, D_)
    over_rate = ratio6(E, D_)
    s.update(prepay_amt=prepay_amt, credit_paid=credit_paid, purchase_unpaid=purchase_unpaid,
             outflow=outflow, collect_frac=frac, inflow=inflow, recv=recv,
             payable=payable, inv_amt=inv_amt, net_cap=net_cap, month_net_cash=month_net_cash,
             sales_amt=sales_amt, cap_ratio=cap_ratio, cover_rate=cover_rate,
             over_rate=over_rate, in_month=in_month)
    # ---- 财务风险分级 ----
    f1 = s["net_impact"] < RISK_NEG_MARGIN
    f2 = D(over_rate) > RISK_OVER_RATIO
    f3 = D(cover_rate) < RISK_COVER_MIN
    f4 = D(cap_ratio) > RISK_CAP_RATIO
    severe = f1 or D(over_rate) > RISK_OVER_SEVERE or D(cover_rate) < RISK_COVER_SEVERE
    score = int(f1) + int(f2) + int(f3) + int(f4)
    if severe or score >= RISK_GRADE_HIGH_SCORE:
        grade = "高"
    elif score == RISK_GRADE_MID_SCORE:
        grade = "中"
    else:
        grade = "低"
    flags = []
    if f1:
        flags.append("F1方案损益为负")
    if f2:
        flags.append("F2期末结余率超20%" + ("（严重超配）" if D(over_rate) > RISK_OVER_SEVERE else ""))
    if f3:
        flags.append("F3需求满足率低于90%" + ("（严重缺口）" if D(cover_rate) < RISK_COVER_SEVERE else ""))
    if f4:
        flags.append("F4资金占用率超50%")
    s.update(f1=f1, f2=f2, f3=f3, f4=f4, risk_score=score, risk_grade=grade,
             risk_flags="；".join(flags) if flags else "无触发")

# ---- 公司与品类汇总 ----
def agg_skus(skus):
    return dict(
        n=len(skus),
        demand=sum(s["demand"] for s in skus),
        Q=sum(s["Q_total"] for s in skus),
        purchase=q2(sum(s["purchase_cost"] for s in skus)),
        self=q2(sum(s["self_cost"] for s in skus)),
        out=q2(sum(s["out_cost"] for s in skus)),
        logi=q2(sum(s["logi_cost"] for s in skus)),
        plan_cost=q2(sum(s["plan_cost"] for s in skus)),
        dV=sum(s["d_qty"] for s in skus),
        dR=q2(sum(s["incr_rev"] for s in skus)),
        std_gp=q2(sum(s["std_gp"] for s in skus)),
        net=q2(sum(s["net_impact"] for s in skus)),
        outflow=q2(sum(s["outflow"] for s in skus)),
        inflow=q2(sum(s["inflow"] for s in skus)),
        recv=q2(sum(s["recv"] for s in skus)),
        payable=q2(sum(s["payable"] for s in skus)),
        inv=q2(sum(s["inv_amt"] for s in skus)),
        net_cap=q2(sum(s["net_cap"] for s in skus)),
        sales=q2(sum(s["sales_amt"] for s in skus)),
    )


TOTAL = agg_skus(SKUS)
CAT_AGG = {c: agg_skus([s for s in SKUS if s["cat"] == c]) for c in CAT_CODES}
TOTAL["plan_cost"] = q2(TOTAL["purchase"] + TOTAL["self"] + TOTAL["out"] + TOTAL["logi"])

# 风险分布
GRADE_CNT = {g: sum(1 for s in SKUS if s["risk_grade"] == g) for g in ("高", "中", "低")}
FLAG_CNT = {k: sum(1 for s in SKUS if s[k]) for k in ("f1", "f2", "f3", "f4")}
print("risk grades:", GRADE_CNT, "| flags:", FLAG_CNT)
for s in SKUS:
    print(s["code"], s["risk_grade"], "score", s["risk_score"],
          "net", s["net_impact"], "cover", s["cover_rate"], "over", s["over_rate"],
          "cap", s["cap_ratio"], "|", s["risk_flags"])
print("TOTAL:", {k: TOTAL[k] for k in ("Q", "plan_cost", "dV", "dR", "net", "net_cap", "sales")})

# ============================================================
# 六、附件01 供需方案财务评估任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "评估范围"
scope_rows = [
    ["评估对象", f"{ENTITY}（{LEGAL_ENTITY}）2026年6月供需平衡方案", "评估期间", f"{PLAN_MONTH}（{MONTH_DAYS}天，6月1日~6月30日）"],
    ["SKU 覆盖", f"{len(SKUS)}个SKU × {len(CATS)}个品类", "供给渠道", "自有产能 / 外协产能 / 外部采购 三渠道"],
    ["方案供给行", f"{N_PLAN_LINES}条SKU×渠道供给明细", "评估维度", "成本三段 / 毛利影响 / 现金流占用 / 财务风险分级"],
    ["采购下单日", f"2026-06-{ORDER_DAY:02d}", "自有产能结算", "加工费月结，次月5日前支付"],
    ["物流结算", "随货发出当月支付", "外协结算", "外协加工费交付付清"],
    ["报告基准日", REPORT_DATE.isoformat(), "复核节点", f"供应链自查{date(2026,6,10).isoformat()}→财务复核{REVIEW_DATE.isoformat()}→经营会{date(2026,6,25).isoformat()}"],
    ["责任部门", "商品企划中心牵头，供应链计划部与财务共享中心联合评估", "交付形态", "单一xlsx评估底稿（8表，真实公式+缓存值）"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], scope_rows,
            widths=[16, 60, 16, 60],
            title=f"{ENTITY} · 附件01 供需方案财务影响评估任务总账",
            notes=["口径：本附件只界定评估范围与任务安排；方案供给明细见附件02，成本费率见附件03，销售与库存基线见附件04，评估公式与风险分级规范见附件05。"])
ws2 = wb.create_sheet("评估口径摘要")
cal_rows = [
    ["成本三段", "采购成本=采购量×采购单价；产能成本=自有量×自有单位成本+外协量×外协单位成本；物流成本=各渠道供给量×渠道×品类物流单价"],
    ["方案成本合计", "采购成本+产能成本+物流成本，按方案供给量全额归集"],
    ["增量销量", "方案销量-基线销量；方案销量=min(需求预测,期初+常规供给+方案供给)，基线销量=min(需求预测,期初+常规供给)"],
    ["增量收入", "增量销量×销售单价"],
    ["方案单位成本", "方案成本合计÷方案供给量（ROUND_HALF_UP保留4位），含物流分摊"],
    ["净财务影响", "增量销量×(销售单价-方案单位成本)；已售供给按方案实际单位成本计，未售供给转入期末库存"],
    ["期末库存", "期初+常规供给+方案供给-方案销量；增量库存=方案供给-增量销量，按单位库存成本计价"],
    ["现金流", "本月流出=采购预付+本月到期采购款+外协产能费+物流费；本月流入=增量收入×本月回款比例；期末净占用=增量库存金额+期末应收-期末应付"],
    ["回款比例", "销量月内均匀分布，回款日=销售日+账期；本月回款比例=(30-账期天数)/30，账期≥30天则本月零回款"],
    ["采购付款", "下单日6月3日付预付比例；余款账期天数到期支付，到期日≤6月30日视为本月支付，否则期末挂应付"],
]
write_table(ws2, 1, ["口径主题", "计算口径"], cal_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件01 评估口径摘要（详见附件05规范）")
wb.save(os.path.join(ATT, "附件01_供需方案财务评估任务总账.xlsx"))
print("att01 done")

# ============================================================
# 七、附件02 供需方案明细台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "供给明细"
line_rows = []
for i, (s, ch, qty) in enumerate(PLAN_LINES, 1):
    line_rows.append([f"SP-{i:03d}", s["code"], s["name"], s["cat_name"],
                      ch, SCH_BY_CODE[ch][1], qty, s["unit"]])
write_table(ws, 1,
            ["方案行号", "SKU编码", "SKU名称", "品类", "供给渠道编码", "供给渠道", "计划供给量", "单位"],
            line_rows, fmts={7: INT_FMT},
            widths=[10, 10, 34, 12, 12, 10, 12, 6],
            title=f"{ENTITY} · 附件02 供需方案供给明细（{N_PLAN_LINES}行，{PLAN_MONTH}）",
            notes=["口径：本表只列方案供给量与渠道归属；渠道单位成本见附件03，SKU需求与库存基线见本附件「SKU需求与库存」表。"])
ws2 = wb.create_sheet("SKU需求与库存")
sku_rows = []
for s in SKUS:
    sku_rows.append([s["code"], s["name"], s["cat_name"], s["unit"], s["demand"],
                     s["opening"], s["baseline"], s["Q_total"],
                     "纳入本期方案评估"])
write_table(ws2, 1,
            ["SKU编码", "SKU名称", "品类", "单位", "月需求预测", "期初库存", "常规在途供给",
             "方案供给合计", "评估状态"],
            sku_rows, fmts={5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT},
            widths=[10, 34, 12, 6, 11, 10, 12, 12, 14], bold_last=True,
            title=f"{ENTITY} · 附件02 SKU需求与库存计划（{len(SKUS)}个SKU）",
            notes=["口径：常规在途供给为不含本方案的常规到货；方案供给合计为本附件「供给明细」按SKU汇总。可供总量与销量须按附件05口径自行计算。"])
wb.save(os.path.join(ATT, "附件02_供需方案明细台账.xlsx"))
print("att02 done")

# ============================================================
# 八、附件03 供需方案成本费率表
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "采购费率"
pur_skus = [s for s in SKUS if "PUR" in s["channels"]]
pur_rows = []
for s in pur_skus:
    p = s["pur"]
    pur_rows.append([s["code"], s["name"], s["cat_name"], s["costs"]["PUR"],
                     p["moq"], p["prepay"], p["terms"], p["supplier"]])
write_table(ws, 1,
            ["SKU编码", "SKU名称", "品类", "采购单价元", "采购MOQ", "预付比例", "账期天数", "供应商"],
            pur_rows, fmts={4: NUM2_FMT, 5: INT_FMT, 6: PCT2_FMT, 7: INT_FMT},
            widths=[10, 32, 12, 12, 10, 10, 10, 14],
            title=f"{ENTITY} · 附件03 采购费率表（{len(pur_skus)}个SKU使用外部采购）",
            notes=["口径：采购成本=采购量×采购单价；MOQ为单SKU单次采购下限，方案采购量不得低于MOQ；预付比例与账期用于现金流占用测算。"])
ws2 = wb.create_sheet("产能费率")
cap_rows = []
for s in SKUS:
    for ch in ("SELF", "OUT"):
        if ch in s["channels"]:
            cap_rows.append([s["code"], s["name"], s["cat_name"], ch,
                             SCH_BY_CODE[ch][1], s["costs"][ch],
                             "加工费月结次月5日付" if ch == "SELF" else "外协费交付付清"])
write_table(ws2, 1,
            ["SKU编码", "SKU名称", "品类", "渠道编码", "供给渠道", "单位产能成本元", "结算口径"],
            cap_rows, fmts={6: NUM2_FMT},
            widths=[10, 32, 12, 10, 10, 14, 22],
            title=f"{ENTITY} · 附件03 自有/外协产能费率表（{len(cap_rows)}个SKU×渠道）",
            notes=["口径：自有/外协产能成本=供给量×单位产能成本（含材料与加工全口径）；自有产能费月结次月支付，外协产能费交付付清。"])
ws3 = wb.create_sheet("物流费率")
logi_rows = []
for ch in SCH_CODES:
    for c in CATS:
        logi_rows.append([ch, SCH_BY_CODE[ch][1], c[1], LOGI_RATES[(ch, c[0])]])
write_table(ws3, 1, ["渠道编码", "供给渠道", "品类", "物流单价元/件"], logi_rows,
            fmts={4: NUM2_FMT}, widths=[10, 10, 14, 14],
            title=f"{ENTITY} · 附件03 物流费率表（供给渠道×品类，{len(logi_rows)}档）",
            notes=["口径：物流成本=该渠道该品类供给量×对应物流单价；物流费随货发出当月支付。寝居/纸尿裤类体积重货费率更高。"])
ws4 = wb.create_sheet("结算参数")
settle_rows = [
    ["采购预付", "下单日2026-06-03支付采购成本×预付比例", "采购货款", "下单日+账期天数到期支付；到期日≤2026-06-30视为本月支付"],
    ["自有产能费", "按月度产量归集，次月5日前支付，本月不发生现金流出、期末挂应付", "外协产能费", "外协加工费随货交付付清，本月流出"],
    ["物流费", "随货发出当月支付，本月流出", "销售回款", "回款日=销售日+账期天数；销量月内均匀分布"],
    ["本月回款比例", "(30-账期天数)/30；账期0天全额本月回款、账期30天及以上本月零回款", "期末应收", "增量收入×(1-本月回款比例)"],
    ["期末应付", "采购未付货款+自有产能费（月结未付）", "期末库存", "增量库存量×单位库存成本"],
]
write_table(ws4, 1, ["项目", "口径", "项目", "口径"], settle_rows,
            widths=[16, 70, 16, 70],
            title=f"{ENTITY} · 附件03 付款与回款结算参数")
wb.save(os.path.join(ATT, "附件03_供需方案成本费率表.xlsx"))
print("att03 done")

# ============================================================
# 九、附件04 销售毛利与库存基线台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU销售基线"
base_rows = []
for s in SKUS:
    sal_name = SAL_BY_CODE[s["sales_channel"]][1]
    base_rows.append([s["code"], s["name"], s["cat_name"], s["unit"],
                      s["price"], s["cogs"], s["inv_cost"], sal_name,
                      s["coll_days"]])
write_table(ws, 1,
            ["SKU编码", "SKU名称", "品类", "单位", "销售单价元", "单位销售成本元", "单位库存成本元",
             "主销售渠道", "回款账期天数"],
            base_rows,
            fmts={5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 9: INT_FMT},
            widths=[10, 32, 12, 6, 11, 13, 13, 12, 12], bold_last=True,
            title=f"{ENTITY} · 附件04 SKU销售毛利与库存基线（{PLAN_MONTH}）",
            notes=["口径：本表只提供销售单价、单位销售成本、单位库存成本、主销售渠道与回款账期等基线事实；月需求、期初库存与常规在途供给见附件02，基线销量与方案销量须按附件05口径自行计算。单位库存成本为期末库存标准成本计价口径。"])
wb.save(os.path.join(ATT, "附件04_销售毛利与库存基线台账.xlsx"))
print("att04 done")

# ============================================================
# 十、附件05 财务影响评估与风险分级规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "评估公式口径"
formula_rows = [
    ["方案供给量", "各供给渠道计划量合计（件）"],
    ["方案销量", "min(月需求预测, 期初库存+常规在途供给+方案供给量)"],
    ["基线销量", "min(月需求预测, 期初库存+常规在途供给)"],
    ["增量销量", "方案销量-基线销量"],
    ["增量收入", "增量销量×销售单价，ROUND_HALF_UP保留2位"],
    ["方案成本合计", "采购成本+自有产能成本+外协产能成本+物流成本"],
    ["方案单位成本", "方案成本合计÷方案供给量，ROUND_HALF_UP保留4位"],
    ["净财务影响", "增量销量×(销售单价-方案单位成本)，保留2位；负值即方案损益为负"],
    ["净财务影响率", "净财务影响÷增量收入，保留6位小数；增量收入为0时记0"],
    ["期末结余", "期初+常规供给+方案供给-方案销量（件）"],
    ["期末结余率", "期末结余÷月需求预测，保留6位小数"],
    ["需求满足率", "方案销量÷月需求预测，保留6位小数"],
    ["增量库存金额", "(方案供给-增量销量)×单位库存成本，保留2位"],
    ["期末应收", "增量收入×(1-本月回款比例)"],
    ["期末应付", "采购未付货款+自有产能费（月结未付）"],
    ["期末净资金占用", "增量库存金额+期末应收-期末应付，保留2位；负值表示供应商/产能账期形成资金占用为净流入"],
    ["资金占用率", "期末净资金占用÷方案月销售额(方案销量×销售单价)，保留6位小数"],
]
write_table(ws, 1, ["指标", "计算口径"], formula_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件05 财务影响评估公式口径")
ws2 = wb.create_sheet("风险分级阈值")
risk_rows = [
    ["F1 方案损益为负", "净财务影响<0", "权重：直接判高风险", "采购或外协单位成本高于售价的倒挂SKU"],
    ["F2 期末结余率超20%", "期末结余÷月需求预测>20%", "超配积压：结余超当月需求两成", "恰=20%按低档不触发"],
    ["F3 需求满足率低于90%", "方案销量÷月需求预测<90%", "供需缺口：缺口超一成", "恰=90%按低档不触发"],
    ["F4 资金占用率超50%", "期末净资金占用÷方案月销售额>50%", "现金占用：占用超销售额半数", "恰=50%按低档不触发"],
    ["严重超配", "期末结余率>35%", "直接判高风险", "大额库存沉淀"],
    ["严重缺口", "需求满足率<80%", "直接判高风险", "缺口超两成"],
    ["风险等级", "高=任一严重触发或≥3项标记；中=恰2项标记；低=≤1项标记", "得分", "F1-F4各计1分，严重触发直接高"],
]
write_table(ws2, 1, ["风险标记", "触发阈值与口径", "含义", "判例说明"], risk_rows,
            widths=[16, 50, 40, 30],
            title=f"{ENTITY} · 附件05 财务风险分级阈值与判定规则",
            notes=["口径：恰压线一律按低档/不触发判定（严格大于/小于才触发）；风险标记可叠加，等级取最高。"])
ws3 = wb.create_sheet("闭合校验口径")
cl_rows = [
    ["供给量闭合", "供给明细行合计=SKU供给合计=品类供给合计=全公司方案供给量"],
    ["成本闭合", "明细行成本合计=采购+产能+物流三段=SKU层=品类层=全公司，差异=0.00元"],
    ["销量闭合", "方案销量合计=SKU层=品类层；增量销量合计=SKU层=品类层"],
    ["毛利闭合", "增量收入/净财务影响SKU层合计=品类层合计=全公司合计"],
    ["现金流闭合", "本月流出/流入/期末应收/应付/净占用各分项合计=SKU层合计=全公司合计"],
    ["库存闭合", "期末结余合计=SKU层=品类层；增量库存金额合计一致"],
    ["风险闭合", "高+中+低风险SKU数=24；各标记触发数合计与逐SKU标记一致"],
    ["容差", "金额容差0.005元（2位小数ROUND_HALF_UP后必须为0.00）；比率6位小数"],
]
write_table(ws3, 1, ["校验主题", "闭合口径"], cl_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件05 归集闭合校验口径")
ws4 = wb.create_sheet("整改建议分类")
advice_rows = [
    ["F1 方案损益为负", "核查供给渠道倒挂原因（采购价/外协费>售价），重谈采购价或调整渠道结构，必要时下架该SKU供给", "商品企划+采购", "方案执行前"],
    ["F2 期末结余率超20%", "下调方案供给量至覆盖缺口，或启用去化渠道（渠道清仓/组合搭赠），避免库存沉淀", "供应链计划", "7天内"],
    ["F3 需求满足率低于90%", "补充供给缺口或接受缺货并评估缺口损失，缺口SKU优先保障", "供应链计划", "7天内"],
    ["F4 资金占用率超50%", "优化付款节奏（拉长账期/降低预付），或压缩供给规模控制营运资金", "财务共享中心", "14天内"],
    ["严重超配/缺口", "直接上会调整方案，超配SKU冻结新增供给、缺口SKU紧急补货评审", "经营会", "3天内"],
    ["整体评级", "高风险占比>25%或总净影响<0时建议方案暂缓执行并重编", "经营会", "执行前"],
]
write_table(ws4, 1, ["风险情形", "处置建议", "责任岗位", "时限"], advice_rows,
            widths=[18, 80, 16, 10],
            title=f"{ENTITY} · 附件05 财务风险整改建议分类")
wb.save(os.path.join(ATT, "附件05_财务影响评估与风险分级规范.xlsx"))
print("att05 done")

# ============================================================
# 十一、交付物：供需方案财务影响评估底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "财务评估结论总览"
ws_cost = wb.create_sheet("SKU成本三段测算")
ws_margin = wb.create_sheet("毛利影响测算")
ws_cash = wb.create_sheet("现金流占用测算")
ws_cat = wb.create_sheet("品类汇总分析")
ws_risk = wb.create_sheet("财务风险分级矩阵")
ws_close = wb.create_sheet("归集闭合校验")
ws_rep = wb.create_sheet("财务评估报告与建议")

COST_S = "'SKU成本三段测算'"
MARGIN_S = "'毛利影响测算'"
CASH_S = "'现金流占用测算'"
CAT_S = "'品类汇总分析'"
RISK_S = "'财务风险分级矩阵'"
CLOSE_S = "'归集闭合校验'"

# ---- Sheet2 方案行明细与SKU成本三段测算 ----
LD_FIRST = 4
LD_LAST = LD_FIRST + N_PLAN_LINES - 1
LD_TOT = LD_LAST + 1
SC_FIRST = LD_TOT + 4
SC_LAST = SC_FIRST + len(SKUS) - 1
SC_TOT = SC_LAST + 1

ws_cost.cell(row=1, column=1,
             value=f"{ENTITY} · 供需方案成本三段测算（{N_PLAN_LINES}条方案行，{len(SKUS)}个SKU）").font = TITLE_FONT
ws_cost.merge_cells(start_row=1, start_column=1, end_row=1, end_column=17)
ld_head = ["方案行号", "SKU编码", "SKU名称", "品类", "渠道编码", "供给渠道",
           "计划供给量", "单位供给成本元", "供给成本元", "物流单价元/件",
           "物流成本元", "行成本合计元", "供给成本归属段"]
for c, h in enumerate(ld_head, 1):
    put(ws_cost, 3, c, h, bold=True, fill=HDR_FILL)
for i, (s, ch, qty) in enumerate(PLAN_LINES, LD_FIRST):
    line_no = f"SP-{i - LD_FIRST + 1:03d}"
    unit = s["costs"][ch]
    supply = q2(D(qty) * unit)
    logi_rate = LOGI_RATES[(ch, s["cat"])]
    logi = q2(D(qty) * logi_rate)
    line_total = q2(supply + logi)
    seg = "采购成本" if ch == "PUR" else ("自有产能成本" if ch == "SELF" else "外协产能成本")
    vals = [
        line_no, s["code"], s["name"], s["cat_name"], ch, SCH_BY_CODE[ch][1], qty, unit,
        (f"=ROUND(G{i}*H{i},2)", supply),
        logi_rate,
        (f"=ROUND(G{i}*J{i},2)", logi),
        (f"=ROUND(I{i}+K{i},2)", line_total),
        (f'=IF(E{i}="PUR","采购成本",IF(E{i}="SELF","自有产能成本","外协产能成本"))', seg),
    ]
    fmts = {7: INT_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT, 11: NUM2_FMT, 12: NUM2_FMT}
    for c, v in enumerate(vals, 1):
        put(ws_cost, i, c, v, fmt=fmts.get(c))
# 方案行合计
put(ws_cost, LD_TOT, 1, "方案行合计", bold=True)
for col, cache, fmt in [
    (7, TOTAL["Q"], INT_FMT),
    (9, q2(TOTAL["purchase"] + TOTAL["self"] + TOTAL["out"]), NUM2_FMT),
    (11, TOTAL["logi"], NUM2_FMT),
    (12, TOTAL["plan_cost"], NUM2_FMT),
]:
    letter = get_column_letter(col)
    put(ws_cost, LD_TOT, col,
        (f"=SUM({letter}{LD_FIRST}:{letter}{LD_LAST})", cache), fmt=fmt, bold=True)
for col in (2, 3, 4, 5, 6, 8, 10, 13):
    put(ws_cost, LD_TOT, col, "", bold=True)

# SKU成本汇总小节
sec_row = LD_TOT + 2
ws_cost.cell(row=sec_row, column=1, value="SKU成本汇总（由上方方案行SUMIFS归集）").font = TITLE_FONT
ws_cost.merge_cells(start_row=sec_row, start_column=1, end_row=sec_row, end_column=17)
sc_head = ["SKU编码", "SKU名称", "品类", "方案供给量", "采购成本元", "自有产能成本元",
           "外协产能成本元", "产能成本小计元", "物流成本元", "方案成本合计元",
           "方案单位成本元/件", "采购成本占比", "产能成本占比", "物流成本占比",
           "主导成本段", "供给行数", "行成本勾稽差元"]
for c, h in enumerate(sc_head, 1):
    put(ws_cost, SC_FIRST - 1, c, h, bold=True, fill=HDR_FILL)

RG = lambda col: f"${col}${LD_FIRST}:${col}${LD_LAST}"
for ri, s in enumerate(SKUS, SC_FIRST):
    cap_cost = q2(s["self_cost"] + s["out_cost"])
    p_ratio = ratio6(s["purchase_cost"], s["plan_cost"])
    cap_ratio_cost = ratio6(cap_cost, s["plan_cost"])
    l_ratio = ratio6(s["logi_cost"], s["plan_cost"])
    if s["purchase_cost"] >= cap_cost and s["purchase_cost"] >= s["logi_cost"]:
        dominant = "采购主导"
    elif cap_cost >= s["logi_cost"]:
        dominant = "产能主导"
    else:
        dominant = "物流主导"
    line_total_sum = q2(sum(l["total"] for l in s["line_costs"]))
    close_diff = q2(s["plan_cost"] - line_total_sum)
    sku_crit = f'"{s["code"]}"'
    vals = [
        s["code"], s["name"], s["cat_name"],
        (f"=SUMIFS({RG('G')},{RG('B')},{sku_crit})", s["Q_total"]),
        (f"=SUMIFS({RG('I')},{RG('B')},{sku_crit},{RG('E')},\"PUR\")", s["purchase_cost"]),
        (f"=SUMIFS({RG('I')},{RG('B')},{sku_crit},{RG('E')},\"SELF\")", s["self_cost"]),
        (f"=SUMIFS({RG('I')},{RG('B')},{sku_crit},{RG('E')},\"OUT\")", s["out_cost"]),
        (f"=ROUND(F{ri}+G{ri},2)", cap_cost),
        (f"=SUMIFS({RG('K')},{RG('B')},{sku_crit})", s["logi_cost"]),
        (f"=ROUND(E{ri}+H{ri}+I{ri},2)", s["plan_cost"]),
        (f"=IF(D{ri}>0,ROUND(J{ri}/D{ri},4),0)", s["plan_unit_cost"]),
        (f"=IF(J{ri}>0,ROUND(E{ri}/J{ri},6),0)", p_ratio),
        (f"=IF(J{ri}>0,ROUND(H{ri}/J{ri},6),0)", cap_ratio_cost),
        (f"=IF(J{ri}>0,ROUND(I{ri}/J{ri},6),0)", l_ratio),
        (f"=IF(AND(L{ri}>=M{ri},L{ri}>=N{ri}),\"采购主导\",IF(M{ri}>=N{ri},\"产能主导\",\"物流主导\"))", dominant),
        (f"=COUNTIFS({RG('B')},{sku_crit})", len(s["lines"])),
        (f"=ROUND(J{ri}-SUMIFS({RG('L')},{RG('B')},{sku_crit}),2)", close_diff),
    ]
    fmts = {4: INT_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT,
            9: NUM2_FMT, 10: NUM2_FMT, 11: NUM4_FMT, 12: PCT6_FMT,
            13: PCT6_FMT, 14: PCT6_FMT, 16: INT_FMT, 17: NUM2_FMT}
    for c, v in enumerate(vals, 1):
        put(ws_cost, ri, c, v, fmt=fmts.get(c))

put(ws_cost, SC_TOT, 1, "全公司合计", bold=True)
company_cap_cost = q2(TOTAL["self"] + TOTAL["out"])
company_unit_cost = q4(TOTAL["plan_cost"] / D(TOTAL["Q"]))
company_cost_ratios = [
    ratio6(TOTAL["purchase"], TOTAL["plan_cost"]),
    ratio6(company_cap_cost, TOTAL["plan_cost"]),
    ratio6(TOTAL["logi"], TOTAL["plan_cost"]),
]
sc_total_defs = [
    (4, TOTAL["Q"], INT_FMT),
    (5, TOTAL["purchase"], NUM2_FMT),
    (6, TOTAL["self"], NUM2_FMT),
    (7, TOTAL["out"], NUM2_FMT),
    (8, company_cap_cost, NUM2_FMT),
    (9, TOTAL["logi"], NUM2_FMT),
    (10, TOTAL["plan_cost"], NUM2_FMT),
    (11, company_unit_cost, NUM4_FMT),
    (12, company_cost_ratios[0], PCT6_FMT),
    (13, company_cost_ratios[1], PCT6_FMT),
    (14, company_cost_ratios[2], PCT6_FMT),
    (16, N_PLAN_LINES, INT_FMT),
    (17, Decimal("0.00"), NUM2_FMT),
]
for col, cache, fmt in sc_total_defs:
    letter = get_column_letter(col)
    if col == 11:
        formula = f"=IF(D{SC_TOT}>0,ROUND(J{SC_TOT}/D{SC_TOT},4),0)"
    elif col == 12:
        formula = f"=IF(J{SC_TOT}>0,ROUND(E{SC_TOT}/J{SC_TOT},6),0)"
    elif col == 13:
        formula = f"=IF(J{SC_TOT}>0,ROUND(H{SC_TOT}/J{SC_TOT},6),0)"
    elif col == 14:
        formula = f"=IF(J{SC_TOT}>0,ROUND(I{SC_TOT}/J{SC_TOT},6),0)"
    else:
        formula = f"=SUM({letter}{SC_FIRST}:{letter}{SC_LAST})"
    put(ws_cost, SC_TOT, col, (formula, cache), fmt=fmt, bold=True)
put(ws_cost, SC_TOT, 15,
    (f'=IF(AND(L{SC_TOT}>=M{SC_TOT},L{SC_TOT}>=N{SC_TOT}),"采购主导",IF(M{SC_TOT}>=N{SC_TOT},"产能主导","物流主导"))',
     "采购主导" if TOTAL["purchase"] >= company_cap_cost and TOTAL["purchase"] >= TOTAL["logi"] else (
         "产能主导" if company_cap_cost >= TOTAL["logi"] else "物流主导")), bold=True)
autowidth(ws_cost, [10, 10, 32, 12, 10, 10, 11, 13, 13, 12, 13, 13, 14,
                    12, 12, 12, 12])
wrap_all(ws_cost)
print("cost sheet done")

# ---- Sheet3 毛利影响测算 ----
M_FIRST = 4
M_LAST = M_FIRST + len(SKUS) - 1
M_TOT = M_LAST + 1
TOTAL_DEMAND_QTY = sum(s["demand"] for s in SKUS)
TOTAL_AVAIL_QTY = sum(s["avail"] for s in SKUS)
TOTAL_SALES_QTY = sum(s["sales"] for s in SKUS)
TOTAL_BASE_SALES_QTY = sum(s["base_sales"] for s in SKUS)
TOTAL_END_INV_QTY = sum(s["end_inv"] for s in SKUS)
TOTAL_DINV_QTY = sum(s["d_inv"] for s in SKUS)

ws_margin.cell(row=1, column=1,
               value=f"{ENTITY} · 供需方案毛利影响测算（{len(SKUS)}个SKU，{PLAN_MONTH}）").font = TITLE_FONT
ws_margin.merge_cells(start_row=1, start_column=1, end_row=1, end_column=24)
m_head = ["SKU编码", "SKU名称", "品类", "月需求预测", "期初库存", "常规在途供给",
          "方案供给量", "可供总量", "方案销量", "基线销量", "增量销量",
          "销售单价元", "单位销售成本元", "方案单位成本元/件", "增量收入元",
          "标准增量毛利元", "成本差异影响元", "净财务影响元", "净财务影响率",
          "需求满足率", "期末结余件", "期末结余率", "增量库存件", "售价倒挂标记"]
for c, h in enumerate(m_head, 1):
    put(ws_margin, 3, c, h, bold=True, fill=HDR_FILL)
for ri, s in enumerate(SKUS, M_FIRST):
    cost_ri = SC_FIRST + s["idx"]
    vals = [
        s["code"], s["name"], s["cat_name"], s["demand"], s["opening"], s["baseline"],
        (f"={COST_S}!D{cost_ri}", s["Q_total"]),
        (f"=E{ri}+F{ri}+G{ri}", s["avail"]),
        (f"=MIN(D{ri},H{ri})", s["sales"]),
        (f"=MIN(D{ri},E{ri}+F{ri})", s["base_sales"]),
        (f"=I{ri}-J{ri}", s["d_qty"]),
        s["price"], s["cogs"],
        (f"={COST_S}!K{cost_ri}", s["plan_unit_cost"]),
        (f"=ROUND(K{ri}*L{ri},2)", s["incr_rev"]),
        (f"=ROUND(K{ri}*(L{ri}-M{ri}),2)", s["std_gp"]),
        (f"=ROUND(K{ri}*(N{ri}-M{ri}),2)", s["cost_diff"]),
        (f"=ROUND(K{ri}*(L{ri}-N{ri}),2)", s["net_impact"]),
        (f"=IF(O{ri}>0,ROUND(R{ri}/O{ri},6),0)", s["net_rate"]),
        (f"=IF(D{ri}>0,ROUND(I{ri}/D{ri},6),0)", s["cover_rate"]),
        (f"=H{ri}-I{ri}", s["end_inv"]),
        (f"=IF(D{ri}>0,ROUND(U{ri}/D{ri},6),0)", s["over_rate"]),
        (f"=G{ri}-K{ri}", s["d_inv"]),
        (f"=IF(N{ri}>L{ri},\"售价倒挂\",\"正常\")", "售价倒挂" if s["plan_unit_cost"] > s["price"] else "正常"),
    ]
    fmts = {4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT,
            9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: NUM2_FMT, 13: NUM2_FMT,
            14: NUM4_FMT, 15: NUM2_FMT, 16: NUM2_FMT, 17: NUM2_FMT,
            18: NUM2_FMT, 19: PCT6_FMT, 20: PCT6_FMT, 21: INT_FMT,
            22: PCT6_FMT, 23: INT_FMT}
    for c, v in enumerate(vals, 1):
        put(ws_margin, ri, c, v, fmt=fmts.get(c))
put(ws_margin, M_TOT, 1, "全公司合计", bold=True)
margin_total_defs = [
    (4, TOTAL_DEMAND_QTY, INT_FMT), (5, sum(s["opening"] for s in SKUS), INT_FMT),
    (6, sum(s["baseline"] for s in SKUS), INT_FMT), (7, TOTAL["Q"], INT_FMT),
    (8, TOTAL_AVAIL_QTY, INT_FMT), (9, TOTAL_SALES_QTY, INT_FMT),
    (10, TOTAL_BASE_SALES_QTY, INT_FMT), (11, TOTAL["dV"], INT_FMT),
    (15, TOTAL["dR"], NUM2_FMT), (16, TOTAL["std_gp"], NUM2_FMT),
    (17, q2(sum(s["cost_diff"] for s in SKUS)), NUM2_FMT),
    (18, TOTAL["net"], NUM2_FMT), (21, TOTAL_END_INV_QTY, INT_FMT),
    (23, TOTAL_DINV_QTY, INT_FMT),
]
for col, cache, fmt in margin_total_defs:
    letter = get_column_letter(col)
    put(ws_margin, M_TOT, col,
        (f"=SUM({letter}{M_FIRST}:{letter}{M_LAST})", cache), fmt=fmt, bold=True)
put(ws_margin, M_TOT, 19,
    (f"=IF(O{M_TOT}>0,ROUND(R{M_TOT}/O{M_TOT},6),0)", ratio6(TOTAL["net"], TOTAL["dR"])),
    fmt=PCT6_FMT, bold=True)
put(ws_margin, M_TOT, 20,
    (f"=IF(D{M_TOT}>0,ROUND(I{M_TOT}/D{M_TOT},6),0)", ratio6(TOTAL_SALES_QTY, TOTAL_DEMAND_QTY)),
    fmt=PCT6_FMT, bold=True)
put(ws_margin, M_TOT, 22,
    (f"=IF(D{M_TOT}>0,ROUND(U{M_TOT}/D{M_TOT},6),0)", ratio6(TOTAL_END_INV_QTY, TOTAL_DEMAND_QTY)),
    fmt=PCT6_FMT, bold=True)
put(ws_margin, M_TOT, 24,
    (f"=COUNTIF(X{M_FIRST}:X{M_LAST},\"售价倒挂\")",
     sum(1 for s in SKUS if s["plan_unit_cost"] > s["price"])), fmt=INT_FMT, bold=True)
autowidth(ws_margin, [10, 32, 12, 11, 10, 12, 11, 10, 10, 10, 10,
                      11, 13, 14, 13, 14, 14, 13, 12, 12, 11, 12, 11, 12])
wrap_all(ws_margin)
print("margin sheet done")

# ---- Sheet4 现金流占用测算 ----
CF_FIRST = 4
CF_LAST = CF_FIRST + len(SKUS) - 1
CF_TOT = CF_LAST + 1
ws_cash.cell(row=1, column=1,
             value=f"{ENTITY} · 供需方案现金流占用测算（{len(SKUS)}个SKU，{PLAN_MONTH}）").font = TITLE_FONT
ws_cash.merge_cells(start_row=1, start_column=1, end_row=1, end_column=29)
cf_head = ["SKU编码", "SKU名称", "品类", "采购成本元", "自有产能成本元", "外协产能成本元",
           "物流成本元", "预付比例", "采购预付元", "采购账期天数", "本月到期标识",
           "本月支付采购款元", "期末采购未付元", "本月现金流出元", "增量收入元",
           "销售回款账期天数", "本月回款比例", "本月现金流入元", "期末应收元",
           "期末应付元", "增量库存件", "单位库存成本元", "增量库存金额元",
           "期末净资金占用元", "方案月销售额元", "资金占用率", "本月净现金流出元",
           "账期边界提示", "采购月末到期标识"]
for c, h in enumerate(cf_head, 1):
    put(ws_cash, 3, c, h, bold=True, fill=HDR_FILL)
MONTH_END_PURCHASE_CNT = sum(
    1 for s in SKUS
    if s["purchase_cost"] > 0 and s["pur"] and ORDER_DAY + s["pur"]["terms"] == MONTH_DAYS)
for ri, s in enumerate(SKUS, CF_FIRST):
    cost_ri = SC_FIRST + s["idx"]
    margin_ri = M_FIRST + s["idx"]
    prepay = s["pur"].get("prepay") if s["pur"] else Decimal("0")
    terms = s["pur"].get("terms") if s["pur"] else 0
    in_month_eff = 1 if s["purchase_cost"] > 0 and ORDER_DAY + terms <= MONTH_DAYS else 0
    if s["coll_days"] >= MONTH_DAYS:
        term_note = "本月零回款"
    elif s["purchase_cost"] > 0 and ORDER_DAY + terms == MONTH_DAYS:
        term_note = "采购款恰月末到期"
    else:
        term_note = "常规"
    vals = [
        s["code"], s["name"], s["cat_name"],
        (f"={COST_S}!E{cost_ri}", s["purchase_cost"]),
        (f"={COST_S}!F{cost_ri}", s["self_cost"]),
        (f"={COST_S}!G{cost_ri}", s["out_cost"]),
        (f"={COST_S}!I{cost_ri}", s["logi_cost"]),
        prepay,
        (f"=ROUND(D{ri}*H{ri},2)", s["prepay_amt"]),
        terms,
        (f"=IF(D{ri}=0,0,IF({ORDER_DAY}+J{ri}<={MONTH_DAYS},1,0))", in_month_eff),
        (f"=ROUND(D{ri}*(1-H{ri})*K{ri},2)", s["credit_paid"]),
        (f"=ROUND(D{ri}*(1-H{ri})*(1-K{ri}),2)", s["purchase_unpaid"]),
        (f"=ROUND(I{ri}+L{ri}+F{ri}+G{ri},2)", s["outflow"]),
        (f"={MARGIN_S}!O{margin_ri}", s["incr_rev"]),
        s["coll_days"],
        (f"=MAX(({MONTH_DAYS}-P{ri})/{MONTH_DAYS},0)", s["collect_frac"]),
        (f"=ROUND(O{ri}*Q{ri},2)", s["inflow"]),
        (f"=ROUND(O{ri}-R{ri},2)", s["recv"]),
        (f"=ROUND(M{ri}+E{ri},2)", s["payable"]),
        (f"={MARGIN_S}!W{margin_ri}", s["d_inv"]),
        s["inv_cost"],
        (f"=ROUND(U{ri}*V{ri},2)", s["inv_amt"]),
        (f"=ROUND(W{ri}+S{ri}-T{ri},2)", s["net_cap"]),
        (f"=ROUND({MARGIN_S}!I{margin_ri}*{MARGIN_S}!L{margin_ri},2)", s["sales_amt"]),
        (f"=IF(Y{ri}>0,ROUND(X{ri}/Y{ri},6),0)", s["cap_ratio"]),
        (f"=ROUND(N{ri}-R{ri},2)", s["month_net_cash"]),
        (f"=IF(P{ri}>={MONTH_DAYS},\"本月零回款\",IF(AND(D{ri}>0,{ORDER_DAY}+J{ri}={MONTH_DAYS}),\"采购款恰月末到期\",\"常规\"))", term_note),
        (f"=IF(AND(D{ri}>0,{ORDER_DAY}+J{ri}={MONTH_DAYS}),1,0)",
         1 if s["purchase_cost"] > 0 and ORDER_DAY + terms == MONTH_DAYS else 0),
    ]
    fmts = {4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: PCT2_FMT,
            9: NUM2_FMT, 10: INT_FMT, 11: INT_FMT, 12: NUM2_FMT, 13: NUM2_FMT,
            14: NUM2_FMT, 15: NUM2_FMT, 16: INT_FMT, 17: PCT6_FMT,
            18: NUM2_FMT, 19: NUM2_FMT, 20: NUM2_FMT, 21: INT_FMT,
            22: NUM2_FMT, 23: NUM2_FMT, 24: NUM2_FMT, 25: NUM2_FMT,
            26: PCT6_FMT, 27: NUM2_FMT, 29: INT_FMT}
    for c, v in enumerate(vals, 1):
        put(ws_cash, ri, c, v, fmt=fmts.get(c))

put(ws_cash, CF_TOT, 1, "全公司合计", bold=True)
TOTAL_PREPAY = q2(sum(s["prepay_amt"] for s in SKUS))
TOTAL_CREDIT_PAID = q2(sum(s["credit_paid"] for s in SKUS))
TOTAL_PURCHASE_UNPAID = q2(sum(s["purchase_unpaid"] for s in SKUS))
TOTAL_MONTH_NET_CASH = q2(sum(s["month_net_cash"] for s in SKUS))
cash_total_defs = [
    (4, TOTAL["purchase"], NUM2_FMT), (5, TOTAL["self"], NUM2_FMT),
    (6, TOTAL["out"], NUM2_FMT), (7, TOTAL["logi"], NUM2_FMT),
    (9, TOTAL_PREPAY, NUM2_FMT), (12, TOTAL_CREDIT_PAID, NUM2_FMT),
    (13, TOTAL_PURCHASE_UNPAID, NUM2_FMT), (14, TOTAL["outflow"], NUM2_FMT),
    (15, TOTAL["dR"], NUM2_FMT), (18, TOTAL["inflow"], NUM2_FMT),
    (19, TOTAL["recv"], NUM2_FMT), (20, TOTAL["payable"], NUM2_FMT),
    (21, TOTAL_DINV_QTY, INT_FMT), (23, TOTAL["inv"], NUM2_FMT),
    (24, TOTAL["net_cap"], NUM2_FMT), (25, TOTAL["sales"], NUM2_FMT),
    (27, TOTAL_MONTH_NET_CASH, NUM2_FMT), (29, MONTH_END_PURCHASE_CNT, INT_FMT),
]
for col, cache, fmt in cash_total_defs:
    letter = get_column_letter(col)
    put(ws_cash, CF_TOT, col,
        (f"=SUM({letter}{CF_FIRST}:{letter}{CF_LAST})", cache), fmt=fmt, bold=True)
put(ws_cash, CF_TOT, 17,
    (f"=IF(O{CF_TOT}>0,ROUND(R{CF_TOT}/O{CF_TOT},6),0)", ratio6(TOTAL["inflow"], TOTAL["dR"])),
    fmt=PCT6_FMT, bold=True)
put(ws_cash, CF_TOT, 26,
    (f"=IF(Y{CF_TOT}>0,ROUND(X{CF_TOT}/Y{CF_TOT},6),0)", ratio6(TOTAL["net_cap"], TOTAL["sales"])),
    fmt=PCT6_FMT, bold=True)
put(ws_cash, CF_TOT, 28,
    (f"=COUNTIF(AB{CF_FIRST}:AB{CF_LAST},\"本月零回款\")",
     sum(1 for s in SKUS if s["coll_days"] >= MONTH_DAYS)), fmt=INT_FMT, bold=True)
autowidth(ws_cash, [10, 32, 12, 13, 14, 14, 13, 10, 13, 12, 12, 14, 14,
                    14, 13, 14, 12, 13, 13, 13, 11, 13, 14, 15, 14, 12, 15, 16, 15])
wrap_all(ws_cash)
print("cash sheet done")

# ---- Sheet5 品类汇总分析 ----
CA_FIRST = 4
CA_LAST = CA_FIRST + len(CATS) - 1
CA_TOT = CA_LAST + 1
ws_cat.cell(row=1, column=1,
            value=f"{ENTITY} · 品类财务影响汇总分析（{len(CATS)}个品类）").font = TITLE_FONT
ws_cat.merge_cells(start_row=1, start_column=1, end_row=1, end_column=23)
ca_head = ["品类", "SKU数", "方案供给量", "采购成本元", "产能成本元", "物流成本元",
           "方案成本合计元", "增量销量", "增量收入元", "标准增量毛利元",
           "成本差异影响元", "净财务影响元", "本月现金流出元", "本月现金流入元",
           "期末应收元", "期末应付元", "增量库存金额元", "期末净资金占用元",
           "方案月销售额元", "资金占用率", "高风险SKU数", "中风险SKU数", "低风险SKU数"]
for c, h in enumerate(ca_head, 1):
    put(ws_cat, 3, c, h, bold=True, fill=HDR_FILL)

COST_CAT_R = f"{COST_S}!$C${SC_FIRST}:$C${SC_LAST}"
COST_VAL_R = lambda col: f"{COST_S}!${col}${SC_FIRST}:${col}${SC_LAST}"
MARG_CAT_R = f"{MARGIN_S}!$C${M_FIRST}:$C${M_LAST}"
MARG_VAL_R = lambda col: f"{MARGIN_S}!${col}${M_FIRST}:${col}${M_LAST}"
CASH_CAT_R = f"{CASH_S}!$C${CF_FIRST}:$C${CF_LAST}"
CASH_VAL_R = lambda col: f"{CASH_S}!${col}${CF_FIRST}:${col}${CF_LAST}"
RISK_CAT_R = f"{RISK_S}!$C$4:$C${3 + len(SKUS)}"
RISK_GRADE_R = f"{RISK_S}!$N$4:$N${3 + len(SKUS)}"


def sum_cat_key(cat_code, key):
    return q2(sum(s[key] for s in SKUS if s["cat"] == cat_code))


for ri, cat in enumerate(CATS, CA_FIRST):
    ccode, cname = cat[0], cat[1]
    ca = CAT_AGG[ccode]
    cap_cost = q2(ca["self"] + ca["out"])
    cost_diff_cat = sum_cat_key(ccode, "cost_diff")
    cat_sales_qty = sum(s["sales"] for s in SKUS if s["cat"] == ccode)
    cat_crit = f'"{cname}"'
    vals = [
        cname,
        (f"=COUNTIFS({MARG_CAT_R},{cat_crit})", ca["n"]),
        (f"=SUMIFS({COST_VAL_R('D')},{COST_CAT_R},{cat_crit})", ca["Q"]),
        (f"=SUMIFS({COST_VAL_R('E')},{COST_CAT_R},{cat_crit})", ca["purchase"]),
        (f"=SUMIFS({COST_VAL_R('H')},{COST_CAT_R},{cat_crit})", cap_cost),
        (f"=SUMIFS({COST_VAL_R('I')},{COST_CAT_R},{cat_crit})", ca["logi"]),
        (f"=SUMIFS({COST_VAL_R('J')},{COST_CAT_R},{cat_crit})", ca["plan_cost"]),
        (f"=SUMIFS({MARG_VAL_R('K')},{MARG_CAT_R},{cat_crit})", ca["dV"]),
        (f"=SUMIFS({MARG_VAL_R('O')},{MARG_CAT_R},{cat_crit})", ca["dR"]),
        (f"=SUMIFS({MARG_VAL_R('P')},{MARG_CAT_R},{cat_crit})", ca["std_gp"]),
        (f"=SUMIFS({MARG_VAL_R('Q')},{MARG_CAT_R},{cat_crit})", cost_diff_cat),
        (f"=SUMIFS({MARG_VAL_R('R')},{MARG_CAT_R},{cat_crit})", ca["net"]),
        (f"=SUMIFS({CASH_VAL_R('N')},{CASH_CAT_R},{cat_crit})", ca["outflow"]),
        (f"=SUMIFS({CASH_VAL_R('R')},{CASH_CAT_R},{cat_crit})", ca["inflow"]),
        (f"=SUMIFS({CASH_VAL_R('S')},{CASH_CAT_R},{cat_crit})", ca["recv"]),
        (f"=SUMIFS({CASH_VAL_R('T')},{CASH_CAT_R},{cat_crit})", ca["payable"]),
        (f"=SUMIFS({CASH_VAL_R('W')},{CASH_CAT_R},{cat_crit})", ca["inv"]),
        (f"=SUMIFS({CASH_VAL_R('X')},{CASH_CAT_R},{cat_crit})", ca["net_cap"]),
        (f"=SUMIFS({CASH_VAL_R('Y')},{CASH_CAT_R},{cat_crit})", ca["sales"]),
        (f"=IF(S{ri}>0,ROUND(R{ri}/S{ri},6),0)", ratio6(ca["net_cap"], ca["sales"])),
        (f"=COUNTIFS({RISK_CAT_R},{cat_crit},{RISK_GRADE_R},\"高\")",
         sum(1 for s in SKUS if s["cat"] == ccode and s["risk_grade"] == "高")),
        (f"=COUNTIFS({RISK_CAT_R},{cat_crit},{RISK_GRADE_R},\"中\")",
         sum(1 for s in SKUS if s["cat"] == ccode and s["risk_grade"] == "中")),
        (f"=COUNTIFS({RISK_CAT_R},{cat_crit},{RISK_GRADE_R},\"低\")",
         sum(1 for s in SKUS if s["cat"] == ccode and s["risk_grade"] == "低")),
    ]
    fmts = {2: INT_FMT, 3: INT_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT,
            7: NUM2_FMT, 8: INT_FMT, 9: NUM2_FMT, 10: NUM2_FMT, 11: NUM2_FMT,
            12: NUM2_FMT, 13: NUM2_FMT, 14: NUM2_FMT, 15: NUM2_FMT,
            16: NUM2_FMT, 17: NUM2_FMT, 18: NUM2_FMT, 19: NUM2_FMT,
            20: PCT6_FMT, 21: INT_FMT, 22: INT_FMT, 23: INT_FMT}
    for c, v in enumerate(vals, 1):
        put(ws_cat, ri, c, v, fmt=fmts.get(c))

put(ws_cat, CA_TOT, 1, "全公司合计", bold=True)
cat_total_values = {
    2: len(SKUS), 3: TOTAL["Q"], 4: TOTAL["purchase"], 5: company_cap_cost,
    6: TOTAL["logi"], 7: TOTAL["plan_cost"], 8: TOTAL["dV"], 9: TOTAL["dR"],
    10: TOTAL["std_gp"], 11: q2(sum(s["cost_diff"] for s in SKUS)),
    12: TOTAL["net"], 13: TOTAL["outflow"], 14: TOTAL["inflow"],
    15: TOTAL["recv"], 16: TOTAL["payable"], 17: TOTAL["inv"],
    18: TOTAL["net_cap"], 19: TOTAL["sales"],
    21: GRADE_CNT["高"], 22: GRADE_CNT["中"], 23: GRADE_CNT["低"],
}
for col, cache in cat_total_values.items():
    letter = get_column_letter(col)
    fmt = PCT6_FMT if col == 20 else (INT_FMT if col in (2, 3, 8, 21, 22, 23) else NUM2_FMT)
    put(ws_cat, CA_TOT, col,
        (f"=SUM({letter}{CA_FIRST}:{letter}{CA_LAST})", cache), fmt=fmt, bold=True)
put(ws_cat, CA_TOT, 20,
    (f"=IF(S{CA_TOT}>0,ROUND(R{CA_TOT}/S{CA_TOT},6),0)", ratio6(TOTAL["net_cap"], TOTAL["sales"])),
    fmt=PCT6_FMT, bold=True)
autowidth(ws_cat, [14, 8, 11, 13, 13, 13, 14, 10, 13, 14, 14, 13,
                   14, 14, 13, 13, 14, 15, 14, 12, 11, 11, 11])
wrap_all(ws_cat)
print("category sheet done")

# ---- Sheet6 财务风险分级矩阵 ----
RK_FIRST = 4
RK_LAST = RK_FIRST + len(SKUS) - 1
RSM_HEAD = RK_LAST + 3
RSM_FIRST = RSM_HEAD + 2
ws_risk.cell(row=1, column=1,
             value=f"{ENTITY} · 财务风险分级矩阵（{len(SKUS)}个SKU）").font = TITLE_FONT
ws_risk.merge_cells(start_row=1, start_column=1, end_row=1, end_column=16)
rk_head = ["SKU编码", "SKU名称", "品类", "净财务影响元", "期末结余率", "需求满足率",
           "资金占用率", "F1损益为负", "F2结余率超20%", "F3满足率低于90%",
           "F4资金占用率超50%", "风险得分", "严重触发", "风险等级", "风险标记", "整改建议"]
for c, h in enumerate(rk_head, 1):
    put(ws_risk, 3, c, h, bold=True, fill=HDR_FILL)


def risk_advice(s):
    advice = []
    if s["f1"]:
        advice.append("核查采购/外协成本倒挂，重谈价格或缩减该SKU方案供给")
    if s["f2"]:
        if D(s["over_rate"]) > RISK_OVER_SEVERE:
            advice.append("冻结新增供给，按缺口重算方案量并制定去化节奏")
        else:
            advice.append("下调供给量或启用去化渠道，控制期末库存沉淀")
    if s["f3"]:
        if D(s["cover_rate"]) < RISK_COVER_SEVERE:
            advice.append("紧急补货评审，优先保障缺口SKU供给并评估缺货损失")
        else:
            advice.append("补充供给缺口或明确接受缺货的经营决策")
    if s["f4"]:
        advice.append("优化付款节奏、降低预付或压缩供给规模，控制营运资金占用")
    if not advice:
        advice.append("按既定方案执行，月度复核成本、库存与回款偏差")
    return "；".join(advice) + "。"


for ri, s in enumerate(SKUS, RK_FIRST):
    margin_ri = M_FIRST + s["idx"]
    cash_ri = CF_FIRST + s["idx"]
    severe_flag = 1 if (s["f1"] or D(s["over_rate"]) > RISK_OVER_SEVERE or D(s["cover_rate"]) < RISK_COVER_SEVERE) else 0
    vals = [
        s["code"], s["name"], s["cat_name"],
        (f"={MARGIN_S}!R{margin_ri}", s["net_impact"]),
        (f"={MARGIN_S}!V{margin_ri}", s["over_rate"]),
        (f"={MARGIN_S}!T{margin_ri}", s["cover_rate"]),
        (f"={CASH_S}!Z{cash_ri}", s["cap_ratio"]),
        (f"=IF(D{ri}<0,1,0)", int(s["f1"])),
        (f"=IF(E{ri}>{RISK_OVER_RATIO},1,0)", int(s["f2"])),
        (f"=IF(F{ri}<{RISK_COVER_MIN},1,0)", int(s["f3"])),
        (f"=IF(G{ri}>{RISK_CAP_RATIO},1,0)", int(s["f4"])),
        (f"=SUM(H{ri}:K{ri})", s["risk_score"]),
        (f"=IF(OR(D{ri}<0,E{ri}>{RISK_OVER_SEVERE},F{ri}<{RISK_COVER_SEVERE}),1,0)", severe_flag),
        (f"=IF(OR(M{ri}=1,L{ri}>=3),\"高\",IF(L{ri}=2,\"中\",\"低\"))", s["risk_grade"]),
        s["risk_flags"], risk_advice(s),
    ]
    fmts = {4: NUM2_FMT, 5: PCT6_FMT, 6: PCT6_FMT, 7: PCT6_FMT,
            8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT,
            12: INT_FMT, 13: INT_FMT}
    for c, v in enumerate(vals, 1):
        put(ws_risk, ri, c, v, fmt=fmts.get(c))

# 风险汇总区
ws_risk.cell(row=RSM_HEAD, column=1, value="风险汇总与计数闭合").font = TITLE_FONT
for c, h in enumerate(["指标", "数值", "口径"], 1):
    put(ws_risk, RSM_HEAD + 1, c, h, bold=True, fill=HDR_FILL)
severe_cnt = sum(1 for s in SKUS
                 if s["f1"] or D(s["over_rate"]) > RISK_OVER_SEVERE or D(s["cover_rate"]) < RISK_COVER_SEVERE)
risk_summary = [
    ("高风险SKU数", (f"=COUNTIF(N{RK_FIRST}:N{RK_LAST},\"高\")", GRADE_CNT["高"]), "严重触发或得分≥3"),
    ("中风险SKU数", (f"=COUNTIF(N{RK_FIRST}:N{RK_LAST},\"中\")", GRADE_CNT["中"]), "得分恰=2"),
    ("低风险SKU数", (f"=COUNTIF(N{RK_FIRST}:N{RK_LAST},\"低\")", GRADE_CNT["低"]), "得分≤1且无严重触发"),
    ("F1触发数", (f"=SUM(H{RK_FIRST}:H{RK_LAST})", FLAG_CNT["f1"]), "净财务影响<0"),
    ("F2触发数", (f"=SUM(I{RK_FIRST}:I{RK_LAST})", FLAG_CNT["f2"]), "期末结余率>20%"),
    ("F3触发数", (f"=SUM(J{RK_FIRST}:J{RK_LAST})", FLAG_CNT["f3"]), "需求满足率<90%"),
    ("F4触发数", (f"=SUM(K{RK_FIRST}:K{RK_LAST})", FLAG_CNT["f4"]), "资金占用率>50%"),
    ("严重触发SKU数", (f"=SUM(M{RK_FIRST}:M{RK_LAST})", severe_cnt), "F1或结余率>35%或满足率<80%"),
    ("风险计数闭合", (f"=IF(SUM(B{RSM_FIRST}:B{RSM_FIRST + 2})={len(SKUS)},\"闭合\",\"不闭合\")", "闭合"), "高+中+低=24"),
    ("高风险占比", (f"=IF(COUNTA(A{RK_FIRST}:A{RK_LAST})>0,ROUND(B{RSM_FIRST}/COUNTA(A{RK_FIRST}:A{RK_LAST}),6),0)",
                    ratio6(GRADE_CNT["高"], len(SKUS))), "高风险SKU数÷SKU总数"),
]
for i, (name, val, note) in enumerate(risk_summary, RSM_FIRST):
    put(ws_risk, i, 1, name)
    fmt = PCT6_FMT if name == "高风险占比" else (INT_FMT if isinstance(val[1], int) else None)
    put(ws_risk, i, 2, val, fmt=fmt)
    put(ws_risk, i, 3, note)
RSM_LAST = RSM_FIRST + len(risk_summary) - 1
autowidth(ws_risk, [10, 32, 12, 13, 12, 12, 12, 10, 13, 14, 15, 9,
                    10, 9, 38, 70])
wrap_all(ws_risk)
print("risk sheet done")

# ---- Sheet7 归集闭合校验 ----
CL_FIRST = 4
ws_close.cell(row=1, column=1,
              value=f"{ENTITY} · 财务评估归集闭合校验").font = TITLE_FONT
ws_close.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
cl_head = ["校验项目", "SKU层合计", "品类层合计", "公司控制数", "最大绝对差", "容差", "判定"]
for c, h in enumerate(cl_head, 1):
    put(ws_close, 3, c, h, bold=True, fill=HDR_FILL)

TOTAL_COST_DIFF = q2(sum(s["cost_diff"] for s in SKUS))
closure_defs = [
    ("方案供给量", f"={COST_S}!D{SC_TOT}", f"={CAT_S}!C{CA_TOT}", TOTAL["Q"], INT_FMT, Decimal("0")),
    ("采购成本", f"={COST_S}!E{SC_TOT}", f"={CAT_S}!D{CA_TOT}", TOTAL["purchase"], NUM2_FMT, Decimal("0.00")),
    ("产能成本", f"={COST_S}!H{SC_TOT}", f"={CAT_S}!E{CA_TOT}", company_cap_cost, NUM2_FMT, Decimal("0.00")),
    ("物流成本", f"={COST_S}!I{SC_TOT}", f"={CAT_S}!F{CA_TOT}", TOTAL["logi"], NUM2_FMT, Decimal("0.00")),
    ("方案成本合计", f"={COST_S}!J{SC_TOT}", f"={CAT_S}!G{CA_TOT}", TOTAL["plan_cost"], NUM2_FMT, Decimal("0.00")),
    ("增量销量", f"={MARGIN_S}!K{M_TOT}", f"={CAT_S}!H{CA_TOT}", TOTAL["dV"], INT_FMT, Decimal("0")),
    ("增量收入", f"={MARGIN_S}!O{M_TOT}", f"={CAT_S}!I{CA_TOT}", TOTAL["dR"], NUM2_FMT, Decimal("0.00")),
    ("标准增量毛利", f"={MARGIN_S}!P{M_TOT}", f"={CAT_S}!J{CA_TOT}", TOTAL["std_gp"], NUM2_FMT, Decimal("0.00")),
    ("成本差异影响", f"={MARGIN_S}!Q{M_TOT}", f"={CAT_S}!K{CA_TOT}", TOTAL_COST_DIFF, NUM2_FMT, Decimal("0.00")),
    ("净财务影响", f"={MARGIN_S}!R{M_TOT}", f"={CAT_S}!L{CA_TOT}", TOTAL["net"], NUM2_FMT, Decimal("0.00")),
    ("本月现金流出", f"={CASH_S}!N{CF_TOT}", f"={CAT_S}!M{CA_TOT}", TOTAL["outflow"], NUM2_FMT, Decimal("0.00")),
    ("本月现金流入", f"={CASH_S}!R{CF_TOT}", f"={CAT_S}!N{CA_TOT}", TOTAL["inflow"], NUM2_FMT, Decimal("0.00")),
    ("期末应收", f"={CASH_S}!S{CF_TOT}", f"={CAT_S}!O{CA_TOT}", TOTAL["recv"], NUM2_FMT, Decimal("0.00")),
    ("期末应付", f"={CASH_S}!T{CF_TOT}", f"={CAT_S}!P{CA_TOT}", TOTAL["payable"], NUM2_FMT, Decimal("0.00")),
    ("增量库存金额", f"={CASH_S}!W{CF_TOT}", f"={CAT_S}!Q{CA_TOT}", TOTAL["inv"], NUM2_FMT, Decimal("0.00")),
    ("期末净资金占用", f"={CASH_S}!X{CF_TOT}", f"={CAT_S}!R{CA_TOT}", TOTAL["net_cap"], NUM2_FMT, Decimal("0.00")),
    ("方案月销售额", f"={CASH_S}!Y{CF_TOT}", f"={CAT_S}!S{CA_TOT}", TOTAL["sales"], NUM2_FMT, Decimal("0.00")),
    ("风险SKU计数", f"=COUNTA({RISK_S}!A{RK_FIRST}:A{RK_LAST})",
     f"=SUM({CAT_S}!U{CA_TOT}:W{CA_TOT})", len(SKUS), INT_FMT, Decimal("0")),
]
for idx, (name, sku_f, cat_f, control, fmt, tol) in enumerate(closure_defs, CL_FIRST):
    put(ws_close, idx, 1, name)
    put(ws_close, idx, 2, (sku_f, control), fmt=fmt)
    put(ws_close, idx, 3, (cat_f, control), fmt=fmt)
    put(ws_close, idx, 4, control, fmt=fmt)
    put(ws_close, idx, 5,
        (f"=ROUND(MAX(ABS(B{idx}-C{idx}),ABS(B{idx}-D{idx}),ABS(C{idx}-D{idx})),2)",
         Decimal("0.00")), fmt=NUM2_FMT)
    put(ws_close, idx, 6, tol, fmt=NUM2_FMT)
    put(ws_close, idx, 7, (f"=IF(E{idx}<=F{idx},\"闭合\",\"不闭合\")", "闭合"))
CL_LAST = CL_FIRST + len(closure_defs) - 1
autowidth(ws_close, [18, 16, 16, 16, 13, 10, 10])
wrap_all(ws_close)
print("closure sheet done")

# ---- Sheet1 财务评估结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · {PLAN_MONTH}供需方案财务影响评估结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)

high_row = RSM_FIRST
mid_row = RSM_FIRST + 1
low_row = RSM_FIRST + 2
f1_row = RSM_FIRST + 3
f2_row = RSM_FIRST + 4
f3_row = RSM_FIRST + 5
f4_row = RSM_FIRST + 6
severe_row = RSM_FIRST + 7
upside_down_cnt = sum(1 for s in SKUS if s["plan_unit_cost"] > s["price"])
month_end_purchase_cnt = MONTH_END_PURCHASE_CNT
zero_collect_cnt = sum(1 for s in SKUS if s["coll_days"] >= MONTH_DAYS)
boundary_cnt = sum(1 for s in SKUS if s["kind"] != "normal")

summary_defs = [
    ("SKU数", (f"=COUNTA({COST_S}!A{SC_FIRST}:A{SC_LAST})", len(SKUS)), "个", "附件02 SKU需求与库存计划", INT_FMT),
    ("品类数", (f"=COUNTA({CAT_S}!A{CA_FIRST}:A{CA_LAST})", len(CATS)), "个", "商品中心标准品类", INT_FMT),
    ("方案供给行数", (f"=COUNTA({COST_S}!A{LD_FIRST}:A{LD_LAST})", N_PLAN_LINES), "条", "附件02供给明细", INT_FMT),
    ("方案供给量", (f"={COST_S}!D{SC_TOT}", TOTAL["Q"]), "件", "自有+外协+采购三渠道合计", INT_FMT),
    ("采购成本", (f"={COST_S}!E{SC_TOT}", TOTAL["purchase"]), "元", "外部采购量×采购单价", NUM2_FMT),
    ("产能成本", (f"={COST_S}!H{SC_TOT}", company_cap_cost), "元", "自有产能成本+外协产能成本", NUM2_FMT),
    ("物流成本", (f"={COST_S}!I{SC_TOT}", TOTAL["logi"]), "元", "渠道×品类物流单价×供给量", NUM2_FMT),
    ("方案成本合计", (f"={COST_S}!J{SC_TOT}", TOTAL["plan_cost"]), "元", "采购+产能+物流三段", NUM2_FMT),
    ("增量销量", (f"={MARGIN_S}!K{M_TOT}", TOTAL["dV"]), "件", "方案销量-基线销量", INT_FMT),
    ("增量收入", (f"={MARGIN_S}!O{M_TOT}", TOTAL["dR"]), "元", "增量销量×销售单价", NUM2_FMT),
    ("标准增量毛利", (f"={MARGIN_S}!P{M_TOT}", TOTAL["std_gp"]), "元", "按单位销售成本口径", NUM2_FMT),
    ("成本差异影响", (f"={MARGIN_S}!Q{M_TOT}", TOTAL_COST_DIFF), "元", "方案单位成本较标准销售成本差异", NUM2_FMT),
    ("净财务影响", (f"={MARGIN_S}!R{M_TOT}", TOTAL["net"]), "元", "增量销量×(售价-方案单位成本)", NUM2_FMT),
    ("净财务影响率", ("=IF(B13>0,ROUND(B16/B13,6),0)", ratio6(TOTAL["net"], TOTAL["dR"])), "比例", "净财务影响÷增量收入", PCT6_FMT),
    ("本月现金流出", (f"={CASH_S}!N{CF_TOT}", TOTAL["outflow"]), "元", "采购预付+到期采购款+外协+物流", NUM2_FMT),
    ("本月现金流入", (f"={CASH_S}!R{CF_TOT}", TOTAL["inflow"]), "元", "增量收入×本月回款比例", NUM2_FMT),
    ("本月净现金流出", ("=ROUND(B18-B19,2)", TOTAL_MONTH_NET_CASH), "元", "本月现金流出-本月现金流入", NUM2_FMT),
    ("期末应收", (f"={CASH_S}!S{CF_TOT}", TOTAL["recv"]), "元", "增量收入未回款部分", NUM2_FMT),
    ("期末应付", (f"={CASH_S}!T{CF_TOT}", TOTAL["payable"]), "元", "采购未付+自有产能月结未付", NUM2_FMT),
    ("增量库存金额", (f"={CASH_S}!W{CF_TOT}", TOTAL["inv"]), "元", "增量库存量×单位库存成本", NUM2_FMT),
    ("期末净资金占用", (f"={CASH_S}!X{CF_TOT}", TOTAL["net_cap"]), "元", "增量库存+期末应收-期末应付", NUM2_FMT),
    ("方案月销售额", (f"={CASH_S}!Y{CF_TOT}", TOTAL["sales"]), "元", "方案销量×销售单价", NUM2_FMT),
    ("资金占用率", ("=IF(B25>0,ROUND(B24/B25,6),0)", ratio6(TOTAL["net_cap"], TOTAL["sales"])), "比例", "期末净资金占用÷方案月销售额", PCT6_FMT),
    ("高风险SKU数", (f"={RISK_S}!B{high_row}", GRADE_CNT["高"]), "个", "严重触发或风险得分≥3", INT_FMT),
    ("中风险SKU数", (f"={RISK_S}!B{mid_row}", GRADE_CNT["中"]), "个", "风险得分恰=2", INT_FMT),
    ("低风险SKU数", (f"={RISK_S}!B{low_row}", GRADE_CNT["低"]), "个", "风险得分≤1且无严重触发", INT_FMT),
    ("F1损益为负触发数", (f"={RISK_S}!B{f1_row}", FLAG_CNT["f1"]), "个", "净财务影响<0", INT_FMT),
    ("F2结余率超20%触发数", (f"={RISK_S}!B{f2_row}", FLAG_CNT["f2"]), "个", "期末结余率>20%", INT_FMT),
    ("F3满足率低于90%触发数", (f"={RISK_S}!B{f3_row}", FLAG_CNT["f3"]), "个", "需求满足率<90%", INT_FMT),
    ("F4资金占用率超50%触发数", (f"={RISK_S}!B{f4_row}", FLAG_CNT["f4"]), "个", "资金占用率>50%", INT_FMT),
    ("严重触发SKU数", (f"={RISK_S}!B{severe_row}", severe_cnt), "个", "F1或结余率>35%或满足率<80%", INT_FMT),
    ("风险计数闭合", ("=IF(SUM(B27:B29)=24,\"闭合\",\"不闭合\")", "闭合"), "判定", "高+中+低=24", None),
    ("闭合校验项数", (f"=COUNTA({CLOSE_S}!A{CL_FIRST}:A{CL_LAST})", len(closure_defs)), "项", "成本/毛利/现金流/风险计数", INT_FMT),
    ("最大闭合差", (f"=MAX({CLOSE_S}!E{CL_FIRST}:E{CL_LAST})", Decimal("0.00")), "元", "SKU层/品类层/公司控制数最大差异", NUM2_FMT),
    ("全部闭合", ("=IF(B37=0,\"是\",\"否\")", "是"), "判定", "最大闭合差=0即全部闭合", None),
    ("特殊边界判例SKU数", boundary_cnt, "个", "exact/cover90/over20/under/negmargin/noinc/moq/over35/under80/overmid", INT_FMT),
    ("售价倒挂SKU数", (f"={MARGIN_S}!X{M_TOT}", upside_down_cnt), "个", "方案单位成本>销售单价", INT_FMT),
    ("采购款恰月末到期SKU数", (f"=SUM({CASH_S}!AC{CF_FIRST}:AC{CF_LAST})", month_end_purchase_cnt), "个", "下单日+账期=6月30日", INT_FMT),
    ("本月零回款SKU数", (f"=COUNTIF({CASH_S}!AB{CF_FIRST}:AB{CF_LAST},\"本月零回款\")", zero_collect_cnt), "个", "销售回款账期≥30天", INT_FMT),
]
for ri, (name, val, unit, note, fmt) in enumerate(summary_defs, 4):
    put(ws, ri, 1, name)
    put(ws, ri, 2, val, fmt=fmt)
    put(ws, ri, 3, unit)
    put(ws, ri, 4, note)
SUM_LAST = 3 + len(summary_defs)
autowidth(ws, [26, 18, 8, 66])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet8 财务评估报告与建议 ----
def money_txt(x):
    return f"{float(x):,.2f}"


def qty_txt(x):
    return f"{int(x):,}"


def pct_txt(x):
    return f"{float(x) * 100:.4f}%"


ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · {PLAN_MONTH}供需方案财务影响评估报告").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
high_skus = [s["code"] for s in SKUS if s["risk_grade"] == "高"]
mid_skus = [s["code"] for s in SKUS if s["risk_grade"] == "中"]
neg_skus = [s["code"] for s in SKUS if s["f1"]]
severe_over_skus = [s["code"] for s in SKUS if D(s["over_rate"]) > RISK_OVER_SEVERE]
severe_under_skus = [s["code"] for s in SKUS if D(s["cover_rate"]) < RISK_COVER_SEVERE]
f4_skus = [s["code"] for s in SKUS if s["f4"]]
rep_lines = [
    ("一、评估范围与口径",
     f"本次评估覆盖{len(SKUS)}个SKU、{len(CATS)}个品类、{N_PLAN_LINES}条SKU×渠道方案供给行，"
     f"评估期间为{PLAN_MONTH}（{MONTH_DAYS}天）。成本按采购、产能、物流三段归集；"
     "毛利影响按方案销量与基线销量差量测算；现金流按采购预付与账期、外协交付付清、自有产能月结、物流当月支付和销售回款账期测算；"
     "风险按F1损益为负、F2期末结余率超20%、F3需求满足率低于90%、F4资金占用率超50%分级，严重超配或严重缺口直接判高。"),
    ("二、方案成本测算结论",
     f"方案供给量合计{qty_txt(TOTAL['Q'])}件，方案成本合计{money_txt(TOTAL['plan_cost'])}元。"
     f"其中采购成本{money_txt(TOTAL['purchase'])}元、产能成本{money_txt(company_cap_cost)}元"
     f"（自有{money_txt(TOTAL['self'])}元、外协{money_txt(TOTAL['out'])}元）、物流成本{money_txt(TOTAL['logi'])}元。"
     f"采购/产能/物流占方案成本比例分别为{pct_txt(company_cost_ratios[0])}、{pct_txt(company_cost_ratios[1])}、{pct_txt(company_cost_ratios[2])}。"),
    ("三、毛利影响测算结论",
     f"方案销量{qty_txt(TOTAL_SALES_QTY)}件，较基线销量{qty_txt(TOTAL_BASE_SALES_QTY)}件增加{qty_txt(TOTAL['dV'])}件；"
     f"增量收入{money_txt(TOTAL['dR'])}元，标准增量毛利{money_txt(TOTAL['std_gp'])}元，"
     f"方案成本差异影响{money_txt(TOTAL_COST_DIFF)}元，净财务影响{money_txt(TOTAL['net'])}元，"
     f"净财务影响率{pct_txt(ratio6(TOTAL['net'], TOTAL['dR']))}。"
     f"{neg_skus[0] if neg_skus else '无SKU'}出现方案单位成本高于销售单价的损益倒挂，应优先复核采购与外协报价。"),
    ("四、现金流占用测算结论",
     f"本月现金流出{money_txt(TOTAL['outflow'])}元，本月现金流入{money_txt(TOTAL['inflow'])}元，"
     f"本月净现金流出{money_txt(TOTAL_MONTH_NET_CASH)}元。期末应收{money_txt(TOTAL['recv'])}元，"
     f"期末应付{money_txt(TOTAL['payable'])}元，增量库存金额{money_txt(TOTAL['inv'])}元，"
     f"期末净资金占用{money_txt(TOTAL['net_cap'])}元，资金占用率{pct_txt(ratio6(TOTAL['net_cap'], TOTAL['sales']))}。"
     f"回款账期达到30天的SKU有{zero_collect_cnt}个，本月形成零回款；采购款恰在月末到期的SKU有{month_end_purchase_cnt}个。"),
    ("五、财务风险分级结论",
     f"高风险SKU {GRADE_CNT['高']}个（{'、'.join(high_skus)}），中风险SKU {GRADE_CNT['中']}个（{'、'.join(mid_skus)}），"
     f"低风险SKU {GRADE_CNT['低']}个。F1触发{FLAG_CNT['f1']}个、F2触发{FLAG_CNT['f2']}个、"
     f"F3触发{FLAG_CNT['f3']}个、F4触发{FLAG_CNT['f4']}个。"
     f"严重超配SKU为{'、'.join(severe_over_skus)}，严重缺口SKU为{'、'.join(severe_under_skus)}。"
     f"资金占用率超50%的SKU为{'、'.join(f4_skus)}。"),
    ("六、边界判例与闭合验证",
     "DP-02期初、常规与方案供给恰好覆盖需求，期末结余为0；CR-03需求满足率恰为90.0000%按低档不触发；"
     "FD-01期末结余率恰为20.0000%按低档不触发且本月零回款；DP-04采购量恰为MOQ且采购款恰在6月30日到期；"
     "MT-01期初与常规供给已覆盖需求，方案供给全部沉淀为库存、增量销量为0。"
     f"归集闭合校验共{len(closure_defs)}项，最大绝对差0.00元，风险计数高+中+低={len(SKUS)}闭合。"),
    ("七、财务建议",
     "1. AP-01立即复核采购与外协报价，未消除倒挂前冻结该SKU新增供给。\n"
     "2. AP-04与MT-01按实际缺口重算供给量，超配部分转入去化方案并停止追加采购。\n"
     "3. FD-04与SL-02补货优先级前置，严重缺口SKU先行评审紧急补给，轻微缺口SKU明确是否接受缺货。\n"
     "4. 对F4资金占用SKU重谈预付比例与账期，优先处理CR-02、SL-03、AP-04等高占用组合。\n"
     "5. 方案执行后按周跟踪实际回款、到货与库存沉淀，月末复跑本底稿并更新风险等级。"),
]
r = 3
for title, body in rep_lines:
    ws.cell(row=r, column=1, value=title).font = Font(bold=True, size=11)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    r += 1
    for para in body.split("\n"):
        cell = ws.cell(row=r, column=1, value=para)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.row_dimensions[r].height = max(30, 16 * (len(para) // 58 + 1))
        r += 1
    r += 1
autowidth(ws, [24, 112])
print("report sheet done")

# ============================================================
# 十二、保存交付物并做语义复核
# ============================================================
DELIV = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV, exist_ok=True)
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_供需方案财务影响评估底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_cost_v = wbv["SKU成本三段测算"]
ws_margin_v = wbv["毛利影响测算"]
ws_cash_v = wbv["现金流占用测算"]
ws_cat_v = wbv["品类汇总分析"]
ws_risk_v = wbv["财务风险分级矩阵"]
ws_close_v = wbv["归集闭合校验"]
ws_sum_v = wbv["财务评估结论总览"]

errors = []


def cellnum(wsx, coord):
    v = wsx[coord].value
    return D(v) if v is not None else None


def check_num(errors_list, wsx, coord, expected, tol=Decimal("0.005"), label=""):
    v = cellnum(wsx, coord)
    if v is None or abs(v - D(expected)) > tol:
        errors_list.append(f"{label or wsx.title + '!' + coord}={v} 期望{expected}")


# 1) 行数闭合
n_line_rows = sum(1 for i in range(LD_FIRST, LD_LAST + 1) if ws_cost_v.cell(row=i, column=1).value)
if n_line_rows != N_PLAN_LINES:
    errors.append(f"方案行数{n_line_rows}!={N_PLAN_LINES}")
n_sku_rows = sum(1 for i in range(SC_FIRST, SC_LAST + 1) if ws_cost_v.cell(row=i, column=1).value)
if n_sku_rows != len(SKUS):
    errors.append(f"SKU成本行数{n_sku_rows}!={len(SKUS)}")
# 2) 成本/毛利/现金流/品类关键合计
for wsx, coord, exp, label in [
    (ws_cost_v, f"D{SC_TOT}", TOTAL["Q"], "方案供给量"),
    (ws_cost_v, f"E{SC_TOT}", TOTAL["purchase"], "采购成本"),
    (ws_cost_v, f"H{SC_TOT}", company_cap_cost, "产能成本"),
    (ws_cost_v, f"I{SC_TOT}", TOTAL["logi"], "物流成本"),
    (ws_cost_v, f"J{SC_TOT}", TOTAL["plan_cost"], "方案成本合计"),
    (ws_margin_v, f"K{M_TOT}", TOTAL["dV"], "增量销量"),
    (ws_margin_v, f"O{M_TOT}", TOTAL["dR"], "增量收入"),
    (ws_margin_v, f"R{M_TOT}", TOTAL["net"], "净财务影响"),
    (ws_cash_v, f"N{CF_TOT}", TOTAL["outflow"], "本月现金流出"),
    (ws_cash_v, f"R{CF_TOT}", TOTAL["inflow"], "本月现金流入"),
    (ws_cash_v, f"X{CF_TOT}", TOTAL["net_cap"], "期末净资金占用"),
    (ws_cash_v, f"Y{CF_TOT}", TOTAL["sales"], "方案月销售额"),
    (ws_cat_v, f"C{CA_TOT}", TOTAL["Q"], "品类层方案供给量"),
    (ws_cat_v, f"G{CA_TOT}", TOTAL["plan_cost"], "品类层方案成本"),
    (ws_cat_v, f"L{CA_TOT}", TOTAL["net"], "品类层净财务影响"),
    (ws_cat_v, f"R{CA_TOT}", TOTAL["net_cap"], "品类层净资金占用"),
]:
    check_num(errors, wsx, coord, exp, label=label)
# 3) SKU层行成本勾稽差全零
for ri in range(SC_FIRST, SC_LAST + 1):
    v = cellnum(ws_cost_v, f"Q{ri}")
    if v is None or abs(v) > Decimal("0.005"):
        errors.append(f"成本勾稽差Q{ri}={v}")
        break
# 4) 闭合校验全零且全闭合
for ri in range(CL_FIRST, CL_LAST + 1):
    v = cellnum(ws_close_v, f"E{ri}")
    if v is None or abs(v) > Decimal("0.005"):
        errors.append(f"闭合差异E{ri}={v}")
        break
    if ws_close_v.cell(row=ri, column=7).value != "闭合":
        errors.append(f"闭合判定G{ri}={ws_close_v.cell(row=ri, column=7).value}")
        break
# 5) 风险计数与边界判例
if ws_sum_v["B27"].value != GRADE_CNT["高"] or ws_sum_v["B28"].value != GRADE_CNT["中"] or ws_sum_v["B29"].value != GRADE_CNT["低"]:
    errors.append("总览风险计数不符")
if ws_sum_v["B35"].value != "闭合" or ws_sum_v["B38"].value != "是":
    errors.append("总览闭合结论不符")


def sku_row(base, code):
    return base + SKU_BY_CODE[code]["idx"]


boundary_checks = [
    ("DP-02", "end_inv", 0, "恰好满足期末结余"),
    ("CR-03", "cover_rate", 0.9, "满足率恰90%"),
    ("FD-01", "over_rate", 0.2, "结余率恰20%"),
    ("MT-01", "d_qty", 0, "无增量销量"),
]
for code, key, exp, label in boundary_checks:
    s = SKU_BY_CODE[code]
    if s[key] != exp:
        errors.append(f"{code}{label}实算不符: {s[key]!r}")
if SKU_BY_CODE["CR-03"]["f3"]:
    errors.append("CR-03恰90%误触发F3")
if SKU_BY_CODE["FD-01"]["f2"]:
    errors.append("FD-01恰20%误触发F2")
if SKU_BY_CODE["AP-01"]["risk_grade"] != "高" or SKU_BY_CODE["AP-01"]["net_impact"] >= 0:
    errors.append("AP-01负毛利高风险判例不符")
if SKU_BY_CODE["AP-04"]["risk_grade"] != "高" or SKU_BY_CODE["FD-04"]["risk_grade"] != "高":
    errors.append("严重超配/严重缺口高风险判例不符")
if ws_cash_v.cell(row=sku_row(CF_FIRST, "DP-04"), column=28).value != "采购款恰月末到期":
    errors.append("DP-04采购款恰月末到期提示不符")
if ws_cash_v.cell(row=sku_row(CF_FIRST, "FD-01"), column=28).value != "本月零回款":
    errors.append("FD-01本月零回款提示不符")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十三、统计、计数闭合与禁用品牌扫描
# ============================================================
line_supply_total = q2(sum(l["supply"] for s in SKUS for l in s["line_costs"]))
line_logi_total = q2(sum(l["logi"] for s in SKUS for l in s["line_costs"]))
line_plan_total = q2(sum(l["total"] for s in SKUS for l in s["line_costs"]))
cat_roll = {
    "Q": sum(CAT_AGG[c]["Q"] for c in CAT_CODES),
    "purchase": q2(sum(CAT_AGG[c]["purchase"] for c in CAT_CODES)),
    "self": q2(sum(CAT_AGG[c]["self"] for c in CAT_CODES)),
    "out": q2(sum(CAT_AGG[c]["out"] for c in CAT_CODES)),
    "logi": q2(sum(CAT_AGG[c]["logi"] for c in CAT_CODES)),
    "plan_cost": q2(sum(CAT_AGG[c]["plan_cost"] for c in CAT_CODES)),
    "dV": sum(CAT_AGG[c]["dV"] for c in CAT_CODES),
    "dR": q2(sum(CAT_AGG[c]["dR"] for c in CAT_CODES)),
    "std_gp": q2(sum(CAT_AGG[c]["std_gp"] for c in CAT_CODES)),
    "net": q2(sum(CAT_AGG[c]["net"] for c in CAT_CODES)),
    "outflow": q2(sum(CAT_AGG[c]["outflow"] for c in CAT_CODES)),
    "inflow": q2(sum(CAT_AGG[c]["inflow"] for c in CAT_CODES)),
    "recv": q2(sum(CAT_AGG[c]["recv"] for c in CAT_CODES)),
    "payable": q2(sum(CAT_AGG[c]["payable"] for c in CAT_CODES)),
    "inv": q2(sum(CAT_AGG[c]["inv"] for c in CAT_CODES)),
    "net_cap": q2(sum(CAT_AGG[c]["net_cap"] for c in CAT_CODES)),
    "sales": q2(sum(CAT_AGG[c]["sales"] for c in CAT_CODES)),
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

boundary_actual = {
    code: {
        "kind": SKU_BY_CODE[code]["kind"],
        "demand": SKU_BY_CODE[code]["demand"],
        "plan_qty": SKU_BY_CODE[code]["Q_total"],
        "sales_qty": SKU_BY_CODE[code]["sales"],
        "incremental_qty": SKU_BY_CODE[code]["d_qty"],
        "end_inv": SKU_BY_CODE[code]["end_inv"],
        "cover_rate": SKU_BY_CODE[code]["cover_rate"],
        "over_rate": SKU_BY_CODE[code]["over_rate"],
        "net_impact": float(SKU_BY_CODE[code]["net_impact"]),
        "risk_grade": SKU_BY_CODE[code]["risk_grade"],
    }
    for code in sorted(SPECIAL)
}

stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "plan_month": PLAN_MONTH,
    "month_days": MONTH_DAYS,
    "skus": len(SKUS),
    "categories": len(CATS),
    "supply_channels": len(SUPPLY_CHANNELS),
    "sales_channels": len(SALES_CHANNELS),
    "plan_lines": N_PLAN_LINES,
    "demand_qty": TOTAL_DEMAND_QTY,
    "opening_qty": sum(s["opening"] for s in SKUS),
    "baseline_supply_qty": sum(s["baseline"] for s in SKUS),
    "plan_supply_qty": TOTAL["Q"],
    "available_qty": TOTAL_AVAIL_QTY,
    "plan_sales_qty": TOTAL_SALES_QTY,
    "baseline_sales_qty": TOTAL_BASE_SALES_QTY,
    "incremental_sales_qty": TOTAL["dV"],
    "end_inventory_qty": TOTAL_END_INV_QTY,
    "incremental_inventory_qty": TOTAL_DINV_QTY,
    "costs": {
        "purchase": float(TOTAL["purchase"]),
        "self_capacity": float(TOTAL["self"]),
        "outsourced_capacity": float(TOTAL["out"]),
        "capacity_subtotal": float(company_cap_cost),
        "logistics": float(TOTAL["logi"]),
        "plan_total": float(TOTAL["plan_cost"]),
        "unit_cost_weighted": float(company_unit_cost),
        "purchase_share": company_cost_ratios[0],
        "capacity_share": company_cost_ratios[1],
        "logistics_share": company_cost_ratios[2],
    },
    "margin_impact": {
        "incremental_revenue": float(TOTAL["dR"]),
        "standard_incremental_gross_profit": float(TOTAL["std_gp"]),
        "cost_difference_impact": float(TOTAL_COST_DIFF),
        "net_financial_impact": float(TOTAL["net"]),
        "net_financial_impact_rate": ratio6(TOTAL["net"], TOTAL["dR"]),
    },
    "cash_flow": {
        "purchase_prepay": float(TOTAL_PREPAY),
        "purchase_credit_paid_in_month": float(TOTAL_CREDIT_PAID),
        "purchase_unpaid_end": float(TOTAL_PURCHASE_UNPAID),
        "cash_outflow_month": float(TOTAL["outflow"]),
        "cash_inflow_month": float(TOTAL["inflow"]),
        "net_cash_outflow_month": float(TOTAL_MONTH_NET_CASH),
        "ending_receivable": float(TOTAL["recv"]),
        "ending_payable": float(TOTAL["payable"]),
        "incremental_inventory_amount": float(TOTAL["inv"]),
        "ending_net_capital_occupation": float(TOTAL["net_cap"]),
        "plan_month_sales_amount": float(TOTAL["sales"]),
        "capital_occupation_rate": ratio6(TOTAL["net_cap"], TOTAL["sales"]),
    },
    "risk": {
        "grade_counts": dict(GRADE_CNT),
        "flag_counts": dict(FLAG_CNT),
        "severe_trigger_count": severe_cnt,
        "high_skus": high_skus,
        "mid_skus": mid_skus,
        "negative_margin_skus": neg_skus,
        "severe_overstock_skus": severe_over_skus,
        "severe_gap_skus": severe_under_skus,
        "f4_skus": f4_skus,
    },
    "boundary_cases": boundary_actual,
    "operational_boundary_counts": {
        "special_case_skus": boundary_cnt,
        "upside_down_skus": upside_down_cnt,
        "month_end_purchase_due_skus": month_end_purchase_cnt,
        "zero_collection_in_month_skus": zero_collect_cnt,
    },
    "reconciliation": {
        "items": len(closure_defs),
        "max_abs_difference": float(max(abs(D(ws_close_v.cell(row=i, column=5).value or 0))
                                        for i in range(CL_FIRST, CL_LAST + 1))),
        "all_closed": all(ws_close_v.cell(row=i, column=7).value == "闭合"
                          for i in range(CL_FIRST, CL_LAST + 1)),
        "risk_count_closed": sum(GRADE_CNT.values()) == len(SKUS),
    },
    "attachments": [
        "附件01_供需方案财务评估任务总账.xlsx",
        "附件02_供需方案明细台账.xlsx",
        "附件03_供需方案成本费率表.xlsx",
        "附件04_销售毛利与库存基线台账.xlsx",
        "附件05_财务影响评估与风险分级规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_供需方案财务影响评估底稿.xlsx",
    "formula_verification": {
        "formula_nodes": formula_nodes,
        "cached_formula_nodes": cached_formula_nodes,
        "cache_mismatch_errors": cache_errors,
        "semantic_errors": errors,
    },
    "assertions": {
        "sku_count_closed": len(SKUS) == 24 and len({s["code"] for s in SKUS}) == len(SKUS),
        "category_count_closed": len(CATS) == 6 and all(ca["n"] == 4 for ca in CAT_AGG.values()),
        "plan_line_count_closed": N_PLAN_LINES == sum(len(s["lines"]) for s in SKUS) and 40 <= N_PLAN_LINES <= 70,
        "supply_qty_closed": TOTAL["Q"] == sum(s["Q_total"] for s in SKUS) == cat_roll["Q"],
        "sku_channel_supply_closed": all(s["Q_total"] == sum(s["qty"].values()) for s in SKUS),
        "cost_three_segment_closed": q2(TOTAL["purchase"] + TOTAL["self"] + TOTAL["out"] + TOTAL["logi"]) == TOTAL["plan_cost"],
        "line_cost_closed": line_plan_total == TOTAL["plan_cost"] and q2(line_supply_total + line_logi_total) == line_plan_total,
        "line_supply_cost_closed": line_supply_total == q2(TOTAL["purchase"] + TOTAL["self"] + TOTAL["out"]),
        "sku_line_reconcile_zero": all(q2(sum(l["total"] for l in s["line_costs"]) - s["plan_cost"]) == Decimal("0.00") for s in SKUS),
        "cat_cost_closed": (cat_roll["purchase"] == TOTAL["purchase"] and cat_roll["self"] == TOTAL["self"]
                            and cat_roll["out"] == TOTAL["out"] and cat_roll["logi"] == TOTAL["logi"]
                            and cat_roll["plan_cost"] == TOTAL["plan_cost"]),
        "margin_amount_closed": (cat_roll["dR"] == TOTAL["dR"] and cat_roll["std_gp"] == TOTAL["std_gp"]
                                 and cat_roll["net"] == TOTAL["net"]),
        "cash_amount_closed": (cat_roll["outflow"] == TOTAL["outflow"] and cat_roll["inflow"] == TOTAL["inflow"]
                               and cat_roll["recv"] == TOTAL["recv"] and cat_roll["payable"] == TOTAL["payable"]
                               and cat_roll["inv"] == TOTAL["inv"] and cat_roll["net_cap"] == TOTAL["net_cap"]
                               and cat_roll["sales"] == TOTAL["sales"]),
        "supply_demand_identity": all(s["avail"] == s["opening"] + s["baseline"] + s["Q_total"]
                                      and s["sales"] == min(s["demand"], s["avail"])
                                      and s["end_inv"] == s["avail"] - s["sales"] for s in SKUS),
        "incremental_sales_identity": all(s["d_qty"] == s["sales"] - s["base_sales"]
                                          and s["d_inv"] == s["Q_total"] - s["d_qty"] for s in SKUS),
        "margin_identity": all(q2(s["std_gp"] - s["cost_diff"]) == s["net_impact"] for s in SKUS)
                           and q2(TOTAL["std_gp"] - TOTAL_COST_DIFF) == TOTAL["net"],
        "cash_identity": all(q2(s["inv_amt"] + s["recv"] - s["payable"]) == s["net_cap"]
                             and q2(s["outflow"] - s["inflow"]) == s["month_net_cash"] for s in SKUS),
        "risk_count_closed": sum(GRADE_CNT.values()) == len(SKUS),
        "risk_high_examples": all(SKU_BY_CODE[c]["risk_grade"] == "高" for c in ("AP-01", "AP-04", "FD-04", "MT-01")),
        "boundary_exact_zero_inventory": SKU_BY_CODE["DP-02"]["end_inv"] == 0,
        "boundary_cover90_not_triggered": SKU_BY_CODE["CR-03"]["cover_rate"] == 0.9 and not SKU_BY_CODE["CR-03"]["f3"],
        "boundary_over20_not_triggered": SKU_BY_CODE["FD-01"]["over_rate"] == 0.2 and not SKU_BY_CODE["FD-01"]["f2"],
        "boundary_no_incremental_sale": SKU_BY_CODE["MT-01"]["d_qty"] == 0 and SKU_BY_CODE["MT-01"]["net_impact"] == Decimal("0.00"),
        "boundary_moq_month_end": SKU_BY_CODE["DP-04"]["qty"].get("PUR") == SKU_BY_CODE["DP-04"]["pur"]["moq"]
                                  and ORDER_DAY + SKU_BY_CODE["DP-04"]["pur"]["terms"] == MONTH_DAYS,
        "negative_margin_exists": len(neg_skus) == 1 and SKU_BY_CODE["AP-01"]["net_impact"] < 0,
        "closure_sheet_all_zero": all(abs(D(ws_close_v.cell(row=i, column=5).value or 0)) <= Decimal("0.005")
                                      for i in range(CL_FIRST, CL_LAST + 1)),
        "formula_cache_complete": formula_nodes == cached_formula_nodes and formula_nodes > 0,
        "formula_cache_zero_error": not cache_errors,
        "semantic_recheck_zero_error": not errors,
    },
}

# 禁用品牌词扫描（xlsx 内部 XML 全量）
BANNED = ["朵" + "芽", "Doo" + "ya", "doo" + "ya", "乐购" + "优品"]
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
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")

# ============================================================
# 十四、spec.json（P2，meta_hit=false）
# ============================================================
attach_names = stats["attachments"]
deliverable_name = stats["deliverable"]
attach_list = "；".join(attach_names)
high_txt = "、".join(high_skus)
mid_txt = "、".join(mid_skus)
neg_txt = "、".join(neg_skus)
severe_over_txt = "、".join(severe_over_skus)
severe_under_txt = "、".join(severe_under_skus)
f4_txt = "、".join(f4_skus)
net_rate_txt = pct_txt(ratio6(TOTAL["net"], TOTAL["dR"]))
cap_rate_txt = pct_txt(ratio6(TOTAL["net_cap"], TOTAL["sales"]))
plan_cost_txt = money_txt(TOTAL["plan_cost"])
purchase_txt = money_txt(TOTAL["purchase"])
capacity_txt = money_txt(company_cap_cost)
logi_txt = money_txt(TOTAL["logi"])
dR_txt = money_txt(TOTAL["dR"])
std_gp_txt = money_txt(TOTAL["std_gp"])
cost_diff_txt = money_txt(TOTAL_COST_DIFF)
net_txt = money_txt(TOTAL["net"])
outflow_txt = money_txt(TOTAL["outflow"])
inflow_txt = money_txt(TOTAL["inflow"])
month_net_txt = money_txt(TOTAL_MONTH_NET_CASH)
recv_txt = money_txt(TOTAL["recv"])
payable_txt = money_txt(TOTAL["payable"])
inv_txt = money_txt(TOTAL["inv"])
net_cap_txt = money_txt(TOTAL["net_cap"])
sales_txt = money_txt(TOTAL["sales"])

prompt = f"""你是{ENTITY}（{LEGAL_ENTITY}）供应链计划部的资深S&OP财务评估专家。公司2026年6月单月供需平衡方案已完成供给编排，现需在方案执行前完成财务影响评估。请仅依据附件01-05独立完成测算、分级与建议，不要使用外部资料。

输入范围为{len(SKUS)}个SKU、{len(CATS)}个品类、{N_PLAN_LINES}条SKU×渠道方案供给行，供给渠道包括自有产能、外协产能、外部采购。附件清单：{attach_list}。

必须完成的工作：
1. 方案成本测算：逐方案行计算供给成本=计划供给量×单位供给成本、物流成本=计划供给量×物流单价、行成本合计；按SKU归集采购成本、自有产能成本、外协产能成本、产能成本小计、物流成本与方案成本合计，方案成本必须严格拆成采购/产能/物流三段，并核对行级成本与SKU成本差异为0.00元。
2. 毛利影响测算：逐SKU计算可供总量=期初库存+常规在途供给+方案供给量，方案销量=min(月需求预测,可供总量)，基线销量=min(月需求预测,期初库存+常规在途供给)，增量销量=方案销量-基线销量；再计算增量收入、标准增量毛利、成本差异影响、净财务影响、净财务影响率、需求满足率、期末结余与期末结余率。金额ROUND_HALF_UP保留2位小数，比例保留6位小数。
3. 现金流占用测算：按附件03结算参数逐SKU计算采购预付、本月到期采购款、期末采购未付、本月现金流出、本月回款比例、本月现金流入、期末应收、期末应付、增量库存金额、期末净资金占用、方案月销售额、资金占用率和本月净现金流出。下单日为2026-06-03，到期日≤2026-06-30视为本月支付；销售回款账期≥30天则本月零回款。
4. 财务风险分级：按附件05执行F1净财务影响<0、F2期末结余率>20%、F3需求满足率<90%、F4资金占用率>50%四项标记；F1、期末结余率>35%或需求满足率<80%直接判高风险，否则得分≥3判高、得分恰=2判中、其余判低。恰压线一律按低档/不触发。逐SKU输出风险标记与可执行整改建议。
5. 品类汇总与闭合校验：按6个品类归集成本、毛利、现金流与风险计数；方案供给量、采购成本、产能成本、物流成本、方案成本、增量销量、增量收入、标准增量毛利、成本差异影响、净财务影响、现金流各分项、期末净资金占用、方案月销售额与风险计数必须在SKU层、品类层和公司控制数之间闭合，最大绝对差为0。
6. 交付单一xlsx底稿，依次包含「财务评估结论总览」「SKU成本三段测算」「毛利影响测算」「现金流占用测算」「品类汇总分析」「财务风险分级矩阵」「归集闭合校验」「财务评估报告与建议」8张工作表。关键计算必须使用真实Excel公式并保留可回读计算结果，不得只贴静态值。"""

steps = [
    f"读取附件01任务总账与附件05评估规范，锁定{PLAN_MONTH}单月、{len(SKUS)}个SKU、{N_PLAN_LINES}条方案行、成本三段与四项风险阈值。",
    f"读取附件02供给明细和附件03成本费率，逐行复算供给成本、物流成本与行成本合计，再按SKU SUMIFS归集采购{money_txt(TOTAL['purchase'])}元、产能{money_txt(company_cap_cost)}元、物流{money_txt(TOTAL['logi'])}元。",
    f"结合附件02需求库存与附件04价格成本账期，复算方案销量{qty_txt(TOTAL_SALES_QTY)}件、基线销量{qty_txt(TOTAL_BASE_SALES_QTY)}件、增量销量{qty_txt(TOTAL['dV'])}件和增量收入{money_txt(TOTAL['dR'])}元。",
    f"逐SKU计算标准增量毛利{money_txt(TOTAL['std_gp'])}元、成本差异影响{money_txt(TOTAL_COST_DIFF)}元、净财务影响{money_txt(TOTAL['net'])}元，识别{neg_txt}方案损益倒挂。",
    f"按结算参数复算本月流出{money_txt(TOTAL['outflow'])}元、流入{money_txt(TOTAL['inflow'])}元、期末净资金占用{money_txt(TOTAL['net_cap'])}元，处理30天零回款与采购款月末到期边界。",
    f"按附件05分级规则输出高风险{GRADE_CNT['高']}个（{high_txt}）、中风险{GRADE_CNT['中']}个（{mid_txt}）、低风险{GRADE_CNT['低']}个，并逐SKU给出整改建议。",
    f"完成6个品类汇总、{len(closure_defs)}项闭合校验和8表Excel底稿，核对最大闭合差0.00元、风险计数高+中+低={len(SKUS)}。",
]

golden = f"""《{deliverable_name[:-5]}》评估结论

一、总体结论
本次评估覆盖{len(SKUS)}个SKU、{len(CATS)}个品类、{N_PLAN_LINES}条方案供给行。方案供给量{qty_txt(TOTAL['Q'])}件，方案成本合计{plan_cost_txt}元；方案销量{qty_txt(TOTAL_SALES_QTY)}件，较基线增加{qty_txt(TOTAL['dV'])}件；增量收入{dR_txt}元，净财务影响{net_txt}元，净财务影响率{net_rate_txt}。期末净资金占用{net_cap_txt}元，资金占用率{cap_rate_txt}。整体净财务影响为正，但高风险SKU{GRADE_CNT['高']}个、资金占用压力集中，建议有条件执行并先整改倒挂与严重超配SKU。

二、方案成本测算
采购成本{purchase_txt}元、产能成本{capacity_txt}元（自有{money_txt(TOTAL['self'])}元、外协{money_txt(TOTAL['out'])}元）、物流成本{logi_txt}元，合计{plan_cost_txt}元；采购/产能/物流占比分别为{pct_txt(company_cost_ratios[0])}、{pct_txt(company_cost_ratios[1])}、{pct_txt(company_cost_ratios[2])}。{N_PLAN_LINES}条方案行到24个SKU的行成本勾稽差均为0.00元。

三、毛利影响
方案销量{qty_txt(TOTAL_SALES_QTY)}件、基线销量{qty_txt(TOTAL_BASE_SALES_QTY)}件、增量销量{qty_txt(TOTAL['dV'])}件；增量收入{dR_txt}元，标准增量毛利{std_gp_txt}元，成本差异影响{cost_diff_txt}元，净财务影响{net_txt}元。{neg_txt}方案单位成本高于销售单价，净财务影响为{money_txt(SKU_BY_CODE['AP-01']['net_impact'])}元，触发F1并直接判高风险。

四、现金流占用
本月现金流出{outflow_txt}元，本月现金流入{inflow_txt}元，本月净现金流出{month_net_txt}元；期末应收{recv_txt}元、期末应付{payable_txt}元、增量库存金额{inv_txt}元，期末净资金占用{net_cap_txt}元。本月零回款SKU{zero_collect_cnt}个，采购款恰月末到期SKU{month_end_purchase_cnt}个。F4资金占用率超50%的SKU为{f4_txt}。

五、财务风险分级
高风险SKU{GRADE_CNT['高']}个：{high_txt}；中风险SKU{GRADE_CNT['中']}个：{mid_txt}；低风险SKU{GRADE_CNT['低']}个。F1触发{FLAG_CNT['f1']}个、F2触发{FLAG_CNT['f2']}个、F3触发{FLAG_CNT['f3']}个、F4触发{FLAG_CNT['f4']}个。严重超配SKU为{severe_over_txt}，严重缺口SKU为{severe_under_txt}。

六、边界判例与闭合
DP-02恰好满足需求、期末结余0件；CR-03需求满足率恰90.0000%不触发F3；FD-01期末结余率恰20.0000%不触发F2且本月零回款；DP-04采购量恰为MOQ且采购款恰6月30日到期；MT-01增量销量为0，方案供给全部沉淀库存。{len(closure_defs)}项归集闭合校验最大绝对差0.00元，风险计数高+中+低={len(SKUS)}闭合。

七、建议
AP-01在消除成本倒挂前冻结新增供给；AP-04与MT-01按缺口重算供给量并制定去化方案；FD-04与SL-02优先评审补货；对CR-02、SL-03、AP-04等F4高占用SKU重谈预付比例和账期。方案执行后按周跟踪回款、到货和库存沉淀，月末复跑底稿更新风险等级。"""


def rubric7(a, b, c, d, e, f, g):
    return [a, b, c, d, e, f, g]


rubrics = [
    rubric7(
        "方案成本三段测算与行级勾稽",
        f"正确使用附件02{N_PLAN_LINES}条方案行与附件03采购/产能/物流费率，逐行计算供给成本、物流成本、行成本合计，并按SKU归集采购成本{purchase_txt}元、自有产能{money_txt(TOTAL['self'])}元、外协产能{money_txt(TOTAL['out'])}元、产能小计{capacity_txt}元、物流成本{logi_txt}元、方案成本{plan_cost_txt}元；行级到SKU级勾稽差全部0.00元。",
        "成本三段是毛利与现金流测算的共同分子；采购、产能、物流不能混口径，行级归集差不为零说明供给行或费率匹配错误。",
        "附件02「供给明细」；附件03「采购费率」「产能费率」「物流费率」；交付物「SKU成本三段测算」。",
        f"方案供给量{qty_txt(TOTAL['Q'])}件；采购{purchase_txt}元、产能{capacity_txt}元、物流{logi_txt}元、合计{plan_cost_txt}元；金额容差0.005元且勾稽差必须0.00元。",
        "允许按SKU先汇总再按行复核，但必须保留渠道维度；无采购渠道SKU采购成本为0；物流成本必须归入三段合计。",
        "漏算物流段；把自有产能与外协合并后无法再拆分；按SKU平均价估算而非行级量×价；行成本合计与方案成本不一致仍通过。",
    ),
    rubric7(
        "供需销量与增量销量测算",
        f"逐SKU计算可供总量、方案销量=min(需求,可供总量)、基线销量=min(需求,期初+常规在途)、增量销量=方案销量-基线销量；全公司方案销量{qty_txt(TOTAL_SALES_QTY)}件、基线销量{qty_txt(TOTAL_BASE_SALES_QTY)}件、增量销量{qty_txt(TOTAL['dV'])}件，期末结余{qty_txt(TOTAL_END_INV_QTY)}件、增量库存{qty_txt(TOTAL_DINV_QTY)}件。",
        "增量销量是财务影响的真实增量口径；把方案全部供给当作销量会高估收入，把基线销量漏掉会高估方案贡献。",
        "附件02「SKU需求与库存」；附件04「SKU销售基线」；交付物「毛利影响测算」。",
        f"需求{qty_txt(TOTAL_DEMAND_QTY)}件、可供{qty_txt(TOTAL_AVAIL_QTY)}件、方案销量{qty_txt(TOTAL_SALES_QTY)}件、增量销量{qty_txt(TOTAL['dV'])}件；数量为整数且必须闭合。",
        "需求超过可供时销量按可供封顶；基线已覆盖需求的SKU增量销量为0；期末结余可为0或正数但不得为负。",
        "直接用方案供给量当销量；忘记扣除基线销量；期末结余不闭环；把缺口负结余或库存方向写反。",
    ),
    rubric7(
        "毛利影响测算与成本倒挂识别",
        f"逐SKU计算增量收入、标准增量毛利、成本差异影响、净财务影响与净财务影响率；全公司增量收入{dR_txt}元、标准增量毛利{std_gp_txt}元、成本差异影响{cost_diff_txt}元、净财务影响{net_txt}元、净财务影响率{net_rate_txt}；识别{neg_txt}售价倒挂且净财务影响{money_txt(SKU_BY_CODE['AP-01']['net_impact'])}元。",
        "方案单位成本包含物流分摊，不能只对照采购价或标准销售成本；净财务影响=标准增量毛利-成本差异影响。",
        "附件04「SKU销售基线」；附件05「评估公式口径」；交付物「毛利影响测算」「财务风险分级矩阵」。",
        f"增量收入{dR_txt}元、净财务影响{net_txt}元、净影响率{net_rate_txt}；金额容差0.005元，比例6位小数。",
        "增量收入为0的SKU净影响率记0；方案单位成本保留4位后再参与毛利计算；负数必须保留符号。",
        "用标准销售成本代替方案单位成本；漏掉物流导致倒挂未识别；净影响率除数用方案月销售额而非增量收入；负毛利取绝对值。",
    ),
    rubric7(
        "现金流付款与回款测算",
        f"按采购预付、账期到期、自有产能次月支付、外协交付付清、物流当月支付和销售回款账期逐SKU复算：采购预付{money_txt(TOTAL_PREPAY)}元、本月支付采购款{money_txt(TOTAL_CREDIT_PAID)}元、期末采购未付{money_txt(TOTAL_PURCHASE_UNPAID)}元、本月流出{outflow_txt}元、本月流入{inflow_txt}元、本月净现金流出{month_net_txt}元。",
        "现金流看收付实现制而非成本发生额；自有产能本月不付现但必须挂期末应付，采购账期是否跨月决定现金流出时点。",
        "附件03「结算参数」；附件04「SKU销售基线」回款账期；交付物「现金流占用测算」。",
        f"本月流出{outflow_txt}元、流入{inflow_txt}元、净流出{month_net_txt}元；下单日+账期≤30判本月支付，账期≥30销售本月零回款。",
        "无采购SKU采购付款为0；销量月内均匀分布时回款比例=(30-账期)/30；恰6月30日到期按本月支付。",
        "把自有产能费计入本月流出；采购余款全额当月支付；漏掉预付比例；账期30天仍计算本月回款；物流费付款时点错误。",
    ),
    rubric7(
        "期末资金占用测算",
        f"逐SKU计算期末应收、期末应付、增量库存金额、期末净资金占用、方案月销售额与资金占用率；全公司期末应收{recv_txt}元、期末应付{payable_txt}元、增量库存金额{inv_txt}元、期末净资金占用{net_cap_txt}元、方案月销售额{sales_txt}元、资金占用率{cap_rate_txt}。",
        "期末净资金占用=增量库存金额+期末应收-期末应付；应付是资金占用抵减项，不能简单把现金流出当期末占用。",
        "附件03「结算参数」；附件05「评估公式口径」；交付物「现金流占用测算」。",
        f"净资金占用{net_cap_txt}元、销售额{sales_txt}元、资金占用率{cap_rate_txt}；金额容差0.005元，比例6位小数。",
        "净资金占用可为负，表示账期与应付形成净抵减；增量库存按单位库存成本而非销售单价计价。",
        "用本月净现金流出替代期末净占用；漏减期末应付；库存按售价计价；资金占用率分母用增量收入而非方案月销售额。",
    ),
    rubric7(
        "财务风险分级与分布",
        f"正确执行F1/F2/F3/F4标记与严重触发规则，输出高风险{GRADE_CNT['高']}个（{high_txt}）、中风险{GRADE_CNT['中']}个（{mid_txt}）、低风险{GRADE_CNT['低']}个；F1={FLAG_CNT['f1']}、F2={FLAG_CNT['f2']}、F3={FLAG_CNT['f3']}、F4={FLAG_CNT['f4']}，高+中+低={len(SKUS)}闭合。",
        "风险分级同时看单项严重性与标记数量；F1、严重超配、严重缺口直接判高，不能只用得分阈值。",
        "附件05「风险分级阈值」；交付物「财务风险分级矩阵」「品类汇总分析」。",
        f"分布高/中/低={GRADE_CNT['高']}/{GRADE_CNT['中']}/{GRADE_CNT['低']}；严重触发{severe_cnt}个；阈值20%/90%/50%均为严格触发，恰压线低档。",
        "多标记可叠加；无触发写无触发；高风险占比可补充但不得替代逐SKU等级。",
        "把恰90%或恰20%误判触发；只按得分不看严重触发；高/中/低合计不等于24；风险标记与阈值公式方向相反。",
    ),
    rubric7(
        "边界判例与恰压线处理",
        "完整覆盖并正确处理关键边界：DP-02恰好满足需求且期末结余0件；CR-03需求满足率恰90.0000%不触发F3；FD-01期末结余率恰20.0000%不触发F2且本月零回款；DP-04采购量恰为MOQ且采购款恰6月30日到期；MT-01基线已覆盖需求、增量销量0且方案供给全部沉淀为库存；AP-04严重超配、FD-04严重缺口直接高风险。",
        "边界判例检验最小化、闭区间、账期月末、零增量和严重触发的口径纪律；这些情形最容易被粗略阈值或直觉误判。",
        "附件02「SKU需求与库存」；附件03「采购费率」「结算参数」；交付物「毛利影响测算」「现金流占用测算」「财务风险分级矩阵」。",
        "恰90%/恰20%不触发；满足率<80%或结余率>35%直接高；DP-04采购量=MOQ；MT-01增量销量=0、净财务影响=0.00元。",
        "压线可用小数或百分数表达但必须严格大于/小于才触发；零回款与月末到期可同时存在但需分别说明。",
        "把恰压线升档；MOQ行未核对；采购到期日跨月判断错误；把MT-01全部方案供给当已售；严重超配/缺口只判中风险。",
    ),
    rubric7(
        "品类汇总与归集闭合校验",
        f"按6个品类归集成本、毛利、现金流与风险计数，并完成{len(closure_defs)}项闭合校验：方案供给量、采购/产能/物流/方案成本、增量销量、增量收入、毛利分项、现金流分项、期末净资金占用、方案月销售额、风险计数在SKU层、品类层和公司控制数间最大绝对差0.00元。",
        "闭合校验是底稿可信度闸门；品类层不是装饰性透视，而是验证SKU归集、费率匹配与现金口径没有断层。",
        "附件05「闭合校验口径」；交付物「品类汇总分析」「归集闭合校验」。",
        f"各层控制数均为供给{qty_txt(TOTAL['Q'])}件、成本{plan_cost_txt}元、增量收入{dR_txt}元、净影响{net_txt}元、净占用{net_cap_txt}元；最大差0.00元。",
        "计数与数量必须精确相等；金额因ROUND_HALF_UP只在分项内保留2位，跨层差异必须为0.00元而非近似相等。",
        "只核对成本不核对现金流；品类合计漏行；用约等于放过0.01元差异；风险计数未闭合；发现差异仍判闭合。",
    ),
    rubric7(
        "交付物结构、真实公式与可复算性",
        f"交付单一xlsx，包含财务评估结论总览、SKU成本三段测算、毛利影响测算、现金流占用测算、品类汇总分析、财务风险分级矩阵、归集闭合校验、财务评估报告与建议8张工作表；关键计算使用真实Excel公式并保留可回读缓存值，公式节点{formula_nodes}个且缓存回读零误差、语义复核零误差。",
        "财务评估底稿必须让评审者从附件事实沿公式追到结论；静态截图式结果无法审计，也无法复算边界判例。",
        f"交付物「{deliverable_name}」全部8表；tmp/stats.json「formula_verification」。",
        f"8表齐全；公式节点{formula_nodes}个、缓存节点{cached_formula_nodes}个；金额2位小数、比例6位小数；语义复核错误0项。",
        "汇总表可引用明细表公式；判定文字可由IF公式或缓存文本承载；样式可不同但 sheet 名称、口径和关键行列必须可追踪。",
        "只贴静态值；公式引用错表错行；缓存缺失或与公式结果不一致；缺少风险矩阵/闭合校验/报告表；用文本截图替代xlsx。",
    ),
    rubric7(
        "财务治理建议与执行取舍（加分项）",
        f"在结论基础上给出可执行治理建议：{neg_txt}倒挂 SKU 先冻结并重谈采购/外协价格；{severe_over_txt}严重超配 SKU 重算供给量并去化；{severe_under_txt}严重缺口 SKU 优先补货评审；对F4高占用SKU（{f4_txt}）优化预付、账期与供给规模；明确执行后按周跟踪回款、到货与库存沉淀并月末复评。",
        "高质量财务评估不只是算数正确，还要把风险转成执行顺序、责任动作与复评机制；加分项考察从财务发现到经营决策的闭环。",
        "交付物「财务评估报告与建议」；附件05「整改建议分类」。",
        "建议至少覆盖倒挂、超配、缺口、资金占用四类中的三类，并与触发SKU一一对应；不得虚构附件外价格或需求数据。",
        "建议可按风险优先级排序，也可按责任部门分组；总体结论可是有条件执行、暂缓部分SKU或全量执行，但必须由净影响与风险分布支撑。",
        "建议与风险清单脱节；只写加强管理无动作；对所有SKU一刀切冻结或放行；编造附件外原因；用建议反向修改阈值或既有判定。",
    ),
]
assert len(rubrics) == 10 and all(len(r) == 7 for r in rubrics)

spec = {
    "tid": TID,
    "s2": "销售与运营计划工作流",
    "s3": "评估供需方案财务影响",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上母婴零售S&OP、供应链财务分析与经营计划评估经验，主导过月度供需平衡方案成本测算、毛利影响评估、现金流占用测算与财务风险分级；熟悉采购/产能/物流三段成本归集、账期与回款现金口径、库存资金占用、ROUND_HALF_UP精度控制和Excel实算底稿，能够把供需方案财务影响评估转化为可审计的8表结构化工作底稿。",
    "prompt": prompt,
    "attach_list": attach_list,
    "long_attach1": "5份附件分别承载评估范围与任务安排、方案供给明细与SKU需求库存、采购/产能/物流费率及结算参数、销售单价/单位成本/库存成本/回款账期基线、财务评估公式与风险分级规范。财务影响评估必须跨附件关联供给量、费率、需求库存、价格账期、结算规则和阈值六类事实，缺少任一附件都无法唯一复算成本三段、毛利影响、现金流占用、风险等级或闭合校验，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": f"理想回复附件是完整Excel财务评估底稿，内含{N_PLAN_LINES}条方案行成本归集、{len(SKUS)}个SKU毛利影响与现金流占用测算、{len(CATS)}个品类汇总、逐SKU风险分级矩阵、{len(closure_defs)}项归集闭合校验与财务评估报告，并使用真实公式与缓存值支撑复算；仅文本回复无法承载行级证据链、SUMIFS/COUNTIFS复核、账期边界、恰压线判定和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "供应链财务与S&OP评估专家",
}
with open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8") as f:
    json.dump(spec, f, ensure_ascii=False, indent=1)
print("spec.json written")

# ============================================================
# 十五、TASK.md 与 docs/tasks/<tid>.md
# ============================================================
TODAY = date.today().isoformat()
att_bullet = "、".join(attach_names)
tmp_files_txt = "spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js"

task_md = f"""---
title: 评估供需方案财务影响 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 评估供需方案财务影响 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 销售与运营计划工作流 |
| 三级Skill | 评估供需方案财务影响 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby（棉朵（上海）母婴科技有限公司）供应链计划部：对 2026 年 6 月单月供需平衡方案做执行前财务影响评估。任务链路为方案成本三段测算（采购/产能/物流）→ 增量毛利影响测算 → 现金流占用测算 → 财务风险分级与整改建议 → 品类汇总与归集闭合校验 → 输出 8 表结构化 Excel 财务评估底稿。

meta 说明：本题为 wave_76 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 评估规模：{len(SKUS)} 个 SKU × {len(CATS)} 个品类，{N_PLAN_LINES} 条方案供给行，3 个供给渠道、5 个销售渠道。
- 供需：需求 {qty_txt(TOTAL_DEMAND_QTY)} 件，方案供给 {qty_txt(TOTAL['Q'])} 件，方案销量 {qty_txt(TOTAL_SALES_QTY)} 件，基线销量 {qty_txt(TOTAL_BASE_SALES_QTY)} 件，增量销量 {qty_txt(TOTAL['dV'])} 件。
- 成本：采购 {purchase_txt} 元、产能 {capacity_txt} 元、物流 {logi_txt} 元，方案成本合计 {plan_cost_txt} 元。
- 毛利：增量收入 {dR_txt} 元，标准增量毛利 {std_gp_txt} 元，成本差异影响 {cost_diff_txt} 元，净财务影响 {net_txt} 元（{net_rate_txt}）。
- 现金流：本月流出 {outflow_txt} 元、流入 {inflow_txt} 元、净流出 {month_net_txt} 元；期末净资金占用 {net_cap_txt} 元，资金占用率 {cap_rate_txt}。
- 风险：高 {GRADE_CNT['高']}（{high_txt}）、中 {GRADE_CNT['中']}（{mid_txt}）、低 {GRADE_CNT['低']}；F1/F2/F3/F4={FLAG_CNT['f1']}/{FLAG_CNT['f2']}/{FLAG_CNT['f3']}/{FLAG_CNT['f4']}。
- 边界：DP-02 期末结余 0；CR-03 满足率恰 90%；FD-01 结余率恰 20%且本月零回款；DP-04 采购量恰 MOQ 且月末到期；MT-01 增量销量 0。
- 交付物公式：{formula_nodes} 个公式单元格，OOXML 缓存值回读零误差，语义复核零误差。

## 产物清单

- `attachments/`（5）：{att_bullet}
- `deliverables/`（1）：{deliverable_name}（8表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：{tmp_files_txt}
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
with open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8") as f:
    f.write(task_md)
print("TASK.md written")

docs_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(docs_dir, exist_ok=True)
docs_md = f"""---
title: 评估供需方案财务影响 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 评估供需方案财务影响

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 销售与运营计划工作流 |
| 三级Skill | 评估供需方案财务影响 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | 棉朵BloomBaby 2026年6月单月供需平衡方案执行前财务影响评估：对{len(SKUS)}个SKU、{N_PLAN_LINES}条方案供给行做采购/产能/物流三段成本测算、增量毛利影响测算、现金流占用测算、财务风险分级与整改建议，输出8表结构化Excel财务评估底稿 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**供需方案财务影响评估**，不是 T5 的审批要件核验/路由提交，也不是 T3/T4 的渠道需求汇总。
- 核心证据是方案供给明细、SKU需求库存、采购/产能/物流费率、销售毛利与库存基线、结算参数、财务评估公式和风险分级阈值。
- 成本口径：方案成本=采购成本+自有产能成本+外协产能成本+物流成本；方案单位成本含物流分摊。
- 毛利口径：增量销量=方案销量-基线销量；净财务影响=增量销量×(销售单价-方案单位成本)。
- 现金口径：采购下单日2026-06-03，到期日≤2026-06-30视为本月支付；自有产能次月支付，外协与物流当月支付；销售账期≥30天本月零回款。
- 风险口径：F1净财务影响<0、F2期末结余率>20%、F3需求满足率<90%、F4资金占用率>50%；F1、结余率>35%或满足率<80%直接高风险；恰压线按低档/不触发。

## 关键数字（tmp/stats.json 实算）

- 评估规模：{len(SKUS)}个SKU、{len(CATS)}个品类、{N_PLAN_LINES}条方案行、{len(SUPPLY_CHANNELS)}个供给渠道、{len(SALES_CHANNELS)}个销售渠道。
- 供需：需求{qty_txt(TOTAL_DEMAND_QTY)}件、期初{qty_txt(sum(s['opening'] for s in SKUS))}件、常规在途{qty_txt(sum(s['baseline'] for s in SKUS))}件、方案供给{qty_txt(TOTAL['Q'])}件、可供{qty_txt(TOTAL_AVAIL_QTY)}件。
- 销量：方案销量{qty_txt(TOTAL_SALES_QTY)}件、基线销量{qty_txt(TOTAL_BASE_SALES_QTY)}件、增量销量{qty_txt(TOTAL['dV'])}件；期末结余{qty_txt(TOTAL_END_INV_QTY)}件、增量库存{qty_txt(TOTAL_DINV_QTY)}件。
- 成本：采购{purchase_txt}元、自有产能{money_txt(TOTAL['self'])}元、外协产能{money_txt(TOTAL['out'])}元、产能小计{capacity_txt}元、物流{logi_txt}元、方案成本{plan_cost_txt}元。
- 毛利：增量收入{dR_txt}元、标准增量毛利{std_gp_txt}元、成本差异影响{cost_diff_txt}元、净财务影响{net_txt}元、净财务影响率{net_rate_txt}。
- 现金流：采购预付{money_txt(TOTAL_PREPAY)}元、本月支付采购款{money_txt(TOTAL_CREDIT_PAID)}元、期末采购未付{money_txt(TOTAL_PURCHASE_UNPAID)}元；本月流出{outflow_txt}元、流入{inflow_txt}元、净流出{month_net_txt}元。
- 期末占用：应收{recv_txt}元、应付{payable_txt}元、增量库存金额{inv_txt}元、净资金占用{net_cap_txt}元、方案月销售额{sales_txt}元、资金占用率{cap_rate_txt}。
- 风险：高{GRADE_CNT['高']}（{high_txt}）、中{GRADE_CNT['中']}（{mid_txt}）、低{GRADE_CNT['低']}；F1/F2/F3/F4={FLAG_CNT['f1']}/{FLAG_CNT['f2']}/{FLAG_CNT['f3']}/{FLAG_CNT['f4']}；严重触发{severe_cnt}个。
- 边界判例：{boundary_cnt}个特殊SKU；售价倒挂{upside_down_cnt}个；采购款恰月末到期{month_end_purchase_cnt}个；本月零回款{zero_collect_cnt}个。
- 公式质量：{formula_nodes}个公式单元格，缓存节点{cached_formula_nodes}个，OOXML缓存回读零误差，语义复核零误差；{len(closure_defs)}项闭合校验最大差0.00元。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | {att_bullet} |
| `deliverables/`（GT） | {deliverable_name}（8表：财务评估结论总览/SKU成本三段测算/毛利影响测算/现金流占用测算/品类汇总分析/财务风险分级矩阵/归集闭合校验/财务评估报告与建议，含真实Excel公式与OOXML缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
"""
with open(os.path.join(docs_dir, f"{TID}.md"), "w", encoding="utf-8") as f:
    f.write(docs_md)
print("docs task file written")
print("ALL DONE")


