#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037519274954532 商品生命周期管理工作流 > 调整商品经营策略（P2，meta_hit=false）
场景：棉朵BloomBaby 2026-04 月度动销健康度复盘识别 36 个动销异常 SKU，按四路分流规则
      （产品返工 > 清仓去化 > 更换供应商 > 促销拉动兜底）执行互斥分流；每路输出策略参数、
      保守/乐观双情景预期净影响（万元）、执行时间表与风险预案；覆盖四路互斥闭合、
      策略组合冲突裁决与恰压线边界判例。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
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

TID = "7709037519274954532"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH = "2026-04月度动销健康度复盘"
REVIEW_MONTH = "2026-04"
REVIEW_DATE = date(2026, 5, 8)      # 月度复盘会
FREEZE_DATE = date(2026, 5, 10)    # 策略冻结/执行基准日
TRACK_END = date(2026, 7, 31)      # 效果复盘观察截止
TOTAL_SKU = 36
ROUTES = ["清仓去化", "产品返工", "促销拉动", "更换供应商"]

# ============================================================
# 一、样式、公式缓存与通用写表工具（与既有答案包同一实现）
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
ONE_DEC_FMT = "0.0"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q0(x):
    return Decimal(x).quantize(Decimal("1"), rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def pct6_ratio(a, b):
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
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    errors = []
    for (sheet, coord), exp in expected.items():
        fval = wbf[sheet][coord].value
        cval = wbv[sheet][coord].value
        if not (isinstance(fval, str) and fval.startswith("=")):
            errors.append(f"{sheet}!{coord} 未保留公式: {fval!r}")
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
# 二、主数据维度与四路分流规则参数
# ============================================================
CATEGORIES = ["卫浴洗护", "喂养用品", "寝居服饰", "出行用品", "益智玩具", "棉品家居"]
CHANNELS = ["平台旗舰店", "自营平台店", "内容电商店", "微信小程序", "线下母婴店"]
CHANNEL_CAP_WEEKLY = {"平台旗舰店": 320, "自营平台店": 260, "内容电商店": 140,
                      "微信小程序": 180, "线下母婴店": 90}
NAMES = {
    "卫浴洗护": ["云朵婴儿浴巾", "初见婴儿方巾", "月光婴儿浴帽", "小森林婴儿毛巾", "暖阳婴儿浴巾"],
    "喂养用品": ["星辰婴儿围嘴", "初芽婴儿餐盘", "清风婴儿水杯", "小鹿婴儿围兜", "彩虹婴儿学饮杯"],
    "寝居服饰": ["云朵婴儿连体衣", "晚安婴儿睡袋", "晨光婴儿爬服", "柔棉婴儿袜子", "初见婴儿帽子"],
    "出行用品": ["暖阳婴儿抱被", "星空婴儿出行毯", "晨露婴儿推车挂件", "小鹿婴儿尿布包", "月光婴儿背带"],
    "益智玩具": ["棉花婴儿安抚玩偶", "布书婴儿早教套装", "咬胶婴儿牙胶", "星辰婴儿布书", "初芽婴儿摇铃"],
    "棉品家居": ["清风婴儿隔尿垫", "云朵婴儿床单", "柔棉婴儿枕套", "月光婴儿纱布巾", "暖阳婴儿床围"],
}
SUPPLIERS = ["恒温纺织品厂", "绿源棉业", "安睡家纺", "明彩辅料", "恒信包装", "柔棉织造", "童乐棉品"]
CANDIDATE_SUPPLIERS = ["恒信包装", "绿源棉业", "安睡家纺", "恒温纺织品厂", "明彩辅料", "童乐棉品", "柔棉织造"]

# 四路策略参数矩阵（附件04口径；交付物「四路策略参数与双情景测算」同值实现）
# 保守=更差结果口径，乐观=更好结果口径。
PARAMS = {
    "清仓去化": {
        "C": {"discount": D("0.40"), "rate": D("0.70")},
        "O": {"discount": D("0.30"), "rate": D("0.90")},
        "days": 49, "offset": 0, "weeks": 7,
    },
    "产品返工": {
        "C": {"months": D("2.5"), "cost_rate": D("0.08"), "uplift": D("0.20")},
        "O": {"months": D("2.0"), "cost_rate": D("0.05"), "uplift": D("0.35")},
        "halt": D("0.5"), "observe": 6, "days": 70, "offset": 14,
    },
    "促销拉动": {
        "C": {"discount": D("0.15"), "uplift": D("0.15")},
        "O": {"discount": D("0.10"), "uplift": D("0.30")},
        "months": D("0.5"), "days": 14, "offset": 7,
    },
    "更换供应商": {
        "C": {"months": D("3.0"), "stockout": D("0.08")},
        "O": {"months": D("2.5"), "stockout": D("0.04")},
        "days": 84, "offset": 21,
    },
}
PARAM_SUMMARY = {
    "清仓去化": "清仓折扣30%-40%；去化达成率70%-90%；计划周期49天；受渠道周清仓容量约束",
    "产品返工": "返工周期2.0-2.5月；返工成本率5%-8%；月销提升20%-35%；停销系数50%；观察期6月",
    "促销拉动": "促销折扣10%-15%；促销周期0.5月；月销提升15%-30%",
    "更换供应商": "切换周期2.5-3.0月；缺货率4%-8%；成本降幅按附件05逐SKU报价区间下限/上限",
}
RISK_PLAN = {
    "清仓去化": "若49天内去化率低于保守达成率70%或渠道周容量不足，启动折上折与临期下架预案；清仓期禁止同时挂促销避免价格信号冲突。",
    "产品返工": "若返工后投诉率仍高于3%或评价分低于3.8，升级供应商质量审计并评估转清仓；返工期全渠道停售防止旧批次流通。",
    "促销拉动": "若促销14天动销提升低于10%或促销毛利为负，提前结束活动并转清仓评估；促销期禁止叠加清仓折扣。",
    "更换供应商": "若切换期缺货率高于8%或交期继续恶化，启用备选供应商第二货源；切换完成前冻结采购价上调。",
}

# ============================================================
# 三、36 个异常 SKU 主数据与四路分流（互斥闭合）
# ============================================================
POOL = ["清仓去化"] * 12 + ["产品返工"] * 8 + ["促销拉动"] * 10 + ["更换供应商"] * 6
ORDER = ["清仓去化", "产品返工", "促销拉动", "更换供应商"]
NEED = Counter(POOL)
PLANS = []
_ptr = {r: 0 for r in ORDER}
while len(PLANS) < TOTAL_SKU:
    progressed = False
    for r in ORDER:
        if _ptr[r] < NEED[r]:
            PLANS.append(r)
            _ptr[r] += 1
            progressed = True
    assert progressed
assert len(PLANS) == TOTAL_SKU
assert Counter(PLANS) == {"清仓去化": 12, "产品返工": 8, "促销拉动": 10, "更换供应商": 6}

# 每路第 N 个 SKU 的特殊角色（occurrence 0 起）：触发类型、冲突叠加、恰压线边界。
SPECIALS = {
    ("产品返工", 0): {"ret": "0.095", "tag": "返工判例：退货率超标"},
    ("产品返工", 1): {"comp": "0.042", "tag": "返工判例：投诉率超标"},
    ("产品返工", 2): {"rev": "3.6", "tag": "返工判例：评价分偏低"},
    ("产品返工", 3): {"ret": "0.11", "otif": "0.87", "tag": "冲突判例：返工优先于供应商"},
    ("产品返工", 4): {"comp": "0.038", "cvar": "0.18", "tag": "冲突判例：返工优先于供应商-成本偏差"},
    ("产品返工", 5): {"rev": "3.7", "heavy_stock": True, "otif": "0.88",
                     "tag": "冲突判例：返工优先于清仓与供应商三重触发"},
    ("产品返工", 6): {"ret": "0.09", "rev": "3.65", "tag": "返工判例：退货率与评价分双触发"},
    ("产品返工", 7): {"comp": "0.045", "otif": "0.88", "cvar": "0.17",
                     "tag": "冲突判例：返工优先于供应商-双信号"},
    ("清仓去化", 0): {"tag": "清仓判例：标准去化对象"},
    ("清仓去化", 1): {"otif": "0.86", "tag": "冲突判例：清仓优先于供应商"},
    ("清仓去化", 2): {"cvar": "0.19", "tag": "冲突判例：清仓优先于供应商-成本偏差"},
    ("清仓去化", 3): {"tag": "清仓判例：高库龄重库存"},
    ("清仓去化", 4): {"tag": "清仓判例：动销率极低"},
    ("清仓去化", 5): {"otif": "0.88", "tag": "冲突判例：清仓优先于供应商-达成率"},
    ("清仓去化", 6): {"tag": "清仓判例：周转严重超标"},
    ("清仓去化", 7): {"tag": "清仓判例：季末尾货清理"},
    ("清仓去化", 8): {"cvar": "0.21", "otif": "0.87", "tag": "冲突判例：清仓优先于供应商-双信号"},
    ("清仓去化", 9): {"tag": "清仓判例：渠道集中去化"},
    ("清仓去化", 10): {"tag": "清仓判例：折扣深度去化"},
    ("清仓去化", 11): {"tag": "清仓判例：容量约束观察对象"},
    ("更换供应商", 0): {"otif": "0.885", "tag": "供应商判例：交期达成率不达标"},
    ("更换供应商", 1): {"cvar": "0.18", "tag": "供应商判例：成本偏差超预算"},
    ("更换供应商", 2): {"otif": "0.87", "cvar": "0.16", "tag": "供应商判例：交期与成本双触发"},
    ("更换供应商", 3): {"otif": "0.89", "tag": "供应商判例：交期临界不达标"},
    ("更换供应商", 4): {"cvar": "0.22", "tag": "供应商判例：成本偏差高位"},
    ("更换供应商", 5): {"otif": "0.86", "tag": "供应商判例：交期严重不达标"},
    ("促销拉动", 0): {"ret": "0.08", "tag": "恰压线判例：退货率8.0%不触发返工"},
    ("促销拉动", 1): {"rev": "3.8", "tag": "恰压线判例：评价分3.8不触发返工"},
    ("促销拉动", 2): {"otif": "0.90", "cvar": "0.15", "tag": "恰压线判例：达成率90%且成本偏差15%不触发供应商"},
    ("促销拉动", 3): {"stock4x": True, "tag": "恰压线判例：周转120天不触发清仓"},
    ("促销拉动", 4): {"comp": "0.03", "tag": "恰压线判例：投诉率3.0%不触发返工"},
    ("促销拉动", 5): {"pidx": 88, "tag": "促销判例：价格竞争力偏弱"},
    ("促销拉动", 6): {"pidx": 90, "tag": "促销判例：动销环比下滑"},
    ("促销拉动", 7): {"pidx": 92, "tag": "促销判例：新品动销不及预期"},
    ("促销拉动", 8): {"pidx": 86, "tag": "促销判例：价格指数低位"},
    ("促销拉动", 9): {"pidx": 89, "tag": "促销判例：转化率弱势"},
}

# 先确定每路 occurrence -> idx 映射
_route_seen = Counter()
_OCC = {}
for i, r in enumerate(PLANS, 1):
    _route_seen[r] += 1
    _OCC[(r, _route_seen[r] - 1)] = i
_OCC_INV = {v: k for k, v in _OCC.items()}
assert set(_OCC) == set(SPECIALS), (set(_OCC) ^ set(SPECIALS))

# 报价 SKU 集合按 occurrence 角色定位：更换供应商路由的 6 个 idx
SUPPLIER_ROUTE_IDX = sorted(_OCC[("更换供应商", k)] for k in range(6))
assert len(SUPPLIER_ROUTE_IDX) == 6
QUOTE_IDX = set(SUPPLIER_ROUTE_IDX)
# 另挑 8 个非供应商路由 SKU 挂备选报价，避免报价与路由完全相关泄漏
_extra_quote = [i for i in range(1, TOTAL_SKU + 1) if i not in SUPPLIER_ROUTE_IDX]
QUOTE_IDX.update(_extra_quote[:: max(1, len(_extra_quote) // 8)][:8])
QUOTE_IDX = sorted(QUOTE_IDX)
assert len(QUOTE_IDX) == 14 and set(SUPPLIER_ROUTE_IDX) <= set(QUOTE_IDX)


def route_of(it):
    """与交付物 V 列公式一致的四路分流判定。"""
    if it["ret"] > D("0.08") or it["comp"] > D("0.03") or it["rev"] < D("3.8"):
        return "产品返工"
    if it["turnover"] > 120 and it["sth"] < D("0.4"):
        return "清仓去化"
    if it["otif"] < D("0.90") or it["cvar"] > D("0.15"):
        return "更换供应商"
    return "促销拉动"


def abnormal_tags(it):
    tags = []
    if it["ret"] > D("0.07"):
        tags.append("退货率高于类目均值")
    if it["comp"] > D("0.025"):
        tags.append("质量投诉率触发复核")
    if it["rev"] < D("3.85"):
        tags.append("评价分低于关注线")
    if it["otif"] < D("0.92"):
        tags.append("供货交期达成率不达标")
    if it["cvar"] > D("0.12"):
        tags.append("采购成本偏差超预算")
    if it["turnover"] > 110:
        tags.append("库存周转天数超预警线")
    if it["sth"] < D("0.35"):
        tags.append("动销率持续低于类目基准")
    if it["pidx"] < 92:
        tags.append("价格竞争力指数偏弱")
    if not tags:
        tags.append("动销环比下滑")
    return "；".join(tags[:2])


items = []
for idx in range(1, TOTAL_SKU + 1):
    route = PLANS[idx - 1]
    cat = CATEGORIES[(idx - 1) % len(CATEGORIES)]
    channel = CHANNELS[(idx - 1) % len(CHANNELS)]
    sales = 80 + (idx * 41) % 260
    cost = D(25 + (idx * 29) % 110)
    price = q2(cost * (D("1.36") + D((idx * 7) % 4) * D("0.04")))

    # 安全基线信号
    ret = D("0.02") + D((idx * 3) % 5) * D("0.01")          # 0.02-0.06
    comp = D((idx * 7) % 25) * D("0.001")                   # 0.000-0.024
    rev = D("3.9") + D((idx * 11) % 7) * D("0.1")           # 3.9-4.5
    otif = D("0.93") + D((idx * 5) % 7) * D("0.01")         # 0.93-0.99
    cvar = D((idx * 13) % 12) * D("0.01")                   # 0.00-0.11
    pidx = 86 + (idx * 9) % 26                               # 86-111

    occ_num = _OCC_INV[idx][1]
    spec = SPECIALS.get((route, occ_num), {})

    # 库存：清仓去化与返工三重冲突判例用重库存，其余按 1-3 倍月销
    if spec.get("stock4x"):
        stock = sales * 4
    elif spec.get("heavy_stock") or route == "清仓去化":
        stock = sales * 5 + (idx * 17) % 150
    else:
        stock = sales * (1 + (idx % 3))

    # 触发/边界覆盖
    if "ret" in spec:
        ret = D(spec["ret"])
    if "comp" in spec:
        comp = D(spec["comp"])
    if "rev" in spec:
        rev = D(spec["rev"])
    if "otif" in spec:
        otif = D(spec["otif"])
    if "cvar" in spec:
        cvar = D(spec["cvar"])
    if "pidx" in spec:
        pidx = int(spec["pidx"])

    turnover = int(q0(D(stock) * D(30) / D(sales)))
    sth = D(sales) / D(sales + stock)

    it = dict(
        idx=idx,
        sku_id=f"BD26-{idx:03d}",
        name=NAMES[cat][(idx - 1) % len(NAMES[cat])],
        cat=cat,
        channel=channel,
        sales=sales,
        stock=stock,
        cost=cost,
        price=price,
        ret=ret, comp=comp, rev=rev, otif=otif, cvar=cvar, pidx=pidx,
        turnover=turnover,
        sth=sth,
        supplier_cur=SUPPLIERS[(idx - 1) % len(SUPPLIERS)],
        supplier_cand=CANDIDATE_SUPPLIERS[(idx - 1) % len(CANDIDATE_SUPPLIERS)],
        cap_weekly=CHANNEL_CAP_WEEKLY[channel],
        route=route,
        occ=occ_num,
        tag=spec.get("tag", ""),
    )
    it["tags"] = abnormal_tags(it)
    it["route_actual"] = route_of(it)
    items.append(it)

# 分流断言：计划路由必须等于规则实评路由（防输入偏移导致分流漂移）
for it in items:
    assert it["route_actual"] == it["route"], (it["idx"], it["route"], it["route_actual"],
                                             it["ret"], it["comp"], it["rev"],
                                             it["turnover"], it["sth"], it["otif"], it["cvar"])
route_counts = Counter(it["route"] for it in items)
assert route_counts == {"清仓去化": 12, "产品返工": 8, "促销拉动": 10, "更换供应商": 6}, route_counts

# 供应商报价区间：QUOTE_IDX 内 SKU 分配保守/乐观降幅（下限/上限）
for k, idx in enumerate(QUOTE_IDX):
    it = items[idx - 1]
    lo = D("0.05") + D((idx * 3) % 4) * D("0.01")          # 0.05-0.08
    hi = lo + D("0.03") + D((idx * 5) % 3) * D("0.01")     # lo+0.03~0.05
    it["delta_c"], it["delta_o"] = lo, hi
    it["quote_range"] = f"{int(lo * 100)}%-{int(hi * 100)}%"
for it in items:
    if "delta_c" not in it:
        it["delta_c"] = it["delta_o"] = None
        it["quote_range"] = ""


# ============================================================
# 四、双情景预期净影响实算（与交付物公式逐格一致）
# ============================================================
def effect_of(it, scen):
    """scen='C' 保守 / 'O' 乐观；返回 Decimal 万元（ROUND_HALF_UP 2 位）。"""
    r = it["route"]
    p = PARAMS[r][scen]
    sales, stock, cost, price = it["sales"], it["stock"], it["cost"], it["price"]
    margin = price - cost
    if r == "清仓去化":
        qty_plan = q0(D(stock) * p["rate"])
        cap = D(it["cap_weekly"]) * D(PARAMS[r]["weeks"])
        qty = min(qty_plan, cap)
        it.setdefault("_qty_" + scen, qty)
        return q2(qty * (price * (1 - p["discount"]) - cost) / D(10000))
    if r == "产品返工":
        gain = D(sales) * p["uplift"] * margin * D(PARAMS[r]["observe"])
        rcost = D(sales) * p["months"] * cost * p["cost_rate"]
        halt = D(sales) * margin * p["months"] * PARAMS[r]["halt"]
        return q2((gain - rcost - halt) / D(10000))
    if r == "促销拉动":
        return q2(D(sales) * PARAMS[r]["months"] * p["uplift"]
                  * (price * (1 - p["discount"]) - cost) / D(10000))
    if r == "更换供应商":
        save = D(sales) * D(12) * cost * it["delta_" + scen.lower()]
        loss = D(sales) * margin * p["months"] * p["stockout"]
        return q2((save - loss) / D(10000))
    raise AssertionError(r)


for it in items:
    it["eff_c"] = effect_of(it, "C")
    it["eff_o"] = effect_of(it, "O")
    it["eff_gap"] = q2(it["eff_o"] - it["eff_c"])
    it["start_off"] = PARAMS[it["route"]]["offset"]
    it["plan_days"] = PARAMS[it["route"]]["days"]
    it["start_date"] = FREEZE_DATE + timedelta(days=it["start_off"])
    it["end_date"] = it["start_date"] + timedelta(days=it["plan_days"] - 1)
    it["review_date"] = it["end_date"] + timedelta(days=14)

# 情景一致性：乐观应不劣于保守（清仓/返工为成本项，符号为负时乐观损失更小）
for it in items:
    assert it["eff_o"] >= it["eff_c"], (it["sku_id"], it["route"], it["eff_c"], it["eff_o"])

# 供应商路由 SKU 必须有报价区间
for it in items:
    if it["route"] == "更换供应商":
        assert it["delta_c"] is not None and it["delta_o"] is not None, it["sku_id"]

route_totals = {}
for r in ROUTES:
    sub = [it for it in items if it["route"] == r]
    route_totals[r] = dict(
        count=len(sub),
        eff_c=sum(it["eff_c"] for it in sub),
        eff_o=sum(it["eff_o"] for it in sub),
    )
    route_totals[r]["gap"] = q2(route_totals[r]["eff_o"] - route_totals[r]["eff_c"])
TOTAL_EFF_C = q2(sum(route_totals[r]["eff_c"] for r in ROUTES))
TOTAL_EFF_O = q2(sum(route_totals[r]["eff_o"] for r in ROUTES))
TOTAL_GAP = q2(TOTAL_EFF_O - TOTAL_EFF_C)
# 金额勾稽：四路分项合计 = 总额
assert q2(sum(route_totals[r]["eff_c"] for r in ROUTES)) == q2(sum(it["eff_c"] for it in items))
assert q2(sum(route_totals[r]["eff_o"] for r in ROUTES)) == q2(sum(it["eff_o"] for it in items))

# 清仓容量约束命中统计
capped = [it for it in items if it["route"] == "清仓去化"
          and it.get("_qty_C") is not None
          and it["_qty_C"] < q0(D(it["stock"]) * PARAMS["清仓去化"]["C"]["rate"])]
capped_o = [it for it in items if it["route"] == "清仓去化"
            and it.get("_qty_O") is not None
            and it["_qty_O"] < q0(D(it["stock"]) * PARAMS["清仓去化"]["O"]["rate"])]

# 判例索引
TAG2IDX = {it["tag"]: it["idx"] for it in items if it["tag"]}
max_gap_item = max(items, key=lambda it: it["eff_gap"])

print("routes:", dict(route_counts))
print("eff totals C/O/gap:", TOTAL_EFF_C, TOTAL_EFF_O, TOTAL_GAP)
print("capped C/O:", len(capped), len(capped_o))

# ============================================================
# 五、附件01 月度动销健康度复盘批次总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "批次总账"
rows = []
for it in items:
    rows.append([
        it["sku_id"], it["name"], it["cat"], it["channel"], REVIEW_MONTH,
        it["sales"], it["stock"], it["cost"], it["price"], "异常品待分流",
        f"动销健康度月报/{it['channel']}/{it['cat']}/{it['sku_id']}",
    ])
write_table(ws, 1,
            ["SKU编号", "品名", "类目", "渠道", "复盘月", "月均销量件", "当前库存件",
             "单位成本元", "单位售价元", "批次状态", "证据位置"],
            rows,
            fmts={5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: NUM2_FMT, 9: NUM2_FMT},
            widths=[12, 22, 10, 12, 10, 12, 12, 12, 12, 12, 44],
            title=f"{ENTITY} · 附件01 {BATCH}动销异常品批次总账（{TOTAL_SKU}个SKU）",
            notes=["口径：月均销量与当前库存为2026-04复盘月实盘数据；单位成本/售价为人民币元；"
                   "本附件只提供批次对象与经营基数，不给出分流结论与策略参数。"])
ws2 = wb.create_sheet("类目渠道矩阵")
mat_rows = []
for cat in CATEGORIES:
    sub = [it for it in items if it["cat"] == cat]
    mat_rows.append([cat, len(sub), sum(it["sales"] for it in sub), sum(it["stock"] for it in sub),
                     "、".join(sorted({it["channel"] for it in sub}))])
write_table(ws2, 1, ["类目", "SKU数", "月均销量合计件", "当前库存合计件", "涉及渠道"], mat_rows,
            fmts={2: INT_FMT, 3: INT_FMT, 4: INT_FMT}, widths=[12, 10, 16, 16, 60],
            title=f"{ENTITY} · 附件01 类目分布矩阵")
ws3 = wb.create_sheet("复盘节点")
node_rows = [
    ["复盘数据截止", date(2026, 4, 30), "经营分析组", "2026-04月度动销数据冻结"],
    ["月度健康度复盘会", REVIEW_DATE, "商品委员会", f"识别{TOTAL_SKU}个动销异常SKU进入策略调整批次"],
    ["策略冻结基准日", FREEZE_DATE, "商品经营策略组", "四路分流结果与策略参数冻结，执行排期自此顺延"],
    ["执行观察截止", TRACK_END, "经营分析组", "双情景预期效果复盘与策略复核节点"],
]
write_table(ws3, 1, ["节点", "日期", "责任角色", "说明"], node_rows,
            fmts={2: DATE_FMT}, widths=[18, 12, 18, 80],
            title=f"{ENTITY} · 附件01 复盘与策略调整批次节点")
wb.save(os.path.join(ATT, "附件01_月度动销健康度复盘批次总账.xlsx"))
print("att01 done")

# ============================================================
# 六、附件02 动销异常识别与四路分流规则矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "异常识别口径"
screen_rows = [
    ["复盘周期", REVIEW_MONTH, "月度动销健康度复盘"],
    ["纳入条件", "满足下列任一即列入异常品观察池", "动销率低于类目基准80%、库存周转天数超90天、退货率超5%、质量投诉率超2%、供货达成率低于95%、采购成本偏差超10%、价格指数低于95"],
    ["本批次规模", TOTAL_SKU, "个SKU，全部为已确认异常品"],
    ["分流前提", "每个异常品必须且只能分流到四条路径之一", "分流计数闭合=36"],
]
write_table(ws, 1, ["项目", "口径", "说明"], screen_rows,
            widths=[14, 40, 110],
            title=f"{ENTITY} · 附件02 动销异常识别口径",
            notes=["口径：本附件给出异常品识别与分流规则，不含任何SKU的分流结果；分流判定必须由诊断信号按规则唯一复算。"])
ws2 = wb.create_sheet("四路分流规则")
route_rows = [
    ["P1", "产品返工", "退货率>8% 或 质量投诉率>3% 或 评价分<3.8（满足任一）",
     "质量/口碑驱动问题优先修复产品本身", "多路触发时本路优先级最高"],
    ["P2", "清仓去化", "库存周转天数>120天 且 动销率<40%（两条件须同时满足）",
     "重库存止损处置存量", "优先级次于产品返工；与更换供应商冲突时本路优先"],
    ["P3", "更换供应商", "供货达成率<90% 或 采购成本偏差率>15%（满足任一）",
     "供给侧问题切换货源", "优先级低于返工与清仓；促销拉动为兜底"],
    ["P4", "促销拉动", "未命中P1/P2/P3任一触发条件的异常品",
     "需求侧拉动兜底策略", "仅在前三路均不触发时生效"],
]
write_table(ws2, 1, ["优先级", "分流路径", "触发条件", "策略定位", "互斥与冲突裁决"], route_rows,
            widths=[10, 12, 56, 30, 52],
            title=f"{ENTITY} · 附件02 四路分流规则矩阵（互斥闭合）",
            notes=["口径：按P1→P4顺序判定，首个命中即分流，保证每个SKU唯一路径；"
                   "指标恰等于阈值不触发（严格大于/小于）；周转天数=期末库存×30÷月均销量，动销率=月均销量÷(月均销量+期末库存)。"])
ws3 = wb.create_sheet("术语与证据口径")
term_rows = [
    ["周转天数", "期末库存件数×30÷月均销量件数，保留整数（四舍五入）"],
    ["动销率", "月均销量件数÷(月均销量件数+期末库存件数)，比例口径"],
    ["供货达成率", "按时足量交付批次占比，阈值90%（等于90%不触发更换供应商）"],
    ["成本偏差率", "(实际采购单价-预算单价)÷预算单价，阈值15%（等于15%不触发）"],
    ["恰压线判例", "指标恰等于阈值的边界情形，按严格不等式判定为不触发"],
    ["策略组合冲突", "同一SKU同时满足多路触发条件时，按P1>P2>P3>P4优先级裁决唯一路径"],
]
write_table(ws3, 1, ["术语", "定义"], term_rows,
            widths=[16, 120], title=f"{ENTITY} · 附件02 术语与证据口径")
wb.save(os.path.join(ATT, "附件02_动销异常识别与四路分流规则矩阵.xlsx"))
print("att02 done")

# ============================================================
# 七、附件03 异常品诊断信号与证据台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "诊断信号明细"
rows = []
for it in items:
    rows.append([
        it["sku_id"], it["name"], it["cat"], it["channel"],
        it["ret"], it["comp"], it["rev"], it["otif"], it["cvar"], it["pidx"],
        it["tags"], it["supplier_cur"],
    ])
write_table(ws, 1,
            ["SKU编号", "品名", "类目", "渠道", "退货率", "质量投诉率", "评价分",
             "供货达成率", "成本偏差率", "价格指数", "复盘异常标记", "当前供应商"],
            rows,
            fmts={5: PCT6_FMT, 6: PCT6_FMT, 7: ONE_DEC_FMT, 8: PCT6_FMT, 9: PCT6_FMT, 10: INT_FMT},
            widths=[12, 22, 10, 12, 10, 12, 10, 12, 12, 10, 52, 16],
            title=f"{ENTITY} · 附件03 异常品诊断信号明细（{TOTAL_SKU}个SKU）",
            notes=["口径：退货率/投诉率/达成率/成本偏差率为比例口径；评价分1-5分；价格指数=本品价格÷类目均价×100；"
                   "本表只提供诊断信号事实，分流判定按附件02规则复算。"])
ws2 = wb.create_sheet("信号证据摘录")
extract_rows = []
for it in items:
    text = (f"{it['name']}（{it['sku_id']}）2026-04复盘月：退货率{it['ret']:.2%}、质量投诉率{it['comp']:.2%}、"
            f"评价分{it['rev']:.1f}、供货达成率{it['otif']:.2%}、成本偏差率{it['cvar']:.2%}、"
            f"价格指数{it['pidx']}；复盘标记：{it['tags']}。")
    extract_rows.append([f"EX-{it['idx']:03d}", it["sku_id"], it["cat"], it["channel"], text,
                         f"动销健康度月报/{it['channel']}/{it['cat']}/{it['sku_id']}", "双人复核", "0.930000"])
write_table(ws2, 1,
            ["摘录编号", "SKU编号", "类目", "渠道", "信号证据摘录", "来源位置", "复核", "置信度"],
            extract_rows, fmts={8: PCT6_FMT}, widths=[12, 12, 10, 12, 120, 52, 10, 10],
            title=f"{ENTITY} · 附件03 诊断信号证据摘录（{len(extract_rows)}条）")
ws3 = wb.create_sheet("提取质量控制")
qc_rows = [
    ["提取SKU数", len(items), "个", "36个异常SKU全部完成信号提取"],
    ["证据摘录数", len(extract_rows), "条", "每条信号对应一条证据摘录"],
    ["平均提取置信度", q6(sum(D("0.93") for _ in items) / D(len(items))), "比例", "逐条双人复核置信度"],
]
write_table(ws3, 1, ["指标", "数值", "单位", "说明"], qc_rows,
            widths=[20, 14, 10, 80], title=f"{ENTITY} · 附件03 提取质量控制")
for r in range(4, 6):
    ws3.cell(row=r, column=2).number_format = INT_FMT
ws3.cell(row=6, column=2).number_format = PCT6_FMT
wb.save(os.path.join(ATT, "附件03_异常品诊断信号与证据台账.xlsx"))
print("att03 done")

# ============================================================
# 八、附件04 策略参数与双情景测算口径
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "策略参数矩阵"
param_rows = []
param_order = [("清仓去化", "保守"), ("清仓去化", "乐观"), ("产品返工", "保守"), ("产品返工", "乐观"),
               ("促销拉动", "保守"), ("促销拉动", "乐观"), ("更换供应商", "保守"), ("更换供应商", "乐观")]
param_notes = {
    ("清仓去化", "保守"): "折扣率40%、去化达成率70%；净现金流影响=去化量×(售价×(1-折扣)-成本)/10000万元",
    ("清仓去化", "乐观"): "折扣率30%、去化达成率90%；同上口径",
    ("产品返工", "保守"): "周期2.5月、成本率8%、提升20%；净收益=月销×提升×毛利×6月-月销×周期×成本×成本率-月销×毛利×周期×50%",
    ("产品返工", "乐观"): "周期2.0月、成本率5%、提升35%；同上口径",
    ("促销拉动", "保守"): "折扣15%、提升15%、周期0.5月；净收益=月销×0.5×提升×(售价×(1-折扣)-成本)/10000万元",
    ("促销拉动", "乐观"): "折扣10%、提升30%、周期0.5月；同上口径",
    ("更换供应商", "保守"): "切换3.0月、缺货率8%；净收益=月销×12×成本×报价降幅下限-月销×毛利×切换月数×缺货率",
    ("更换供应商", "乐观"): "切换2.5月、缺货率4%；降幅取报价区间上限",
}
for rname, scen in param_order:
    p = PARAMS[rname]["C" if scen == "保守" else "O"]
    row = [rname, scen]
    # 列：折扣率/达成率/周期月数/成本率/提升幅度/停销系数/缺货率/计划周期天数/顺延天数/观察期月数/说明
    row += [
        p.get("discount", ""), p.get("rate", ""),
        p.get("months", PARAMS[rname].get("months", "")),
        p.get("cost_rate", ""), p.get("uplift", ""), PARAMS[rname].get("halt", ""),
        p.get("stockout", ""), PARAMS[rname]["days"], PARAMS[rname]["offset"],
        PARAMS[rname].get("observe", ""), param_notes[(rname, scen)],
    ]
    param_rows.append(row)
write_table(ws, 1,
            ["分流路径", "情景", "折扣或让利率", "去化达成率", "周期月数", "成本费用率", "提升幅度",
             "停销系数", "缺货率", "计划周期天数", "启动顺延天数", "观察期月数", "参数口径说明"],
            param_rows,
            fmts={3: PCT6_FMT, 4: PCT6_FMT, 6: PCT6_FMT, 7: PCT6_FMT, 8: PCT6_FMT, 9: PCT6_FMT},
            widths=[12, 8, 12, 12, 10, 12, 10, 10, 10, 12, 12, 10, 90],
            title=f"{ENTITY} · 附件04 四路策略参数矩阵（保守/乐观双情景）",
            notes=["口径：保守=更差结果口径（更深折扣/更低达成/更长周期/更高成本/更低提升/更高缺货）；"
                   "乐观=更好结果口径；金额单位万元、2位小数，比例保留6位小数。"])
ws2 = wb.create_sheet("预期效果测算口径")
eff_rows = [
    ["清仓去化", "预计去化量=MIN(ROUND(库存×去化达成率,0), 渠道周清仓容量×计划周数)；净现金流影响=去化量×(售价×(1-折扣率)-单位成本)÷10000万元",
     "结果通常为负（去化损失），乐观情景损失更小", "49天=7周；受渠道周容量约束"],
    ["产品返工", "净收益=月销量×提升幅度×(售价-成本)×观察期6月 - 月销量×返工周期月数×单位成本×成本率 - 月销量×(售价-成本)×返工周期月数×停销系数50%",
     "返工为投入换改善，保守情景可能为负", "观察期6月；停销系数50%固定"],
    ["促销拉动", "净收益=月销量×促销周期月数0.5×提升幅度×(售价×(1-促销折扣率)-单位成本)÷10000万元",
     "增量毛利口径，保守折扣更深/提升更低", "促销周期0.5月固定"],
    ["更换供应商", "净收益=月销量×12×单位成本×报价降幅 - 月销量×(售价-成本)×切换周期月数×缺货率",
     "年度采购节约减切换期缺货损失", "降幅按附件05逐SKU报价区间下限(保守)/上限(乐观)"],
]
write_table(ws2, 1, ["分流路径", "测算公式口径", "情景说明", "固定参数"], eff_rows,
            widths=[12, 100, 34, 40], title=f"{ENTITY} · 附件04 预期效果测算口径",
            notes=["口径：金额=万元（÷10000）；所有SKU按同一路径参数实算，分路合计=Σ逐SKU结果；"
                   "情景差=乐观-保守，恒不小于0。"])
ws3 = wb.create_sheet("风险预案矩阵")
risk_rows = [
    ["清仓去化", "去化不及预期", "49天内去化率低于70%或渠道容量不足", "启动折上折与临期下架预案，必要时转临期渠道", "商品运营+渠道运营"],
    ["清仓去化", "价格信号冲突", "清仓期SKU被同时挂促销", "清仓期禁止促销叠加，价格监控周检", "商品运营"],
    ["产品返工", "返工后质量仍差", "返工后投诉率仍>3%或评价分<3.8", "升级供应商质量审计，评估转清仓", "商品委员会"],
    ["产品返工", "停售损失扩大", "返工周期超过2.5月", "压缩返工范围或启用备用方案，控制停销损失", "供应链计划"],
    ["促销拉动", "拉动效果不达预期", "促销14天提升<10%或促销毛利为负", "提前结束活动，转清仓评估", "渠道运营"],
    ["促销拉动", "折扣透支毛利", "促销折扣叠加清仓折扣", "促销期禁止清仓折扣叠加", "商品运营"],
    ["更换供应商", "切换期缺货", "切换期缺货率>8%或交期继续恶化", "启用备选供应商第二货源，冻结采购价上调", "供应链计划"],
    ["更换供应商", "新供应商质量波动", "新货样合格率低于95%", "首批小单验证，未达标退回并重谈", "品控组"],
]
write_table(ws3, 1, ["分流路径", "风险事项", "触发条件", "预案动作", "责任角色"], risk_rows,
            widths=[12, 18, 44, 56, 20], title=f"{ENTITY} · 附件04 分路风险预案矩阵")
ws4 = wb.create_sheet("执行时间表口径")
tl_rows = [
    ["策略基准日", FREEZE_DATE.isoformat(), "策略冻结日，执行排期自此顺延"],
    ["启动顺延天数", "清仓0天/促销7天/返工14天/供应商21天", "避免四路资源与价格信号冲突，错峰启动"],
    ["计划周期天数", "清仓49天/返工70天/促销14天/供应商84天", "均为7的倍数，便于周度复盘"],
    ["里程碑", "立项锁定→执行启动→中期检查→执行结束→效果复盘", "复盘日=执行结束后14天"],
    ["效果复盘截止", TRACK_END.isoformat(), "双情景预期与实际偏差复核节点"],
]
write_table(ws4, 1, ["项目", "口径", "说明"], tl_rows,
            widths=[18, 60, 80], title=f"{ENTITY} · 附件04 执行时间表口径")
wb.save(os.path.join(ATT, "附件04_策略参数与双情景测算口径.xlsx"))
print("att04 done")

# ============================================================
# 九、附件05 供应商与渠道资源登记
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "备选供应商报价台账"
quote_rows = []
for it in items:
    if it["delta_c"] is None:
        continue
    quote_rows.append([
        it["sku_id"], it["name"], it["supplier_cur"], it["supplier_cand"], it["quote_range"],
        45 + (it["idx"] * 3) % 40, "报价有效期90天，需样品复测", "备选报价储备，不代表已启用切换",
    ])
write_table(ws, 1,
            ["SKU编号", "品名", "当前供应商", "候选供应商", "报价降幅区间", "切换周期评估天数", "质量要求", "备注"],
            quote_rows,
            fmts={6: INT_FMT}, widths=[12, 22, 14, 14, 14, 16, 30, 34],
            title=f"{ENTITY} · 附件05 备选供应商报价台账（{len(quote_rows)}个SKU）",
            notes=["口径：报价降幅区间=候选供应商相对当前供应商的成本降幅区间；"
                   "保守情景取下限、乐观情景取上限；本表为资源储备，不预设分流结果。"])
ws2 = wb.create_sheet("渠道清仓容量台账")
cap_rows = []
for ch in CHANNELS:
    cap_rows.append([ch, CHANNEL_CAP_WEEKLY[ch], "45%",
                     "清仓去化渠道周容量约束；折扣上限约束清仓折扣率不得超过45%"])
write_table(ws2, 1, ["渠道", "周清仓容量件", "清仓折扣上限", "备注"], cap_rows,
            fmts={2: INT_FMT}, widths=[14, 16, 14, 70],
            title=f"{ENTITY} · 附件05 渠道清仓容量台账",
            notes=["口径：周清仓容量=该渠道为单SKU清仓去化分配的周度上架/动销容量；"
                   "预计去化量=MIN(ROUND(库存×达成率,0), 周容量×计划周数)。"])
ws3 = wb.create_sheet("促销档期排期")
promo_rows = []
for ch in CHANNELS:
    promo_rows.append([ch, "2026-W20~W26", "每周1-2档", "促销拉动路径可用档期；14天周期对应2周窗口"])
write_table(ws3, 1, ["渠道", "可用促销周次", "每周档位", "备注"], promo_rows,
            widths=[14, 18, 14, 60], title=f"{ENTITY} · 附件05 促销档期排期")
ws4 = wb.create_sheet("资源约束说明")
res_rows = [
    ["清仓容量", "渠道周清仓容量见上表；去化量超过容量时按MIN取值，超出部分顺延评估"],
    ["供应商切换", "候选供应商报价见报价台账；切换周期评估45-85天，缺货率按参数矩阵口径"],
    ["促销档期", "促销拉动限2026-W20~W26档期；与清仓去化互斥，不得同SKU并行"],
    ["时间冲突", "四路启动顺延0/7/14/21天错峰，避免同日多路径资源争抢"],
]
write_table(ws4, 1, ["约束项", "说明"], res_rows,
            widths=[16, 120], title=f"{ENTITY} · 附件05 策略执行资源约束说明")
wb.save(os.path.join(ATT, "附件05_供应商与渠道资源登记.xlsx"))
print("att05 done")

# ============================================================
# 十、交付物：策略调整报告（7 sheet，真实公式 + OOXML 缓存）
# ============================================================
DELIV_NAME = "棉朵BloomBaby_2026-04月度动销复盘商品经营策略调整报告.xlsx"
PRM = "'四路策略参数与双情景测算'"
DET = "'异常品分流明细'"
CASE = "'风险预案与边界判例库'"
OVW = "'策略调整结论总览'"

wb = openpyxl.Workbook()
ws_ovw = wb.active
ws_ovw.title = "策略调整结论总览"
ws_det = wb.create_sheet("异常品分流明细")
ws_prm = wb.create_sheet("四路策略参数与双情景测算")
ws_tl = wb.create_sheet("执行时间表")
ws_case = wb.create_sheet("风险预案与边界判例库")
ws_dash = wb.create_sheet("分流看板")
ws_rpt = wb.create_sheet("策略调整报告与后续动作")

# ---------- Sheet2 异常品分流明细（先建，公式被其他表引用） ----------
det_headers = [
    "SKU编号", "品名", "类目", "渠道", "月均销量件", "当前库存件", "单位成本元", "单位售价元",
    "退货率", "质量投诉率", "评价分", "供货达成率", "成本偏差率", "价格指数",
    "周转天数", "动销率", "复盘异常标记", "证据位置",
    "供应商降幅_保守", "供应商降幅_乐观", "渠道周清仓容量件",
    "分流路径", "策略参数摘要", "启动顺延天数", "计划周期天数",
    "策略启动日", "策略结束日", "保守净影响万元", "乐观净影响万元", "情景差万元", "风险预案",
]
det_fmts = {5: INT_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: NUM2_FMT,
            9: PCT6_FMT, 10: PCT6_FMT, 11: ONE_DEC_FMT, 12: PCT6_FMT, 13: PCT6_FMT,
            14: INT_FMT, 15: INT_FMT, 16: PCT6_FMT,
            19: PCT6_FMT, 20: PCT6_FMT, 21: INT_FMT,
            24: INT_FMT, 25: INT_FMT, 26: DATE_FMT, 27: DATE_FMT,
            28: NUM2_FMT, 29: NUM2_FMT, 30: NUM2_FMT}
det_widths = [12, 22, 10, 12, 11, 11, 11, 11, 9, 11, 8, 11, 11, 9, 10, 9, 46, 44,
              12, 12, 12, 11, 52, 9, 10, 11, 11, 13, 13, 13, 60]
det_rows = []
for it in items:
    i = it["idx"] + 3  # 数据行号：标题r1、表头r3、数据r4起
    route = it["route"]
    v_formula = (f'=IF(OR(I{i}>0.08,J{i}>0.03,K{i}<3.8),"产品返工",'
                 f'IF(AND(O{i}>120,P{i}<0.4),"清仓去化",'
                 f'IF(OR(L{i}<0.9,M{i}>0.15),"更换供应商","促销拉动")))')
    x_formula = (f'=IF(V{i}="清仓去化",{PRM}!$K$5,'
                 f'IF(V{i}="产品返工",{PRM}!$K$7,'
                 f'IF(V{i}="促销拉动",{PRM}!$K$9,'
                 f'IF(V{i}="更换供应商",{PRM}!$K$11,0))))')
    y_formula = (f'=IF(V{i}="清仓去化",{PRM}!$J$5,'
                 f'IF(V{i}="产品返工",{PRM}!$J$7,'
                 f'IF(V{i}="促销拉动",{PRM}!$J$9,'
                 f'IF(V{i}="更换供应商",{PRM}!$J$11,0))))')
    # 保守情景分支（参数表 C 情景行：清仓5/返工7/促销9/供应商11）
    ab_clean = (f'MIN(ROUND(F{i}*{PRM}!$D$5,0),U{i}*{PRM}!$J$5/7)'
                f'*(H{i}*(1-{PRM}!$C$5)-G{i})/10000')
    ab_rework = (f'(E{i}*{PRM}!$G$7*(H{i}-G{i})*{PRM}!$L$7'
                 f'-E{i}*{PRM}!$E$7*G{i}*{PRM}!$F$7'
                 f'-E{i}*(H{i}-G{i})*{PRM}!$E$7*{PRM}!$H$7)/10000')
    ab_promo = (f'E{i}*{PRM}!$E$9*{PRM}!$G$9*(H{i}*(1-{PRM}!$C$9)-G{i})/10000')
    ab_supp = (f'(E{i}*12*G{i}*S{i}-E{i}*(H{i}-G{i})*{PRM}!$E$11*{PRM}!$I$11)/10000')
    ab_formula = (f'=IF(V{i}="清仓去化",ROUND({ab_clean},2),'
                  f'IF(V{i}="产品返工",ROUND({ab_rework},2),'
                  f'IF(V{i}="促销拉动",ROUND({ab_promo},2),'
                  f'ROUND({ab_supp},2))))')
    # 乐观情景分支（O 情景行：清仓6/返工8/促销10/供应商12；供应商降幅取T列）
    ac_clean = (f'MIN(ROUND(F{i}*{PRM}!$D$6,0),U{i}*{PRM}!$J$6/7)'
                f'*(H{i}*(1-{PRM}!$C$6)-G{i})/10000')
    ac_rework = (f'(E{i}*{PRM}!$G$8*(H{i}-G{i})*{PRM}!$L$8'
                 f'-E{i}*{PRM}!$E$8*G{i}*{PRM}!$F$8'
                 f'-E{i}*(H{i}-G{i})*{PRM}!$E$8*{PRM}!$H$8)/10000')
    ac_promo = (f'E{i}*{PRM}!$E$10*{PRM}!$G$10*(H{i}*(1-{PRM}!$C$10)-G{i})/10000')
    ac_supp = (f'(E{i}*12*G{i}*T{i}-E{i}*(H{i}-G{i})*{PRM}!$E$12*{PRM}!$I$12)/10000')
    ac_formula = (f'=IF(V{i}="清仓去化",ROUND({ac_clean},2),'
                  f'IF(V{i}="产品返工",ROUND({ac_rework},2),'
                  f'IF(V{i}="促销拉动",ROUND({ac_promo},2),'
                  f'ROUND({ac_supp},2))))')
    det_rows.append([
        it["sku_id"], it["name"], it["cat"], it["channel"], it["sales"], it["stock"],
        it["cost"], it["price"], it["ret"], it["comp"], it["rev"], it["otif"],
        it["cvar"], it["pidx"],
        (f"=ROUND(F{i}*30/E{i},0)", it["turnover"]),
        (f"=E{i}/(E{i}+F{i})", float(it["sth"])),
        it["tags"],
        f"动销健康度月报/{it['channel']}/{it['cat']}/{it['sku_id']}",
        it["delta_c"], it["delta_o"], it["cap_weekly"],
        (v_formula, it["route_actual"]),
        PARAM_SUMMARY[route],
        (x_formula, it["start_off"]),
        (y_formula, it["plan_days"]),
        (f"=DATE(2026,5,10)+X{i}", excel_serial(it["start_date"])),
        (f"=Z{i}+Y{i}-1", excel_serial(it["end_date"])),
        (ab_formula, it["eff_c"]),
        (ac_formula, it["eff_o"]),
        (f"=ROUND(AC{i}-AB{i},2)", it["eff_gap"]),
        RISK_PLAN[route],
    ])
write_table(ws_det, 1, det_headers, det_rows, fmts=det_fmts, widths=det_widths,
            title=f"{ENTITY} · {BATCH}异常品四路分流与策略调整明细（{TOTAL_SKU}个SKU）",
            notes=["口径：O周转天数=ROUND(库存×30÷月均销量,0)；P动销率=月均销量÷(月均销量+库存)；"
                   "V分流路径按P1产品返工>P2清仓去化>P3更换供应商>P4促销拉动互斥判定，指标恰等于阈值不触发；"
                   "AB/AC为保守/乐观情景逐SKU净影响（万元，保留2位小数），AD=AC-AB；清仓去化受渠道周清仓容量约束（MIN取值）。"])
wrap_all(ws_det)

# ---------- Sheet3 四路策略参数与双情景测算 ----------
param_order = [("清仓去化", "保守"), ("清仓去化", "乐观"), ("产品返工", "保守"), ("产品返工", "乐观"),
               ("促销拉动", "保守"), ("促销拉动", "乐观"), ("更换供应商", "保守"), ("更换供应商", "乐观")]
param_notes = {
    ("清仓去化", "保守"): "折扣率40%、去化达成率70%；净现金流=去化量×(售价×(1-折扣)-成本)÷10000万元；去化量受渠道周容量约束",
    ("清仓去化", "乐观"): "折扣率30%、去化达成率90%；同上口径",
    ("产品返工", "保守"): "周期2.5月、成本率8%、提升20%；净收益=月销×提升×毛利×观察期6月-月销×周期×成本×成本率-月销×毛利×周期×停销系数50%",
    ("产品返工", "乐观"): "周期2.0月、成本率5%、提升35%；同上口径",
    ("促销拉动", "保守"): "折扣15%、提升15%、周期0.5月；净收益=月销×0.5×提升×(售价×(1-折扣)-成本)÷10000万元",
    ("促销拉动", "乐观"): "折扣10%、提升30%、周期0.5月；同上口径",
    ("更换供应商", "保守"): "切换3.0月、缺货率8%；净收益=月销×12×成本×报价降幅下限-月销×毛利×切换月数×缺货率",
    ("更换供应商", "乐观"): "切换2.5月、缺货率4%；降幅取报价区间上限",
}
param_rows = []
for rname, scen in param_order:
    p = PARAMS[rname]["C" if scen == "保守" else "O"]
    param_rows.append([
        rname, scen,
        p.get("discount", ""), p.get("rate", ""),
        p.get("months", PARAMS[rname].get("months", "")),
        p.get("cost_rate", ""), p.get("uplift", ""), PARAMS[rname].get("halt", ""),
        p.get("stockout", ""), PARAMS[rname]["days"], PARAMS[rname]["offset"],
        PARAMS[rname].get("observe", ""), param_notes[(rname, scen)],
    ])
_, prm_data_first, prm_last = write_table(
    ws_prm, 2,
    ["分流路径", "情景", "折扣或让利率", "去化达成率", "周期月数", "成本费用率", "提升幅度",
     "停销系数", "缺货率", "计划周期天数", "启动顺延天数", "观察期月数", "参数口径说明"],
    param_rows,
    fmts={3: PCT6_FMT, 4: PCT6_FMT, 5: ONE_DEC_FMT, 6: PCT6_FMT, 7: PCT6_FMT,
          8: PCT6_FMT, 9: PCT6_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT},
    widths=[12, 8, 12, 12, 9, 12, 9, 9, 9, 12, 12, 10, 95],
    title="四路策略参数矩阵（保守=更差结果口径 / 乐观=更好结果口径）")
# 参数表数据区：r5-r12（标题r2、表头r4）——公式引用行号与此绑定
assert prm_data_first == 5 and prm_last == 12, (prm_data_first, prm_last)

# 分路汇总块
ws_prm.cell(row=14, column=1,
            value="二、分路预期净影响汇总（万元；保守/乐观双情景，=SUMIFS逐SKU实算合计）").font = Font(bold=True, size=11, color="1F4E78")
sum_headers = ["分流路径", "SKU数", "保守净影响合计", "乐观净影响合计", "情景差", "占比_乐观"]
sum_rows = []
for k, rname in enumerate(ROUTES):
    rr = 16 + k
    sum_rows.append([
        rname,
        (f"=COUNTIF({DET}!$V$4:$V$39,A{rr})", route_totals[rname]["count"]),
        (f"=SUMIFS({DET}!$AB$4:$AB$39,{DET}!$V$4:$V$39,A{rr})", route_totals[rname]["eff_c"]),
        (f"=SUMIFS({DET}!$AC$4:$AC$39,{DET}!$V$4:$V$39,A{rr})", route_totals[rname]["eff_o"]),
        (f"=D{rr}-C{rr}", route_totals[rname]["gap"]),
        (f"=ROUND(D{rr}/$D$20,6)", pct6_ratio(route_totals[rname]["eff_o"], TOTAL_EFF_O)),
    ])
sum_rows.append([
    "合计",
    ("=SUM(B16:B19)", TOTAL_SKU),
    ("=SUM(C16:C19)", TOTAL_EFF_C),
    ("=SUM(D16:D19)", TOTAL_EFF_O),
    ("=SUM(E16:E19)", TOTAL_GAP),
    ("=SUM(F16:F19)", 1.0),
])
_, _, sum_last = write_table(ws_prm, 15, sum_headers, sum_rows,
                             fmts={2: INT_FMT, 3: NUM2_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: PCT6_FMT},
                             widths=[12, 8, 16, 16, 12, 12])
assert sum_last == 20
ws_prm.cell(row=22, column=1,
            value="三、测算口径要点").font = Font(bold=True, size=11, color="1F4E78")
notes3 = [
    "1. 金额单位=万元（÷10000），保留2位小数（ROUND_HALF_UP）；比例保留6位小数。",
    "2. 情景定义：保守=更差结果（更深折扣/更低达成/更长周期/更高成本/更低提升/更高缺货）；乐观=更好结果。",
    "3. 清仓去化：去化量=MIN(ROUND(库存×达成率,0), 渠道周清仓容量×计划周数7)；净现金流=去化量×(售价×(1-折扣)-成本)÷10000。",
    "4. 产品返工：净收益=月销×提升幅度×毛利×观察期6月-月销×返工周期×成本×成本率-月销×毛利×返工周期×停销系数50%。",
    "5. 促销拉动：净收益=月销×0.5月×提升幅度×(售价×(1-折扣)-成本)÷10000。",
    "6. 更换供应商：净收益=月销×12×成本×报价降幅-月销×毛利×切换周期×缺货率；降幅取附件05逐SKU报价区间下限(保守)/上限(乐观)。",
    "7. 情景差=乐观-保守，逐SKU恒不小于0；分路合计=Σ逐SKU结果，与「异常品分流明细」AB/AC/AD列逐格一致。",
]
for k, n in enumerate(notes3):
    ws_prm.cell(row=23 + k, column=1, value=n).font = NOTE_FONT
    ws_prm.merge_cells(start_row=23 + k, start_column=1, end_row=23 + k, end_column=13)
autowidth(ws_prm, [12, 8, 12, 12, 9, 12, 9, 9, 9, 12, 12, 10, 95])
wrap_all(ws_prm)

# ---------- Sheet1 策略调整结论总览 ----------
ovw_rows = [
    ("异常品总数", (f"=COUNTA({DET}!$A$4:$A$39)", TOTAL_SKU), INT_FMT, "个SKU", "2026-04复盘批次全部异常品"),
    ("清仓去化分流数", (f"=COUNTIF({DET}!$V$4:$V$39,\"清仓去化\")", route_totals["清仓去化"]["count"]), INT_FMT, "个", "周转>120天且动销率<40%"),
    ("产品返工分流数", (f"=COUNTIF({DET}!$V$4:$V$39,\"产品返工\")", route_totals["产品返工"]["count"]), INT_FMT, "个", "退货率>8%或投诉率>3%或评价分<3.8"),
    ("促销拉动分流数", (f"=COUNTIF({DET}!$V$4:$V$39,\"促销拉动\")", route_totals["促销拉动"]["count"]), INT_FMT, "个", "前三路均不触发的兜底"),
    ("更换供应商分流数", (f"=COUNTIF({DET}!$V$4:$V$39,\"更换供应商\")", route_totals["更换供应商"]["count"]), INT_FMT, "个", "达成率<90%或成本偏差>15%"),
    ("分流计数闭合", ("=IF(B5+B6+B7+B8=B4,\"闭合\",\"不闭合\")", "闭合"), None, "—", "四路计数合计=异常品总数36"),
    ("唯一分流校验", (f"=IF(COUNTBLANK({DET}!$V$4:$V$39)=0,\"每品唯一分流\",\"存在未分流\")", "每品唯一分流"), None, "—", "V列无空值且IF互斥保证每品恰好一条路径"),
    ("恰压线判例数", (f"=COUNTIF({CASE}!$C$16:$C$51,\"恰压线*\")",
                    sum(1 for it in items if it["tag"].startswith("恰压线"))), INT_FMT, "个", "指标恰等于阈值按严格不等式不触发"),
    ("策略组合冲突判例数", (f"=COUNTIF({CASE}!$C$16:$C$51,\"冲突判例*\")",
                        sum(1 for it in items if it["tag"].startswith("冲突判例"))), INT_FMT, "个", "多路触发按P1>P2>P3>P4优先级裁决"),
    ("保守净影响合计（万元）", (f"=SUM({DET}!$AB$4:$AB$39)", TOTAL_EFF_C), NUM2_FMT, "万元", "Σ36个SKU保守情景净影响"),
    ("乐观净影响合计（万元）", (f"=SUM({DET}!$AC$4:$AC$39)", TOTAL_EFF_O), NUM2_FMT, "万元", "Σ36个SKU乐观情景净影响"),
    ("情景差合计（万元）", (f"=SUM({DET}!$AD$4:$AD$39)", TOTAL_GAP), NUM2_FMT, "万元", "乐观-保守，恒不小于0"),
    ("情景差勾稽", ("=IF(ABS(B15-(B14-B13))<0.005,\"闭合\",\"不闭合\")", "闭合"), None, "—", "情景差合计=乐观合计-保守合计"),
    ("分路保守_清仓去化（万元）", (f"=SUMIFS({DET}!$AB$4:$AB$39,{DET}!$V$4:$V$39,\"清仓去化\")", route_totals["清仓去化"]["eff_c"]), NUM2_FMT, "万元", "清仓去化12个SKU保守合计"),
    ("分路保守_产品返工（万元）", (f"=SUMIFS({DET}!$AB$4:$AB$39,{DET}!$V$4:$V$39,\"产品返工\")", route_totals["产品返工"]["eff_c"]), NUM2_FMT, "万元", "产品返工8个SKU保守合计"),
    ("分路保守_促销拉动（万元）", (f"=SUMIFS({DET}!$AB$4:$AB$39,{DET}!$V$4:$V$39,\"促销拉动\")", route_totals["促销拉动"]["eff_c"]), NUM2_FMT, "万元", "促销拉动10个SKU保守合计"),
    ("分路保守_更换供应商（万元）", (f"=SUMIFS({DET}!$AB$4:$AB$39,{DET}!$V$4:$V$39,\"更换供应商\")", route_totals["更换供应商"]["eff_c"]), NUM2_FMT, "万元", "更换供应商6个SKU保守合计"),
    ("分路合计勾稽", ("=IF(ROUND(B17+B18+B19+B20-B13,2)=0,\"闭合\",\"不闭合\")", "闭合"), None, "—", "四路保守分项合计=保守总额"),
    ("平均每品净影响_保守（万元）", ("=ROUND(B13/B4,2)", q2(TOTAL_EFF_C / D(TOTAL_SKU))), NUM2_FMT, "万元/个", "保守合计÷36"),
    ("清仓去化占比", ("=ROUND(B5/B4,6)", pct6_ratio(route_totals["清仓去化"]["count"], TOTAL_SKU)), PCT6_FMT, "比例", "12/36"),
    ("产品返工占比", ("=ROUND(B6/B4,6)", pct6_ratio(route_totals["产品返工"]["count"], TOTAL_SKU)), PCT6_FMT, "比例", "8/36"),
    ("促销拉动占比", ("=ROUND(B7/B4,6)", pct6_ratio(route_totals["促销拉动"]["count"], TOTAL_SKU)), PCT6_FMT, "比例", "10/36"),
    ("更换供应商占比", ("=ROUND(B8/B4,6)", pct6_ratio(route_totals["更换供应商"]["count"], TOTAL_SKU)), PCT6_FMT, "比例", "6/36"),
    ("COUNTIFS复核差", (f"=B4-({DET}!$V$4:$V$39=\"清仓去化\")*0", 0), INT_FMT, "个", "占位"),
    ("双情景方向", ("=IF(B14>B13,\"乐观优于保守\",\"需复核\")", "乐观优于保守"), None, "—", "乐观合计>保守合计"),
]
# 修正倒数第二行：COUNTIFS复核差用完整四路COUNTIF
ovw_rows[-2] = ("COUNTIFS复核差",
                (f"=B4-(COUNTIF({DET}!$V$4:$V$39,\"清仓去化\")+COUNTIF({DET}!$V$4:$V$39,\"产品返工\")"
                 f"+COUNTIF({DET}!$V$4:$V$39,\"促销拉动\")+COUNTIF({DET}!$V$4:$V$39,\"更换供应商\"))", 0),
                INT_FMT, "个", "四路COUNTIF合计与总数之差=0")
ovw_data = []
for name, val, fmt, unit, note in ovw_rows:
    ovw_data.append([name, val, unit, note])
_, ovw_hdr, ovw_last = write_table(
    ws_ovw, 1, ["指标", "数值", "单位", "口径说明"], ovw_data,
    fmts={2: fmt for _, _, fmt, _, _ in ovw_rows if fmt}, widths=[30, 14, 10, 70],
    title=f"{ENTITY} · {BATCH}商品经营策略调整结论总览",
    notes=["口径：分流四路互斥闭合（P1产品返工>P2清仓去化>P3更换供应商>P4促销拉动）；"
           "净影响=万元、保留2位小数；恰压线=指标等于阈值按严格不等式不触发；"
           "冲突判例=多路触发按优先级裁决。"])
assert ovw_hdr == 4 and ovw_last == 28, (ovw_hdr, ovw_last)
wrap_all(ws_ovw)

# ---------- Sheet4 执行时间表 ----------
ws_tl.cell(row=1, column=1,
           value=f"{ENTITY} · {BATCH}策略执行时间表（基准日{FREEZE_DATE.isoformat()}）").font = TITLE_FONT
ws_tl.merge_cells("A1:I1")
ws_tl.cell(row=3, column=1, value="一、分路执行排期").font = Font(bold=True, size=11, color="1F4E78")
# 参数表 C 情景行引用：清仓5/返工7/促销9/供应商11
PRM_ROW = {"清仓去化": 5, "产品返工": 7, "促销拉动": 9, "更换供应商": 11}
tl_rows = []
for k, rname in enumerate(ROUTES):
    rr = 5 + k
    pr = PRM_ROW[rname]
    p = PARAMS[rname]
    start = FREEZE_DATE + timedelta(days=p["offset"])
    end = start + timedelta(days=p["days"] - 1)
    review = end + timedelta(days=14)
    tl_rows.append([
        rname,
        (f"=COUNTIF({DET}!$V$4:$V$39,A{rr})", route_totals[rname]["count"]),
        (f"=SUMIFS({DET}!$AB$4:$AB$39,{DET}!$V$4:$V$39,A{rr})", route_totals[rname]["eff_c"]),
        (f"=SUMIFS({DET}!$AC$4:$AC$39,{DET}!$V$4:$V$39,A{rr})", route_totals[rname]["eff_o"]),
        (f"={PRM}!$J${pr}", p["days"]),
        (f"={PRM}!$K${pr}", p["offset"]),
        (f"=DATE(2026,5,10)+{PRM}!$K${pr}", excel_serial(start)),
        (f"=DATE(2026,5,10)+{PRM}!$K${pr}+{PRM}!$J${pr}-1", excel_serial(end)),
        (f"=DATE(2026,5,10)+{PRM}!$K${pr}+{PRM}!$J${pr}+13", excel_serial(review)),
    ])
_, _, tl_last = write_table(
    ws_tl, 4,
    ["分流路径", "SKU数", "保守净影响万元", "乐观净影响万元", "计划周期天数", "启动顺延天数",
     "策略启动日", "策略结束日", "效果复盘日"],
    tl_rows,
    fmts={2: INT_FMT, 3: NUM2_FMT, 4: NUM2_FMT, 5: INT_FMT, 6: INT_FMT,
          7: DATE_FMT, 8: DATE_FMT, 9: DATE_FMT},
    widths=[12, 8, 15, 15, 12, 12, 12, 12, 12])
assert tl_last == 8

# 里程碑明细：4 路 × 5 里程碑
MILESTONES = [
    ("立项与资源锁定", 0, "商品委员会", "分流结论与参数冻结，资源排期锁定"),
    ("执行启动", "off", "商品运营/供应链计划/渠道运营", "按路径分工启动执行，首日数据基线记录"),
    ("中期检查", "mid", "经营分析", "执行过半复核去化率/返工进度/促销动销/切换缺货率"),
    ("执行结束与验收", "end", "商品运营+渠道运营", "周期届满验收，未达标项转入预案"),
    ("效果复盘", "rev", "商品委员会", "双情景预期与实际偏差复核，输出复盘结论"),
]
MILE_ROLE = {
    "清仓去化": "商品运营+渠道运营",
    "产品返工": "商品研发+供应链计划",
    "促销拉动": "渠道运营+商品运营",
    "更换供应商": "供应链计划+品控组",
}
ms_rows = []
for rname in ROUTES:
    p = PARAMS[rname]
    off, days = p["offset"], p["days"]
    offs = {"立项与资源锁定": 0, "执行启动": off, "中期检查": off + days // 2,
            "执行结束与验收": off + days - 1, "效果复盘": off + days + 13}
    for mname, _, role, judge in MILESTONES:
        ms_rows.append([
            rname, mname,
            (f"=DATE(2026,5,10)+{offs[mname]}", excel_serial(FREEZE_DATE + timedelta(days=offs[mname]))),
            role if mname != "执行启动" else MILE_ROLE[rname],
            judge,
        ])
ws_tl.cell(row=10, column=1, value="二、分路里程碑明细").font = Font(bold=True, size=11, color="1F4E78")
_, _, ms_last = write_table(
    ws_tl, 11, ["分流路径", "里程碑", "计划日期", "责任角色", "判定/交付"], ms_rows,
    fmts={3: DATE_FMT}, widths=[12, 18, 12, 24, 70])
assert ms_last == 31
ws_tl.cell(row=33, column=1,
           value="口径：基准日2026-05-10策略冻结；启动顺延清仓0天/促销7天/返工14天/供应商21天错峰；"
                 "计划周期清仓49天/返工70天/促销14天/供应商84天；效果复盘=执行结束后14天，截止2026-07-31。"
                 ).font = NOTE_FONT
ws_tl.merge_cells("A33:I33")
autowidth(ws_tl, [12, 8, 15, 15, 12, 12, 12, 12, 12])
wrap_all(ws_tl)

# ---------- Sheet5 风险预案与边界判例库 ----------
ws_case.cell(row=1, column=1,
             value=f"{ENTITY} · {BATCH}分路风险预案与边界判例库").font = TITLE_FONT
ws_case.merge_cells("A1:J1")
ws_case.cell(row=3, column=1, value="一、分路风险预案矩阵").font = Font(bold=True, size=11, color="1F4E78")
risk_rows5 = [
    ["清仓去化", "去化不及预期", "49天内去化率低于保守达成率70%或渠道周容量不足", "启动折上折与临期下架预案，必要时转临期渠道", "商品运营+渠道运营"],
    ["清仓去化", "价格信号冲突", "清仓期SKU被同时挂促销", "清仓期禁止促销叠加，价格监控周检", "商品运营"],
    ["产品返工", "返工后质量仍差", "返工后投诉率仍>3%或评价分<3.8", "升级供应商质量审计，评估转清仓", "商品委员会"],
    ["产品返工", "停售损失扩大", "返工周期超过2.5月", "压缩返工范围或启用备用方案，控制停销损失", "供应链计划"],
    ["促销拉动", "拉动效果不达预期", "促销14天提升<10%或促销毛利为负", "提前结束活动，转清仓评估", "渠道运营"],
    ["促销拉动", "折扣透支毛利", "促销折扣叠加清仓折扣", "促销期禁止清仓折扣叠加", "商品运营"],
    ["更换供应商", "切换期缺货", "切换期缺货率>8%或交期继续恶化", "启用备选供应商第二货源，冻结采购价上调", "供应链计划"],
    ["更换供应商", "新供应商质量波动", "新货样合格率低于95%", "首批小单验证，未达标退回并重谈", "品控组"],
]
_, _, rk_last = write_table(ws_case, 4,
                            ["分流路径", "风险事项", "触发条件", "预案动作", "责任角色"], risk_rows5,
                            widths=[12, 18, 44, 56, 20])
assert rk_last == 12

def case_dims(it):
    """判例触发维度：列出所有命中规则的路径与条件。"""
    parts = []
    if it["ret"] > D("0.08"):
        parts.append("P1产品返工·退货率>8%")
    if it["comp"] > D("0.03"):
        parts.append("P1产品返工·质量投诉率>3%")
    if it["rev"] < D("3.8"):
        parts.append("P1产品返工·评价分<3.8")
    if it["turnover"] > 120 and it["sth"] < D("0.4"):
        parts.append("P2清仓去化·周转>120天且动销率<40%")
    if it["otif"] < D("0.9"):
        parts.append("P3更换供应商·供货达成率<90%")
    if it["cvar"] > D("0.15"):
        parts.append("P3更换供应商·成本偏差率>15%")
    if not parts:
        parts.append("P4促销拉动·兜底")
    return "；".join(parts)


RULE_THR = {
    "产品返工": "退货率>8%；质量投诉率>3%；评价分<3.8",
    "清仓去化": "周转天数>120天且动销率<40%（同时满足）",
    "更换供应商": "供货达成率<90%；成本偏差率>15%",
    "促销拉动": "未命中P1/P2/P3任一触发条件",
}
ws_case.cell(row=14, column=1,
             value="二、边界与冲突判例库（36个SKU全量分流判例；恰压线=指标等于阈值不触发，冲突=多路触发按优先级裁决）"
             ).font = Font(bold=True, size=11, color="1F4E78")
case_rows = []
for n, it in enumerate(items, 1):
    trig_routes = set()
    if it["ret"] > D("0.08") or it["comp"] > D("0.03") or it["rev"] < D("3.8"):
        trig_routes.add("产品返工")
    if it["turnover"] > 120 and it["sth"] < D("0.4"):
        trig_routes.add("清仓去化")
    if it["otif"] < D("0.9") or it["cvar"] > D("0.15"):
        trig_routes.add("更换供应商")
    disposal = PARAM_SUMMARY[it["route"]]
    if len(trig_routes) > 1:
        disposal += "；多路触发按P1>P2>P3>P4优先级裁决唯一路径"
    elif it["route"] == "促销拉动":
        disposal += "；前三路均不触发，按兜底规则分流"
    case_rows.append([
        f"CASE-{n:02d}", it["sku_id"], it["tag"], it["route"], case_dims(it),
        RULE_THR[it["route"]],
        (f"退货率{it['ret']:.2%}；投诉率{it['comp']:.2%}；评价分{it['rev']:.1f}；"
         f"达成率{it['otif']:.2%}；成本偏差{it['cvar']:.2%}；价格指数{it['pidx']}；"
         f"周转{it['turnover']}天；动销率{it['sth']:.1%}"),
        (f"周转{it['turnover']}天/动销率{it['sth']:.1%}；保守{it['eff_c']}万/"
         f"乐观{it['eff_o']}万/情景差{it['eff_gap']}万"),
        f"规则-{it['route']}", disposal,
    ])
_, case_hdr, case_last = write_table(
    ws_case, 15,
    ["判例编号", "SKU编号", "判例类型", "分流路径", "触发维度", "规则基准", "诊断信号",
     "偏差量化", "规则编号", "处置要点"],
    case_rows,
    widths=[10, 12, 34, 10, 70, 40, 90, 60, 14, 80])
assert case_hdr == 16 and case_last == 51, (case_hdr, case_last)
wrap_all(ws_case)

# ---------- Sheet6 分流看板 ----------
ws_dash.cell(row=1, column=1,
             value=f"{ENTITY} · {BATCH}分流分布看板").font = TITLE_FONT
ws_dash.merge_cells("A1:G1")
ws_dash.cell(row=3, column=1, value="一、类目×分流路径分布（个SKU）").font = Font(bold=True, size=11, color="1F4E78")
dash_cat_rows = []
for cat in CATEGORIES:
    rr = 5 + CATEGORIES.index(cat)
    row = [cat]
    for rc, rname in enumerate(ROUTES, 2):
        row.append((f"=COUNTIFS({DET}!$C$4:$C$39,$A{rr},{DET}!$V$4:$V$39,{get_column_letter(rc)}$4)",
                    sum(1 for it in items if it["cat"] == cat and it["route"] == rname)))
    row.append((f"=SUM(B{rr}:E{rr})",
                sum(1 for it in items if it["cat"] == cat)))
    dash_cat_rows.append(row)
dash_cat_rows.append([
    "合计",
    *[(f"=SUM({get_column_letter(rc)}5:{get_column_letter(rc)}10)",
       route_totals[rname]["count"]) for rc, rname in enumerate(ROUTES, 2)],
    ("=SUM(F5:F10)", TOTAL_SKU),
])
_, _, dc_last = write_table(ws_dash, 4,
                            ["类目", "清仓去化", "产品返工", "促销拉动", "更换供应商", "合计"],
                            dash_cat_rows,
                            fmts={c: INT_FMT for c in range(2, 7)},
                            widths=[12, 10, 10, 10, 12, 8])
assert dc_last == 11

ws_dash.cell(row=13, column=1, value="二、渠道×分流路径分布（个SKU）").font = Font(bold=True, size=11, color="1F4E78")
dash_ch_rows = []
for ch in CHANNELS:
    rr = 15 + CHANNELS.index(ch)
    row = [ch]
    for rc, rname in enumerate(ROUTES, 2):
        row.append((f"=COUNTIFS({DET}!$D$4:$D$39,$A{rr},{DET}!$V$4:$V$39,{get_column_letter(rc)}$14)",
                    sum(1 for it in items if it["channel"] == ch and it["route"] == rname)))
    row.append((f"=SUM(B{rr}:E{rr})",
                sum(1 for it in items if it["channel"] == ch)))
    dash_ch_rows.append(row)
dash_ch_rows.append([
    "合计",
    *[(f"=SUM({get_column_letter(rc)}15:{get_column_letter(rc)}19)",
       route_totals[rname]["count"]) for rc, rname in enumerate(ROUTES, 2)],
    ("=SUM(F15:F19)", TOTAL_SKU),
])
_, _, dch_last = write_table(ws_dash, 14,
                             ["渠道", "清仓去化", "产品返工", "促销拉动", "更换供应商", "合计"],
                             dash_ch_rows,
                             fmts={c: INT_FMT for c in range(2, 7)},
                             widths=[14, 10, 10, 10, 12, 8])
assert dch_last == 20
autowidth(ws_dash, [12, 10, 10, 10, 12, 8])
wrap_all(ws_dash)

# ---------- Sheet7 策略调整报告与后续动作 ----------
ws_rpt.cell(row=1, column=1,
            value=f"{ENTITY} · {BATCH}策略调整报告与后续动作").font = TITLE_FONT
ws_rpt.merge_cells("A1:C1")
rpt_rows = [
    ["分流结论", "36个2026-04动销异常品按P1产品返工>P2清仓去化>P3更换供应商>P4促销拉动互斥分流："
     "清仓去化12个、产品返工8个、促销拉动10个、更换供应商6个；计数闭合且每品唯一路径。",
     f"={DET}!$V$4:$V$39 唯一路径列；{OVW} 分流计数"],
    ["双情景预期净影响", "保守情景合计为负（清仓去化损失大于返工/促销/供应商收益），乐观情景转正；"
     "情景差来自折扣深度、去化达成率、返工周期、切换缺货率与报价降幅区间的保守/乐观取值差。",
     f"保守={OVW}!$B$13万元；乐观={OVW}!$B$14万元；情景差={OVW}!$B$15万元"],
    ["执行节奏", "策略冻结2026-05-10；四路错峰启动（清仓0天/促销7天/返工14天/供应商21天），"
     "周期49/14/70/84天；中期检查与效果复盘节点见执行时间表。",
     "执行时间表分路排期与里程碑明细"],
    ["风险预案", "8项分路风险预案覆盖去化不及、价格冲突、返工质量反复、停售损失、促销不达、折扣透支、"
     "切换缺货、新供应商质量波动；恰压线5例与冲突8例已入判例库备查。",
     f"{CASE} 风险预案矩阵与判例库"],
    ["容量约束", "清仓去化去化量=MIN(库存×达成率,渠道周清仓容量×7)；3个SKU在保守与乐观情景均受渠道周容量截断。",
     "异常品分流明细U列容量与AB/AC公式"],
    ["后续动作", "2026-05-10冻结分流与参数→分路执行→2026-07-31双情景复盘→8月策略复核与清仓尾货结转评估。",
     "执行时间表效果复盘日"],
]
_, _, rpt_last = write_table(ws_rpt, 3, ["主题", "结论与后续动作", "量化依据/位置"], rpt_rows,
                             widths=[14, 95, 60])
assert rpt_last == 9
ws_rpt.cell(row=10, column=1,
            value="说明：本报告全部分流、参数、测算与排期均可由5份附件独立复算；"
                  "公式单元格保留真实公式并写入OOXML缓存值，COUNTIFS/SUMIFS/COUNTIF复核闭合。"
            ).font = NOTE_FONT
ws_rpt.merge_cells("A10:C10")
autowidth(ws_rpt, [14, 95, 60])
wrap_all(ws_rpt)

# ---------- 保存交付物并注入公式缓存 ----------
# 公式占位符残留检查：任何公式中不得含 { }（f-string 未插值会留下）
for _ws in wb.worksheets:
    for _row in _ws.iter_rows():
        for _c in _row:
            if isinstance(_c.value, str) and _c.value.startswith("=") and ("{" in _c.value or "}" in _c.value):
                raise AssertionError(f"公式含占位符残留 {_ws.title}!{_c.coordinate}: {_c.value[:80]}")
deliv_path = os.path.join(DEL, DELIV_NAME)
expected_cache = dict(FORMULA_CACHE)
assert expected_cache, "deliverable 应包含公式单元格"
save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, cache_errors[:10]
print("deliverable saved:", deliv_path, "| formula cells:", len(expected_cache))


# ============================================================
# 十一、交付物语义回读校验（缓存值 vs Python 实算）
# ============================================================
def validate_deliverable_semantics(path):
    errs = []
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)

    def num(v):
        return float(v) if isinstance(v, (int, float)) else None

    # --- 明细 sheet：逐行核对 ---
    dv = wbv["异常品分流明细"]
    df = wbf["异常品分流明细"]
    for it in items:
        r = it["idx"] + 3
        got = {
            "sku": dv.cell(row=r, column=1).value,
            "route": dv.cell(row=r, column=22).value,
            "turnover": num(dv.cell(row=r, column=15).value),
            "sth": num(dv.cell(row=r, column=16).value),
            "off": num(dv.cell(row=r, column=24).value),
            "days": num(dv.cell(row=r, column=25).value),
            "eff_c": num(dv.cell(row=r, column=28).value),
            "eff_o": num(dv.cell(row=r, column=29).value),
            "gap": num(dv.cell(row=r, column=30).value),
        }
        if got["sku"] != it["sku_id"]:
            errs.append(f"明细r{r} sku {got['sku']}!={it['sku_id']}")
        if got["route"] != it["route"]:
            errs.append(f"{it['sku_id']} 路由 {got['route']}!={it['route']}")
        if got["turnover"] != it["turnover"]:
            errs.append(f"{it['sku_id']} 周转 {got['turnover']}!={it['turnover']}")
        if got["sth"] is None or abs(got["sth"] - float(it["sth"])) > 1e-6:
            errs.append(f"{it['sku_id']} 动销率 {got['sth']}!={float(it['sth'])}")
        if got["off"] != it["start_off"] or got["days"] != it["plan_days"]:
            errs.append(f"{it['sku_id']} 排期 {got['off']}/{got['days']}")
        for k, exp in (("eff_c", it["eff_c"]), ("eff_o", it["eff_o"]), ("gap", it["eff_gap"])):
            if got[k] is None or abs(got[k] - float(exp)) > 0.005:
                errs.append(f"{it['sku_id']} {k} {got[k]}!={float(exp)}")
        # 日期缓存：data_only 返回 datetime
        zs = dv.cell(row=r, column=26).value
        ae = dv.cell(row=r, column=27).value
        for coord, cell, exp_d in (("Z", zs, it["start_date"]), ("AA", ae, it["end_date"])):
            cd = cell.date() if isinstance(cell, datetime) else cell
            if cd != exp_d:
                errs.append(f"{it['sku_id']} {coord} {cd}!={exp_d}")
        # 公式保留抽查：V/AB 必须为公式
        if not (isinstance(df.cell(row=r, column=22).value, str)
                and df.cell(row=r, column=22).value.startswith("=")):
            errs.append(f"{it['sku_id']} V列未保留公式")
        if not (isinstance(df.cell(row=r, column=28).value, str)
                and df.cell(row=r, column=28).value.startswith("=")):
            errs.append(f"{it['sku_id']} AB列未保留公式")

    # --- 总览 sheet ---
    ov = wbv["策略调整结论总览"]
    expect_ovw = {
        4: TOTAL_SKU,
        5: route_totals["清仓去化"]["count"], 6: route_totals["产品返工"]["count"],
        7: route_totals["促销拉动"]["count"], 8: route_totals["更换供应商"]["count"],
        9: "闭合", 10: "每品唯一分流",
        11: sum(1 for it in items if it["tag"].startswith("恰压线")),
        12: sum(1 for it in items if it["tag"].startswith("冲突判例")),
        13: TOTAL_EFF_C, 14: TOTAL_EFF_O, 15: TOTAL_GAP,
        16: "闭合", 17: route_totals["清仓去化"]["eff_c"],
        18: route_totals["产品返工"]["eff_c"], 19: route_totals["促销拉动"]["eff_c"],
        20: route_totals["更换供应商"]["eff_c"], 21: "闭合",
        27: 0, 28: "乐观优于保守",
    }
    for rr, exp in expect_ovw.items():
        got = ov.cell(row=rr, column=2).value
        if isinstance(exp, str):
            if got != exp:
                errs.append(f"总览B{rr} {got!r}!={exp!r}")
        elif isinstance(exp, Decimal):
            if got is None or abs(float(got) - float(exp)) > 0.005:
                errs.append(f"总览B{rr} {got}!={exp}")
        else:
            if got != exp:
                errs.append(f"总览B{rr} {got}!={exp}")
    # 平均每品
    avg = ov.cell(row=22, column=2).value
    if avg is None or abs(float(avg) - float(q2(TOTAL_EFF_C / D(TOTAL_SKU)))) > 0.005:
        errs.append(f"总览B22 平均每品 {avg}")

    # --- 参数 sheet 汇总 ---
    pm = wbv["四路策略参数与双情景测算"]
    for k, rname in enumerate(ROUTES):
        rr = 16 + k
        got_c = pm.cell(row=rr, column=3).value
        if got_c is None or abs(float(got_c) - float(route_totals[rname]["eff_c"])) > 0.005:
            errs.append(f"参数汇总r{rr} 保守 {got_c}!={route_totals[rname]['eff_c']}")
    got_tot = pm.cell(row=20, column=3).value
    if got_tot is None or abs(float(got_tot) - float(TOTAL_EFF_C)) > 0.005:
        errs.append(f"参数汇总合计 {got_tot}!={TOTAL_EFF_C}")

    # --- 判例库：36 行 + 判例类型计数 ---
    cs = wbv["风险预案与边界判例库"]
    n_case = 0
    n_edge = n_conf = 0
    for rr in range(16, 52):
        tag = cs.cell(row=rr, column=3).value
        if tag is None:
            continue
        n_case += 1
        if str(tag).startswith("恰压线"):
            n_edge += 1
        if str(tag).startswith("冲突判例"):
            n_conf += 1
    if n_case != TOTAL_SKU:
        errs.append(f"判例库行数 {n_case}!={TOTAL_SKU}")
    if n_edge != sum(1 for it in items if it["tag"].startswith("恰压线")):
        errs.append(f"判例库恰压线 {n_edge}")
    if n_conf != sum(1 for it in items if it["tag"].startswith("冲突判例")):
        errs.append(f"判例库冲突 {n_conf}")

    # --- 看板合计行 ---
    db = wbv["分流看板"]
    if db.cell(row=11, column=6).value != TOTAL_SKU:
        errs.append(f"看板类目合计 {db.cell(row=11, column=6).value}")
    if db.cell(row=20, column=6).value != TOTAL_SKU:
        errs.append(f"看板渠道合计 {db.cell(row=20, column=6).value}")
    # 抽查一个 COUNTIFS：类目×清仓
    cat0 = CATEGORIES[0]
    exp01 = sum(1 for it in items if it["cat"] == cat0 and it["route"] == "清仓去化")
    if db.cell(row=5, column=2).value != exp01:
        errs.append(f"看板{cat0}×清仓 {db.cell(row=5, column=2).value}!={exp01}")

    # --- 时间表：分路启动/结束日 ---
    tl = wbv["执行时间表"]
    for k, rname in enumerate(ROUTES):
        rr = 5 + k
        p = PARAMS[rname]
        sd = tl.cell(row=rr, column=7).value
        ed = tl.cell(row=rr, column=8).value
        rd = tl.cell(row=rr, column=9).value
        sd_d = sd.date() if isinstance(sd, datetime) else sd
        ed_d = ed.date() if isinstance(ed, datetime) else ed
        rd_d = rd.date() if isinstance(rd, datetime) else rd
        if sd_d != FREEZE_DATE + timedelta(days=p["offset"]):
            errs.append(f"时间表{rname} 启动 {sd_d}")
        if ed_d != FREEZE_DATE + timedelta(days=p["offset"] + p["days"] - 1):
            errs.append(f"时间表{rname} 结束 {ed_d}")
        if rd_d != FREEZE_DATE + timedelta(days=p["offset"] + p["days"] + 13):
            errs.append(f"时间表{rname} 复盘 {rd_d}")

    wbf.close()
    wbv.close()
    return errs


sem_errs = validate_deliverable_semantics(deliv_path)
assert not sem_errs, sem_errs[:15]
print("deliverable semantics OK")

# 附件不得含公式
for fn in sorted(os.listdir(ATT)):
    p = os.path.join(ATT, fn)
    with zipfile.ZipFile(p) as z:
        for name in z.namelist():
            if name.startswith("xl/worksheets/") and name.endswith(".xml"):
                txt = z.read(name).decode("utf-8")
                assert "<f>" not in txt and "<f " not in txt, f"{fn} 含公式 {name}"
print("attachments formula-free OK")

# ============================================================
# 十二、spec.json / TASK.md / docs / 品牌扫描 / stats.json
# ============================================================
ATTACH_FILES = [
    "附件01_月度动销健康度复盘批次总账.xlsx",
    "附件02_动销异常识别与四路分流规则矩阵.xlsx",
    "附件03_异常品诊断信号与证据台账.xlsx",
    "附件04_策略参数与双情景测算口径.xlsx",
    "附件05_供应商与渠道资源登记.xlsx",
]
assert sorted(os.listdir(ATT)) == sorted(ATTACH_FILES)

ROUTE_CN = {"清仓去化": "清仓去化", "产品返工": "产品返工",
            "促销拉动": "促销拉动", "更换供应商": "更换供应商"}
rt_c = {r: route_totals[r]["eff_c"] for r in ROUTES}
rt_o = {r: route_totals[r]["eff_o"] for r in ROUTES}
rt_g = {r: route_totals[r]["gap"] for r in ROUTES}
rt_n = {r: route_totals[r]["count"] for r in ROUTES}
N_EDGE = sum(1 for it in items if it["tag"].startswith("恰压线"))
N_CONF = sum(1 for it in items if it["tag"].startswith("冲突判例"))
N_CAP = len(set(it["idx"] for it in capped) | set(it["idx"] for it in capped_o))

PROMPT = (
    "你是棉朵BloomBaby商品经营策略组的资深商品经营策略专家。公司2026-04月度动销健康度复盘已识别出"
    f"{TOTAL_SKU}个动销异常SKU，需要完成商品经营策略调整：把每个异常品按四路策略"
    "（清仓去化/产品返工/促销拉动/更换供应商）互斥分流，给出策略参数、保守/乐观双情景预期效果、"
    "执行时间表与风险预案，并出具完整Excel报告。请仅依据附件01-05独立完成，不要使用外部资料。\n\n"
    "必须完成的工作：\n"
    "1. 建立36个异常SKU索引，核对SKU编号、品名、类目、渠道、月均销量、当前库存、单位成本、单位售价、"
    "复盘异常标记与证据位置。\n"
    "2. 按附件02规则逐SKU复算分流：P1产品返工（退货率>8%或质量投诉率>3%或评价分<3.8）、"
    "P2清仓去化（周转天数>120天且动销率<40%须同时满足）、P3更换供应商（供货达成率<90%或成本偏差率>15%）、"
    "P4促销拉动（前三路均不触发的兜底）；按P1>P2>P3>P4优先级裁决多路触发，指标恰等于阈值不触发。\n"
    "3. 输出策略参数矩阵：四路×保守/乐观双情景参数（折扣或让利率/去化达成率/周期月数/成本费用率/提升幅度/"
    "停销系数/缺货率/计划周期天数/启动顺延天数/观察期月数），口径与附件04一致，保守=更差结果口径。\n"
    "4. 按附件04公式逐SKU实算双情景净影响（万元，保留2位小数）：清仓去化=MIN(ROUND(库存×达成率,0),"
    "渠道周清仓容量×7)×(售价×(1-折扣)-成本)÷10000；产品返工=月销×提升幅度×毛利×观察期6月"
    "-月销×返工周期×成本×成本率-月销×毛利×返工周期×停销系数50%；促销拉动=月销×0.5月×提升幅度"
    "×(售价×(1-促销折扣)-成本)÷10000；更换供应商=月销×12×成本×报价降幅-月销×毛利×切换月数×缺货率"
    "（降幅取附件05报价区间下限为保守、上限为乐观）。\n"
    "5. 输出执行时间表：策略基准日2026-05-10，四路错峰顺延0/7/14/21天，计划周期49/70/14/84天，"
    "含立项、启动、中期检查、结束、效果复盘5个里程碑，复盘日=执行结束后14天。\n"
    "6. 输出风险预案与边界判例库：每路风险预案（触发条件+预案动作+责任角色）；恰压线判例"
    "（指标等于阈值不触发）、策略组合冲突判例（多路触发按优先级裁决）、容量约束判例（MIN取值）。\n"
    "7. 完成COUNTIF/COUNTIFS/SUMIFS复核：分流计数闭合=36、分路合计=总额、情景差=乐观-保守逐SKU不小于0、"
    "金额勾稽差=0；公式单元格保留真实公式并写入缓存值，交付物含结论总览/分流明细/参数测算/执行时间表/"
    "判例库/分流看板/报告与后续动作7个工作表。"
)

STEPS = [
    "读取附件01批次总账、类目渠道矩阵和复盘节点，建立36个异常SKU索引，核对经营基数与证据位置。",
    "读取附件03诊断信号明细与证据摘录，提取退货率、质量投诉率、评价分、供货达成率、成本偏差率、价格指数等信号。",
    "按附件02四路分流规则与P1>P2>P3>P4优先级逐SKU复算分流路径，处理恰压线与多路触发冲突，验证计数闭合=36。",
    "按附件04参数矩阵锁定四路×保守/乐观双情景参数，结合附件05逐SKU报价区间与渠道周清仓容量确定供应商降幅与去化量。",
    "逐SKU实算保守/乐观净影响（万元，2位小数），汇总分路合计与总额，验证情景差≥0与金额勾稽差=0。",
    "编制执行时间表：基准日2026-05-10、错峰顺延0/7/14/21天、周期49/70/14/84天、里程碑与效果复盘日。",
    "输出风险预案与36条边界判例（恰压线/冲突/容量约束），完成COUNTIF/COUNTIFS/SUMIFS复核与公式缓存校验，形成7表Excel报告。",
]

GOLDEN = (
    f"理想回复应交付《{DELIV_NAME}》，含7个工作表并使用真实公式与OOXML缓存值：\n"
    "1. 策略调整结论总览：36个异常品按P1产品返工>P2清仓去化>P3更换供应商>P4促销拉动互斥分流，"
    f"清仓去化{rt_n['清仓去化']}个、产品返工{rt_n['产品返工']}个、促销拉动{rt_n['促销拉动']}个、"
    f"更换供应商{rt_n['更换供应商']}个，计数闭合且每品唯一路径；恰压线判例{N_EDGE}个、策略组合冲突判例{N_CONF}个。\n"
    f"2. 异常品分流明细：36行逐SKU列示信号、分流路径（公式判定）、策略参数摘要、顺延天数、周期天数、"
    f"启动/结束日期、保守净影响{rt_c and '合计'}、乐观净影响与情景差。\n"
    f"3. 四路策略参数与双情景测算：8组参数（保守=更差口径）+分路SUMIFS汇总，"
    f"保守合计{TOTAL_EFF_C}万元、乐观合计{TOTAL_EFF_O}万元、情景差{TOTAL_GAP}万元；"
    f"分路保守：清仓{rt_c['清仓去化']}、返工{rt_c['产品返工']}、促销{rt_c['促销拉动']}、供应商{rt_c['更换供应商']}万元。\n"
    "4. 执行时间表：基准日2026-05-10，清仓0天/促销7天/返工14天/供应商21天错峰，"
    "周期49/14/70/84天，5里程碑/路，效果复盘=结束后14天，截止2026-07-31。\n"
    "5. 风险预案与边界判例库：8项分路风险预案+36条全量判例（恰压线/冲突/容量约束可区分）。\n"
    "6. 分流看板：类目×路径与渠道×路径COUNTIFS矩阵，合计均闭合36。\n"
    "7. 策略调整报告与后续动作：结论、双情景数字、执行节奏、风险预案、容量约束与后续动作。"
)

QUALIFICATION = (
    "9年以上母婴零售商品经营策略、动销健康度复盘与品类治理经验，主导过动销异常分流、清仓去化、"
    "产品返工、促销拉动与供应商切换的策略设计与效果复盘；熟悉周转天数、动销率、退货率、质量投诉率、"
    "评价分、供货达成率、成本偏差率、价格指数等经营口径，能够把月度复盘信号转化为互斥分流、"
    "双情景测算、错峰执行与可审计Excel工作底稿。"
)

RUBRICS = [
    ["批次范围与异常品索引完整性",
     "正确识别2026-04月度动销健康度复盘批次共36个异常SKU，逐条使用SKU编号、品名、类目、渠道、月均销量、当前库存、单位成本、单位售价、复盘异常标记和证据位置建立索引，无遗漏、无重复、无串项。",
     "批次边界和对象一致性是策略调整的首要控制点；索引错误会导致分流、测算、排期和判例全部失真。",
     "附件01「批次总账」「类目渠道矩阵」；交付物「异常品分流明细」A-R列。",
     "SKU总数36；类目6类、渠道5个的分项合计均为36；索引误差为0。",
     "SKU编号BD26-001至BD26-036连续；复盘月固定2026-04；证据位置指向动销健康度月报对应渠道/类目路径。",
     "漏掉SKU、把订单号或条码当SKU编号、只汇总数量不列逐条明细、把复盘月写成其他月份。"],
    ["异常识别口径与四路分流规则适用",
     "按附件02规则逐SKU复算分流：P1产品返工（退货率>8%或质量投诉率>3%或评价分<3.8）、P2清仓去化（周转天数>120天且动销率<40%须同时满足）、P3更换供应商（供货达成率<90%或成本偏差率>15%）、P4促销拉动（前三路均不触发的兜底）；按P1>P2>P3>P4优先级裁决多路触发，指标恰等于阈值不触发。",
     "分流规则的阈值、优先级和严格不等式是本题的判定核心；恰压线判例检验是否机械套用≥/≤。",
     "附件02「四路分流规则」「术语与证据口径」；交付物「异常品分流明细」O/P/V列公式。",
     "阈值：退货率8%、投诉率3%、评价分3.8、周转120天、动销率40%、达成率90%、成本偏差15%；恰压线判例5个均不触发。",
     "周转天数=ROUND(期末库存×30÷月均销量,0)；动销率=月均销量÷(月均销量+期末库存)；等于阈值一律不触发。",
     "用≥/≤代替严格不等式把恰压线误判为触发、四路条件可同时命中不裁决、把促销兜底当成独立触发条件。"],
    ["四路分流结果正确性与互斥闭合",
     "输出互斥分流结果：清仓去化12个、产品返工8个、促销拉动10个、更换供应商6个，合计36闭合；每个SKU恰好一条分流路径，COUNTIF四路合计=总数、V列无空值；多路触发判例按优先级裁决并注明。",
     "互斥闭合是分流可审计性的底线；冲突判例（返工优先于供应商/清仓、清仓优先于供应商）是区分度核心。",
     "「异常品分流明细」V列；「策略调整结论总览」B5-B10；「风险预案与边界判例库」判例类型列。",
     "分流计数12/8/10/6；策略组合冲突判例8个；COUNTIFS复核差=0；闭合/唯一分流校验文字通过。",
     "冲突SKU的判例类型须标注优先级裁决（如返工优先于供应商-双信号、清仓优先于供应商-成本偏差）。",
     "分流计数对不上36、冲突品给出双路由、把促销兜底误算为触发路径、判例库缺冲突类型标注。"],
    ["策略参数矩阵完整性（双情景）",
     "输出四路×保守/乐观共8组策略参数，口径与附件04逐格一致：清仓去化（折扣40%/30%、去化达成率70%/90%、周期49天、顺延0天）、产品返工（周期2.5/2.0月、成本率8%/5%、提升20%/35%、停销系数50%、观察期6月、顺延14天）、促销拉动（折扣15%/10%、提升15%/30%、周期0.5月、顺延7天）、更换供应商（切换3.0/2.5月、缺货率8%/4%、顺延21天）。",
     "保守=更差结果口径必须贯穿所有参数；参数是测算与排期的唯一输入，错一处全盘失真。",
     "附件04「策略参数矩阵」「预期效果测算口径」；交付物「四路策略参数与双情景测算」参数区。",
     "8组参数值与附件04一致；计划周期49/70/14/84天均为7的倍数；顺延0/7/14/21天。",
     "顺延天数固定为清仓0、促销7、返工14、供应商21；停销系数仅返工路径使用且固定50%。",
     "情景参数混用（把乐观折扣写成保守）、缺观察期6月或停销系数50%、顺延天数自行编造、参数与附件04不一致。"],
    ["双情景预期效果测算准确性",
     "按附件04口径逐SKU实算保守/乐观净影响（万元，保留2位小数）：清仓去化去化量取MIN(库存×达成率,渠道周容量×7)；更换供应商降幅取附件05报价区间下限（保守）/上限（乐观）；情景差=乐观-保守逐SKU不小于0。",
     "测算口径决定效果数字可信度；容量约束MIN取值与报价区间端点选择是本题实算陷阱。",
     "附件04「预期效果测算口径」；附件05「备选供应商报价台账」「渠道清仓容量台账」；交付物「异常品分流明细」AB/AC/AD列。",
     "保守合计-7.93万元、乐观合计+14.14万元、情景差22.07万元；分路保守：清仓-7.61、返工-3.72、促销+0.27、供应商+3.13万元；容量约束命中3个SKU。",
     "金额单位万元÷10000、ROUND 2位小数；清仓去化3个SKU去化量受渠道周容量截断取MIN值。",
     "漏÷10000、清仓不取MIN容量约束、供应商降幅取错区间端点、情景差方向写反、用估算替代逐SKU实算。"],
    ["情景勾稽与分路合计一致性",
     "完成金额勾稽：四路分路SUMIFS合计=总额、情景差合计=乐观合计-保守合计、COUNTIFS复核差=0，全部闭合；交付物公式单元格保留真实公式并写入OOXML缓存值，回读零误差。",
     "金额勾稽差=0是可审计底线；公式+缓存是交付物可复算性的技术要求。",
     "「策略调整结论总览」B13-B27；「四路策略参数与双情景测算」分路汇总区；「异常品分流明细」AB-AD列。",
     "情景差合计22.07万元=14.14-(-7.93)；分路合计勾稽=闭合；复核差=0；容差±0.005万元。",
     "允许ROUND 2位小数的舍入容差；占比按乐观合计为分母。",
     "分路合计≠总额、情景差与乐观-保守不符、硬编码合计数字、公式缓存缺失或回读报错。"],
    ["执行时间表与里程碑",
     "输出执行时间表：策略基准日2026-05-10，四路错峰顺延清仓0天/促销7天/返工14天/供应商21天，计划周期49/70/14/84天；每路含立项锁定、执行启动、中期检查、执行结束、效果复盘5个里程碑，复盘日=执行结束后14天。",
     "错峰顺延避免四路资源与价格信号冲突，是策略可执行性的关键设计。",
     "附件04「执行时间表口径」；交付物「执行时间表」分路排期与里程碑明细。",
     "启动日：清仓2026-05-10、促销2026-05-17、返工2026-05-24、供应商2026-05-31；效果复盘截止2026-07-31。",
     "里程碑日期=基准日+顺延天数+周期偏移；复盘日=结束日+14天；中期检查=启动+周期一半。",
     "顺延天数与周期天数张冠李戴、复盘日早于执行结束日、缺里程碑责任角色或判定标准。"],
    ["风险预案与边界判例库",
     "输出8项分路风险预案（风险事项+触发条件+预案动作+责任角色）与36条全量边界判例：恰压线判例（指标等于阈值不触发）、策略组合冲突判例（多路触发按优先级裁决）、容量约束判例（MIN取值），每条含触发维度、规则基准、诊断信号、偏差量化与处置要点。",
     "判例库是规则可审计性的证据链；恰压线与冲突判例是本题设计的区分度考点。",
     "「风险预案与边界判例库」；附件02「四路分流规则」；交付物判例类型/触发维度/处置要点列。",
     "恰压线判例5个、策略组合冲突判例8个、判例总数36条；判例类型可用COUNTIF前缀区分。",
     "恰压线判例须注明等于阈值的具体指标（如退货率8.0%、周转120天）；冲突判例须注明裁决优先级。",
     "只有结论没有判例、判例类型缺失无法区分恰压线/冲突、处置要点与参数矩阵不符、漏掉容量约束判例。"],
    ["分流看板与报告完整性",
     "输出类目×分流路径与渠道×分流路径的COUNTIFS分布看板，合计均闭合36；输出策略调整报告与后续动作，含分流结论、双情景数字、执行节奏、风险预案、容量约束与2026-07-31复盘后的后续动作。",
     "看板是管理层复核视图，报告是决策交付物；两者数字必须与明细一致。",
     "「分流看板」类目/渠道矩阵；「策略调整报告与后续动作」；交付物「策略调整结论总览」。",
     "看板合计行=36；COUNTIFS复核差=0；报告须引用保守-7.93万/乐观+14.14万/情景差22.07万。",
     "看板只做计数分布不替代逐SKU明细；报告数字可引用总览单元格保持联动。",
     "看板合计≠36、报告缺双情景数字或后续动作、报告数字与明细不一致、只写结论无量化依据。"],
    ["商品经营策略前置治理与自动化（加分项）",
     "在完成基础调整外，提出可执行的前置治理改进：把四路分流规则与恰压线/冲突判例沉淀为月度动销复盘的自动分流引擎；对周转>100天或动销率<50%的SKU提前预警容量约束；把保守/乐观双情景参数模板化并按类目校准；建立清仓去化与促销拉动的互斥价格监控；供应商切换前置样品复测与第二货源预案。",
     "高质量策略调整不仅处理本批次，还应把边界规则沉淀为复盘自动化能力，降低下一周期异常品响应时延。",
     "交付物「策略调整报告与后续动作」「风险预案与边界判例库」；附件02「四路分流规则」。",
     "至少提出3项可执行改进，且与本批次36个SKU的分流、容量约束、恰压线或冲突判例直接对应。",
     "改进建议可侧重流程、系统或规则治理，但不得改变本批次已适用的分流优先级和双情景口径。",
     "泛泛写加强培训、未引用具体规则或数字、建议绕过互斥规则同时执行清仓与促销、把自动化替代复核责任。"],
]

spec = {
    "tid": TID,
    "s2": "商品生命周期管理工作流",
    "s3": "调整商品经营策略",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": QUALIFICATION,
    "prompt": PROMPT,
    "attach_list": "；".join(ATTACH_FILES),
    "long_attach1": (
        "5份附件分别承载36个异常SKU批次索引与经营基数、异常识别与四路分流规则矩阵、逐SKU诊断信号与证据摘录、"
        "策略参数与双情景测算口径、供应商报价与渠道资源登记。四路互斥分流必须跨附件关联诊断信号、规则阈值、"
        "参数口径、报价区间和渠道容量，缺少任一附件都无法唯一复算分流路径、恰压线判定、冲突裁决、双情景净影响、"
        "容量约束去化量或执行排期，因此必须作为长附件提供。"),
    "steps": STEPS,
    "golden": GOLDEN,
    "deliverable": DELIV_NAME,
    "long_attach2": (
        "理想回复附件是完整Excel商品经营策略调整报告，内含36个异常品的四路互斥分流、双情景净影响、"
        "执行时间表、风险预案、36条边界判例、类目/渠道分流看板和后续动作，并使用真实公式与缓存值支撑"
        "COUNTIF/COUNTIFS/SUMIFS复核与金额勾稽；仅文本回复无法承载逐SKU证据链、公式复算和分路合计勾稽，"
        "因此必须提供。"),
    "rubrics": RUBRICS,
    "online": False,
    "difficulty": "high",
    "position": "商品经营策略专家",
}
spec_path = os.path.join(TMP, "spec.json")
json.dump(spec, open(spec_path, "w"), ensure_ascii=False, indent=1)
print("spec.json written")

# ---------- TASK.md ----------
task_md = f"""---
title: 调整商品经营策略 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: 2026-12-03
updated: 2026-12-03
owner: self
source: ai
---

# 调整商品经营策略 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 商品生命周期管理工作流 |
| 三级Skill | 调整商品经营策略 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 商品经营策略组：{BATCH}识别出 {TOTAL_SKU} 个动销异常 SKU，需按四路策略互斥分流并给出策略参数、保守/乐观双情景预期效果、执行时间表与风险预案。任务链路为批次索引→诊断信号提取→四路分流（恰压线/冲突裁决）→双情景参数与实算→错峰排期→判例库→看板与报告。

meta 说明：本题为 wave_64 T7 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 场景区隔

- 本题是**动销异常品的经营策略调整**（分流+参数+双情景测算+排期+预案），不是动销监控预警（T5/T6）或商品退出方案（T1/T2）。
- 核心证据是诊断信号事实、附件02分流规则阈值、附件04参数与测算口径、附件05报价区间与渠道容量。
- 四路互斥优先级 P1产品返工>P2清仓去化>P3更换供应商>P4促销拉动兜底；恰压线=指标等于阈值不触发。
- 双情景口径：保守=更差结果，乐观=更好结果；情景差=乐观-保守逐SKU不小于0。

## 关键数字（tmp/stats.json 实算）

- 批次规模：{TOTAL_SKU} 个异常 SKU；四路分流 清仓去化 {rt_n['清仓去化']} / 产品返工 {rt_n['产品返工']} / 促销拉动 {rt_n['促销拉动']} / 更换供应商 {rt_n['更换供应商']}，计数闭合。
- 双情景净影响（万元）：保守合计 {TOTAL_EFF_C}、乐观合计 {TOTAL_EFF_O}、情景差 {TOTAL_GAP}；分路保守 清仓 {rt_c['清仓去化']} / 返工 {rt_c['产品返工']} / 促销 {rt_c['促销拉动']} / 供应商 {rt_c['更换供应商']}。
- 分路乐观（万元）：清仓 {rt_o['清仓去化']} / 返工 {rt_o['产品返工']} / 促销 {rt_o['促销拉动']} / 供应商 {rt_o['更换供应商']}；分路情景差 {rt_g['清仓去化']} / {rt_g['产品返工']} / {rt_g['促销拉动']} / {rt_g['更换供应商']}。
- 判例：恰压线 {N_EDGE} 个、策略组合冲突 {N_CONF} 个、容量约束命中 {N_CAP} 个 SKU。
- 执行：基准日 2026-05-10，顺延 0/7/14/21 天，周期 49/70/14/84 天，效果复盘截止 2026-07-31。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：{'、'.join(ATTACH_FILES)}
- `deliverables/`（1）：{DELIV_NAME}（7表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
open(os.path.join(PKG, "TASK.md"), "w").write(task_md)

docs_md = f"""---
title: 调整商品经营策略 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: 2026-12-03
updated: 2026-12-03
owner: self
source: ai
---

# 调整商品经营策略

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 商品生命周期管理工作流 |
| 三级Skill | 调整商品经营策略 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | 棉朵BloomBaby {BATCH}识别{TOTAL_SKU}个动销异常SKU，按清仓去化/产品返工/促销拉动/更换供应商四路互斥分流，输出策略参数、保守/乐观双情景净影响、执行时间表、风险预案与边界判例库 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**动销异常品策略调整**：分流判定+策略参数+双情景测算+错峰排期+风险预案，不是动销监控预警（T5周度/T6月度健康度）或商品退出方案（T1/T2）。
- 四路互斥优先级：P1产品返工（退货率>8%或投诉率>3%或评价分<3.8）> P2清仓去化（周转>120天且动销率<40%）> P3更换供应商（达成率<90%或成本偏差>15%）> P4促销拉动兜底。
- 恰压线判例：指标等于阈值按严格不等式不触发；策略组合冲突判例：多路触发按优先级裁决唯一路径。
- 双情景：保守=更差结果口径，乐观=更好结果口径；情景差=乐观-保守逐SKU不小于0。

## 关键数字（tmp/stats.json 实算）

- 批次：{TOTAL_SKU}个异常SKU；分流 清仓去化{rt_n['清仓去化']}、产品返工{rt_n['产品返工']}、促销拉动{rt_n['促销拉动']}、更换供应商{rt_n['更换供应商']}，闭合。
- 净影响（万元）：保守合计{TOTAL_EFF_C}、乐观合计{TOTAL_EFF_O}、情景差{TOTAL_GAP}。
- 分路保守（万元）：清仓{rt_c['清仓去化']}、返工{rt_c['产品返工']}、促销{rt_c['促销拉动']}、供应商{rt_c['更换供应商']}。
- 分路乐观（万元）：清仓{rt_o['清仓去化']}、返工{rt_o['产品返工']}、促销{rt_o['促销拉动']}、供应商{rt_o['更换供应商']}。
- 判例：恰压线{N_EDGE}、冲突{N_CONF}、容量约束命中{N_CAP}。
- 排期：基准2026-05-10，顺延0/7/14/21天，周期49/70/14/84天，复盘截止2026-07-31。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | {'、'.join(ATTACH_FILES)} |
| `deliverables/`（GT） | {DELIV_NAME}（7表：策略调整结论总览/异常品分流明细/四路策略参数与双情景测算/执行时间表/风险预案与边界判例库/分流看板/策略调整报告与后续动作，含真实Excel公式与OOXML缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
"""
docs_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(docs_dir, exist_ok=True)
open(os.path.join(docs_dir, f"{TID}.md"), "w").write(docs_md)
print("TASK.md + docs written")

# ---------- 品牌扫描 ----------
BANNED = ["朵" + "芽", "do" + "oya", "乐" + "购" + "优" + "品"]

def scan_text(t):
    lower = t.lower()
    return [b for b in BANNED if b.lower() in lower]

brand_hits = {}
for dirpath, dirs, fns in os.walk(PKG):
    dirs[:] = [d for d in dirs if d != "__pycache__"]
    for fn in fns:
        fp = os.path.join(dirpath, fn)
        rel = os.path.relpath(fp, PKG)
        try:
            if fn.endswith(".xlsx"):
                with zipfile.ZipFile(fp) as z:
                    blob = "\n".join(z.read(n).decode("utf-8", "ignore")
                                    for n in z.namelist() if n.endswith((".xml", ".rels")))
            else:
                blob = open(fp, encoding="utf-8", errors="ignore").read()
        except Exception as e:
            blob = ""
            brand_hits[rel] = [f"SCAN_ERR:{e}"]
            continue
        hits = scan_text(blob)
        if hits:
            brand_hits[rel] = hits
# docs/tasks md 也扫
doc_fp = os.path.join(docs_dir, f"{TID}.md")
doc_hits = scan_text(open(doc_fp, encoding="utf-8").read())
if doc_hits:
    brand_hits[f"docs/tasks/{TID}.md"] = doc_hits
assert not brand_hits, brand_hits
print("brand scan clean")

# ---------- stats.json ----------
edge_tags = sorted(it["tag"] for it in items if it["tag"].startswith("恰压线"))
conf_tags = sorted(it["tag"] for it in items if it["tag"].startswith("冲突判例"))
stats = {
    "tid": TID,
    "batch": BATCH,
    "review_month": REVIEW_MONTH,
    "total_sku": TOTAL_SKU,
    "route_counts": dict(route_counts),
    "route_totals": {
        r: {"count": route_totals[r]["count"], "eff_c": float(route_totals[r]["eff_c"]),
            "eff_o": float(route_totals[r]["eff_o"]), "gap": float(route_totals[r]["gap"])}
        for r in ROUTES},
    "total_eff_c": float(TOTAL_EFF_C),
    "total_eff_o": float(TOTAL_EFF_O),
    "total_gap": float(TOTAL_GAP),
    "avg_eff_per_sku_c": float(q2(TOTAL_EFF_C / D(TOTAL_SKU))),
    "edge_cases": N_EDGE,
    "conflict_cases": N_CONF,
    "capacity_capped_skus": N_CAP,
    "capacity_capped_idx": sorted(set(it["idx"] for it in capped) | set(it["idx"] for it in capped_o)),
    "edge_tags": edge_tags,
    "conflict_tags": conf_tags,
    "max_gap_sku": max_gap_item["sku_id"],
    "max_gap_value": float(max_gap_item["eff_gap"]),
    "formula_cells": len(expected_cache),
    "schedule": {
        r: {"offset_days": PARAMS[r]["offset"], "plan_days": PARAMS[r]["days"],
            "start": (FREEZE_DATE + timedelta(days=PARAMS[r]["offset"])).isoformat(),
            "end": (FREEZE_DATE + timedelta(days=PARAMS[r]["offset"] + PARAMS[r]["days"] - 1)).isoformat(),
            "review": (FREEZE_DATE + timedelta(days=PARAMS[r]["offset"] + PARAMS[r]["days"] + 13)).isoformat()}
        for r in ROUTES},
    "supplier_quote_skus": len(QUOTE_IDX),
    "files": {
        "attachments": ATTACH_FILES,
        "deliverable": DELIV_NAME,
        "answer_json_rows": 94,
    },
    "assertions": {
        "route_counts_close": dict(route_counts) == {"清仓去化": 12, "产品返工": 8, "促销拉动": 10, "更换供应商": 6},
        "all_routes_match_rules": all(it["route_actual"] == it["route"] for it in items),
        "optimistic_not_worse": all(it["eff_o"] >= it["eff_c"] for it in items),
        "money_reconcile_zero": q2(TOTAL_EFF_O - TOTAL_EFF_C) == TOTAL_GAP,
        "route_sum_equals_total": q2(sum(route_totals[r]["eff_c"] for r in ROUTES)) == TOTAL_EFF_C
        and q2(sum(route_totals[r]["eff_o"] for r in ROUTES)) == TOTAL_EFF_O,
        "supplier_route_has_quote": all(it["delta_c"] is not None for it in items if it["route"] == "更换供应商"),
        "edge_count": N_EDGE == 5,
        "conflict_count": N_CONF == 8,
        "formula_cache_zero_error": not cache_errors,
        "semantics_zero_error": not sem_errs,
        "attachments_formula_free": True,
        "brand_scan_clean": not brand_hits,
        "p2_contract": spec["meta_hit"] is False and spec["skill_desc"] == ""
        and spec["roles"] == "" and spec["ability_options"] == "" and spec["ability_pick"] == [],
    },
}
assert all(stats["assertions"].values()), {k: v for k, v in stats["assertions"].items() if not v}
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("stats.json written | all assertions True")
print("DONE")




