#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037528410345252 商品上架发布工作流 > 发布商品页面（P2，meta_hit=false）
场景：棉朵BloomBaby 已售商品页面更新与下架联动——12个商品×20个渠道页面×4个渠道，
      2026-02-01~2026-03-31 共59天 96条页面变更申请（价格/库存/详情/主图/规格五类），
      4起下架事件联动、页面版本管理、变更影响评估与多维闭合校验。
产出：attachments/ 5份 xlsx + deliverables/ 1份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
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

TID = "7709037528410345252"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD_START = date(2026, 2, 1)
PERIOD_END = date(2026, 3, 31)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1   # 59
BASE_DATE = date(2026, 4, 5)                          # 联动核算基准日
REVIEW_DATE = date(2026, 4, 12)

# 审批与判定阈值（附件05规范口径）
APPROVE_PRICE_HIGH = Decimal("0.30")   # 价格变动幅度>30% 需总监审批（恰=30%按复核）
APPROVE_PRICE_MID = Decimal("0.15")    # 价格变动幅度>15% 需复核审批（恰=15%按标准）
APPROVE_STOCK_MID = Decimal("0.50")    # 库存调整幅度>50% 需复核审批（恰=50%按标准）
SELF_CHECK_ITEMS = 10                  # 内容类变更合规自检项数
RETURN_DAYS_MIN = 30                   # 下架退货窗口下限（天）
IMPACT_HIGH_SALES = Decimal("50000")   # 影响销售额≥5万 → 高影响
IMPACT_MID_SALES = Decimal("10000")    # 影响销售额≥1万 → 中影响
IMPACT_HIGH_RATE = Decimal("0.30")     # 变动幅度>30% → 高影响
IMPACT_MID_RATE = Decimal("0.15")      # 变动幅度>15% → 中影响
TYPE_SHARE_MAIN = Decimal("0.30")      # 变更类型申请数占比≥30% → 主要变更类型
CHAN_SHARE_MAIN = Decimal("0.30")      # 渠道申请数占比≥30% → 变更主力渠道
PAGE_FOCUS_HIGH = 2                    # 页面高影响变更数≥2 → 重点关注

N_PRODUCTS = 12
N_CHANNELS = 4
N_TYPES = 5
N_CHANGES = 96
N_DELIST = 4
N_PAGES = 20

# ============================================================
# 一、样式、公式缓存与通用写表工具（与既有答案包同构）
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


def q4(x):
    return Decimal(x).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def pct6_ratio(a, b):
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
# 二、商品、渠道、页面与下架事件主数据
# ============================================================
# 商品：code, 名称, 品类, 售价, SKU数, 详情基准字数, 主图基准张数, 参数基准项数, 商品月均订单
PRODUCTS = [
    ("CB-1001", "棉朵BloomBaby云柔纸尿裤M码", "纸尿裤", D("159.00"), 8, 512, 5, 18, 5200),
    ("CB-1002", "棉朵BloomBaby云柔纸尿裤L码", "纸尿裤", D("169.00"), 8, 498, 5, 18, 3800),
    ("CB-1003", "棉朵BloomBaby纯棉湿巾80抽", "湿巾", D("39.90"), 6, 465, 6, 14, 6100),
    ("CB-1004", "棉朵BloomBaby婴儿洗发沐浴二合一", "洗护", D("59.00"), 5, 441, 5, 16, 2900),
    ("CB-1005", "棉朵BloomBaby奶瓶Wide口径240ml", "喂养", D("89.00"), 7, 523, 6, 20, 2400),
    ("CB-1006", "棉朵BloomBaby安抚奶嘴0-6月", "喂养", D("25.90"), 9, 388, 4, 12, 1800),
    ("CB-1007", "棉朵BloomBaby婴儿连体衣纯棉", "服饰", D("129.00"), 10, 476, 5, 15, 2100),
    ("CB-1008", "棉朵BloomBaby四季纱布睡袋", "寝居", D("199.00"), 6, 534, 6, 19, 1600),
    ("CB-1009", "棉朵BloomBaby防胀气奶瓶120ml", "喂养", D("69.00"), 7, 502, 5, 17, 1500),
    ("CB-1010", "棉朵BloomBaby婴儿润肤乳200ml", "洗护", D("75.00"), 5, 458, 5, 15, 2700),
    ("CB-1011", "棉朵BloomBaby孕妇托腹裤", "孕产", D("99.00"), 8, 421, 4, 13, 1300),
    ("CB-1012", "棉朵BloomBaby益智积木套装", "玩具", D("159.00"), 4, 467, 5, 16, 900),
]
PROD_BY_CODE = {p[0]: p for p in PRODUCTS}
CATEGORIES = sorted({p[2] for p in PRODUCTS})

# 客单价 = 售价×1.8（ROUND_HALF_UP 2位）
PROD_AOV = {p[0]: q2(p[3] * D("1.8")) for p in PRODUCTS}

CHANNELS = [
    ("TM", "天猫旗舰店", "平台电商", "收入分成"),
    ("JD", "京东自营", "平台电商", "底价结算"),
    ("DY", "抖音小店", "内容电商", "直播分成"),
    ("SB", "私域小程序", "私域渠道", "自营零售"),
]
CHAN_BY_CODE = {c[0]: c for c in CHANNELS}
CHAN_FACTOR = {"TM": D("1.00"), "JD": D("0.80"), "DY": D("0.55"), "SB": D("0.35")}

# 页面：prod_idx, chan_code, 上架日期, 期初可售库存, 下架事件(None=在售)
# 下架事件字段：delist_date, 原因, 剩余库存, 库存处理, 在途订单数, 退货窗口天数
PAGES = [
    dict(prod=0, chan="TM", list_date=date(2025, 9, 12), stock=5200, delist=None),
    dict(prod=0, chan="JD", list_date=date(2025, 10, 8), stock=4100, delist=None),
    dict(prod=1, chan="TM", list_date=date(2025, 9, 20), stock=3600,
         delist=dict(date=date(2026, 3, 15), reason="生命周期结束", remain=0,
                     handle="无需处理", transit=0, ret_days=30)),
    dict(prod=2, chan="TM", list_date=date(2025, 8, 15), stock=6800, delist=None),
    dict(prod=2, chan="DY", list_date=date(2025, 11, 2), stock=3200, delist=None),
    dict(prod=3, chan="JD", list_date=date(2025, 10, 20), stock=2600, delist=None),
    dict(prod=3, chan="DY", list_date=date(2025, 12, 1), stock=1800, delist=None),
    dict(prod=4, chan="TM", list_date=date(2025, 9, 5), stock=2900, delist=None),   # +30%边界页
    dict(prod=4, chan="SB", list_date=date(2025, 12, 15), stock=900, delist=None),
    dict(prod=5, chan="DY", list_date=date(2025, 10, 28), stock=1500,
         delist=dict(date=date(2026, 2, 20), reason="滞销清仓", remain=860,
                     handle="清仓折扣出清", transit=45, ret_days=30)),               # 在途+下架后变更
    dict(prod=6, chan="TM", list_date=date(2025, 9, 28), stock=2300, delist=None),
    dict(prod=6, chan="JD", list_date=date(2025, 11, 18), stock=1700, delist=None),
    dict(prod=7, chan="TM", list_date=date(2025, 10, 5), stock=1900, delist=None),   # +15%边界页
    dict(prod=8, chan="JD", list_date=date(2025, 11, 25), stock=1400, delist=None),
    dict(prod=8, chan="SB", list_date=date(2025, 12, 20), stock=700,
         delist=dict(date=date(2026, 2, 28), reason="质量整改", remain=150,
                     handle="未处理", transit=0, ret_days=15)),                      # 库存未处理+窗口不足
    dict(prod=9, chan="DY", list_date=date(2025, 12, 5), stock=2400,
         delist=dict(date=date(2026, 3, 5), reason="渠道调整退出", remain=320,
                     handle="退供厂商", transit=0, ret_days=60)),                    # 下架后变更
    dict(prod=9, chan="TM", list_date=date(2026, 1, 10), stock=2100, delist=None),
    dict(prod=10, chan="TM", list_date=date(2025, 11, 8), stock=1600, delist=None),
    dict(prod=10, chan="SB", list_date=date(2026, 1, 15), stock=600, delist=None),
    dict(prod=11, chan="DY", list_date=date(2026, 1, 20), stock=2400, delist=None),  # 库存50%边界页
]
assert len(PAGES) == N_PAGES
PAGE_IDX_BY_KEY = {(PAGES[i]["prod"], PAGES[i]["chan"]): i for i in range(N_PAGES)}
DELIST_PAGE_IDXS = [i for i, p in enumerate(PAGES) if p["delist"]]
assert len(DELIST_PAGE_IDXS) == N_DELIST

# 页面月均订单/销售额（下架页面为下架前口径）
for p in PAGES:
    prod = PRODUCTS[p["prod"]]
    p["orders_m"] = int((D(prod[8]) * CHAN_FACTOR[p["chan"]]).quantize(D("1"), rounding=ROUND_HALF_UP))
    p["sales_m"] = q2(D(p["orders_m"]) * PROD_AOV[prod[0]])
    p["status"] = "已下架" if p["delist"] else "在售"
    p["delist_date"] = p["delist"]["date"] if p["delist"] else None
    p["onboard_no"] = f"ONB-{PAGES.index(p) + 1:03d}"
TOTAL_ORDERS_M = sum(p["orders_m"] for p in PAGES)
TOTAL_SALES_M = q2(sum(p["sales_m"] for p in PAGES))

# 变更类型：code, 名称, 变更对象, 单位, 计数（固定配额保证占比判定确定）
CHANGE_TYPES = [
    ("PRICE", "价格调整", "售价", "元", 20),
    ("STOCK", "库存同步调整", "可售库存", "件", 18),
    ("DETAIL", "详情文案更新", "详情页文案", "字", 30),
    ("IMG", "主图素材更新", "主图素材", "张", 14),
    ("SPEC", "规格参数更新", "规格参数", "项", 14),
]
CTYPE_BY_CODE = {t[0]: t for t in CHANGE_TYPES}
assert sum(t[4] for t in CHANGE_TYPES) == N_CHANGES
TYPE_NAMES = {"PRICE": "价格调整版本", "STOCK": "库存同步版本", "DETAIL": "详情文案版本",
              "IMG": "主图素材版本", "SPEC": "规格参数版本"}
CONTENT_TYPES = {"DETAIL", "IMG", "SPEC"}   # 需合规自检的内容类变更

# 审批级别序：标准=1 < 复核=2 < 总监=3
APPROVE_RANK = {"标准": 1, "复核": 2, "总监": 3}

STATUS_WEIGHTS = [("已生效", 74), ("审核中", 11), ("已驳回", 10), ("已撤销", 5)]
REJECT_REASONS = {"已驳回": ["价格口径与促销计划冲突", "文案含未过审卖点", "库存数据与WMS不一致"],
                  "已撤销": ["业务调整撤回申请", "重复提交合并撤回"]}

# 预留边界页：PRICE 不得落在 page7(CB-1005/TM)/page12(CB-1008/TM)；STOCK 不得落在 page19(CB-1012/DY)
PRICE_BAN_PAGES = {7, 12}
STOCK_BAN_PAGES = {19}
BOUNDARY_PRICE15_PAGE = 12   # 售价199.00 → 228.85（恰+15.000000%）
BOUNDARY_PRICE30_PAGE = 7    # 售价89.00 → 115.70（恰+30.000000%）
BOUNDARY_STOCK50_PAGE = 19   # 期初库存2400 → 1200（恰-50.000000%）

# 变更类型影响系数（用于影响订单数生成）
TYPE_IMPACT_FACTOR = {"PRICE": D("0.06"), "STOCK": D("0.05"), "DETAIL": D("0.04"),
                      "IMG": D("0.03"), "SPEC": D("0.02")}

# ============================================================
# 三、页面变更申请生成（恰压线/零值/期间边界/下架联动/审批与合规判例）
# ============================================================
rng = random.Random(7709037528)

# 3.1 类型配额洗牌（固定计数保证 DETAIL 占比=31.25%≥30% 判定确定）
type_bag = []
for t in CHANGE_TYPES:
    type_bag += [t[0]] * t[4]
rng.shuffle(type_bag)
assert len(type_bag) == N_CHANGES

# 3.2 预留边界槽位：PRICE 前两槽分别钉到 page12(+15%)/page7(+30%)；STOCK 首槽钉到 page19(50%)
price_slots = [i for i, t in enumerate(type_bag) if t == "PRICE"]
stock_slots = [i for i, t in enumerate(type_bag) if t == "STOCK"]
assert len(price_slots) == 20 and len(stock_slots) == 18
boundary_assign = {price_slots[0]: BOUNDARY_PRICE15_PAGE,
                   price_slots[1]: BOUNDARY_PRICE30_PAGE,
                   stock_slots[0]: BOUNDARY_STOCK50_PAGE}
protected = set(boundary_assign)          # 工程槽位不参与修复/重分配
valfix = {price_slots[0]: D("228.85"),     # 199.00→228.85 恰+15%
          price_slots[1]: D("115.70"),     # 89.00→115.70 恰+30%
          stock_slots[0]: 1200}            # 2400→1200 恰-50%


def pick_page(i):
    tp = type_bag[i]
    if i in boundary_assign:
        return boundary_assign[i]
    weights = []
    for pi, p in enumerate(PAGES):
        if tp == "PRICE" and pi in PRICE_BAN_PAGES:
            weights.append(0)
        elif tp == "STOCK" and pi in STOCK_BAN_PAGES:
            weights.append(0)
        else:
            weights.append(p["orders_m"])
    assert sum(weights) > 0
    return rng.choices(range(N_PAGES), weights=weights)[0]


def pick_status_time(pi):
    """按页面下架状态约束抽状态与日期；下架页面已生效变更必须生效于下架前。"""
    p = PAGES[pi]
    st = rng.choices([s for s, _ in STATUS_WEIGHTS],
                     weights=[w for _, w in STATUS_WEIGHTS])[0]
    apply_d = PERIOD_START + timedelta(days=rng.randrange(PERIOD_DAYS))
    eff_d = None
    if st == "已生效":
        if p["delist"]:
            dl = p["delist"]["date"]
            if apply_d >= dl:
                st = "审核中"          # 下架后提交的申请只能停留在审核中（合法路径）
            else:
                eff_d = apply_d + timedelta(days=rng.randint(0, 4))
                if eff_d >= dl:
                    eff_d = dl - timedelta(days=1)
                if eff_d < apply_d:
                    eff_d = apply_d
        else:
            eff_d = apply_d + timedelta(days=rng.randint(0, 4))
            if eff_d > BASE_DATE:
                eff_d = BASE_DATE
    return st, apply_d, eff_d


# slots: idx, type, page, status, apply_d, eff_d, 自检项数/通过数, 审批级别(后填), 备注
slots = []
for i in range(N_CHANGES):
    pi = pick_page(i)
    st, ad, ed = pick_status_time(pi)
    slots.append(dict(idx=i, type=type_bag[i], page=pi, status=st,
                      apply_d=ad, eff_d=ed, chk_items=0, chk_pass=0,
                      approve_actual=None, remark="", tag=""))

# 三条恰压线记录强制为已生效（保证版本链与判例真实性）
for bidx in boundary_assign:
    bc = next(c for c in slots if c["idx"] == bidx)
    bc["status"] = "已生效"
    bc["eff_d"] = bc["apply_d"] + timedelta(days=1)
    if bc["eff_d"] > BASE_DATE:
        bc["eff_d"] = BASE_DATE
    bc["remark"] = "恰压线判例"


def count_on_page(pi):
    return sum(1 for c in slots if c["page"] == pi)


def fix_for_page(c):
    """页面被重分配到下架页后，重校验状态/日期合法性（工程违规槽位除外）。"""
    if c.get("tag") == "postdelist":
        return
    p = PAGES[c["page"]]
    if not p["delist"]:
        return
    dl = p["delist"]["date"]
    if c["status"] == "已生效":
        if c["apply_d"] >= dl:
            c["status"] = "审核中"
            c["eff_d"] = None
        else:
            eff = c["apply_d"] + timedelta(days=rng.randint(0, 4))
            if eff >= dl:
                eff = dl - timedelta(days=1)
            if eff < c["apply_d"]:
                eff = c["apply_d"]
            c["eff_d"] = eff


# 3.3 下架页面变更量修复：page9≥3、page15≥3、page2≥2、page14≥2（工程槽位已占2个）
MIN_DELIST = {9: 3, 14: 2, 15: 3, 2: 2}
LIVE_PAGES = [i for i in range(N_PAGES) if i not in DELIST_PAGE_IDXS]
for pi, need in MIN_DELIST.items():
    guard = 0
    while count_on_page(pi) < need and guard < 500:
        guard += 1
        donors = [c for c in slots
                  if c["page"] in LIVE_PAGES and c["idx"] not in protected
                  and count_on_page(c["page"]) > 3]
        if not donors:
            break
        donor = donors[0]
        donor["page"] = pi
        fix_for_page(donor)
assert all(count_on_page(pi) >= MIN_DELIST[pi] for pi in MIN_DELIST), \
    {pi: count_on_page(pi) for pi in MIN_DELIST}

# 3.4 工程槽位：下架后仍生效×3 + 下架后待审×1 + 期间首末日×2 + 零影响×1
eng_slots = [c for c in slots if c["idx"] not in protected]
# 期间首末日（在售页）
first_last = []
for want in (PERIOD_START, PERIOD_END):
    cand = [c for c in eng_slots if PAGES[c["page"]]["delist"] is None
            and c["idx"] not in first_last]
    c = cand[0]
    first_last.append(c["idx"])
    c["apply_d"] = want
    if c["status"] == "已生效":
        c["eff_d"] = min(want + timedelta(days=1), BASE_DATE)
        if c["eff_d"] < c["apply_d"]:
            c["eff_d"] = c["apply_d"]
# 零影响变更：SPEC 落到最低流量在售页 page18(CB-1011/SB)
zero_cand = [c for c in eng_slots if c["type"] == "SPEC"
             and c["idx"] not in first_last]
zero_slot = zero_cand[0]
zero_slot["page"] = 18
zero_slot["remark"] = "零影响变更判例"
# 下架后变更判例（违规，tag=postdelist 不参与 fix_for_page）
post_pool = [c for c in eng_slots if c["idx"] not in first_last
             and c["idx"] != zero_slot["idx"]
             and PAGES[c["page"]]["delist"] is None]
if len(post_pool) < 4:
    post_pool = [c for c in eng_slots if c["idx"] not in first_last
                 and c["idx"] != zero_slot["idx"]]
post1, post2, post3, postpend = post_pool[0], post_pool[1], post_pool[2], post_pool[3]
post1.update(page=9, status="已生效", apply_d=date(2026, 2, 22),
             eff_d=date(2026, 2, 25), tag="postdelist", remark="下架后变更仍生效判例")
post2.update(page=9, status="已生效", apply_d=date(2026, 2, 27),
             eff_d=date(2026, 3, 2), tag="postdelist", remark="下架后变更仍生效判例")
post3.update(page=15, status="已生效", apply_d=date(2026, 3, 8),
             eff_d=date(2026, 3, 10), tag="postdelist", remark="下架后变更仍生效判例")
postpend.update(page=9, status="审核中", apply_d=date(2026, 3, 5),
                eff_d=None, tag="pending_delisted", remark="下架后提交待审")
for c in (post1, post2, post3, postpend):
    protected.add(c["idx"])

# 自检项数/通过数：内容类 T=10；非生效状态允许 U<10（不构成异常）
for c in slots:
    if c["type"] in CONTENT_TYPES:
        c["chk_items"] = SELF_CHECK_ITEMS
        if c["status"] == "已生效":
            c["chk_pass"] = SELF_CHECK_ITEMS
        else:
            c["chk_pass"] = SELF_CHECK_ITEMS if rng.random() < 0.7 else rng.randint(5, 9)

# 3.5 链式生成变更前值/后值：按页面×类型分组、申请时间排序、仅已生效推进基线
def make_after(tp, before, c):
    """按类型生成变更后值；返回 Decimal(PRICE) 或 int。"""
    if tp == "PRICE":
        # 高幅度值加权出现，保证 >30%/15-30% 审批判例池充足
        mags = [D("-0.25"), D("-0.20"), D("-0.12"), D("-0.06"), D("0.06"),
                D("0.12"), D("0.18"), D("0.22"), D("0.26"), D("0.33"), D("0.36"),
                D("0.33"), D("0.36")]
        for _ in range(60):
            m = rng.choice(mags)
            after = q2(D(before) * (D(1) + m))
            if after > 0:
                return after
        raise AssertionError("price after 生成失败")
    if tp == "STOCK":
        mags = [-0.45, -0.30, -0.15, 0.15, 0.30, 0.45, 0.60, 0.75, 0.60, 0.75]
        m = rng.choice(mags)
        return max(0, int(D(before) * (D(1) + D(str(m)))))
    if tp == "DETAIL":
        delta = rng.choice([-60, -40, -20, -10, 10, 25, 45, 70])
        return min(900, max(200, int(before) + delta))
    if tp == "IMG":
        delta = rng.choice([-1, 1, 1, 2])
        return min(10, max(1, int(before) + delta))
    if tp == "SPEC":
        delta = rng.choice([-2, -1, 1, 2, 3])
        return min(30, max(5, int(before) + delta))
    raise AssertionError(tp)


def chain_values():
    groups = defaultdict(list)
    for c in slots:
        groups[(c["page"], c["type"])].append(c)
    for (pi, tp), lst in groups.items():
        page = PAGES[pi]
        prod = PRODUCTS[page["prod"]]
        cur = {"PRICE": prod[3], "STOCK": page["stock"], "DETAIL": prod[5],
               "IMG": prod[6], "SPEC": prod[7]}[tp]
        for c in sorted(lst, key=lambda x: (x["apply_d"], x["idx"])):
            c["before"] = cur
            if c["idx"] in valfix:
                c["after"] = valfix[c["idx"]]
            else:
                c["after"] = make_after(tp, cur, c)
            if c["status"] == "已生效":
                cur = c["after"]


chain_values()
# 边界值复核：三条恰压线记录前值必须等于基线值
assert slots[price_slots[0]]["before"] == D("199.00")
assert slots[price_slots[0]]["after"] == D("228.85")
assert slots[price_slots[1]]["before"] == D("89.00")
assert slots[price_slots[1]]["after"] == D("115.70")
assert slots[stock_slots[0]]["before"] == 2400
assert slots[stock_slots[0]]["after"] == 1200

# 3.6 影响订单数/销售额（零影响判例在链后覆写）
def gen_impact(c):
    page = PAGES[c["page"]]
    prod = PRODUCTS[page["prod"]]
    u = D(str(rng.uniform(0.3, 1.0)))
    orders = int((D(page["orders_m"]) * TYPE_IMPACT_FACTOR[c["type"]] * u)
                 .quantize(D("1"), rounding=ROUND_HALF_UP))
    orders = max(0, orders)
    v = D(str(rng.uniform(0.6, 1.4)))
    sales = q2(D(orders) * PROD_AOV[prod[0]] * v) if orders else D("0.00")
    c["impact_orders"] = orders
    c["impact_sales"] = sales


for c in slots:
    gen_impact(c)
zero_slot["impact_orders"] = 0
zero_slot["impact_sales"] = D("0.00")
zero_slot["remark"] = "零影响变更判例：低流量页面SPEC更新，影响订单与销售额均为0"

# 3.7 派生字段（Python 侧镜像 Excel 公式口径）
def change_ratio(c):
    b = D(c["before"])
    if b == 0:
        return D("0")
    return q6(abs(D(c["after"]) - b) / b)


def required_approve(tp, ratio):
    if tp == "PRICE":
        if ratio > APPROVE_PRICE_HIGH:
            return "总监"
        if ratio > APPROVE_PRICE_MID:
            return "复核"
        return "标准"
    if tp == "STOCK":
        if ratio > APPROVE_STOCK_MID:
            return "复核"
        return "标准"
    return "标准"


def approve_ok(actual, required):
    return APPROVE_RANK[actual] >= APPROVE_RANK[required]


for c in slots:
    c["ratio"] = change_ratio(c)
    c["req_approve"] = required_approve(c["type"], c["ratio"])
    c["approve_actual"] = c["req_approve"]   # 默认审批合规，违规在下方覆写

# 审批级别不足判例（A1）：4条；reserved_eng 槽位不参与挑选
reserved_eng = set(first_last) | {zero_slot["idx"]}
viol_pool = [c for c in slots if c["idx"] not in protected and c["idx"] not in reserved_eng]
a1_cases = []
# PRICE 幅度>30% 需总监 → 录复核 / 录标准
p_hi = [c for c in viol_pool if c["type"] == "PRICE" and c["ratio"] > APPROVE_PRICE_HIGH]
assert len(p_hi) >= 2, "PRICE>30%样本不足"
a1_cases += [(p_hi[0], "复核"), (p_hi[1], "标准")]
# STOCK 幅度>50% 需复核 → 录标准
s_hi = [c for c in viol_pool if c["type"] == "STOCK" and c["ratio"] > APPROVE_STOCK_MID]
assert s_hi, "STOCK>50%样本不足"
a1_cases.append((s_hi[0], "标准"))
# PRICE 15%<幅度≤30% 需复核 → 录标准
p_mid = [c for c in viol_pool if c["type"] == "PRICE"
         and APPROVE_PRICE_MID < c["ratio"] <= APPROVE_PRICE_HIGH]
assert p_mid, "PRICE 15-30%样本不足"
a1_cases.append((p_mid[0], "标准"))
for c, lv in a1_cases:
    c["approve_actual"] = lv
    c["remark"] = (c["remark"] + "；" if c["remark"] else "") + "审批级别不足判例"
    viol_pool.remove(c)

# 合规未过仍生效判例（A2）：3条内容类已生效变更
content_eff = [c for c in viol_pool if c["type"] in CONTENT_TYPES
               and c["status"] == "已生效" and c["chk_pass"] == SELF_CHECK_ITEMS]
assert len(content_eff) >= 3
for c, np_ in zip(content_eff[:3], (8, 9, 7)):
    c["chk_pass"] = np_
    c["remark"] = (c["remark"] + "；" if c["remark"] else "") + "合规自检未过仍生效判例"
    viol_pool.remove(c)

# 变更后值非法判例（A4）：STOCK 后值=-50、PRICE 后值=0；
# 选非已生效记录，避免污染同页同类型的链式基线
s_neg = [c for c in viol_pool if c["type"] == "STOCK" and c["status"] != "已生效"]
p_zero = [c for c in viol_pool if c["type"] == "PRICE" and c["status"] != "已生效"]
assert s_neg and p_zero
s_neg[0].update(status="已驳回", after=-50,
                remark="变更后值非法判例：库存为负", eff_d=None)
p_zero[0].update(status="已驳回", after=D("0.00"),
                 remark="变更后值非法判例：售价为0", eff_d=None)
for c in (s_neg[0], p_zero[0]):
    c["ratio"] = change_ratio(c)
    c["req_approve"] = required_approve(c["type"], c["ratio"])
    c["approve_actual"] = c["req_approve"]   # 隔离A4：审批级别按规则补足
    viol_pool.remove(c)

# 驳回/撤销原因
for c in slots:
    if c["status"] in REJECT_REASONS:
        c["remark"] = (c["remark"] + "；" if c["remark"] else "") + \
            rng.choice(REJECT_REASONS[c["status"]])

# 3.8 派生判定（镜像 Excel）：合规判定/异常项数/异常说明/影响等级
def page_delist_date(c):
    return PAGES[c["page"]]["delist_date"]


def is_post_delist_effective(c):
    pd = page_delist_date(c)
    return (pd is not None and c["status"] == "已生效"
            and c["eff_d"] is not None and c["eff_d"] > pd)


ANOM_LABEL = {"A1": "审批级别不足", "A2": "合规未过仍生效",
              "A3": "下架后变更仍生效", "A4": "变更后值非法"}
for c in slots:
    ratio, req = c["ratio"], c["req_approve"]
    act = c["approve_actual"]
    c["chk_verdict"] = ("不适用" if c["chk_items"] == 0
                        else ("未过" if c["chk_pass"] < c["chk_items"] else "通过"))
    flags = []
    if not approve_ok(act, req):
        flags.append("A1")
    if c["chk_verdict"] == "未过" and c["status"] == "已生效":
        flags.append("A2")
    if is_post_delist_effective(c):
        flags.append("A3")
    if (c["type"] == "STOCK" and D(c["after"]) < 0) or \
            (c["type"] == "PRICE" and D(c["after"]) <= 0):
        flags.append("A4")
    c["anomaly_n"] = len(flags)
    c["anomaly_codes"] = flags
    c["anomaly_note"] = "；".join(ANOM_LABEL[f] for f in flags) if flags else "—"
    # 影响等级
    page = PAGES[c["page"]]
    high = (D(c["impact_sales"]) >= IMPACT_HIGH_SALES or ratio > IMPACT_HIGH_RATE
            or is_post_delist_effective(c))
    mid = (D(c["impact_sales"]) >= IMPACT_MID_SALES or ratio > IMPACT_MID_RATE
           or page["delist"] is not None)
    c["impact_level"] = "高" if high else ("中" if mid else "低")
    # 审批判定文本
    c["approve_verdict"] = "正常" if approve_ok(act, req) else "不足"

# 3.9 排序编号 + 版本台账构建
slots.sort(key=lambda c: (c["apply_d"], c.get("eff_d") or date(2100, 1, 1), c["page"], c["idx"]))
for i, c in enumerate(slots, 1):
    c["rid"] = f"CHG-{i:04d}"
    c["seq"] = i
N_CHG = len(slots)
assert N_CHG == N_CHANGES

# 每页已生效变更按生效时间排序 → 版本号 2..N（v1=首发上架）
version_rows = []
vno_counter = 0
for pi, page in enumerate(PAGES):
    prod = PRODUCTS[page["prod"]]
    vno_counter += 1
    version_rows.append(dict(vno=f"VER-{vno_counter:04d}", page=pi, ver=1,
                             vtype="首发上架版本", vtime=page["list_date"],
                             src=page["onboard_no"], status="已生效"))
    eff = sorted([c for c in slots if c["page"] == pi and c["status"] == "已生效"],
                 key=lambda c: (c["eff_d"], c["rid"]))
    for k, c in enumerate(eff, 2):
        vno_counter += 1
        version_rows.append(dict(vno=f"VER-{vno_counter:04d}", page=pi, ver=k,
                                 vtype=TYPE_NAMES[c["type"]], vtime=c["eff_d"],
                                 src=c["rid"], status="已生效"))
        c["version_no"] = k
N_VERSIONS = len(version_rows)
# 版本号连续性断言：每页版本号=1..count 无缺
for pi, page in enumerate(PAGES):
    vers = sorted(v["ver"] for v in version_rows if v["page"] == pi)
    assert vers == list(range(1, len(vers) + 1)), (pi, vers)

# 3.10 多维聚合 + 闭合断言
def agg_changes(cs):
    return dict(
        count=len(cs),
        orders=sum(c["impact_orders"] for c in cs),
        sales=q2(sum(c["impact_sales"] for c in cs)),
        anomalies=sum(1 for c in cs if c["anomaly_n"] > 0),
        anomaly_items=sum(c["anomaly_n"] for c in cs),
        effective=sum(1 for c in cs if c["status"] == "已生效"),
        high=sum(1 for c in cs if c["impact_level"] == "高"),
        mid=sum(1 for c in cs if c["impact_level"] == "中"),
        low=sum(1 for c in cs if c["impact_level"] == "低"),
    )


type_agg = {t[0]: agg_changes([c for c in slots if c["type"] == t[0]]) for t in CHANGE_TYPES}
chan_agg = {ch[0]: agg_changes([c for c in slots if PAGES[c["page"]]["chan"] == ch[0]])
            for ch in CHANNELS}
page_agg = {pi: agg_changes([c for c in slots if c["page"] == pi]) for pi in range(N_PAGES)}
TOTAL_IMPACT_ORDERS = sum(c["impact_orders"] for c in slots)
TOTAL_IMPACT_SALES = q2(sum(c["impact_sales"] for c in slots))
TOTAL_ANOMALY_REQ = sum(1 for c in slots if c["anomaly_n"] > 0)
TOTAL_ANOMALY_ITEMS = sum(c["anomaly_n"] for c in slots)
TOTAL_EFFECTIVE = sum(1 for c in slots if c["status"] == "已生效")
N_STATUS = Counter(c["status"] for c in slots)

# 闭合断言：类型/渠道/页面三层合计=明细合计
for dim, aggs in (("type", type_agg), ("chan", chan_agg), ("page", page_agg)):
    assert sum(a["count"] for a in aggs.values()) == N_CHG, dim
    assert sum(a["orders"] for a in aggs.values()) == TOTAL_IMPACT_ORDERS, dim
    assert q2(sum(a["sales"] for a in aggs.values())) == TOTAL_IMPACT_SALES, dim
    assert sum(a["anomalies"] for a in aggs.values()) == TOTAL_ANOMALY_REQ, dim
    assert sum(a["anomaly_items"] for a in aggs.values()) == TOTAL_ANOMALY_ITEMS, dim
    assert sum(a["effective"] for a in aggs.values()) == TOTAL_EFFECTIVE, dim
# 版本勾稽：版本总数 = 页面数 + 已生效变更数
assert N_VERSIONS == N_PAGES + TOTAL_EFFECTIVE, (N_VERSIONS, TOTAL_EFFECTIVE)
# 每页版本数 = 1 + 该页已生效变更数
for pi in range(N_PAGES):
    nv = sum(1 for v in version_rows if v["page"] == pi)
    assert nv == 1 + page_agg[pi]["effective"], (pi, nv, page_agg[pi]["effective"])
# 恰压线与边界判例存在性（按 idx 取槽位对象，排序后 slots 顺序已变）
by_idx = {c["idx"]: c for c in slots}
ratio15 = q6(abs(by_idx[price_slots[0]]["after"] - by_idx[price_slots[0]]["before"])
             / by_idx[price_slots[0]]["before"])
ratio30 = q6(abs(by_idx[price_slots[1]]["after"] - by_idx[price_slots[1]]["before"])
             / by_idx[price_slots[1]]["before"])
ratio50 = q6(abs(by_idx[stock_slots[0]]["after"] - by_idx[stock_slots[0]]["before"])
             / D(by_idx[stock_slots[0]]["before"]))
assert ratio15 == D("0.150000") and ratio30 == D("0.300000") and ratio50 == D("0.500000"), \
    (ratio15, ratio30, ratio50)
assert zero_slot["impact_orders"] == 0 and zero_slot["impact_sales"] == D("0.00")
assert any(c["apply_d"] == PERIOD_START for c in slots)
assert any(c["apply_d"] == PERIOD_END for c in slots)
assert sum(1 for c in slots if is_post_delist_effective(c)) == 3
# 工程重分配后下架页变更量仍满足下限
assert all(count_on_page(pi) >= MIN_DELIST[pi] for pi in MIN_DELIST), \
    {pi: count_on_page(pi) for pi in MIN_DELIST}
# 非工程记录不得意外触发 A1/A2/A4（engineered 含全部人为判例槽位）
engineered_idx = (set(protected) | reserved_eng |
                  {c["idx"] for c, _ in a1_cases} |
                  {c["idx"] for c in content_eff[:3]} |
                  {s_neg[0]["idx"], p_zero[0]["idx"]})
for c in slots:
    if c["idx"] in engineered_idx:
        continue
    assert not (c["type"] == "STOCK" and D(c["after"]) < 0), c["rid"]
    assert not (c["type"] == "PRICE" and D(c["after"]) <= 0), c["rid"]
    if c["status"] == "已生效" and c["type"] in CONTENT_TYPES:
        assert c["chk_pass"] == SELF_CHECK_ITEMS, c["rid"]
    if c["type"] == "PRICE":
        assert abs(c["ratio"] - APPROVE_PRICE_MID) > D("0.003")
        assert abs(c["ratio"] - APPROVE_PRICE_HIGH) > D("0.003")
    if c["type"] == "STOCK":
        assert abs(c["ratio"] - APPROVE_STOCK_MID) > D("0.003")
print("changes:", N_CHG, "| versions:", N_VERSIONS,
      "| effective:", TOTAL_EFFECTIVE, "| anomalies:", TOTAL_ANOMALY_REQ,
      "| anomaly_items:", TOTAL_ANOMALY_ITEMS)
print("status:", dict(N_STATUS))
print("impact orders:", TOTAL_IMPACT_ORDERS, "| impact sales:", TOTAL_IMPACT_SALES)
print("type agg:", {k: (v["count"], str(v["sales"])) for k, v in type_agg.items()})
print("chan agg:", {k: v["count"] for k, v in chan_agg.items()})
print("levels:", {lv: sum(1 for c in slots if c["impact_level"] == lv)
                   for lv in ("高", "中", "低")})

# ============================================================
# 四、附件01 页面更新与下架联动任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "页面清单"
page_rows = []
for p in PAGES:
    prod = PRODUCTS[p["prod"]]
    page_rows.append([prod[0], prod[1], prod[2], p["chan"], CHAN_BY_CODE[p["chan"]][1],
                      p["status"], p["list_date"], p["stock"], p["orders_m"],
                      p["sales_m"], p["delist_date"] or "", "纳入本期联动核算"])
write_table(ws, 1,
            ["商品编码", "商品名称", "品类", "渠道编码", "渠道名称", "页面状态", "上架日期",
             "期初可售库存件", "月均订单数", "月均销售额元", "下架时间", "核算状态"],
            page_rows,
            fmts={7: DATE_FMT, 8: INT_FMT, 9: INT_FMT, 10: NUM2_FMT, 11: DATE_FMT},
            widths=[10, 34, 8, 9, 12, 9, 12, 13, 11, 14, 12, 14],
            title=f"{ENTITY} · 附件01 商品页面清单（{N_PRODUCTS}商品×{N_CHANNELS}渠道={N_PAGES}页面）",
            notes=["口径：月均订单数/月均销售额为下架前最近90天日均口径×30天的页面基线值；"
                   "下架页面的页面状态=已下架并给出下架时间，其余页面为在售。"])
ws2 = wb.create_sheet("任务总账")
task_rows = [
    ["核算期间", f"{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}（共{PERIOD_DAYS}天，含首尾）",
     "联动基准日", BASE_DATE.isoformat()],
    ["核算范围", f"{N_PRODUCTS}个商品 × {N_PAGES}个渠道页面 × {N_TYPES}类变更 × {N_CHG}条变更申请 × {N_DELIST}起下架事件 × {N_VERSIONS}条页面版本记录",
     "变更类型", "价格调整/库存同步调整/详情文案更新/主图素材更新/规格参数更新"],
    ["审批阈值", "价格幅度>30%需总监、>15%需复核；库存幅度>50%需复核；恰压线按低档", 
     "合规自检", f"内容类变更（详情/主图/规格）自检{SELF_CHECK_ITEMS}项须全部通过"],
    ["下架联动", f"下架后不得有已生效变更；在途订单清零；库存须登记处理方式；退货窗口≥{RETURN_DAYS_MIN}天",
     "影响分级", "高：销售额≥50000或幅度>30%或下架后生效；中：销售额≥10000或幅度>15%或已下架页；其余低"],
    ["版本口径", "每页面版本号从1连续编号，版本数=1+已生效变更数", 
     "闭合要求", "申请数/影响订单/影响销售额/异常数/已生效数/版本数在类型、渠道、页面层与明细层闭合，差异=0"],
    ["责任部门", "商品中心页面运营组牵头，渠道运营与法务合规复核", 
     "复核节点", f"运营自查{date(2026,4,6).isoformat()}→渠道复核{date(2026,4,9).isoformat()}→总部终审{REVIEW_DATE.isoformat()}"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DATE_FMT}, widths=[14, 78, 14, 60],
            title=f"{ENTITY} · 附件01 页面更新与下架联动核算任务总账",
            notes=["口径：本附件只提供核算范围与任务安排；变更明细见附件03，版本与下架记录见附件04，"
                   "判定规则见附件05，商品与渠道主数据见附件02。"])
wb.save(os.path.join(ATT, "附件01_页面更新与下架联动任务总账.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 商品与渠道主数据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "商品主数据"
prod_rows = []
for p in PRODUCTS:
    prod_rows.append([p[0], p[1], p[2], p[3], PROD_AOV[p[0]], p[4], p[5], p[6], p[7], p[8]])
write_table(ws, 1,
            ["商品编码", "商品名称", "品类", "售价元", "客单价元", "SKU数",
             "详情基准字数", "主图基准张数", "参数基准项数", "商品月均订单数"],
            prod_rows,
            fmts={4: NUM2_FMT, 5: NUM2_FMT, 10: INT_FMT},
            widths=[10, 36, 8, 10, 11, 8, 12, 12, 12, 14],
            title=f"{ENTITY} · 附件02 商品主数据（{N_PRODUCTS}个在售商品）",
            notes=["口径：售价/客单价为当前标价；详情基准字数、主图基准张数、参数基准项数为页面首发版本基线，"
                   "变更台账的变更前值在首版基础上按生效顺序链式推进。"])
ws2 = wb.create_sheet("渠道字典")
chan_rows = []
for ch in CHANNELS:
    npg = sum(1 for p in PAGES if p["chan"] == ch[0])
    nord = sum(p["orders_m"] for p in PAGES if p["chan"] == ch[0])
    chan_rows.append([ch[0], ch[1], ch[2], ch[3], npg, nord])
write_table(ws2, 1, ["渠道编码", "渠道名称", "渠道类型", "结算模式", "在售页面数", "页面月均订单合计"],
            chan_rows, fmts={5: INT_FMT, 6: INT_FMT}, widths=[9, 14, 10, 10, 11, 16],
            title=f"{ENTITY} · 附件02 渠道字典（{N_CHANNELS}个渠道）",
            notes=["口径：页面数含已下架页面；月均订单为页面基线合计。"], bold_last=True)
ws3 = wb.create_sheet("字段口径")
fd_rows = [
    ["售价/客单价", "商品当前标价与客单价（元，2位小数）；客单价=售价×1.8口径"],
    ["详情基准字数/主图基准张数/参数基准项数", "页面首发版本的内容基线，供变更前值链式核对"],
    ["期初可售库存", "页面在核算期初的可售库存（件），库存变更的链式基线"],
    ["月均订单数/月均销售额", "页面基线运营值；变更影响订单/销售额以此为量级参照"],
]
write_table(ws3, 1, ["字段", "口径说明"], fd_rows, widths=[30, 100],
            title=f"{ENTITY} · 附件02 字段口径")
wb.save(os.path.join(ATT, "附件02_商品与渠道主数据.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 页面变更申请台账（96行输入事实，不含派生判定列）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "变更申请明细"
rows = []
for c in slots:
    page = PAGES[c["page"]]
    prod = PRODUCTS[page["prod"]]
    tp = CTYPE_BY_CODE[c["type"]]
    note = c["remark"] if c["remark"] else {
        "已生效": "变更已生效并生成新页面版本",
        "审核中": "变更申请审核中，尚未生效",
        "已驳回": "变更申请被驳回，未生效",
        "已撤销": "变更申请被撤销，未生效",
    }[c["status"]]
    rows.append([c["rid"], prod[0], prod[1], prod[2], page["chan"],
                 CHAN_BY_CODE[page["chan"]][1], page["status"], page["delist_date"] or "",
                 c["type"], tp[1], tp[2], c["before"], c["after"],
                 c["impact_orders"], c["impact_sales"], c["approve_actual"],
                 c["chk_items"], c["chk_pass"], c["status"], c["apply_d"],
                 c["eff_d"] or "", note])
write_table(ws, 1,
            ["变更单号", "商品编码", "商品名称", "品类", "渠道编码", "渠道名称", "页面状态", "下架时间",
             "变更类型编码", "变更类型", "变更对象", "变更前值", "变更后值", "影响订单数",
             "影响销售额元", "实际审批级别", "合规自检项数", "合规自检通过数", "状态",
             "申请时间", "实际生效时间", "变更说明"],
            rows,
            fmts={8: DATE_FMT, 14: INT_FMT, 15: NUM2_FMT, 20: DATE_FMT, 21: DATE_FMT},
            widths=[11, 10, 32, 8, 9, 12, 9, 12, 11, 12, 12, 11, 11, 11, 14,
                    11, 11, 11, 9, 12, 12, 46],
            title=f"{ENTITY} · 附件03 页面变更申请台账（{N_CHG}条，{PERIOD_DAYS}天）",
            notes=["口径：变更前值/后值单位随变更类型（元/件/字/张/项）；影响订单数与影响销售额为申请时登记的"
                   "预估影响；实际生效时间仅已生效变更填写；审批级别与自检数为录入事实，判定结果由核算方复核。"])
# 前值/后值按类型用不同格式：PRICE 2位小数，其余整数
for ri, c in enumerate(slots, 4):
    if c["type"] == "PRICE":
        ws.cell(row=ri, column=12).number_format = NUM2_FMT
        ws.cell(row=ri, column=13).number_format = NUM2_FMT
    else:
        ws.cell(row=ri, column=12).number_format = INT_FMT
        ws.cell(row=ri, column=13).number_format = INT_FMT
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["变更单号", "页面变更申请单号，全局唯一，按申请时间排序编号"],
    ["页面状态/下架时间", "申请时点该页面的状态快照；已下架页面给出下架时间"],
    ["变更前值/后值", "变更对象的当前值与目标值；价格为元（2位），库存为件，文案为字数，主图为张数，参数为项数"],
    ["影响订单数/影响销售额", "申请时按页面基线预估的影响量，供变更影响评估分级使用"],
    ["实际审批级别", "申请实际走的审批层级：标准/复核/总监"],
    ["合规自检项数/通过数", "内容类变更的合规自检结果；价格与库存变更为0（不适用）"],
    ["状态", "已生效/审核中/已驳回/已撤销；仅已生效变更生成新页面版本"],
    ["实际生效时间", "变更在前台实际生效的日期；未生效变更为空"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件03 变更申请台账字段口径")
wb.save(os.path.join(ATT, "附件03_页面变更申请台账.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 页面版本与下架记录台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "页面版本台账"
ver_rows = []
for v in version_rows:
    page = PAGES[v["page"]]
    prod = PRODUCTS[page["prod"]]
    ver_rows.append([v["vno"], prod[0], prod[1], prod[2], page["chan"],
                     CHAN_BY_CODE[page["chan"]][1], v["ver"], v["vtype"],
                     v["vtime"], v["src"], v["status"]])
write_table(ws, 1,
            ["版本记录号", "商品编码", "商品名称", "品类", "渠道编码", "渠道名称",
             "版本号", "版本类型", "版本时间", "来源单号", "版本状态"],
            ver_rows, fmts={9: DATE_FMT},
            widths=[11, 10, 32, 8, 9, 12, 8, 14, 12, 11, 10],
            title=f"{ENTITY} · 附件04 页面版本台账（{N_VERSIONS}条，{N_PAGES}页面）",
            notes=["口径：版本号按页面从1连续编号；首发版本来源为上架单号，变更版本来源为变更单号；"
                   "版本数=1+该页面已生效变更数，供版本管理勾稽。"])
ws2 = wb.create_sheet("下架事件台账")
# 下架事件按下架时间排序编号
delist_events = []
for pi in DELIST_PAGE_IDXS:
    page = PAGES[pi]
    prod = PRODUCTS[page["prod"]]
    d = page["delist"]
    delist_events.append(dict(page=pi, prod=prod, page_info=page, **d))
delist_events.sort(key=lambda e: e["date"])
LINK_REG = {"滞销清仓": "已完成", "质量整改": "进行中", "渠道调整退出": "已完成",
            "生命周期结束": "已完成"}
dl_rows = []
for k, e in enumerate(delist_events, 1):
    prod, page, d = e["prod"], e["page_info"], e
    transit_amt = q2(D(e["transit"]) * PROD_AOV[prod[0]])
    dl_rows.append([f"OFF-{k:03d}", prod[0], prod[1], prod[2], page["chan"],
                    CHAN_BY_CODE[page["chan"]][1], e["date"], e["reason"],
                    page["sales_m"], e["remain"], e["handle"], e["transit"],
                    transit_amt, e["ret_days"], LINK_REG[e["reason"]],
                    "联动状态为渠道系统登记值，须以实际处理凭证复核"])
    e["off_no"] = f"OFF-{k:03d}"
    e["transit_amt"] = transit_amt
write_table(ws2, 1,
            ["下架单号", "商品编码", "商品名称", "品类", "渠道编码", "渠道名称", "下架时间",
             "下架原因", "下架前月均销售额元", "剩余库存数量", "库存处理方式", "在途订单数",
             "在途订单金额元", "退货窗口天数", "联动状态", "备注"],
            dl_rows,
            fmts={7: DATE_FMT, 9: NUM2_FMT, 10: INT_FMT, 13: NUM2_FMT, 12: INT_FMT,
                  14: INT_FMT},
            widths=[10, 10, 30, 8, 9, 12, 12, 12, 16, 12, 12, 11, 14, 12, 10, 40],
            title=f"{ENTITY} · 附件04 商品下架事件台账（{N_DELIST}起）",
            notes=["口径：在途订单数/金额为下架时点未完结订单；退货窗口自下架日起算；"
                   "联动状态为登记值，实际联动完成度以核算判定为准。"])
ws3 = wb.create_sheet("字段口径")
fd_rows = [
    ["版本记录号/版本号", "页面维度的版本流水号与版本序号；版本号从1连续递增无缺"],
    ["版本类型", "首发上架版本或五类变更对应的版本（价格调整/库存同步/详情文案/主图素材/规格参数）"],
    ["来源单号", "首发版本为上架单号ONB-xxx，变更版本为变更单号CHG-xxxx"],
    ["下架时间/下架原因", "页面正式下架的日期与业务原因"],
    ["剩余库存数量/库存处理方式", "下架时点剩余可售库存及登记的处理方式（清仓折扣出清/退供厂商/报损核销/无需处理/未处理）"],
    ["在途订单数/金额", "下架时点已支付未完结订单，须全部履约或取消"],
    ["退货窗口天数", "下架后退货退款受理窗口，自下架日起算"],
]
write_table(ws3, 1, ["字段", "口径说明"], fd_rows, widths=[24, 110],
            title=f"{ENTITY} · 附件04 版本与下架台账字段口径")
wb.save(os.path.join(ATT, "附件04_页面版本与下架记录台账.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 页面变更联动与判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "变更类型与审批规则"
appr_rows = []
for t in CHANGE_TYPES:
    tp = t
    if tp[0] == "PRICE":
        rule = "变动幅度=|后值-前值|÷前值；>30%需总监审批，>15%且≤30%需复核审批，≤15%标准审批；恰压线按低档"
    elif tp[0] == "STOCK":
        rule = "调整幅度=|后值-前值|÷前值；>50%需复核审批，≤50%标准审批；变更后值不得为负"
    else:
        rule = "内容类变更须完成合规自检且全部通过；幅度不触发升级审批，标准审批即可"
    appr_rows.append([tp[1], tp[0], tp[2] + "（" + tp[3] + "）", rule])
write_table(ws, 1, ["变更类型", "类型编码", "变更对象（单位）", "审批与幅度规则"], appr_rows,
            widths=[14, 11, 16, 100],
            title=f"{ENTITY} · 附件05 五类页面变更类型与审批规则",
            notes=["口径：幅度一律按绝对值计算，保留6位小数后与阈值比较；恰等于阈值按低档判定（严格大于才升级）。"])
ws2 = wb.create_sheet("合规与内容规则")
comp_rows = [
    ["合规自检范围", "详情文案更新、主图素材更新、规格参数更新三类内容变更须自检", "价格调整、库存同步调整不适用自检"],
    ["自检项数", f"每条内容类变更自检{SELF_CHECK_ITEMS}项", "自检项包括禁用极限词、医疗宣称、品牌词白名单、参数一致性、图片规格、资质标注"],
    ["通过判定", "自检通过数=自检项数判通过；通过数<项数判未过", "未过且状态=已生效判合规异常"],
    ["未生效变更", "审核中/已驳回/已撤销变更的自检未过不构成异常", "但须在台账中如实登记自检结果"],
]
write_table(ws2, 1, ["规则主题", "规则内容", "补充说明"], comp_rows, widths=[16, 70, 60],
            title=f"{ENTITY} · 附件05 内容合规自检规则")
ws3 = wb.create_sheet("下架联动规则")
dl_rule_rows = [
    ["下架后变更", "页面下架生效后，不得再有状态=已生效且生效时间晚于下架时间的变更", "审核中/已驳回/已撤销的下架后申请不构成联动异常，但应撤回或驳回"],
    ["在途订单", "下架联动核算时点在途订单数必须为0", "在途订单须全部履约完成或取消退款"],
    ["库存处理", "剩余库存须登记处理方式，不得为未处理", "清仓折扣出清/退供厂商/报损核销均视为已处理；无需处理仅限剩余库存=0"],
    ["退货窗口", f"退货窗口天数≥{RETURN_DAYS_MIN}天", "窗口自下架日起算，短于下限判联动异常"],
    ["联动判定", "在途订单=0且库存已处理且下架后生效变更=0且退货窗口≥30天，四项同时满足判联动完成", "任一不满足判联动异常"],
]
write_table(ws3, 1, ["联动规则", "判定口径", "补充说明"], dl_rule_rows,
            widths=[14, 80, 60],
            title=f"{ENTITY} · 附件05 下架联动判定规则")
ws4 = wb.create_sheet("影响评估口径")
imp_rows = [
    ["高影响", "影响销售额≥50000元，或变动幅度>30%，或属下架后仍生效变更", "直接影响销售与售后，须优先评估"],
    ["中影响", "影响销售额≥10000元，或变动幅度>15%，或变更发生在已下架页面", "常规评估并纳入复盘"],
    ["低影响", "不满足高/中条件的其余变更", "常规归档"],
    ["影响订单/销售额", "以变更申请登记的预估值为准，单位分别为单与元", "零影响变更（订单=0、销售额=0）正常归集不剔除"],
]
write_table(ws4, 1, ["影响等级", "判定条件", "评估要求"], imp_rows, widths=[12, 80, 50],
            title=f"{ENTITY} · 附件05 变更影响评估口径")
ws5 = wb.create_sheet("版本管理与闭合口径")
ver_rows_spec = [
    ["版本编号", "每页面版本号从1开始连续编号；首发版本=1，首个已生效变更版本=2，依次递增", "版本号不得缺号、不得重复"],
    ["版本勾稽", "页面版本数=1+该页面已生效变更数", "版本台账记录数须与页面版本管理汇总一致"],
    ["归集层级", "明细层（变更申请）→类型层→渠道层→页面层→版本台账层", "各层指标须逐级闭合"],
    ["闭合指标", "变更申请数、影响订单数合计、影响销售额合计、异常申请数、已生效变更数、页面版本总数", "六层级间差异必须为0（金额差异0.00元）"],
    ["恰压线口径", "幅度恰等于审批阈值按低档判定；影响等级阈值为严格大于", "闭区间归属以规范原文为准"],
]
write_table(ws5, 1, ["主题", "口径", "补充说明"], ver_rows_spec, widths=[14, 80, 60],
            title=f"{ENTITY} · 附件05 版本管理与闭合校验口径")
wb.save(os.path.join(ATT, "附件05_页面变更联动与判定规范.xlsx"))
print("att05 done")

# ============================================================
# 九、交付物：商品页面更新与下架联动核算底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "更新联动结论总览"
ws_det = wb.create_sheet("变更申请明细归集")
ws_typ = wb.create_sheet("变更类型结构分析")
ws_chn = wb.create_sheet("渠道维度分析")
ws_ver = wb.create_sheet("页面版本台账")
ws_pm = wb.create_sheet("商品页面版本管理")
ws_imp = wb.create_sheet("页面影响评估")
ws_off = wb.create_sheet("下架联动校验")
ws_cls = wb.create_sheet("联动闭合校验")
ws_rep = wb.create_sheet("更新与下架联动报告与建议")

DET = "'变更申请明细归集'"
TYP = "'变更类型结构分析'"
CHN = "'渠道维度分析'"
VER = "'页面版本台账'"
PM = "'商品页面版本管理'"
IMP = "'页面影响评估'"
OFFS = "'下架联动校验'"
CLS = "'联动闭合校验'"
D_FIRST, D_LAST = 4, 4 + N_CHG - 1                    # 4..99
T_FIRST, T_LAST, T_TR = 4, 4 + N_TYPES - 1, 4 + N_TYPES      # 4..8, 合计9
C_FIRST, C_LAST, C_TR = 4, 4 + N_CHANNELS - 1, 4 + N_CHANNELS  # 4..7, 合计8
V_FIRST, V_LAST = 4, 4 + N_VERSIONS - 1               # 版本台账
P_FIRST, P_LAST, P_TR = 4, 4 + N_PAGES - 1, 4 + N_PAGES      # 4..23, 合计24
RDET = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"
RTYP = lambda col: f"{TYP}!${col}${T_FIRST}:${col}${T_LAST}"
RCHN = lambda col: f"{CHN}!${col}${C_FIRST}:${col}${C_LAST}"
RVER_B = f"{VER}!$B${V_FIRST}:$B${V_LAST}"
RVER_E = f"{VER}!$E${V_FIRST}:$E${V_LAST}"

# ---- Sheet 变更申请明细归集 ----
det_head = ["变更单号", "商品编码", "商品名称", "品类", "渠道编码", "渠道名称", "页面状态",
            "下架时间", "变更类型编码", "变更类型", "变更对象", "变更前值", "变更后值",
            "变动幅度", "影响订单数", "影响销售额元", "应审批级别", "实际审批级别",
            "审批级别判定", "合规自检项数", "合规自检通过数", "合规判定", "状态",
            "申请时间", "实际生效时间", "异常项数", "异常说明", "影响等级"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 页面变更申请明细归集（{N_CHG}条，{PERIOD_DAYS}天）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
for i, c in enumerate(slots, D_FIRST):
    page = PAGES[c["page"]]
    prod = PRODUCTS[page["prod"]]
    tp = CTYPE_BY_CODE[c["type"]]
    is_price = c["type"] == "PRICE"
    vals = [
        c["rid"], prod[0], prod[1], prod[2], page["chan"], CHAN_BY_CODE[page["chan"]][1],
        page["status"], page["delist_date"],
        c["type"], tp[1], tp[2],
        c["before"], c["after"],
        (f"=IF(L{i}>0,ROUND(ABS(M{i}-L{i})/L{i},6),0)", float(c["ratio"])),
        c["impact_orders"], c["impact_sales"],
        (f'=IF(I{i}="PRICE",IF(N{i}>0.3,"总监",IF(N{i}>0.15,"复核","标准")),'
         f'IF(I{i}="STOCK",IF(N{i}>0.5,"复核","标准"),"标准"))', c["req_approve"]),
        c["approve_actual"],
        (f'=IF(((R{i}="复核")*1+(R{i}="总监")*2+1)'
         f'>=((Q{i}="复核")*1+(Q{i}="总监")*2+1),"正常","不足")', c["approve_verdict"]),
        c["chk_items"], c["chk_pass"],
        (f'=IF(T{i}=0,"不适用",IF(U{i}<T{i},"未过","通过"))', c["chk_verdict"]),
        c["status"], c["apply_d"], c["eff_d"],
        (f'=IF(S{i}="不足",1,0)+IF(AND(V{i}="未过",W{i}="已生效"),1,0)'
         f'+IF(AND(G{i}="已下架",W{i}="已生效",Y{i}>H{i}),1,0)'
         f'+IF(OR(AND(I{i}="STOCK",M{i}<0),AND(I{i}="PRICE",M{i}<=0)),1,0)',
         c["anomaly_n"]),
        c["anomaly_note"],
        (f'=IF(OR(P{i}>=50000,N{i}>0.3,AND(G{i}="已下架",W{i}="已生效",Y{i}>H{i})),'
         f'"高",IF(OR(P{i}>=10000,N{i}>0.15,G{i}="已下架"),"中","低"))',
         c["impact_level"]),
    ]
    fmts = {8: DATE_FMT, 12: NUM2_FMT if is_price else INT_FMT,
            13: NUM2_FMT if is_price else INT_FMT, 14: PCT6_FMT, 15: INT_FMT,
            16: NUM2_FMT, 20: INT_FMT, 21: INT_FMT, 24: DATE_FMT, 25: DATE_FMT, 26: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
autowidth(ws_det, [11, 10, 30, 8, 9, 12, 9, 12, 11, 12, 12, 11, 11, 11, 11,
                   13, 11, 11, 11, 10, 10, 9, 9, 12, 12, 9, 30, 9])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet 变更类型结构分析 ----
typ_head = ["变更类型", "类型编码", "变更对象（单位）", "申请数", "已生效数", "异常申请数",
            "影响订单合计", "影响销售额合计", "申请数占比", "影响销售额占比", "判定"]
for ccol, h in enumerate(typ_head, 1):
    put(ws_typ, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_typ.cell(row=1, column=1, value=f"{ENTITY} · 变更类型结构分析（{N_TYPES}类）").font = TITLE_FONT
ws_typ.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(typ_head))
for ri, t in enumerate(CHANGE_TYPES, T_FIRST):
    a = type_agg[t[0]]
    vals = [
        t[1], t[0], f"{t[2]}（{t[3]}）",
        (f"=COUNTIFS({RDET('I')},A{ri})", a["count"]),
        (f'=COUNTIFS({RDET("I")},A{ri},{RDET("W")},"已生效")', a["effective"]),
        (f'=COUNTIFS({RDET("I")},A{ri},{RDET("Z")},">0")', a["anomalies"]),
        (f"=SUMIFS({RDET('O')},{RDET('I')},A{ri})", a["orders"]),
        (f"=SUMIFS({RDET('P')},{RDET('I')},A{ri})", a["sales"]),
        (f"=IF($D${T_TR}>0,ROUND(D{ri}/$D${T_TR},6),0)",
         pct6_ratio(a["count"], N_CHG)),
        (f"=IF($H${T_TR}>0,ROUND(H{ri}/$H${T_TR},6),0)",
         pct6_ratio(a["sales"], TOTAL_IMPACT_SALES)),
        (f'=IF(I{ri}>={TYPE_SHARE_MAIN},"主要变更类型","一般变更类型")',
         "主要变更类型" if D(pct6_ratio(a["count"], N_CHG)) >= TYPE_SHARE_MAIN
         else "一般变更类型"),
    ]
    fmts = {4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: NUM2_FMT,
            9: PCT6_FMT, 10: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_typ, ri, col, val, fmt=fmts.get(col))
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(D{T_FIRST}:D{T_LAST})", N_CHG, INT_FMT),
        (f"=SUM(E{T_FIRST}:E{T_LAST})", TOTAL_EFFECTIVE, INT_FMT),
        (f"=SUM(F{T_FIRST}:F{T_LAST})", TOTAL_ANOMALY_REQ, INT_FMT),
        (f"=SUM(G{T_FIRST}:G{T_LAST})", TOTAL_IMPACT_ORDERS, INT_FMT),
        (f"=SUM(H{T_FIRST}:H{T_LAST})", TOTAL_IMPACT_SALES, NUM2_FMT),
        (f"=ROUND(SUM(I{T_FIRST}:I{T_LAST}),6)",
         q6(sum(pct6_ratio(type_agg[t[0]]["count"], N_CHG) for t in CHANGE_TYPES)), PCT6_FMT),
        (f"=ROUND(SUM(J{T_FIRST}:J{T_LAST}),6)",
         q6(sum(pct6_ratio(type_agg[t[0]]["sales"], TOTAL_IMPACT_SALES)
                for t in CHANGE_TYPES)), PCT6_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_typ, T_TR, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_typ, T_TR, col, cache if cache is not None else "", bold=True)
put(ws_typ, T_TR, 1, "合计", bold=True)
autowidth(ws_typ, [14, 11, 18, 9, 10, 11, 13, 15, 11, 13, 13])
wrap_all(ws_typ)
print("type sheet done")

# ---- Sheet 渠道维度分析 ----
chn_head = ["渠道编码", "渠道名称", "渠道类型", "申请数", "已生效数", "异常申请数",
            "影响订单合计", "影响销售额合计", "申请数占比", "影响销售额占比", "判定"]
for ccol, h in enumerate(chn_head, 1):
    put(ws_chn, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_chn.cell(row=1, column=1, value=f"{ENTITY} · 渠道维度变更分析（{N_CHANNELS}渠道）").font = TITLE_FONT
ws_chn.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(chn_head))
for ri, ch in enumerate(CHANNELS, C_FIRST):
    a = chan_agg[ch[0]]
    vals = [
        ch[0], ch[1], ch[2],
        (f"=COUNTIFS({RDET('E')},A{ri})", a["count"]),
        (f'=COUNTIFS({RDET("E")},A{ri},{RDET("W")},"已生效")', a["effective"]),
        (f'=COUNTIFS({RDET("E")},A{ri},{RDET("Z")},">0")', a["anomalies"]),
        (f"=SUMIFS({RDET('O')},{RDET('E')},A{ri})", a["orders"]),
        (f"=SUMIFS({RDET('P')},{RDET('E')},A{ri})", a["sales"]),
        (f"=IF($D${C_TR}>0,ROUND(D{ri}/$D${C_TR},6),0)",
         pct6_ratio(a["count"], N_CHG)),
        (f"=IF($H${C_TR}>0,ROUND(H{ri}/$H${C_TR},6),0)",
         pct6_ratio(a["sales"], TOTAL_IMPACT_SALES)),
        (f'=IF(I{ri}>={CHAN_SHARE_MAIN},"变更主力渠道","常规渠道")',
         "变更主力渠道" if D(pct6_ratio(a["count"], N_CHG)) >= CHAN_SHARE_MAIN
         else "常规渠道"),
    ]
    fmts = {4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: NUM2_FMT,
            9: PCT6_FMT, 10: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_chn, ri, col, val, fmt=fmts.get(col))
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(D{C_FIRST}:D{C_LAST})", N_CHG, INT_FMT),
        (f"=SUM(E{C_FIRST}:E{C_LAST})", TOTAL_EFFECTIVE, INT_FMT),
        (f"=SUM(F{C_FIRST}:F{C_LAST})", TOTAL_ANOMALY_REQ, INT_FMT),
        (f"=SUM(G{C_FIRST}:G{C_LAST})", TOTAL_IMPACT_ORDERS, INT_FMT),
        (f"=SUM(H{C_FIRST}:H{C_LAST})", TOTAL_IMPACT_SALES, NUM2_FMT),
        (f"=ROUND(SUM(I{C_FIRST}:I{C_LAST}),6)",
         q6(sum(pct6_ratio(chan_agg[ch[0]]["count"], N_CHG) for ch in CHANNELS)), PCT6_FMT),
        (f"=ROUND(SUM(J{C_FIRST}:J{C_LAST}),6)",
         q6(sum(pct6_ratio(chan_agg[ch[0]]["sales"], TOTAL_IMPACT_SALES)
                for ch in CHANNELS)), PCT6_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_chn, C_TR, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_chn, C_TR, col, cache if cache is not None else "", bold=True)
put(ws_chn, C_TR, 1, "合计", bold=True)
autowidth(ws_chn, [10, 14, 10, 9, 10, 11, 13, 15, 11, 13, 13])
wrap_all(ws_chn)
print("chan sheet done")

# ---- Sheet 页面版本台账（静态事实，与附件04一致） ----
ver_head = ["版本记录号", "商品编码", "商品名称", "品类", "渠道编码", "渠道名称",
            "版本号", "版本类型", "版本时间", "来源单号", "版本状态"]
for ccol, h in enumerate(ver_head, 1):
    put(ws_ver, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_ver.cell(row=1, column=1,
            value=f"{ENTITY} · 页面版本台账（{N_VERSIONS}条，供版本勾稽）").font = TITLE_FONT
ws_ver.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ver_head))
for ri, v in enumerate(version_rows, V_FIRST):
    page = PAGES[v["page"]]
    prod = PRODUCTS[page["prod"]]
    vals = [v["vno"], prod[0], prod[1], prod[2], page["chan"],
            CHAN_BY_CODE[page["chan"]][1], v["ver"], v["vtype"], v["vtime"],
            v["src"], v["status"]]
    fmts = {7: INT_FMT, 9: DATE_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_ver, ri, col, val, fmt=fmts.get(col))
autowidth(ws_ver, [11, 10, 30, 8, 9, 12, 8, 14, 12, 11, 10])
wrap_all(ws_ver)
print("version sheet done")

# ---- Sheet 商品页面版本管理 ----
pm_head = ["商品编码", "商品名称", "品类", "渠道编码", "渠道名称", "页面状态", "上架日期",
           "版本记录数", "当前版本号", "变更申请数", "已生效变更数", "异常变更数",
           "版本勾稽差", "下架时间", "联动判定"]
for ccol, h in enumerate(pm_head, 1):
    put(ws_pm, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_pm.cell(row=1, column=1,
           value=f"{ENTITY} · 商品页面版本管理（{N_PAGES}页面）").font = TITLE_FONT
ws_pm.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(pm_head))
for ri, pi in enumerate(range(N_PAGES), P_FIRST):
    page = PAGES[pi]
    prod = PRODUCTS[page["prod"]]
    a = page_agg[pi]
    nv = sum(1 for v in version_rows if v["page"] == pi)
    assert nv == 1 + a["effective"]
    verdict = ("需整改" if a["anomalies"] > 0
               else ("已下架" if page["delist"] else "正常"))
    vals = [
        prod[0], prod[1], prod[2], page["chan"], CHAN_BY_CODE[page["chan"]][1],
        page["status"], page["list_date"],
        (f"=COUNTIFS({RVER_B},A{ri},{RVER_E},D{ri})", nv),
        (f"=H{ri}", nv),
        (f"=COUNTIFS({RDET('B')},A{ri},{RDET('E')},D{ri})", a["count"]),
        (f'=COUNTIFS({RDET("B")},A{ri},{RDET("E")},D{ri},{RDET("W")},"已生效")',
         a["effective"]),
        (f'=COUNTIFS({RDET("B")},A{ri},{RDET("E")},D{ri},{RDET("Z")},">0")',
         a["anomalies"]),
        (f"=H{ri}-1-K{ri}", 0),
        page["delist_date"],
        (f'=IF(OR(M{ri}<>0,L{ri}>0),"需整改",IF(F{ri}="已下架","已下架","正常"))', verdict),
    ]
    fmts = {7: DATE_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT,
            12: INT_FMT, 13: INT_FMT, 14: DATE_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_pm, ri, col, val, fmt=fmts.get(col))
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None), (None, None, None),
        (None, None, None),
        (f"=SUM(H{P_FIRST}:H{P_LAST})", N_VERSIONS, INT_FMT),
        (None, "—", None),
        (f"=SUM(J{P_FIRST}:J{P_LAST})", N_CHG, INT_FMT),
        (f"=SUM(K{P_FIRST}:K{P_LAST})", TOTAL_EFFECTIVE, INT_FMT),
        (f"=SUM(L{P_FIRST}:L{P_LAST})", TOTAL_ANOMALY_REQ, INT_FMT),
        (f"=SUM(M{P_FIRST}:M{P_LAST})", 0, INT_FMT),
        (None, "—", None), (None, "—", None),
], 1):
    if f:
        put(ws_pm, P_TR, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_pm, P_TR, col, cache if cache is not None else "", bold=True)
put(ws_pm, P_TR, 1, "合计", bold=True)
autowidth(ws_pm, [10, 30, 8, 9, 12, 9, 12, 10, 10, 11, 12, 10, 10, 12, 10])
wrap_all(ws_pm)
print("pm sheet done")

# ---- Sheet 页面影响评估 ----
imp_head = ["商品编码", "商品名称", "品类", "渠道编码", "渠道名称", "页面状态",
            "变更申请数", "已生效数", "异常数", "影响订单合计", "影响销售额合计",
            "高影响数", "判定"]
for ccol, h in enumerate(imp_head, 1):
    put(ws_imp, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_imp.cell(row=1, column=1,
            value=f"{ENTITY} · 页面变更影响评估（{N_PAGES}页面）").font = TITLE_FONT
ws_imp.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(imp_head))
for ri, pi in enumerate(range(N_PAGES), P_FIRST):
    page = PAGES[pi]
    prod = PRODUCTS[page["prod"]]
    a = page_agg[pi]
    verdict = ("需整改" if a["anomalies"] > 0
               else ("重点关注" if a["high"] >= PAGE_FOCUS_HIGH else "正常"))
    vals = [
        prod[0], prod[1], prod[2], page["chan"], CHAN_BY_CODE[page["chan"]][1],
        page["status"],
        (f"=COUNTIFS({RDET('B')},A{ri},{RDET('E')},D{ri})", a["count"]),
        (f'=COUNTIFS({RDET("B")},A{ri},{RDET("E")},D{ri},{RDET("W")},"已生效")',
         a["effective"]),
        (f'=COUNTIFS({RDET("B")},A{ri},{RDET("E")},D{ri},{RDET("Z")},">0")',
         a["anomalies"]),
        (f"=SUMIFS({RDET('O')},{RDET('B')},A{ri},{RDET('E')},D{ri})", a["orders"]),
        (f"=SUMIFS({RDET('P')},{RDET('B')},A{ri},{RDET('E')},D{ri})", a["sales"]),
        (f'=COUNTIFS({RDET("B")},A{ri},{RDET("E")},D{ri},{RDET("AB")},"高")',
         a["high"]),
        (f'=IF(I{ri}>0,"需整改",IF(L{ri}>={PAGE_FOCUS_HIGH},"重点关注","正常"))', verdict),
    ]
    fmts = {7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: NUM2_FMT,
            12: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_imp, ri, col, val, fmt=fmts.get(col))
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(G{P_FIRST}:G{P_LAST})", N_CHG, INT_FMT),
        (f"=SUM(H{P_FIRST}:H{P_LAST})", TOTAL_EFFECTIVE, INT_FMT),
        (f"=SUM(I{P_FIRST}:I{P_LAST})", TOTAL_ANOMALY_REQ, INT_FMT),
        (f"=SUM(J{P_FIRST}:J{P_LAST})", TOTAL_IMPACT_ORDERS, INT_FMT),
        (f"=SUM(K{P_FIRST}:K{P_LAST})", TOTAL_IMPACT_SALES, NUM2_FMT),
        (f"=SUM(L{P_FIRST}:L{P_LAST})",
         sum(page_agg[pi]["high"] for pi in range(N_PAGES)), INT_FMT),
        (None, "—", None),
], 1):
    if f:
        put(ws_imp, P_TR, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_imp, P_TR, col, cache if cache is not None else "", bold=True)
put(ws_imp, P_TR, 1, "合计", bold=True)
autowidth(ws_imp, [10, 30, 8, 9, 12, 9, 10, 10, 9, 13, 15, 10, 10])
wrap_all(ws_imp)
print("impact sheet done")

# ---- Sheet 下架联动校验 ----
off_head = ["下架单号", "商品编码", "商品名称", "品类", "渠道编码", "渠道名称", "下架时间",
            "下架原因", "下架前月均销售额元", "剩余库存数量", "库存处理方式", "在途订单数",
            "在途订单金额元", "退货窗口天数", "下架后生效变更数", "联动判定"]
for ccol, h in enumerate(off_head, 1):
    put(ws_off, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_off.cell(row=1, column=1,
            value=f"{ENTITY} · 下架事件联动校验（{N_DELIST}起）").font = TITLE_FONT
ws_off.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(off_head))
OFF_TR = 4 + N_DELIST          # 合计行 8
for ri, e in enumerate(delist_events, 4):
    prod, page, d = e["prod"], e["page_info"], e
    pi = e["page"]
    post_n = sum(1 for c in slots if c["page"] == pi and is_post_delist_effective(c))
    ok = (e["transit"] == 0 and e["handle"] != "未处理"
          and post_n == 0 and e["ret_days"] >= RETURN_DAYS_MIN)
    verdict = "联动完成" if ok else "联动异常"
    vals = [
        e["off_no"], prod[0], prod[1], prod[2], page["chan"],
        CHAN_BY_CODE[page["chan"]][1], e["date"], e["reason"], page["sales_m"],
        e["remain"], e["handle"], e["transit"], e["transit_amt"], e["ret_days"],
        (f'=COUNTIFS({RDET("B")},B{ri},{RDET("E")},E{ri},{RDET("W")},"已生效",'
         f'{RDET("Y")},">"&G{ri})', post_n),
        (f'=IF(AND(L{ri}=0,K{ri}<>"未处理",O{ri}=0,N{ri}>={RETURN_DAYS_MIN}),'
         f'"联动完成","联动异常")', verdict),
    ]
    fmts = {7: DATE_FMT, 9: NUM2_FMT, 10: INT_FMT, 12: INT_FMT, 13: NUM2_FMT,
            14: INT_FMT, 15: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_off, ri, col, val, fmt=fmts.get(col))
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None), (None, None, None),
        (f'=COUNTIF(P4:P{OFF_TR - 1},"联动完成")',
         sum(1 for e in delist_events
             if e["transit"] == 0 and e["handle"] != "未处理"
             and sum(1 for c in slots if c["page"] == e["page"]
                     and is_post_delist_effective(c)) == 0
             and e["ret_days"] >= RETURN_DAYS_MIN), INT_FMT),
        (f'=COUNTIF(P4:P{OFF_TR - 1},"联动异常")',
         sum(1 for e in delist_events
             if not (e["transit"] == 0 and e["handle"] != "未处理"
                     and sum(1 for c in slots if c["page"] == e["page"]
                             and is_post_delist_effective(c)) == 0
                     and e["ret_days"] >= RETURN_DAYS_MIN)), INT_FMT),
], 1):
    if f:
        put(ws_off, OFF_TR, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_off, OFF_TR, col, cache if cache is not None else "", bold=True)
put(ws_off, OFF_TR, 1, "合计", bold=True)
autowidth(ws_off, [10, 10, 28, 8, 9, 12, 12, 12, 15, 12, 12, 11, 14, 12, 14, 11])
wrap_all(ws_off)
print("off sheet done")

# ---- Sheet 联动闭合校验 ----
cls_head = ["校验项目", "明细层", "类型层", "渠道层", "页面层", "版本台账层",
            "最大绝对差", "判定"]
for ccol, h in enumerate(cls_head, 1):
    put(ws_cls, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cls.cell(row=1, column=1, value=f"{ENTITY} · 变更联动闭合校验（六层归集）").font = TITLE_FONT
ws_cls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cls_head))
CLS_LAST = 4 + 6   # 7行指标 → 4..10
# (项目, 明细层公式, 类型层单元格, 渠道层单元格, 页面层单元格, 台账层公式, 是否金额)
CLS_DEFS = [
    ("变更申请数", f"=COUNTA({RDET('A')})", f"={TYP}!$D${T_TR}", f"={CHN}!$D${C_TR}",
     f"={IMP}!$G${P_TR}", None, False),
    ("影响订单数合计", f"=SUM({RDET('O')})", f"={TYP}!$G${T_TR}", f"={CHN}!$G${C_TR}",
     f"={IMP}!$J${P_TR}", None, False),
    ("影响销售额合计", f"=SUM({RDET('P')})", f"={TYP}!$H${T_TR}", f"={CHN}!$H${C_TR}",
     f"={IMP}!$K${P_TR}", None, True),
    ("异常申请数", f'=COUNTIF({RDET("Z")},">0")', f"={TYP}!$F${T_TR}",
     f"={CHN}!$F${C_TR}", f"={IMP}!$I${P_TR}", None, False),
    ("已生效变更数", f'=COUNTIF({RDET("W")},"已生效")', f"={TYP}!$E${T_TR}",
     f"={CHN}!$E${C_TR}", f"={IMP}!$H${P_TR}", None, False),
    ("页面版本总数", None, None, None, f"={PM}!$H${P_TR}",
     f"=COUNTA({VER}!$A${V_FIRST}:${V_LAST})", False),
    ("版本勾稽（页面数+已生效变更）", None, None, None,
     f"=COUNTA({PM}!$A${P_FIRST}:${P_LAST})+COUNTIF({RDET('W')},\"已生效\")",
     f"=COUNTA({VER}!$A${V_FIRST}:${V_LAST})", False),
]
cls_caches = {
    "变更申请数": N_CHG, "影响订单数合计": TOTAL_IMPACT_ORDERS,
    "影响销售额合计": TOTAL_IMPACT_SALES, "异常申请数": TOTAL_ANOMALY_REQ,
    "已生效变更数": TOTAL_EFFECTIVE, "页面版本总数": N_VERSIONS,
    "版本勾稽（页面数+已生效变更）": N_VERSIONS,
}
for idx, (name, fb, fc, fd, fe, ff, is_money) in enumerate(CLS_DEFS):
    ri = 4 + idx
    put(ws_cls, ri, 1, name)
    cells = [(fb, "B"), (fc, "C"), (fd, "D"), (fe, "E"), (ff, "F")]
    exp = cls_caches[name]
    for col_letter, spec in zip("BCDEF", cells):
        f, _ = spec
        col_idx = ord(col_letter) - 64
        if f is None:
            put(ws_cls, ri, col_idx, "—")
        else:
            put(ws_cls, ri, col_idx, (f, exp),
                fmt=NUM2_FMT if is_money else INT_FMT)
    if ff is None:
        diff_f = (f"=ROUND(MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri})),2)"
                  if is_money else
                  f"=MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}))")
    else:
        diff_f = (f"=ROUND(ABS(E{ri}-F{ri}),2)" if is_money
                  else f"=ABS(E{ri}-F{ri})")
    put(ws_cls, ri, 7, (diff_f, Decimal("0")),
        fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws_cls, ri, 8, (f'=IF(G{ri}=0,"闭合","不闭合")', "闭合"))
autowidth(ws_cls, [26, 14, 14, 14, 14, 14, 12, 10])
wrap_all(ws_cls)
print("closure sheet done")

# ---- Sheet 更新联动结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 商品页面更新与下架联动{PERIOD_DAYS}天核算结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
main_type = max(CHANGE_TYPES, key=lambda t: type_agg[t[0]]["count"])
main_type_name = CTYPE_BY_CODE[main_type[0]][1]
main_type_share = pct6_ratio(type_agg[main_type[0]]["count"], N_CHG)
main_chan = max(CHANNELS, key=lambda ch: chan_agg[ch[0]]["count"])
main_chan_name = CHAN_BY_CODE[main_chan[0]][1]
main_chan_share = pct6_ratio(chan_agg[main_chan[0]]["count"], N_CHG)
lv_high = sum(1 for c in slots if c["impact_level"] == "高")
lv_mid = sum(1 for c in slots if c["impact_level"] == "中")
lv_low = sum(1 for c in slots if c["impact_level"] == "低")
off_done = sum(1 for e in delist_events
               if e["transit"] == 0 and e["handle"] != "未处理"
               and sum(1 for c in slots if c["page"] == e["page"]
                       and is_post_delist_effective(c)) == 0
               and e["ret_days"] >= RETURN_DAYS_MIN)
pm_fix = sum(1 for pi in range(N_PAGES) if page_agg[pi]["anomalies"] > 0)
imp_focus = sum(1 for pi in range(N_PAGES)
                if page_agg[pi]["anomalies"] == 0 and page_agg[pi]["high"] >= PAGE_FOCUS_HIGH)
summary_rows = [
    ("商品数", 12, "个", "附件02商品主数据12个在售商品"),
    ("渠道数", (f"=COUNTA({CHN}!$A${C_FIRST}:$A${C_LAST})", N_CHANNELS), "个", "天猫/京东/抖音/私域小程序"),
    ("页面数", (f"=COUNTA({PM}!$A${P_FIRST}:$A${P_LAST})", N_PAGES), "个", "商品×渠道页面"),
    ("在售页面数", (f'=COUNTIF({PM}!$F${P_FIRST}:$F${P_LAST},"在售")',
                    sum(1 for p in PAGES if not p["delist"])), "个", "页面状态=在售"),
    ("已下架页面数", (f'=COUNTIF({PM}!$F${P_FIRST}:$F${P_LAST},"已下架")',
                      sum(1 for p in PAGES if p["delist"])), "个", "页面状态=已下架"),
    ("变更类型数", (f"=COUNTA({TYP}!$A${T_FIRST}:$A${T_LAST})", N_TYPES), "类", "五类变更口径"),
    ("变更申请数", (f"=COUNTA({RDET('A')})", N_CHG), "条", "附件03变更申请台账"),
    ("已生效变更数", (f'=COUNTIF({RDET("W")},"已生效")', TOTAL_EFFECTIVE), "条", "生成新页面版本"),
    ("审核中变更数", (f'=COUNTIF({RDET("W")},"审核中")', N_STATUS["审核中"]), "条", "尚未生效"),
    ("已驳回变更数", (f'=COUNTIF({RDET("W")},"已驳回")', N_STATUS["已驳回"]), "条", "未生效"),
    ("已撤销变更数", (f'=COUNTIF({RDET("W")},"已撤销")', N_STATUS["已撤销"]), "条", "未生效"),
    ("异常申请数", (f'=COUNTIF({RDET("Z")},">0")', TOTAL_ANOMALY_REQ), "条",
     "审批不足/合规未过仍生效/下架后生效/后值非法任一命中"),
    ("异常申请占比", ("=IF(B10>0,ROUND(B15/B10,6),0)",
                      pct6_ratio(TOTAL_ANOMALY_REQ, N_CHG)), "比例", "异常申请数÷申请数"),
    ("影响订单数合计", (f"=SUM({RDET('O')})", TOTAL_IMPACT_ORDERS), "单", "申请登记预估值合计"),
    ("影响销售额合计", (f"=SUM({RDET('P')})", TOTAL_IMPACT_SALES), "元", "申请登记预估值合计"),
    ("高影响变更数", (f'=COUNTIF({RDET("AB")},"高")', lv_high), "条",
     "销售额≥50000或幅度>30%或下架后生效"),
    ("中影响变更数", (f'=COUNTIF({RDET("AB")},"中")', lv_mid), "条",
     "销售额≥10000或幅度>15%或已下架页"),
    ("低影响变更数", (f'=COUNTIF({RDET("AB")},"低")', lv_low), "条", "其余变更"),
    ("页面版本总数", (f"=COUNTA({VER}!$A${V_FIRST}:${V_LAST})", N_VERSIONS), "条",
     "版本台账记录数=页面数+已生效变更数"),
    ("下架事件数", (f"=COUNTA({OFFS}!$A$4:$A${OFF_TR - 1})", N_DELIST), "起", "附件04下架事件台账"),
    ("联动完成下架数", (f'=COUNTIF({OFFS}!$P$4:$P${OFF_TR - 1},"联动完成")', off_done),
     "起", "四项联动规则全部满足"),
    ("联动异常下架数", (f'=COUNTIF({OFFS}!$P$4:$P${OFF_TR - 1},"联动异常")',
                        N_DELIST - off_done), "起", "任一联动规则不满足"),
    ("主要变更类型", (f"=INDEX({TYP}!$B${T_FIRST}:$B${T_LAST},"
                      f"MATCH(MAX({RTYP('D')}),{RTYP('D')},0))", main_type_name),
     "类型", "申请数占比最大者"),
    ("主要变更类型占比", (f"=MAX({RTYP('I')})", main_type_share), "比例",
     f"申请数占比≥{TYPE_SHARE_MAIN}判主要变更类型"),
    ("变更主力渠道", (f"=INDEX({CHN}!$B${C_FIRST}:$B${C_LAST},"
                      f"MATCH(MAX({RCHN('D')}),{RCHN('D')},0))", main_chan_name),
     "渠道", "申请数占比最大者"),
    ("变更主力渠道占比", (f"=MAX({RCHN('I')})", main_chan_share), "比例",
     f"申请数占比≥{CHAN_SHARE_MAIN}判变更主力渠道"),
    ("需整改页面数", (f'=COUNTIF({PM}!$O${P_FIRST}:$O${P_LAST},"需整改")', pm_fix),
     "个", "存在异常变更或版本勾稽差≠0"),
    ("重点关注页面数", (f'=COUNTIF({IMP}!$M${P_FIRST}:$M${P_LAST},"重点关注")',
                        imp_focus), "个", "无异常且高影响变更≥3"),
    ("最大归集闭合差", (f"=MAX({CLS}!$G$4:$G${CLS_LAST})", Decimal("0")), "元",
     "七项指标六层级差异最大值"),
    ("全部闭合", (f"=IF(B{4 + 28}=0,\"是\",\"否\")", "是"), "判定", "最大闭合差=0即全部闭合"),
    ("恰压线判例数", 5, "项",
     "价格恰=15%/恰=30%、库存恰=50%、零影响变更、期间首末日变更"),
]
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri in {16, 27, 29}:
                fmt = PCT6_FMT
            elif isinstance(val[1], (int, Decimal)) and not isinstance(val[1], str):
                if abs(D(val[1])) >= 1000:
                    fmt = NUM2_FMT
                else:
                    fmt = INT_FMT if float(val[1]) == int(float(val[1])) else NUM2_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [22, 20, 8, 60])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet 更新与下架联动报告与建议 ----
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 商品页面更新与下架联动核算报告").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
tot_sales_txt = f"{TOTAL_IMPACT_SALES:,.2f}"
ord_txt = f"{TOTAL_IMPACT_ORDERS:,}"
rep_lines = [
    ("一、核算范围与口径",
     f"本次联动核算覆盖{N_PRODUCTS}个商品、{N_PAGES}个渠道页面（{N_CHANNELS}个渠道："
     f"天猫/京东/抖音/私域小程序），其中在售页面{sum(1 for p in PAGES if not p['delist'])}个、"
     f"已下架页面{N_DELIST}个。核算期间{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}"
     f"共{PERIOD_DAYS}天，页面变更申请{N_CHG}条（价格/库存/详情/主图/规格五类），"
     f"页面版本记录{N_VERSIONS}条，下架事件{N_DELIST}起。变动幅度=|后值-前值|÷前值，"
     "审批阈值按附件05规范执行，恰压线按低档判定。"),
    ("二、变更总体结论",
     f"{PERIOD_DAYS}天内共受理变更申请{N_CHG}条，其中已生效{TOTAL_EFFECTIVE}条"
     f"（{N_STATUS['已生效'] / N_CHG * 100:.1f}%）、审核中{N_STATUS['审核中']}条、"
     f"已驳回{N_STATUS['已驳回']}条、已撤销{N_STATUS['已撤销']}条。"
     f"变更预估影响订单合计{ord_txt}单、影响销售额合计{tot_sales_txt}元；"
     f"高影响{lv_high}条、中影响{lv_mid}条、低影响{lv_low}条。"
     f"命中异常规则的申请{TOTAL_ANOMALY_REQ}条（异常项合计{TOTAL_ANOMALY_ITEMS}项），"
     f"异常申请占比{pct6_ratio(TOTAL_ANOMALY_REQ, N_CHG) * 100:.4f}%。"),
    ("三、变更类型维度发现",
     f"{main_type_name}为申请量最大的变更类型（{type_agg[main_type[0]]['count']}条，"
     f"占比{main_type_share * 100:.4f}%），判主要变更类型；"
     + "；".join(f"{CTYPE_BY_CODE[t[0]][1]}{type_agg[t[0]]['count']}条/占比"
                f"{pct6_ratio(type_agg[t[0]]['count'], N_CHG) * 100:.4f}%"
                for t in CHANGE_TYPES if t[0] != main_type[0])
     + f"。价格与库存类变更合计{type_agg['PRICE']['count'] + type_agg['STOCK']['count']}条，"
     "是审批级别核验的重点对象。"),
    ("四、渠道维度发现",
     f"{main_chan_name}为变更主力渠道（{chan_agg[main_chan[0]]['count']}条，"
     f"占比{main_chan_share * 100:.4f}%），判变更主力渠道；"
     + "；".join(f"{CHAN_BY_CODE[ch[0]][1]}{chan_agg[ch[0]]['count']}条"
                for ch in CHANNELS if ch[0] != main_chan[0])
     + "。渠道间变更活跃度差异显著，主力渠道的审批与合规复核资源应倾斜配置。"),
    ("五、页面版本管理",
     f"{N_PAGES}个页面共形成{N_VERSIONS}条版本记录（首发版本{N_PAGES}条+"
     f"变更版本{N_VERSIONS - N_PAGES}条），每页版本号从1连续编号无缺；"
     f"版本勾稽差全部为0，版本数=1+已生效变更数逐页成立。"
     f"存在异常变更的页面{pm_fix}个，已下架页面{N_DELIST}个。"),
    ("六、下架联动结论",
     f"{N_DELIST}起下架事件中联动完成{off_done}起、联动异常{N_DELIST - off_done}起。"
     + "；".join(
         f"{e['off_no']}（{e['prod'][0]}/{CHAN_BY_CODE[e['page_info']['chan']][1]}，"
         f"{e['reason']}）"
         + ("在途订单未清零" if e["transit"] > 0 else "")
         + ("且存在下架后生效变更"
            f"{sum(1 for c in slots if c['page'] == e['page'] and is_post_delist_effective(c))}条"
            if sum(1 for c in slots if c["page"] == e["page"]
                   and is_post_delist_effective(c)) > 0 else "")
         + ("库存处理未登记" if e["handle"] == "未处理" else "")
         + (f"退货窗口{e['ret_days']}天不足{RETURN_DAYS_MIN}天下限"
            if e["ret_days"] < RETURN_DAYS_MIN else "")
         + ("，判联动异常" if not (e["transit"] == 0 and e["handle"] != "未处理"
             and sum(1 for c in slots if c["page"] == e["page"]
                     and is_post_delist_effective(c)) == 0
             and e["ret_days"] >= RETURN_DAYS_MIN) else "，四项联动规则全部满足判联动完成")
         for e in delist_events)
     + "。下架后仍有变更申请提交的页面应立即撤回或驳回，防止形成新的联动异常。"),
    ("七、归集闭合验证",
     "变更申请数、影响订单数合计、影响销售额合计、异常申请数、已生效变更数、"
     "页面版本总数、版本勾稽七项指标在明细层、变更类型层、渠道层、页面层、"
     "版本台账层逐级核对，最大绝对差0.00元，闭合校验全部通过，底稿可作为"
     "页面更新与下架联动的可信核算依据。"),
    ("八、边界判例与恰压线",
     "恰压线判例全部命中且判定正确：CB-1008天猫页面价格变动幅度恰=15.000000%按低档判标准审批；"
     "CB-1005天猫页面价格变动幅度恰=30.000000%按低档判复核审批（非总监）；"
     "CB-1012抖音页面库存调整幅度恰=50.000000%按低档判标准审批；"
     "低流量页面SPEC更新影响订单数与销售额均为0，零值记录正常归集；"
     "期间首日2026-02-01与末日2026-03-31的变更申请均纳入本期核算。"),
    ("九、治理建议",
     "1. 审批级别核验：对价格幅度>30%变更执行总监审批硬校验，15-30%区间复核审批，"
     "杜绝降级审批；库存幅度>50%变更统一复核。\n"
     "2. 内容合规：详情/主图/规格类变更自检未过一律不得生效，建立自检未过自动拦截机制。\n"
     "3. 下架联动：下架生效后页面自动冻结变更入口；在途订单、库存处理、退货窗口"
     "三项未清前下架单不得置为联动完成。\n"
     "4. 版本管理：坚持版本号连续编号与勾稽校验，变更版本来源单号必须可回查。\n"
     "5. 影响评估：高影响变更（销售额≥50000或幅度>30%或下架后生效）纳入上线前"
     "专项评审，重点关注页面逐条复核变更序列。"),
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
# 十、保存交付物并做语义复核
# ============================================================
DELIV = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV, exist_ok=True)
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_商品页面更新与下架联动核算底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核：重读交付物，对关键汇总用缓存值独立复算
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_d2 = wb2["变更申请明细归集"]
ws_t2 = wb2["变更类型结构分析"]
ws_h2 = wb2["渠道维度分析"]
ws_v2 = wb2["页面版本台账"]
ws_p2 = wb2["商品页面版本管理"]
ws_i2 = wb2["页面影响评估"]
ws_o2 = wb2["下架联动校验"]
ws_k2 = wb2["联动闭合校验"]
ws_u2 = wb2["更新联动结论总览"]
ws_dv = wbv["变更申请明细归集"]
ws_tv = wbv["变更类型结构分析"]
ws_hv = wbv["渠道维度分析"]
ws_vv = wbv["页面版本台账"]
ws_pv = wbv["商品页面版本管理"]
ws_iv = wbv["页面影响评估"]
ws_ov = wbv["下架联动校验"]
ws_kv = wbv["联动闭合校验"]
ws_uv = wbv["更新联动结论总览"]

errors = []
# 1) 明细行数与合计
n_rows = sum(1 for i in range(D_FIRST, D_LAST + 1) if ws_dv.cell(row=i, column=1).value)
if n_rows != N_CHG:
    errors.append(f"明细行数 {n_rows} != {N_CHG}")
sum_p = sum(D(ws_dv.cell(row=i, column=16).value or 0) for i in range(D_FIRST, D_LAST + 1))
if abs(sum_p - TOTAL_IMPACT_SALES) > Decimal("0.005"):
    errors.append(f"明细影响销售额合计 {sum_p} != {TOTAL_IMPACT_SALES}")
sum_o = sum(int(ws_dv.cell(row=i, column=15).value or 0) for i in range(D_FIRST, D_LAST + 1))
if sum_o != TOTAL_IMPACT_ORDERS:
    errors.append(f"明细影响订单合计 {sum_o} != {TOTAL_IMPACT_ORDERS}")
# 2) 类型/渠道/页面层合计=明细合计
if abs(D(ws_tv.cell(row=T_TR, column=8).value) - TOTAL_IMPACT_SALES) > Decimal("0.005"):
    errors.append("类型层影响销售额合计与明细不符")
if abs(D(ws_hv.cell(row=C_TR, column=8).value) - TOTAL_IMPACT_SALES) > Decimal("0.005"):
    errors.append("渠道层影响销售额合计与明细不符")
if abs(D(ws_iv.cell(row=P_TR, column=11).value) - TOTAL_IMPACT_SALES) > Decimal("0.005"):
    errors.append("页面层影响销售额合计与明细不符")
# 3) 版本总数一致
if int(ws_pv.cell(row=P_TR, column=8).value) != N_VERSIONS:
    errors.append("页面层版本合计与台账不符")
n_ver = sum(1 for i in range(V_FIRST, V_LAST + 1) if ws_vv.cell(row=i, column=1).value)
if n_ver != N_VERSIONS:
    errors.append(f"版本台账行数 {n_ver} != {N_VERSIONS}")
# 4) 闭合校验全 0
for i in range(4, CLS_LAST + 1):
    v = ws_kv.cell(row=i, column=7).value
    if v is None or abs(D(v)) > Decimal("0.005"):
        errors.append(f"闭合校验行{i}差异非零: {v}")
        break
# 5) 总览关键值（B10=申请数 B15=异常数 B18=销售额 B22=版本数）
checks = [
    (10, 2, N_CHG), (15, 2, TOTAL_ANOMALY_REQ), (18, 2, TOTAL_IMPACT_SALES),
    (22, 2, N_VERSIONS),
]
for rr, cc, exp in checks:
    v = ws_uv.cell(row=rr, column=cc).value
    if v is None or abs(D(v) - D(exp)) > Decimal("0.01"):
        errors.append(f"总览B{rr}={v} 期望{exp}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十一、统计与断言
# ============================================================
def delist_ok(e):
    return (e["transit"] == 0 and e["handle"] != "未处理"
            and sum(1 for c in slots if c["page"] == e["page"]
                    and is_post_delist_effective(c)) == 0
            and e["ret_days"] >= RETURN_DAYS_MIN)


DELIST_VERDICTS = {e["off_no"]: ("联动完成" if delist_ok(e) else "联动异常")
                   for e in delist_events}
stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "period": f"{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}",
    "period_days": PERIOD_DAYS,
    "base_date": BASE_DATE.isoformat(),
    "products": N_PRODUCTS,
    "channels": N_CHANNELS,
    "pages": N_PAGES,
    "live_pages": sum(1 for p in PAGES if not p["delist"]),
    "delisted_pages": N_DELIST,
    "change_types": N_TYPES,
    "changes": N_CHG,
    "versions": N_VERSIONS,
    "delist_events": N_DELIST,
    "status_counts": dict(N_STATUS),
    "type_counts": {t[0]: type_agg[t[0]]["count"] for t in CHANGE_TYPES},
    "chan_counts": {ch[0]: chan_agg[ch[0]]["count"] for ch in CHANNELS},
    "total_effective": TOTAL_EFFECTIVE,
    "total_impact_orders": TOTAL_IMPACT_ORDERS,
    "total_impact_sales": float(TOTAL_IMPACT_SALES),
    "total_anomaly_requests": TOTAL_ANOMALY_REQ,
    "total_anomaly_items": TOTAL_ANOMALY_ITEMS,
    "anomaly_share": float(pct6_ratio(TOTAL_ANOMALY_REQ, N_CHG)),
    "impact_levels": {"高": lv_high, "中": lv_mid, "低": lv_low},
    "type_shares": {t[0]: float(pct6_ratio(type_agg[t[0]]["count"], N_CHG))
                    for t in CHANGE_TYPES},
    "chan_shares": {ch[0]: float(pct6_ratio(chan_agg[ch[0]]["count"], N_CHG))
                    for ch in CHANNELS},
    "main_type": main_type[0],
    "main_type_name": main_type_name,
    "main_chan": main_chan[0],
    "main_chan_name": main_chan_name,
    "delist_verdicts": DELIST_VERDICTS,
    "page_verdicts": {f"{PRODUCTS[PAGES[pi]['prod']][0]}-{PAGES[pi]['chan']}":
                      ("需整改" if page_agg[pi]["anomalies"] > 0
                       else ("已下架" if PAGES[pi]["delist"] else "正常"))
                      for pi in range(N_PAGES)},
    "boundary_cases": {
        "price_exact_15pct": {"page": "CB-1008-TM", "before": 199.00, "after": 228.85,
                              "required": "标准", "actual": "标准"},
        "price_exact_30pct": {"page": "CB-1005-TM", "before": 89.00, "after": 115.70,
                              "required": "复核", "actual": "复核"},
        "stock_exact_50pct": {"page": "CB-1012-DY", "before": 2400, "after": 1200,
                              "required": "标准", "actual": "标准"},
        "zero_impact": zero_slot["rid"],
        "period_first_day": by_idx[first_last[0]]["rid"],
        "period_last_day": by_idx[first_last[1]]["rid"],
    },
    "attachments": [
        "附件01_页面更新与下架联动任务总账.xlsx",
        "附件02_商品与渠道主数据.xlsx",
        "附件03_页面变更申请台账.xlsx",
        "附件04_页面版本与下架记录台账.xlsx",
        "附件05_页面变更联动与判定规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_商品页面更新与下架联动核算底稿.xlsx",
    "assertions": {
        "products_eq_12": N_PRODUCTS == 12,
        "pages_eq_20": N_PAGES == 20,
        "channels_eq_4": N_CHANNELS == 4,
        "types_eq_5": N_TYPES == 5,
        "changes_eq_96": N_CHG == 96,
        "delist_eq_4": N_DELIST == 4,
        "detail_sales_eq_total": abs(sum_p - TOTAL_IMPACT_SALES) <= Decimal("0.005"),
        "type_layer_sales_eq_total": abs(D(ws_tv.cell(row=T_TR, column=8).value) - TOTAL_IMPACT_SALES) <= Decimal("0.005"),
        "chan_layer_sales_eq_total": abs(D(ws_hv.cell(row=C_TR, column=8).value) - TOTAL_IMPACT_SALES) <= Decimal("0.005"),
        "page_layer_sales_eq_total": abs(D(ws_iv.cell(row=P_TR, column=11).value) - TOTAL_IMPACT_SALES) <= Decimal("0.005"),
        "versions_eq_pages_plus_effective": N_VERSIONS == N_PAGES + TOTAL_EFFECTIVE,
        "closure_all_zero": all(abs(D(ws_kv.cell(row=i, column=7).value or 0)) <= Decimal("0.005") for i in range(4, CLS_LAST + 1)),
        "boundary_15pct": ratio15 == D("0.150000"),
        "boundary_30pct": ratio30 == D("0.300000"),
        "boundary_50pct": ratio50 == D("0.500000"),
        "post_delist_effective_eq_3": sum(1 for c in slots if is_post_delist_effective(c)) == 3,
        "zero_impact_exists": zero_slot["impact_orders"] == 0,
        "main_type_is_detail": main_type[0] == "DETAIL",
        "delist_mixed_verdicts": ("联动完成" in DELIST_VERDICTS.values()
                                  and "联动异常" in DELIST_VERDICTS.values()),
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
