#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037511326699318 商品组合规划工作流 > 监控商品组合健康度（P2，meta_hit=false）
场景：棉朵BloomBaby 双12 抖音直播货盘组合健康专项监控，
      2026-12-01~2026-12-12 共12天，抖音直播间/短视频/商城3个阵地、32个活动SKU按日监控，
      覆盖货盘角色覆盖、流量承接效率、佣金后毛利、库存安全、价格冲突与阵地间互补性，
      输出每日货盘健康评分、下播后调整清单与次日排品建议。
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

TID = "7709037511326699318"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD_START = date(2026, 12, 1)
PERIOD_END = date(2026, 12, 12)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1   # 12
DAYS = [PERIOD_START + timedelta(days=i) for i in range(PERIOD_DAYS)]
DAY_SET = set(DAYS)

# 阵地定义：code, 名称, 组合短名（SKU日覆盖表用）
POSITIONS = [
    ("LIVE", "抖音直播间", "直播间"),
    ("VIDEO", "抖音短视频", "短视频"),
    ("MALL", "抖音商城", "商城"),
]
POS_BY_CODE = {p[0]: p for p in POSITIONS}
POS_CODES = [p[0] for p in POSITIONS]

# SKU 角色：code, 名称（顺序即展示顺序）
ROLES = [
    ("TRAFFIC", "引流款"),
    ("MAIN", "主推款"),
    ("PROFIT", "利润款"),
    ("IMAGE", "形象款"),
    ("CLEAR", "清仓款"),
]
ROLE_BY_CODE = {r[0]: r for r in ROLES}
ROLE_CODES = [r[0] for r in ROLES]
N_ROLES = len(ROLE_CODES)   # 5

# 品类：code, 名称
CATS = [
    ("NA", "婴幼儿奶粉"),
    ("DK", "纸尿裤"),
    ("WS", "湿巾"),
    ("XH", "婴童洗护"),
    ("FB", "婴幼儿辅食"),
    ("YQ", "喂养器具"),
    ("JC", "寝居用品"),
    ("YF", "孕产用品"),
]
CAT_BY_CODE = {c[0]: c for c in CATS}

# ============================================================
# 一、样式、公式缓存与通用写表工具（沿用既有答案包同一实现）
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


def q1(x):
    return Decimal(x).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)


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
# 二、Excel 语义复刻辅助：ROUND/SUM/COUNTIFS 结果按 IEEE754 double
#    计算后 ROUND_HALF_UP，与 Excel 缓存值保持一致
# ============================================================
def xl_round(x, ndigits):
    """模拟 Excel ROUND(x, ndigits)：对 double 精确值做四舍五入（远离零）。"""
    q = Decimal(1).scaleb(-ndigits)
    return float(Decimal.from_float(float(x)).quantize(q, rounding=ROUND_HALF_UP))


def xl_round_div(a, b, ndigits):
    """模拟 Excel ROUND(a/b, ndigits)，a/b 先按 double 求值。"""
    return xl_round(float(a) / float(b), ndigits)


def xl_round_prod(a, b, ndigits):
    """模拟 Excel ROUND(a*b, ndigits)，a*b 先按 double 求值。"""
    return xl_round(float(a) * float(b), ndigits)


def boundary_free_product(a, b, ndigits):
    """检查 Decimal 精确积 a*b 在 ndigits 位 ROUND 下是否落在 .5 边界。
    返回 (ok, decimal_value)。若精确积恰为 x.xx..5（有限小数边界），
    Excel 二进制结果可能与 Decimal HALF_UP 分歧，须微调输入。"""
    p = D(a) * D(b)
    q = Decimal(1).scaleb(-ndigits)
    pq = p.quantize(q, rounding=ROUND_HALF_UP)
    # 边界判定：p 恰好等于 q 粒度下半个最小单位（即第 ndigits+1 位起全为5且之后为0）
    step = q / 2
    frac = p - (p // q) * q
    on_boundary = (frac == step)
    return (not on_boundary), pq

# ============================================================
# 三、SKU 档案、活跃窗口与阵地组合（32 SKU × 5 角色）
# 字段: code, 名称, 品类, 角色, 标准售价, 成本价率, 券后毛利率基准,
#       目标日均销量, 安全库存天数, 期初库存(占位后由消耗路径回填),
#       活跃起日序号, 活跃止日序号, 阵地组合 tuple
# ============================================================
# 角色窗口：引流/主推/利润全期；形象 12-04 起；清仓 12-08 止
W_FULL = (0, 11)
W_IMAGE = (3, 11)     # 12-04 ~ 12-12
W_CLEAR = (0, 7)      # 12-01 ~ 12-08
FP_LV = ("LIVE", "VIDEO")     # 引流：直播+短视频承接
FP_LM = ("LIVE", "MALL")      # 主推/利润/清仓：直播+商城
FP_V = ("VIDEO",)             # 形象：短视频阵地


def _sku(code, name, cat, role, price, cost_rate, margin, daily, safe, wstart, wend, fp):
    return dict(code=code, name=name, cat=cat, role=role, price=D(price),
                cost_rate=D(cost_rate), margin=D(margin), daily=daily, safe=safe,
                wstart=wstart, wend=wend, fp=fp)


SKUS = [
    # ---- 引流款 6（直播+短视频，全期）----
    _sku("SKU-1001", "棉朵有机婴儿奶粉试用装800g", "NA", "TRAFFIC", "129.00", "0.62", "0.38", 46, 4, *W_FULL, FP_LV),
    _sku("SKU-1002", "棉朵纯水柔湿巾80抽", "WS", "TRAFFIC", "39.00", "0.55", "0.45", 120, 4, *W_FULL, FP_LV),
    _sku("SKU-1003", "棉朵婴儿手口湿巾3包", "WS", "TRAFFIC", "29.00", "0.52", "0.48", 150, 4, *W_FULL, FP_LV),
    _sku("SKU-1004", "棉朵婴儿洗手液300ml", "XH", "TRAFFIC", "49.00", "0.58", "0.42", 62, 5, *W_FULL, FP_LV),
    _sku("SKU-1005", "棉朵高铁婴儿米粉225g", "FB", "TRAFFIC", "45.00", "0.60", "0.40", 56, 5, *W_FULL, FP_LV),
    _sku("SKU-1006", "棉朵硅胶软勺3支装", "YQ", "TRAFFIC", "29.00", "0.50", "0.50", 82, 4, *W_FULL, FP_LV),
    # ---- 主推款 10（直播+商城，全期）----
    _sku("SKU-1011", "棉朵有机婴儿奶粉3段900g", "NA", "MAIN", "268.00", "0.64", "0.36", 30, 5, *W_FULL, FP_LM),
    _sku("SKU-1012", "棉朵幼儿奶粉4段800g", "NA", "MAIN", "238.00", "0.62", "0.38", 28, 5, *W_FULL, FP_LM),
    _sku("SKU-1013", "棉朵云感纸尿裤L码76片", "DK", "MAIN", "139.00", "0.66", "0.34", 56, 5, *W_FULL, FP_LM),
    _sku("SKU-1014", "棉朵夜用纸尿裤XL码62片", "DK", "MAIN", "159.00", "0.67", "0.33", 48, 5, *W_FULL, FP_LM),
    _sku("SKU-1015", "棉朵大包装湿巾200抽", "WS", "MAIN", "59.00", "0.60", "0.40", 72, 5, *W_FULL, FP_LM),
    _sku("SKU-1016", "棉朵婴儿洗发沐浴二合一500ml", "XH", "MAIN", "89.00", "0.64", "0.36", 40, 5, *W_FULL, FP_LM),
    _sku("SKU-1017", "棉朵混合谷物婴儿辅食350g", "FB", "MAIN", "69.00", "0.62", "0.38", 46, 5, *W_FULL, FP_LM),
    _sku("SKU-1018", "棉朵果泥吸吸袋12袋", "FB", "MAIN", "79.00", "0.60", "0.40", 42, 5, *W_FULL, FP_LM),
    _sku("SKU-1019", "棉朵防胀气奶瓶240ml", "YQ", "MAIN", "99.00", "0.65", "0.35", 36, 5, *W_FULL, FP_LM),
    _sku("SKU-1020", "棉朵孕产妇护臀霜50g", "YF", "MAIN", "89.00", "0.58", "0.42", 30, 5, *W_FULL, FP_LM),
    # ---- 利润款 8（直播+商城，全期，高毛利）----
    _sku("SKU-1021", "棉朵有机婴儿奶粉2段800g", "NA", "PROFIT", "288.00", "0.58", "0.42", 22, 6, *W_FULL, FP_LM),
    _sku("SKU-1022", "棉朵奢护纸尿裤XXL码48片", "DK", "PROFIT", "189.00", "0.60", "0.40", 40, 6, *W_FULL, FP_LM),
    _sku("SKU-1023", "棉朵裸睡裤型纸尿裤L码88片", "DK", "PROFIT", "199.00", "0.59", "0.41", 38, 6, *W_FULL, FP_LM),
    _sku("SKU-1024", "棉朵婴童防晒霜50ml", "XH", "PROFIT", "119.00", "0.55", "0.45", 25, 6, *W_FULL, FP_LM),
    _sku("SKU-1025", "棉朵婴儿润肤乳200ml", "XH", "PROFIT", "99.00", "0.56", "0.44", 33, 6, *W_FULL, FP_LM),
    _sku("SKU-1026", "棉朵有机藜麦米粉300g", "FB", "PROFIT", "99.00", "0.57", "0.43", 28, 6, *W_FULL, FP_LM),
    _sku("SKU-1027", "棉朵恒温调奶器", "YQ", "PROFIT", "159.00", "0.62", "0.38", 20, 6, *W_FULL, FP_LM),
    _sku("SKU-1028", "棉朵婴儿纱布睡袋", "JC", "PROFIT", "139.00", "0.54", "0.46", 18, 7, *W_FULL, FP_LM),
    # ---- 形象款 4（短视频阵地，12-04 起）----
    _sku("SKU-1031", "棉朵有机A2奶粉旗舰版900g", "NA", "IMAGE", "358.00", "0.52", "0.48", 8, 8, *W_IMAGE, FP_V),
    _sku("SKU-1032", "棉朵母婴联名纸尿裤礼包", "DK", "IMAGE", "259.00", "0.56", "0.44", 10, 8, *W_IMAGE, FP_V),
    _sku("SKU-1033", "棉朵纯棉婴儿连体衣3件套", "JC", "IMAGE", "189.00", "0.55", "0.45", 12, 8, *W_IMAGE, FP_V),
    _sku("SKU-1034", "棉朵孕妈礼盒装", "YF", "IMAGE", "159.00", "0.54", "0.46", 15, 8, *W_IMAGE, FP_V),
    # ---- 清仓款 4（直播+商城，12-08 止，深折价）----
    _sku("SKU-1041", "棉朵经典款纸尿裤M码58片(清仓)", "DK", "CLEAR", "99.00", "0.62", "0.38", 90, 3, *W_CLEAR, FP_LM),
    _sku("SKU-1042", "棉朵早期款湿巾80抽(清仓)", "WS", "CLEAR", "29.00", "0.65", "0.35", 130, 3, *W_CLEAR, FP_LM),
    _sku("SKU-1043", "棉朵经典洗护套装(清仓)", "XH", "CLEAR", "69.00", "0.66", "0.34", 70, 3, *W_CLEAR, FP_LM),
    _sku("SKU-1044", "棉朵纯棉小被子(清仓)", "JC", "CLEAR", "89.00", "0.60", "0.40", 45, 4, *W_CLEAR, FP_LM),
]
SKU_BY_CODE = {s["code"]: s for s in SKUS}
SKU_CODES = [s["code"] for s in SKUS]
assert len(SKUS) == 32
ROLE_CNT = Counter(s["role"] for s in SKUS)
assert ROLE_CNT == {"TRAFFIC": 6, "MAIN": 10, "PROFIT": 8, "IMAGE": 4, "CLEAR": 4}, ROLE_CNT
CAT_CNT = Counter(s["cat"] for s in SKUS)
assert sum(CAT_CNT.values()) == 32

# SKU 衍生字段：成本价、供货底价、活跃日序号列表
for s in SKUS:
    s["cost"] = q2(s["price"] * s["cost_rate"])
    s["floor"] = q2(s["cost"] * D("1.05"))
    s["active_days"] = list(range(s["wstart"], s["wend"] + 1))
    s["combo"] = "+".join(POS_BY_CODE[p][2] for p in s["fp"])

# ============================================================
# 四、SKU×日 覆盖与消耗/库存路径生成
# ============================================================
def sku_day_list():
    """全部活跃 SKU×日 对（按日、SKU 排序）。"""
    out = []
    for si, s in enumerate(SKUS):
        for di in s["active_days"]:
            out.append((di, si))
    out.sort(key=lambda t: (t[0], t[1]))
    return out


SKU_DAYS = sku_day_list()
N_SKU_DAYS = len(SKU_DAYS)
# 期望：days0-2 无形象(28) days3-7 全量(32) days8-11 无清仓(28) => 84+160+112=356
assert N_SKU_DAYS == 356, N_SKU_DAYS

# 每 SKU×日 需求件数（清仓放大；形象可为 0 的新品冷启动日）
def gen_demand(si, di, rng):
    s = SKUS[si]
    base = s["daily"]
    if s["role"] == "CLEAR":
        base = int(base * 1.7)
    if s["role"] == "IMAGE" and di <= 4:
        # 形象款前两天冷启动，允许 0~低动销
        return rng.randint(0, max(1, base // 3))
    jitter = rng.uniform(0.72, 1.38)
    return max(0, int(round(base * jitter)))


def gen_sku_day_demands():
    """返回 {(di,si): demand}；先粗生成，后做恰压线工程。"""
    demands = {}
    for di, si in SKU_DAYS:
        rng = random.Random(7709037 + di * 1000 + si * 37)
        demands[(di, si)] = gen_demand(si, di, rng)
    return demands


DEMAND = gen_sku_day_demands()

# ---- 恰压线判例：选 SKU-1022(利润, safe=6)，令某日在其后段某日
#      期末库存恰 = 目标日均×安全天数（覆盖天数恰=6.0 判正常）----
EXACT_SKU = "SKU-1022"
EXACT_DI = 9   # 第10天（0基序号9 = 12-10）
EXACT_SI = SKU_CODES.index(EXACT_SKU)
_s = SKU_BY_CODE[EXACT_SKU]
cum = 0
cum_map = {}
for di in _s["active_days"]:
    cum += DEMAND[(di, EXACT_SI)]
    cum_map[di] = cum
total_demand = cum
# 期望该 SKU 期末路径：opening_d = prev closing；closing_d = opening_d - demand_d
# 要求 closing_{EXACT_DI} = daily*safe；反推 opening_{EXACT_DI}
# opening_{EXACT_DI} = closing_{EXACT_DI-1}，先用常规 opening 试算不行，
# 直接把期初库存设为 cum_{EXACT_DI} + daily*safe - (cum_total - cum_{EXACT_DI})? 不，
# opening 是期初一次性值，closing_d = opening - cum_d（d 为活跃日累计）。
# 要 closing_{EXACT_DI} = daily*safe => opening = cum_{EXACT_DI} + daily*safe。
need_open = cum_map[EXACT_DI] + _s["daily"] * _s["safe"]
assert need_open - total_demand >= 0, "恰压线工程后期末库存为负"
# 校验 opening 合理区间（15~30 倍日均）
assert 15 * _s["daily"] <= need_open <= 32 * _s["daily"], need_open
EXACT_OPENING = int(need_open)
# 记录判例元数据
EXACT_CASE = dict(sku=EXACT_SKU, day_index=EXACT_DI, opening=EXACT_OPENING,
                  target_closing=_s["daily"] * _s["safe"], safe=_s["safe"])

# ---- 期初库存：常规 SKU = ceil(12日需求×覆盖系数)，清仓款贴近消耗曲线 ----
ROLE_OPEN_FACTOR = {"TRAFFIC": D("1.55"), "MAIN": D("1.50"), "PROFIT": D("1.52"),
                    "IMAGE": D("1.60"), "CLEAR": D("1.02")}
SKU_OPENING = {}
for si, s in enumerate(SKUS):
    if s["code"] == EXACT_SKU:
        SKU_OPENING[s["code"]] = EXACT_OPENING
        continue
    tot = sum(DEMAND[(di, si)] for di in s["active_days"])
    if tot == 0:
        SKU_OPENING[s["code"]] = s["daily"] * 20
        continue
    if s["role"] == "CLEAR":
        # 清仓：期初=全程需求+尾部结余，尾部结余制造末段预警/缺货判例
        # 期末结余 reserve：1041=0(缺货) 1042=daily 1043=2*daily 1044=2*daily(均<safe*daily→预警)
        reserve = {"SKU-1041": 0, "SKU-1042": s["daily"],
                   "SKU-1043": s["daily"] * 2, "SKU-1044": s["daily"] * 2}[s["code"]]
        SKU_OPENING[s["code"]] = int(tot + reserve)
    else:
        # 常规：期初 = 总需求 + 目标覆盖(6~14天)×日均
        cover_extra = {"TRAFFIC": 7, "MAIN": 8, "PROFIT": 9, "IMAGE": 10}[s["role"]]
        SKU_OPENING[s["code"]] = int(round(tot + s["daily"] * cover_extra))

# ---- 计算每个 SKU×日 的期初/消耗/期末（SKU 池口径）----
# 返回 {(di,si): dict(open, demand, close)}
SKU_DAY_STOCK = {}
for si, s in enumerate(SKUS):
    opening = SKU_OPENING[s["code"]]
    for di in s["active_days"]:
        dem = DEMAND[(di, si)]
        close = opening - dem
        SKU_DAY_STOCK[(di, si)] = dict(open=opening, demand=dem, close=close)
        assert close >= 0, f"{s['code']} day{di} 期末库存为负: {close}"
        opening = close

# 校验恰压线判例
_ex = SKU_DAY_STOCK[(EXACT_DI, EXACT_SI)]
assert _ex["close"] == EXACT_CASE["target_closing"], (_ex["close"], EXACT_CASE["target_closing"])
assert _ex["close"] == _s["daily"] * _s["safe"]

# ============================================================
# 五、监控明细台账行生成（SKU×日×阵地 = 676 行）
# ============================================================
SLOT_TYPES = {
    "LIVE": [("讲解坑", 0.34), ("秒杀坑", 0.15), ("福袋坑", 0.10), ("连麦坑", 0.16), ("直播专享坑", 0.25)],
    "VIDEO": [("商品卡坑", 0.50), ("短视频贴片坑", 0.30), ("主页橱窗坑", 0.20)],
    "MALL": [("货架坑", 0.50), ("搜索坑", 0.30), ("推荐坑", 0.20)],
}
SLOT_SLOT_ADJ = {"秒杀坑": D("-0.03"), "福袋坑": D("-0.02"), "直播专享坑": D("-0.01")}

# 佣金率区间（小数，按阵地×角色）
COMM_RANGE = {
    "LIVE": {"TRAFFIC": (D("0.10"), D("0.18")), "MAIN": (D("0.12"), D("0.20")),
             "PROFIT": (D("0.08"), D("0.15")), "IMAGE": (D("0.10"), D("0.16")),
             "CLEAR": (D("0.05"), D("0.10"))},
    "VIDEO": {"TRAFFIC": (D("0.08"), D("0.14")), "MAIN": (D("0.08"), D("0.14")),
              "PROFIT": (D("0.05"), D("0.12")), "IMAGE": (D("0.08"), D("0.14")),
              "CLEAR": (D("0.04"), D("0.09"))},
    "MALL": {"TRAFFIC": (D("0.00"), D("0.03")), "MAIN": (D("0.00"), D("0.03")),
             "PROFIT": (D("0.00"), D("0.03")), "IMAGE": (D("0.00"), D("0.03")),
             "CLEAR": (D("0.00"), D("0.03"))},
}

# 到手价折扣：角色基准 + 阵地调整 + 抖动（清仓款阵地价差拉大制造价差冲突）
DISC_BASE = {"TRAFFIC": D("0.16"), "MAIN": D("0.09"), "PROFIT": D("0.07"),
             "IMAGE": D("0.04"), "CLEAR": D("0.18")}
DISC_POS = {
    "TRAFFIC": {"LIVE": D("0.05"), "VIDEO": D("0.03"), "MALL": D("0.00")},
    "MAIN": {"LIVE": D("0.05"), "VIDEO": D("0.03"), "MALL": D("0.00")},
    "PROFIT": {"LIVE": D("0.05"), "VIDEO": D("0.03"), "MALL": D("0.00")},
    "IMAGE": {"LIVE": D("0.04"), "VIDEO": D("0.02"), "MALL": D("0.00")},
    "CLEAR": {"LIVE": D("0.14"), "VIDEO": D("0.08"), "MALL": D("0.00")},
}

# 订单量区间（按阵地×角色，件/天/坑位行）
ORDER_RANGE = {
    "LIVE": {"TRAFFIC": (55, 175), "MAIN": (24, 68), "PROFIT": (8, 34),
             "IMAGE": (0, 0), "CLEAR": (80, 215)},
    "VIDEO": {"TRAFFIC": (14, 48), "MAIN": (0, 0), "PROFIT": (0, 0),
              "IMAGE": (3, 18), "CLEAR": (18, 58)},
    "MALL": {"TRAFFIC": (0, 0), "MAIN": (14, 52), "PROFIT": (12, 48),
             "IMAGE": (0, 0), "CLEAR": (38, 108)},
}

# 千川流量UV区间与千川单价（元/UV）
QC_UV_RANGE = {"LIVE": (2200, 9800), "VIDEO": (900, 5200), "MALL": (0, 0)}
QC_UNIT = {"LIVE": (D("0.10"), D("0.30")), "VIDEO": (D("0.08"), D("0.24")), "MALL": (D("0"), D("0"))}
# 点击量：千川阵地按 UV×点击率；商城按独立货架点击
CTR_OF_UV = {"LIVE": (D("0.20"), D("0.45")), "VIDEO": (D("0.16"), D("0.42")), "MALL": (D("0"), D("0"))}
MALL_CLICK = (220, 3200)

# 退货预估率区间（按角色）
RETURN_RANGE = {"TRAFFIC": (D("0.08"), D("0.15")), "MAIN": (D("0.05"), D("0.10")),
                "PROFIT": (D("0.03"), D("0.07")), "IMAGE": (D("0.04"), D("0.08")),
                "CLEAR": (D("0.10"), D("0.18"))}
# 连带销售率区间（按阵地，×角色微调）
ATTACH_RANGE = {"LIVE": (D("0.08"), D("0.20")), "VIDEO": (D("0.05"), D("0.14")),
                "MALL": (D("0.03"), D("0.10"))}
ATTACH_ROLE_ADD = {"TRAFFIC": D("0.03"), "MAIN": D("0.02"), "PROFIT": D("0.01"),
                   "IMAGE": D("0.00"), "CLEAR": D("0.02")}

LIVE_THEMES = ["双12开门红专场", "品类日：奶粉/纸尿裤", "福利夜：福袋+秒杀", "达人拼播专场",
               "清仓冲刺日", "连麦答疑专场", "品类日：洗护/辅食", "大促返场专场"]
VIDEO_THEMES = ["种草短视频日更", "买家秀合集", "对比测评", "开箱视频", "场景化种草"]
MALL_THEMES = ["商城搜索承接日", "货架陈列优化日", "店铺秒杀会场", "跨品类凑单页"]


def pick_slot(rng, pos):
    slots = SLOT_TYPES[pos]
    r = rng.random()
    acc = 0.0
    for name, w in slots:
        acc += w
        if r <= acc:
            return name
    return slots[-1][0]


def disc_of(role, pos, rng, sku):
    d = DISC_BASE[role] + DISC_POS[role][pos] + D(str(round(rng.uniform(-0.02, 0.02), 4)))
    if d < 0:
        d = D("0")
    if d > D("0.55"):
        d = D("0.55")
    return d


def gen_rows():
    """生成全部台账行 dict。返回 list[dict]，按 日→阵地→SKU 排序。"""
    # SKU×日 的阵地消耗拆分权重
    POS_W = {"LIVE": D("0.55"), "MALL": D("0.30"), "VIDEO": D("0.15")}
    rows = []
    # 预生成每个 (di,si) 的拆分
    split = {}
    for (di, si) in SKU_DAYS:
        s = SKUS[si]
        total = SKU_DAY_STOCK[(di, si)]["demand"]
        parts = {}
        if total == 0:
            for p in s["fp"]:
                parts[p] = 0
        elif len(s["fp"]) == 1:
            parts[s["fp"][0]] = total
        else:
            ws = [POS_W[p] for p in s["fp"]]
            wsum = sum(ws)
            raw = [D(total) * w / wsum for w in ws]
            floors = [int(x) for x in raw]
            rem = total - sum(floors)
            order = sorted(range(len(s["fp"])), key=lambda i: raw[i] - floors[i], reverse=True)
            for i in order[:rem]:
                floors[i] += 1
            for i, p in enumerate(s["fp"]):
                parts[p] = floors[i]
            assert sum(parts.values()) == total
        split[(di, si)] = parts

    # 场次/内容编号计数器
    live_seq = defaultdict(int)   # (di) -> 场次序号 0/1
    vid_seq = defaultdict(int)
    mall_seq = defaultdict(int)
    note_special = {}             # (di,si,pos) -> 备注

    # 判例：SKU-1033 在 12-05(VIDEO) 订单/点击/GMV 全 0（di=4）
    ZERO_CASE = (4, SKU_CODES.index("SKU-1033"), "VIDEO")

    for di, si in SKU_DAYS:
        s = SKUS[si]
        day = DAYS[di]
        ymd = f"{day.year}{day.month:02d}{day.day:02d}"
        for pos in s["fp"]:
            pinfo = POS_BY_CODE[pos]
            rng = random.Random(880000 + di * 7919 + si * 131 + POS_CODES.index(pos) * 17)
            slot = pick_slot(rng, pos)
            # 场次/内容编号
            if pos == "LIVE":
                sess = "A" if (si + di) % 2 == 0 else "B"
                cid = f"ZB-{ymd}-{sess}"
            elif pos == "VIDEO":
                vid_seq[di] += 1
                cid = f"SP-{ymd}-{vid_seq[di]:03d}"
            else:
                mall_seq[di] += 1
                cid = f"SC-{ymd}-{mall_seq[di]:02d}"
            # 讲解时长
            if pos == "LIVE":
                dur = {"讲解坑": rng.randint(5, 15), "秒杀坑": rng.randint(2, 5),
                       "福袋坑": rng.randint(1, 3), "连麦坑": rng.randint(4, 10),
                       "直播专享坑": rng.randint(6, 15)}[slot]
            elif pos == "VIDEO":
                dur = rng.randint(1, 4)
            else:
                dur = 0
            # 千川流量与点击
            lo, hi = QC_UV_RANGE[pos]
            uv = rng.randint(lo, hi) if hi > 0 else 0
            if pos == "MALL":
                clicks = rng.randint(*MALL_CLICK)
            else:
                c_lo, c_hi = CTR_OF_UV[pos]
                clicks = max(0, int(round(uv * float(D(str(round(rng.uniform(float(c_lo), float(c_hi)), 4)))))))
            # 订单与 GMV
            olo, ohi = ORDER_RANGE[pos][s["role"]]
            if ohi == 0:
                orders = 0
            else:
                base_o = rng.randint(olo, ohi)
                orders = max(0, int(round(base_o * rng.uniform(0.72, 1.38))))
            # 到手价
            disc = disc_of(s["role"], pos, rng, s)
            price = q2(s["price"] * (D("1") - disc))
            if price <= 0:
                price = q2(s["floor"] * D("1.02"))
            gmv = q2(D(orders) * price)
            # 判例零值行
            if (di, si, pos) == ZERO_CASE:
                clicks = 0
                orders = 0
                gmv = D("0.00")
            # 佣金率
            clo, chi = COMM_RANGE[pos][s["role"]]
            comm = q4(D(str(round(rng.uniform(float(clo), float(chi)), 4))))
            # 券后毛利率
            m = s["margin"] + SLOT_SLOT_ADJ.get(slot, D("0")) + D(str(round(rng.uniform(-0.015, 0.015), 4)))
            if m < D("0.15"):
                m = D("0.15")
            if m > D("0.60"):
                m = D("0.60")
            margin = q4(m)
            # 千川消耗
            if pos == "MALL" or uv == 0:
                qc_cost = D("0.00")
            else:
                ulo, uhi = QC_UNIT[pos]
                unit = D(str(round(rng.uniform(float(ulo), float(uhi)), 4)))
                qc_cost = q2(D(uv) * unit)
            # 退货预估率
            rlo, rhi = RETURN_RANGE[s["role"]]
            ret = q4(D(str(round(rng.uniform(float(rlo), float(rhi)), 4))))
            # 连带销售额
            alo, ahi = ATTACH_RANGE[pos]
            arate = D(str(round(rng.uniform(float(alo), float(ahi)), 4))) + ATTACH_ROLE_ADD[s["role"]]
            if arate > D("0.35"):
                arate = D("0.35")
            attach_amt = q2(gmv * arate)
            # 库存
            stk = SKU_DAY_STOCK[(di, si)]
            cons = split[(di, si)][pos]
            close = stk["close"]
            # 备注
            note = ""
            if (di, si, pos) == ZERO_CASE:
                note = "商城/短视频当日无点击无成交，千川UV已消耗"
            rows.append(dict(
                day=day, di=di, cid=cid, pos=pos, pos_name=pinfo[1],
                sku=s["code"], sku_name=s["name"], cat=s["cat"], cat_name=CAT_BY_CODE[s["cat"]][1],
                role=s["role"], role_name=ROLE_BY_CODE[s["role"]][1], slot=slot, dur=dur,
                uv=uv, clicks=clicks, orders=orders, price=price, gmv=gmv,
                comm_rate=comm, margin_rate=margin, qc_cost=qc_cost, ret_rate=ret,
                attach=attach_amt, cons=cons, close=close, note=note,
                si=si, floor=s["floor"],
            ))
    rows.sort(key=lambda r: (r["di"], POS_CODES.index(r["pos"]), r["si"]))
    return rows


ROWS = gen_rows()
N_ROWS = len(ROWS)
# 期望行数：days0-2 56/天, days3-7 60/天, days8-11 52/天 => 168+300+208=676
assert N_ROWS == 676, N_ROWS
for r in ROWS:
    assert r["day"] in DAY_SET
assert min(r["day"] for r in ROWS) == PERIOD_START
assert max(r["day"] for r in ROWS) == PERIOD_END

# ============================================================
# 六、金额勾稽与 ROUND_HALF_UP 边界安全审计
# ============================================================
# 每行四个金额推导：佣金=ROUND(GMV*佣金率)、券后毛利=ROUND(GMV*毛利率)、
# 退货额=ROUND(GMV*退货率)、连带=ROUND(GMV*连带率已入库为输入值)。
# 对公式列（佣金/毛利/退货）做 Decimal 精确积 vs float 模拟的一致性审计；
# 命中 .5 边界时微调该率并重算，保证 Excel 重算与缓存一致。
def row_money(row):
    gmv = row["gmv"]
    comm = q2(gmv * row["comm_rate"])
    margin_amt = q2(gmv * row["margin_rate"])
    ret_amt = q2(gmv * row["ret_rate"])
    net = q2(margin_amt - comm - row["qc_cost"])
    return comm, margin_amt, ret_amt, net


def float_money(row):
    gmv = float(row["gmv"])
    comm = xl_round_prod(gmv, float(row["comm_rate"]), 2)
    margin_amt = xl_round_prod(gmv, float(row["margin_rate"]), 2)
    ret_amt = xl_round_prod(gmv, float(row["ret_rate"]), 2)
    net = xl_round(margin_amt - comm - float(row["qc_cost"]), 2)
    return comm, margin_amt, ret_amt, net


ROUNDING_CASE = None
for r in ROWS:
    if r["gmv"] == 0:
        continue
    dec = row_money(r)
    flt = float_money(r)
    # Decimal 与 float 模拟结果必须一致；不一致说明命中 .5 边界，微调佣金率
    if any(abs(D(str(a)) - D(str(b))) > Decimal("0.004") for a, b in zip(dec, flt)):
        # 统一搜索：佣金率/券后毛利率/退货率 费率微调，或千川消耗 ±0.01，
        # 直至 Decimal 与 float 两种口径全部一致（单行可能多金额同时压边界）
        fixed = False
        field_trials = [
            ("comm_rate", D("0"), D("0.30"), "佣金率"),
            ("margin_rate", D("0.15"), D("0.60"), "券后毛利率"),
            ("ret_rate", D("0"), D("0.30"), "退货预估率"),
        ]
        deltas = [D("0.0001"), D("-0.0001"), D("0.0002"), D("-0.0002"),
                  D("0.0005"), D("-0.0005"), D("0.001"), D("-0.001"),
                  D("0.002"), D("-0.002"), D("0.005"), D("-0.005")]
        for fld, lo, hi, tag in field_trials:
            for delta in deltas:
                nr = dict(r)
                nr[fld] = q4(D(r[fld]) + delta)
                if nr[fld] < lo or nr[fld] > hi:
                    continue
                d2 = row_money(nr)
                f2 = float_money(nr)
                if all(abs(D(str(a)) - D(str(b))) <= Decimal("0.004")
                       for a, b in zip(d2, f2)):
                    r[fld] = nr[fld]
                    r["note"] = (r["note"] + "；" if r["note"] else "") + \
                        f"{tag}取值使对应金额落在0.005舍入边界"
                    ROUNDING_CASE = r
                    fixed = True
                    break
            if fixed:
                break
        if not fixed:
            for delta in [D("0.01"), D("-0.01"), D("0.02"), D("-0.02"),
                          D("0.05"), D("-0.05"), D("0.10"), D("-0.10")]:
                nr = dict(r)
                nr["qc_cost"] = q2(D(r["qc_cost"]) + delta)
                if nr["qc_cost"] < 0:
                    continue
                d2 = row_money(nr)
                f2 = float_money(nr)
                if all(abs(D(str(a)) - D(str(b))) <= Decimal("0.004")
                       for a, b in zip(d2, f2)):
                    r["qc_cost"] = nr["qc_cost"]
                    r["note"] = (r["note"] + "；" if r["note"] else "") + \
                        "千川消耗取值使净毛利额落在0.005舍入边界"
                    ROUNDING_CASE = r
                    fixed = True
                    break
        assert fixed, f"行 {r['cid']} 金额边界无法消解"
# 精确判例：找到一条佣金金额恰为 x.xx5 的记录（Decimal 口径），
# 并确认 float 口径一致（即 Excel 重算同值）
found_round = None
for r in ROWS:
    if r["gmv"] == 0:
        continue
    p = D(r["gmv"]) * D(r["comm_rate"])
    p3 = p.quantize(Decimal("0.001"))
    if p3 == p and p3.as_tuple().digits[-1] == 5:
        # float 口径复核
        fv = float(r["gmv"]) * float(r["comm_rate"])
        fq = Decimal.from_float(fv).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        dq = q2(p)
        if fq == dq:
            found_round = (r, p, dq)
            break
assert found_round is not None, "未找到 ROUND_HALF_UP 判例"
ROUND_CASE_ROW, ROUND_CASE_PRODUCT, ROUND_CASE_VALUE = found_round
ROUND_CASE_ROW["note"] = (ROUND_CASE_ROW["note"] + "；" if ROUND_CASE_ROW["note"] else "") + \
    "佣金率取值使佣金金额产生0.005舍入边界"

# 全局审计：所有公式金额的 Decimal 与 float 口径必须一致
money_audit_errors = []
for r in ROWS:
    if r["gmv"] == 0:
        continue
    dec = row_money(r)
    flt = float_money(r)
    for i, (a, b) in enumerate(zip(dec, flt)):
        if abs(D(str(a)) - D(str(b))) > Decimal("0.004"):
            money_audit_errors.append((r["cid"], i, a, b))
assert not money_audit_errors, money_audit_errors[:5]

# GMV 勾稽：GMV == ROUND(订单×到手价,2)
for r in ROWS:
    assert r["gmv"] == q2(D(r["orders"]) * D(r["price"])), r["cid"]

# ============================================================
# 七、多维聚合（SKU日 / 日 / 阵地 / 角色 / 品类）
# ============================================================
def agg_rows(recs):
    gmv = q2(sum(r["gmv"] for r in recs))
    orders = sum(r["orders"] for r in recs)
    clicks = sum(r["clicks"] for r in recs)
    uv = sum(r["uv"] for r in recs)
    comm = q2(sum(q2(r["gmv"] * r["comm_rate"]) for r in recs))
    margin_amt = q2(sum(q2(r["gmv"] * r["margin_rate"]) for r in recs))
    qc = q2(sum(r["qc_cost"] for r in recs))
    ret = q2(sum(q2(r["gmv"] * r["ret_rate"]) for r in recs))
    attach = q2(sum(r["attach"] for r in recs))
    net = q2(margin_amt - comm - qc)
    cons = sum(r["cons"] for r in recs)
    return dict(n=len(recs), gmv=gmv, orders=orders, clicks=clicks, uv=uv,
                comm=comm, margin=margin_amt, qc=qc, ret=ret, attach=attach,
                net=net, cons=cons)


DAY_AGG = {di: agg_rows([r for r in ROWS if r["di"] == di]) for di in range(PERIOD_DAYS)}
POS_AGG = {p: agg_rows([r for r in ROWS if r["pos"] == p]) for p in POS_CODES}
ROLE_DAY_AGG = {}
for di in range(PERIOD_DAYS):
    for role in ROLE_CODES:
        ROLE_DAY_AGG[(di, role)] = agg_rows(
            [r for r in ROWS if r["di"] == di and r["role"] == role])
# SKU日层（SKU×日 聚合其全部阵地行）
SKU_DAY_AGG = {}
for (di, si) in SKU_DAYS:
    s = SKUS[si]
    SKU_DAY_AGG[(di, si)] = agg_rows(
        [r for r in ROWS if r["di"] == di and r["si"] == si])
# 品类层（辅助分析）
CAT_AGG = {c: agg_rows([r for r in ROWS if r["cat"] == c]) for c in CAT_BY_CODE}

TOTAL = agg_rows(ROWS)
TOTAL_GMV = TOTAL["gmv"]
TOTAL_ORDERS = TOTAL["orders"]
TOTAL_COMM = TOTAL["comm"]
TOTAL_MARGIN = TOTAL["margin"]
TOTAL_QC = TOTAL["qc"]
TOTAL_NET = TOTAL["net"]
TOTAL_CONS = TOTAL["cons"]
TOTAL_CLICKS = TOTAL["clicks"]
TOTAL_UV = TOTAL["uv"]
TOTAL_RET = TOTAL["ret"]
TOTAL_ATTACH = TOTAL["attach"]

# 角色覆盖：每日活跃角色集合（按 SKU日 层，去重）
def active_roles_day(di):
    roles = set()
    for (dd, si) in SKU_DAYS:
        if dd == di:
            roles.add(SKUS[si]["role"])
    return roles


DAY_ACTIVE_SKUS = {}
DAY_ACTIVE_ROLES = {}
for di in range(PERIOD_DAYS):
    DAY_ACTIVE_SKUS[di] = sum(1 for (dd, si) in SKU_DAYS if dd == di)
    DAY_ACTIVE_ROLES[di] = active_roles_day(di)
assert all(len(DAY_ACTIVE_ROLES[di]) == N_ROLES for di in range(3, 8))
assert all(len(DAY_ACTIVE_ROLES[di]) == N_ROLES - 1 for di in list(range(0, 3)) + list(range(8, 12)))

# 价格冲突（SKU日层）：同 SKU 同日跨阵地到手价最高/最低 + 底价
# 价差率按 Excel ROUND((max-min)/min,6) 口径计算，判定引用舍入后值
SKU_DAY_PRICE = {}
for (di, si) in SKU_DAYS:
    s = SKUS[si]
    prices = [r["price"] for r in ROWS if r["di"] == di and r["si"] == si]
    pmin = min(prices)
    pmax = max(prices)
    spread = xl_round_div(float(pmax) - float(pmin), float(pmin), 6) if pmin > 0 else 0.0
    # 判定：最低价<供货底价 -> 底价冲突；价差率(舍入后)>10% -> 价差冲突
    if pmin < s["floor"]:
        verdict = "底价冲突"
    elif D(spread) > D("0.10"):
        verdict = "价差冲突"
    else:
        verdict = "—"
    SKU_DAY_PRICE[(di, si)] = dict(pmin=pmin, pmax=pmax, spread=spread,
                                   floor=s["floor"], verdict=verdict)

# 库存判定（SKU日层）
SKU_DAY_STOCK_VERDICT = {}
for (di, si) in SKU_DAYS:
    s = SKUS[si]
    st = SKU_DAY_STOCK[(di, si)]
    close = st["close"]
    if close <= 0:
        v = "缺货"
    elif D(close) < D(s["daily"]) * D(s["safe"]):
        v = "预警"
    else:
        v = "正常"
    cover = xl_round_div(close, s["daily"], 1) if s["daily"] > 0 else 0.0
    SKU_DAY_STOCK_VERDICT[(di, si)] = dict(verdict=v, cover=cover, close=close)

# 每日聚合指标（健康评分输入）
def day_metrics(di):
    a = DAY_AGG[di]
    # 千川承接率：千川UV>0 行的订单/千川UV
    qc_rows = [r for r in ROWS if r["di"] == di and r["uv"] > 0]
    qc_orders = sum(r["orders"] for r in qc_rows)
    qc_uv = sum(r["uv"] for r in qc_rows)
    qc_rate = q6(D(qc_orders) / D(qc_uv)) if qc_uv > 0 else D("0")
    ctr_rate = q6(D(a["orders"]) / D(a["clicks"])) if a["clicks"] > 0 else D("0")
    net_rate = q6(D(a["net"]) / D(a["gmv"])) if a["gmv"] > 0 else D("0")
    # 库存预警 SKU日数
    warn = sum(1 for (dd, si) in SKU_DAYS
               if dd == di and SKU_DAY_STOCK_VERDICT[(dd, si)]["verdict"] in ("预警", "缺货"))
    # 价格冲突 SKU日数
    conf = sum(1 for (dd, si) in SKU_DAYS
               if dd == di and SKU_DAY_PRICE[(dd, si)]["verdict"] in ("价差冲突", "底价冲突"))
    return dict(active=DAY_ACTIVE_SKUS[di], roles=len(DAY_ACTIVE_ROLES[di]),
                gmv=a["gmv"], orders=a["orders"], net=a["net"], net_rate=net_rate,
                qc_rate=qc_rate, ctr_rate=ctr_rate, warn=warn, conf=conf)


DAY_METRICS = {di: day_metrics(di) for di in range(PERIOD_DAYS)}

# 阵地互补性（SKU日层）：两两阵地 SKU 交集/并集
PAIR_LIST = [("LIVE", "VIDEO"), ("LIVE", "MALL"), ("VIDEO", "MALL")]
PAIR_NAME = {("LIVE", "VIDEO"): "直播间×短视频", ("LIVE", "MALL"): "直播间×商城",
             ("VIDEO", "MALL"): "短视频×商城"}
COMBO_HAS = {
    ("LIVE", "VIDEO"): lambda c: ("直播间" in c) and ("短视频" in c),
    ("LIVE", "MALL"): lambda c: ("直播间" in c) and ("商城" in c),
    ("VIDEO", "MALL"): lambda c: ("短视频" in c) and ("商城" in c),
}
COMBO_NEITHER = {
    ("LIVE", "VIDEO"): lambda c: ("直播间" not in c) and ("短视频" not in c),
    ("LIVE", "MALL"): lambda c: ("直播间" not in c) and ("商城" not in c),
    ("VIDEO", "MALL"): lambda c: ("短视频" not in c) and ("商城" not in c),
}


def pair_metrics(di, pair):
    skus_day = [si for (dd, si) in SKU_DAYS if dd == di]
    total = len(skus_day)
    inter = sum(1 for si in skus_day if COMBO_HAS[pair](SKUS[si]["combo"]))
    union = sum(1 for si in skus_day if not COMBO_NEITHER[pair](SKUS[si]["combo"]))
    overlap = q6(D(inter) / D(union)) if union > 0 else D("0")
    comp = q6(D("1") - overlap) if union > 0 else D("1")
    return dict(inter=inter, union=union, overlap=overlap, comp=comp)


PAIR_DAY = {(di, p): pair_metrics(di, p) for di in range(PERIOD_DAYS) for p in PAIR_LIST}
PAIR_TOTAL = {}
for p in PAIR_LIST:
    inter = sum(PAIR_DAY[(di, p)]["inter"] for di in range(PERIOD_DAYS))
    union = sum(PAIR_DAY[(di, p)]["union"] for di in range(PERIOD_DAYS))
    overlap = q6(D(inter) / D(union)) if union else D("0")
    PAIR_TOTAL[p] = dict(inter=inter, union=union, overlap=overlap,
                         comp=q6(D("1") - overlap) if union else D("1"))

# ============================================================
# 八、单元格级缓存值预计算（与交付物公式语义逐一对齐）
# ============================================================
QC_BENCH = 0.008      # 千川承接率基准 0.8%
CTR_BENCH = 0.030     # 点击转化率基准 3.0%
MARGIN_FULL = 0.18    # 净毛利率 18% 得满分
W_ROLE, W_FLOW, W_MARGIN = 0.20, 0.20, 0.25
W_STOCK, W_PRICE, W_COMP = 0.15, 0.10, 0.10
STOCK_PENALTY = 150.0   # 库存得分：预警SKU日占比×150
PRICE_PENALTY = 8.0     # 冲突得分：每个冲突SKU日 -8
GRADE_BANDS = [(85.0, "健康"), (75.0, "关注"), (60.0, "预警"), (0.0, "危险")]

# 互补性单元格值（F列 互补度 = ROUND(1-ROUND(C/D,6),6)）
COMP_CELL = {}
for di in range(PERIOD_DAYS):
    for p in PAIR_LIST:
        pm = PAIR_DAY[(di, p)]
        e_val = xl_round_div(pm["inter"], pm["union"], 6) if pm["union"] > 0 else 0.0
        f_val = xl_round(1.0 - e_val, 6)
        COMP_CELL[(di, p)] = f_val

# 每日健康评分单元格值
DAY_CELL = {}
for di in range(PERIOD_DAYS):
    a = DAY_AGG[di]
    dm = DAY_METRICS[di]
    qc_rows = [r for r in ROWS if r["di"] == di and r["uv"] > 0]
    qc_orders = sum(r["orders"] for r in qc_rows)
    qc_uv = sum(r["uv"] for r in qc_rows)
    clicks_c = a["clicks"]
    gmv_c = float(a["gmv"])
    B = DAY_ACTIVE_SKUS[di]
    C = gmv_c
    Dv = a["orders"]
    E = float(a["comm"])
    F = float(a["net"])
    G = xl_round_div(F, C, 6) if C > 0 else 0.0
    H = xl_round_div(qc_orders, qc_uv, 6) if qc_uv > 0 else 0.0
    I = xl_round_div(Dv, clicks_c, 6) if clicks_c > 0 else 0.0
    J = xl_round(0.6 * min(100.0, H / QC_BENCH * 100.0) + 0.4 * min(100.0, I / CTR_BENCH * 100.0), 1)
    K = xl_round(min(100.0, G / MARGIN_FULL * 100.0), 1)
    L = dm["warn"]
    M = xl_round(max(0.0, 100.0 - (L / B) * STOCK_PENALTY), 1)
    N = dm["conf"]
    O = xl_round(max(0.0, 100.0 - N * PRICE_PENALTY), 1)
    comps = [COMP_CELL[(di, p)] for p in PAIR_LIST]
    P = xl_round((comps[0] + comps[1] + comps[2]) / 3.0 * 100.0, 1)
    # Q = ROUND(COUNTIFS(日,角色覆盖数)/5*100,1) = (覆盖角色数/5)*100
    Q = xl_round((len(DAY_ACTIVE_ROLES[di]) / 5.0) * 100.0, 1)
    R = xl_round(W_ROLE * Q + W_FLOW * J + W_MARGIN * K + W_STOCK * M + W_PRICE * O + W_COMP * P, 1)
    grade = next(g for th, g in GRADE_BANDS if R >= th)
    DAY_CELL[di] = dict(B=B, C=C, D=Dv, E=E, F=F, G=G, H=H, I=I, J=J, K=K, L=L, M=M,
                        N=N, O=O, P=P, Q=Q, R=R, S=grade)

SCORE_DIST = Counter(v["S"] for v in DAY_CELL.values())
print("day scores:", {di: (DAY_CELL[di]["R"], DAY_CELL[di]["S"]) for di in range(PERIOD_DAYS)})
print("score dist:", dict(SCORE_DIST))
print("total gmv:", TOTAL_GMV, "| orders:", TOTAL_ORDERS, "| net:", TOTAL_NET,
      "| net_rate:", pct6_ratio(TOTAL_NET, TOTAL_GMV))
print("qc_rate avg:", {di: DAY_METRICS[di]["qc_rate"] for di in range(PERIOD_DAYS)})
print("warn/conf per day:", {di: (DAY_METRICS[di]["warn"], DAY_METRICS[di]["conf"]) for di in range(PERIOD_DAYS)})
print("pair totals:", {PAIR_NAME[p]: (PAIR_TOTAL[p]["inter"], PAIR_TOTAL[p]["union"],
                                     PAIR_TOTAL[p]["overlap"], PAIR_TOTAL[p]["comp"]) for p in PAIR_LIST})

# ============================================================
# 九、附件01 双12货盘监控任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "阵地与SKU规模"
scale_rows = [
    ["监控期间", f"{PERIOD_START.isoformat()} ~ {PERIOD_END.isoformat()}（共{PERIOD_DAYS}天，含首尾）", "监控阵地", "抖音直播间 / 抖音短视频 / 抖音商城 3个阵地"],
    ["活动SKU数", len(SKUS), "SKU角色", "引流款/主推款/利润款/形象款/清仓款 5类"],
    ["监控粒度", "SKU×监控日×阵地（按日台账）", "SKU日覆盖", f"{N_SKU_DAYS}个SKU×日组合"],
    ["坑位类型", "直播间5类/短视频3类/商城3类", "数据口径", "千川流量、点击、订单、到手价、佣金率、毛利率、千川消耗、退货率、连带销售额、库存消耗、期末库存"],
]
write_table(ws, 1, ["项目", "数值", "项目", "数值"], scale_rows, widths=[16, 50, 16, 50],
            title=f"{ENTITY} · 附件01 双12抖音直播货盘监控任务总账（规模与口径）",
            notes=["口径：本附件只提供监控范围与任务安排；指标公式与判定阈值见附件02，台账明细见附件03，SKU档案与阵地排期见附件04，健康评分与判定规范见附件05。"])
ws2 = wb.create_sheet("监控任务安排")
task_rows = [
    ["监控期间", f"{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}（共{PERIOD_DAYS}天）", "监控对象", f"{len(SKUS)}个活动SKU × {len(POSITIONS)}个阵地"],
    ["监控频率", "按日（每日24:00前完成当日台账归集）", "数据来源", "直播中控/千川后台/商品中心库存/售后预估/价格监控系统"],
    ["核算基准", "每日货盘健康评分 + 下播后调整清单 + 次日排品建议", "复核机制", "商品运营当日复盘→货盘负责人次日确认→周度复盘会"],
    ["责任部门", "直播电商商品运营组牵头，商品中心与供应链协同", "异常升级", "价格冲突/缺货风险/负毛利当日升级至商品总监"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows, widths=[14, 66, 14, 60],
            title=f"{ENTITY} · 附件01 双12货盘监控任务安排",
            notes=["口径：本次为大促期间单平台（抖音）直播货盘专项监控，与全渠道月度例行监控口径不同；按日粒度、流量与角色导向。"])
wb.save(os.path.join(ATT, "附件01_双12货盘监控任务总账.xlsx"))
print("att01 done")

# ============================================================
# 十、附件02 货盘角色坑位与指标口径规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU角色定义"
role_rows = []
for rc, rn in ROLES:
    role_rows.append([rn, rc,
                      {"TRAFFIC": "低价高频引流SKU，承担冷启动与人群拉新",
                       "MAIN": "核心走量SKU，承担GMV主力与转化承接",
                       "PROFIT": "高毛利SKU，承担利润贡献与连带销售",
                       "IMAGE": "品牌形象SKU，承担内容种草与价格锚定",
                       "CLEAR": "清仓SKU，承担库存去化与短期GMV冲量"}[rc],
                      {"TRAFFIC": "直播间+短视频", "MAIN": "直播间+商城", "PROFIT": "直播间+商城",
                       "IMAGE": "短视频", "CLEAR": "直播间+商城"}[rc]])
write_table(ws, 1, ["SKU角色", "角色编码", "角色定位", "默认阵地组合"], role_rows,
            widths=[12, 12, 60, 18],
            title=f"{ENTITY} · 附件02 五类货盘角色定义",
            notes=["口径：SKU角色以商品中心货盘档案为准；本次活动SKU角色分布为引流6/主推10/利润8/形象4/清仓4。"])
ws2 = wb.create_sheet("指标口径")
metric_rows = [
    ["SKU日覆盖", "同一SKU同一监控日在其排期阵地集合内各生成一行台账；SKU日数=SKU×监控日去重组合数"],
    ["GMV", "SUM(成交订单数×到手价)，台账登记值，ROUND_HALF_UP保留2位"],
    ["券后毛利额", "ROUND(GMV×券后毛利率,2)；券后毛利率为坑位券后口径"],
    ["达人佣金额", "ROUND(GMV×达人佣金率,2)；商城自播/货架佣金率可为0"],
    ["净毛利额", "券后毛利额-达人佣金额-千川消耗额，保留2位"],
    ["净毛利率", "净毛利额÷GMV，保留6位小数"],
    ["千川承接率", "千川UV>0阵地行的成交订单合计÷千川流量UV合计，保留6位小数；千川UV=0时不适用"],
    ["点击转化率", "成交订单合计÷点击量合计，保留6位小数；点击量=0时按0处理"],
    ["库存覆盖天数", "期末库存件÷目标日均销量，保留1位小数；期末库存≤0判缺货"],
    ["库存预警", "期末库存<目标日均销量×安全库存天数判预警；覆盖天数恰=安全天数按低档判正常"],
    ["价格冲突", "同SKU同监控日跨阵地到手价最低价<供货底价判底价冲突；最高最低价差率>10%判价差冲突"],
    ["阵地互补度", "1-(两阵地共同在售SKU日数÷两阵地在售SKU日并集数)，按日与按期分别计算"],
]
write_table(ws2, 1, ["指标", "计算口径"], metric_rows, widths=[18, 110],
            title=f"{ENTITY} · 附件02 货盘监控指标口径")
ws3 = wb.create_sheet("坑位类型")
slot_rows = []
for pos in POS_CODES:
    for name, w in SLOT_TYPES[pos]:
        slot_rows.append([POS_BY_CODE[pos][1], name, f"{w:.0%}"])
write_table(ws3, 1, ["阵地", "坑位类型", "坑位权重"], slot_rows, widths=[14, 18, 12],
            title=f"{ENTITY} · 附件02 各阵地坑位类型与权重",
            notes=["口径：坑位类型决定讲解时长、券后毛利率调整与连带销售倾向；权重为该阵地坑位分布参考。"])
wb.save(os.path.join(ATT, "附件02_货盘角色坑位与指标口径规范.xlsx"))
print("att02 done")

# ============================================================
# 十一、附件03 每日货盘监控明细台账（676行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "监控明细台账"
rows = []
for r in ROWS:
    rows.append([r["day"], r["cid"], r["pos"], r["pos_name"], r["sku"], r["sku_name"],
                 r["cat"], r["cat_name"], r["role"], r["slot"], r["dur"], r["uv"],
                 r["clicks"], r["orders"], r["price"], r["gmv"], r["comm_rate"],
                 r["margin_rate"], r["qc_cost"], r["ret_rate"], r["attach"],
                 r["cons"], r["close"], r["note"]])
write_table(ws, 1,
            ["监控日", "场次/内容编号", "阵地编码", "阵地名称", "SKU编码", "SKU名称",
             "品类编码", "品类名称", "SKU角色", "坑位类型", "讲解时长min", "千川流量UV",
             "点击量", "成交订单数", "到手价元", "GMV元", "达人佣金率", "券后毛利率",
             "千川消耗额元", "退货预估率", "连带销售额元", "库存消耗件", "期末库存件", "备注"],
            rows,
            fmts={1: DATE_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: INT_FMT,
                  15: NUM2_FMT, 16: NUM2_FMT, 17: PCT4_FMT, 18: PCT4_FMT, 19: NUM2_FMT,
                  20: PCT4_FMT, 21: NUM2_FMT, 22: INT_FMT, 23: INT_FMT},
            widths=[11, 15, 9, 12, 10, 30, 9, 12, 9, 12, 11, 11, 10, 10, 10, 11,
                    10, 10, 12, 10, 12, 10, 10, 40],
            title=f"{ENTITY} · 附件03 每日货盘监控明细台账（{N_ROWS}行，{N_SKU_DAYS}个SKU日，{PERIOD_DAYS}天）",
            notes=["口径：GMV=订单数×到手价（台账登记值）；期末库存为SKU日末口径（同一SKU同日多阵地行取值一致，库存为SKU共享池）；商城阵地千川流量为0属正常（货架自然流量承接）。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["监控日", "台账归集自然日，全部落在2026-12-01~2026-12-12内"],
    ["场次/内容编号", "直播间场次ZB-日期-A/B、短视频内容SP-日期-序号、商城批次SC-日期-序号"],
    ["阵地编码", "LIVE=抖音直播间，VIDEO=抖音短视频，MALL=抖音商城"],
    ["SKU角色", "引流款/主推款/利润款/形象款/清仓款，以商品中心货盘档案为准"],
    ["坑位类型", "该SKU当日在该阵地的坑位类型，影响讲解与券口径"],
    ["千川流量UV", "千川投放引流UV；商城阵地为0表示无千川投放"],
    ["点击量", "阵地内商品点击量（直播商品点击/短视频商品卡点击/商城货架点击）"],
    ["到手价", "该坑位SKU券后到手价（元），价格冲突判定输入"],
    ["达人佣金率", "达人带货佣金占GMV比例；自播/货架为0~3%"],
    ["券后毛利率", "券后口径毛利率（已扣优惠券成本，不含佣金与千川）"],
    ["千川消耗额", "千川投放消耗（元），按UV×投放单价登记"],
    ["退货预估率", "售后系统预估退货率，用于退货预估额测算"],
    ["连带销售额", "该坑位带动的关联SKU成交GMV（元）"],
    ["库存消耗件", "该坑位当日该SKU成交件数（SKU日总需求按阵地权重拆分）"],
    ["期末库存件", "SKU日末共享库存结余（=期初-当日全部阵地消耗合计）"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件03 监控明细台账字段口径")
wb.save(os.path.join(ATT, "附件03_每日货盘监控明细台账.xlsx"))
print("att03 done")

# ============================================================
# 十二、附件04 SKU档案与阵地排期
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU档案"
sku_rows = []
for s in SKUS:
    sku_rows.append([s["code"], s["name"], s["cat"], CAT_BY_CODE[s["cat"]][1],
                     ROLE_BY_CODE[s["role"]][1], s["price"], s["cost"], s["floor"],
                     s["margin"], s["daily"], SKU_OPENING[s["code"]],
                     DAYS[s["wstart"]].isoformat(), DAYS[s["wend"]].isoformat(),
                     s["combo"], s["safe"],
                     "清仓款" if s["role"] == "CLEAR" else "常规"])
write_table(ws, 1,
            ["SKU编码", "SKU名称", "品类编码", "品类名称", "SKU角色", "标准售价元",
             "成本价元", "供货底价元", "券后毛利率基准", "目标日均销量件",
             "期初库存件", "活跃起日", "活跃止日", "阵地组合", "安全库存天数", "备注"],
            sku_rows,
            fmts={6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: PCT4_FMT, 11: INT_FMT,
                  12: DATE_FMT, 13: DATE_FMT, 15: INT_FMT},
            widths=[10, 32, 9, 12, 9, 11, 11, 11, 13, 12, 11, 11, 11, 16, 12, 10],
            title=f"{ENTITY} · 附件04 活动SKU档案（{len(SKUS)}个）",
            notes=["口径：期初库存为2026-12-01活动开始时点共享库存；期间无补货入库；供货底价=成本价×1.05；阵地组合决定该SKU每日在哪些阵地生成台账行。"])
ws2 = wb.create_sheet("阵地日程")
sched_rows = []
for pos in POSITIONS:
    for di, day in enumerate(DAYS):
        ymd = f"{day.year}{day.month:02d}{day.day:02d}"
        if pos[0] == "LIVE":
            for sess, tm in (("A", "12:00-15:00"), ("B", "19:00-23:00")):
                sched_rows.append([pos[0], pos[1], day.isoformat(), f"ZB-{ymd}-{sess}", tm,
                                   LIVE_THEMES[(di + (0 if sess == "A" else 4)) % len(LIVE_THEMES)], "正常排期"])
        elif pos[0] == "VIDEO":
            sched_rows.append([pos[0], pos[1], day.isoformat(), f"SP-{ymd}-批次", "全天",
                               VIDEO_THEMES[di % len(VIDEO_THEMES)], "正常排期"])
        else:
            for bt, tm in (("01", "00:00-12:00"), ("02", "12:00-24:00")):
                sched_rows.append([pos[0], pos[1], day.isoformat(), f"SC-{ymd}-{bt}", tm,
                                   MALL_THEMES[(di + (0 if bt == "01" else 2)) % len(MALL_THEMES)], "正常排期"])
write_table(ws2, 1, ["阵地编码", "阵地名称", "监控日", "场次/批次编号", "时段", "主题标签", "排期状态"],
            sched_rows, fmts={3: DATE_FMT}, widths=[10, 12, 11, 16, 14, 22, 10],
            title=f"{ENTITY} · 附件04 三阵地12天排期（{len(sched_rows)}条）",
            notes=["口径：直播间每日2场、商城每日2个货架批次、短视频每日1个内容批次；SKU在阵地内的具体坑位见附件03台账。"])
ws3 = wb.create_sheet("阵地组合规则")
combo_rows = []
for rc, rn in ROLES:
    fps = {"TRAFFIC": "直播间+短视频", "MAIN": "直播间+商城", "PROFIT": "直播间+商城",
           "IMAGE": "短视频", "CLEAR": "直播间+商城"}[rc]
    combo_rows.append([rn, rc, fps,
                       {"TRAFFIC": "引流款全期双阵地，短视频种草直播承接",
                        "MAIN": "主推款直播间转化+商城货架承接",
                        "PROFIT": "利润款直播间讲解+商城高毛利成交",
                        "IMAGE": "形象款短视频内容种草，不直接强转化",
                        "CLEAR": "清仓款直播间逼单+商城清仓会场"}[rc]])
write_table(ws3, 1, ["SKU角色", "角色编码", "阵地组合", "组合说明"], combo_rows,
            widths=[12, 12, 16, 80],
            title=f"{ENTITY} · 附件04 SKU角色-阵地组合规则",
            notes=["口径：形象款活跃窗口为12-04~12-12（新品上新），清仓款活跃窗口为12-01~12-08（清仓周期），其余角色全期12-01~12-12。"])
wb.save(os.path.join(ATT, "附件04_SKU档案与阵地排期.xlsx"))
print("att04 done")

# ============================================================
# 十三、附件05 健康评分与判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "健康评分模型"
score_rows = [
    ["角色覆盖分", "当日活跃SKU覆盖角色数÷5×100", "权重20%", "形象款12-04起、清仓款12-08止，导致首尾日期角色覆盖为4/5=80分"],
    ["流量承接得分", "0.6×MIN(100,千川承接率÷0.8%×100)+0.4×MIN(100,点击转化率÷3.0%×100)", "权重20%", "千川承接率=千川UV>0行订单÷千川UV；点击转化率=订单÷点击"],
    ["券后净毛利得分", "MIN(100,净毛利率÷18%×100)", "权重25%", "净毛利率=净毛利额÷GMV"],
    ["库存安全得分", "MAX(0,100-预警SKU日数÷活跃SKU日数×150)", "权重15%", "预警含预警+缺货两档"],
    ["价格冲突得分", "MAX(0,100-冲突SKU日数×8)", "权重10%", "冲突含价差冲突+底价冲突"],
    ["阵地互补得分", "三组阵地对互补度均值×100", "权重10%", "互补度=1-重叠率，按日计算"],
    ["综合健康评分", "0.2×角色覆盖+0.2×承接+0.25×毛利+0.15×库存+0.1×冲突+0.1×互补", "合计100%", "ROUND(...,1)保留1位小数"],
]
write_table(ws, 1, ["分项", "计算公式", "权重", "说明"], score_rows, widths=[16, 80, 10, 60],
            title=f"{ENTITY} · 附件05 每日货盘健康评分模型",
            notes=["口径：各分项先按公式计算0-100分，综合评分为加权和；所有比率保留6位小数后再参与评分。"])
ws2 = wb.create_sheet("健康分级")
grade_rows = [
    ["健康", "综合评分≥85", "绿", "正常运营，维持当前排品"],
    ["关注", "75≤综合评分<85", "黄", "当日复盘，次日微调坑位与流量"],
    ["预警", "60≤综合评分<75", "橙", "下播后调整清单必填，次日排品调整"],
    ["危险", "综合评分<60", "红", "当日升级商品总监，暂停低效投放"],
]
write_table(ws2, 1, ["健康分级", "判定阈值", "色标", "处置要求"], grade_rows,
            widths=[12, 22, 8, 60],
            title=f"{ENTITY} · 附件05 货盘健康分级标准",
            notes=["口径：恰压线按低档判定（评分恰=85判健康，恰=75判关注，恰=60判预警）。"])
ws3 = wb.create_sheet("判定与闭合规范")
rule_rows = [
    ["角色覆盖", "当日活跃SKU至少覆盖5类角色为满分；缺失角色计入覆盖分扣减", "形象款上新日/清仓款收尾日允许4/5覆盖"],
    ["库存预警", "期末库存<目标日均×安全天数判预警；恰=安全天数判正常", "清仓款见底属预期但须在调整清单说明"],
    ["价格冲突", "跨阵地到手价差率>10%或低于供货底价", "清仓款直播间深折与商城标价差异需单独管控"],
    ["除零守卫", "千川UV=0/点击=0/GMV=0时对应比率按0处理，不得产生NaN", "商城阵地千川承接率不适用"],
    ["归集闭合", "SKU日数/GMV/订单/佣金/净毛利在SKU日层、日层、阵地层、角色层、明细层逐级加总，最大绝对差=0", "金额容差0.00元"],
    ["ROUND_HALF_UP", "所有金额推导与比率保留位均按ROUND_HALF_UP", "恰=0.005边界向上取整"],
]
write_table(ws3, 1, ["判定主题", "判定口径", "处置说明"], rule_rows, widths=[16, 80, 60],
            title=f"{ENTITY} · 附件05 判定口径与归集闭合规范")
wb.save(os.path.join(ATT, "附件05_健康评分与判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十四、交付物：双12抖音直播货盘健康监控底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "货盘健康结论总览"
ws_led = wb.create_sheet("监控明细台账")
ws_sku = wb.create_sheet("SKU档案与阵地排期")
ws_cov = wb.create_sheet("SKU日阵地覆盖")
ws_stk = wb.create_sheet("SKU日库存监控")
ws_prc = wb.create_sheet("SKU日价格冲突")
ws_day = wb.create_sheet("每日健康评分")
ws_role = wb.create_sheet("角色覆盖分析")
ws_flow = wb.create_sheet("流量承接与毛利分析")
ws_cmp = wb.create_sheet("阵地互补性分析")
ws_adv = wb.create_sheet("调整清单与次日排品")
ws_cls = wb.create_sheet("归集闭合校验")

LED = "'监控明细台账'"
COV = "'SKU日阵地覆盖'"
STK = "'SKU日库存监控'"
PRC = "'SKU日价格冲突'"
DAY = "'每日健康评分'"
ROLE = "'角色覆盖分析'"
FLOW = "'流量承接与毛利分析'"
COMP = "'阵地互补性分析'"
SKU = "'SKU档案与阵地排期'"
CLS = "'归集闭合校验'"

L_FIRST, L_LAST = 4, 4 + N_ROWS - 1            # 4..679
V_FIRST, V_LAST = 4, 4 + N_SKU_DAYS - 1        # 4..359
D_FIRST, D_LAST = 4, 4 + PERIOD_DAYS - 1       # 4..15
R_FIRST, R_LAST = 4, 4 + PERIOD_DAYS * N_ROLES - 1  # 4..63
P_FIRST, P_LAST = 4, 4 + PERIOD_DAYS * len(PAIR_LIST) - 1  # 4..39

RL = lambda col: f"{LED}!${col}${L_FIRST}:${col}${L_LAST}"
RV = lambda col: f"{COV}!${col}${V_FIRST}:${col}${V_LAST}"
RS = lambda col: f"{STK}!${col}${V_FIRST}:${col}${V_LAST}"
RP = lambda col: f"{PRC}!${col}${V_FIRST}:${col}${V_LAST}"

# ---- Sheet 监控明细台账 ----
led_head = ["监控日", "场次/内容编号", "阵地编码", "阵地名称", "SKU编码", "SKU名称",
            "品类编码", "品类名称", "SKU角色", "坑位类型", "讲解时长min", "千川流量UV",
            "点击量", "成交订单数", "到手价元", "GMV元", "达人佣金率", "券后毛利率",
            "千川消耗额元", "退货预估率", "连带销售额元", "库存消耗件", "期末库存件",
            "备注", "佣金金额元", "券后毛利额元", "净毛利额元", "退货预估额元",
            "点击转化率", "净毛利率", "GMV勾稽差元"]
for ccol, h in enumerate(led_head, 1):
    put(ws_led, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_led.cell(row=1, column=1,
            value=f"{ENTITY} · 双12货盘监控明细台账（{N_ROWS}行，{N_SKU_DAYS}个SKU日，{PERIOD_DAYS}天）"
).font = TITLE_FONT
ws_led.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(led_head))
for i, r in enumerate(ROWS, L_FIRST):
    comm, margin_amt, ret_amt, net = row_money(r)
    # 与 row_money 同口径的 float 缓存
    vals = [
        r["day"], r["cid"], r["pos"], r["pos_name"], r["sku"], r["sku_name"],
        r["cat"], r["cat_name"], r["role_name"], r["slot"], r["dur"], r["uv"],
        r["clicks"], r["orders"], r["price"], r["gmv"], r["comm_rate"],
        r["margin_rate"], r["qc_cost"], r["ret_rate"], r["attach"],
        r["cons"], r["close"], r["note"],
        (f"=ROUND(P{i}*Q{i},2)", comm),
        (f"=ROUND(P{i}*R{i},2)", margin_amt),
        (f"=ROUND(Z{i}-Y{i}-S{i},2)", net),
        (f"=ROUND(P{i}*T{i},2)", ret_amt),
        (f"=IF(M{i}>0,ROUND(N{i}/M{i},6),0)", xl_round_div(r["orders"], r["clicks"], 6) if r["clicks"] > 0 else 0.0),
        (f"=IF(P{i}>0,ROUND(AA{i}/P{i},6),0)", xl_round_div(float(net), float(r["gmv"]), 6) if r["gmv"] > 0 else 0.0),
        (f"=ROUND(N{i}*O{i},2)-P{i}", Decimal("0")),
    ]
    fmts = {1: DATE_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: INT_FMT,
            15: NUM2_FMT, 16: NUM2_FMT, 17: PCT4_FMT, 18: PCT4_FMT, 19: NUM2_FMT,
            20: PCT4_FMT, 21: NUM2_FMT, 22: INT_FMT, 23: INT_FMT,
            25: NUM2_FMT, 26: NUM2_FMT, 27: NUM2_FMT, 28: NUM2_FMT,
            29: RATIO6_FMT, 30: RATIO6_FMT, 31: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_led, i, col, val, fmt=fmts.get(col))
autowidth(ws_led, [11, 15, 9, 12, 10, 30, 9, 12, 9, 12, 10, 11, 9, 10, 10, 11,
                    10, 10, 12, 9, 12, 9, 10, 12, 12, 12, 12, 11, 10, 11, 34])
wrap_all(ws_led)
print("ledger sheet done")

# ---- Sheet SKU档案与阵地排期 ----
ws = ws_sku
ws.cell(row=1, column=1, value=f"{ENTITY} · 活动SKU档案（{len(SKUS)}个）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=16)
for ccol, h in enumerate(["SKU编码", "SKU名称", "品类编码", "品类名称", "SKU角色", "标准售价元",
                          "成本价元", "供货底价元", "券后毛利率基准", "目标日均销量件",
                          "期初库存件", "活跃起日", "活跃止日", "阵地组合", "安全库存天数", "备注"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for ri, s in enumerate(SKUS, 4):
    vals = [s["code"], s["name"], s["cat"], CAT_BY_CODE[s["cat"]][1],
            ROLE_BY_CODE[s["role"]][1], s["price"], s["cost"], s["floor"], s["margin"],
            s["daily"], SKU_OPENING[s["code"]], DAYS[s["wstart"]].isoformat(),
            DAYS[s["wend"]].isoformat(), s["combo"], s["safe"],
            "清仓款" if s["role"] == "CLEAR" else "常规"]
    fmts = {6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: PCT4_FMT, 11: INT_FMT,
            12: DATE_FMT, 13: DATE_FMT, 15: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
autowidth(ws, [10, 32, 9, 12, 9, 11, 11, 11, 13, 12, 11, 11, 11, 16, 12, 10])
wrap_all(ws)
# 阵地日程块
r0 = 40
ws.cell(row=r0 - 1, column=1,
        value=f"{ENTITY} · 三阵地12天排期").font = TITLE_FONT
sched_head = ["阵地编码", "阵地名称", "监控日", "场次/批次编号", "时段", "主题标签", "排期状态"]
for ccol, h in enumerate(sched_head, 1):
    put(ws, r0, ccol, h, bold=True, fill=HDR_FILL)
ri = r0 + 1
for pos in POSITIONS:
    for di, day in enumerate(DAYS):
        ymd = f"{day.year}{day.month:02d}{day.day:02d}"
        if pos[0] == "LIVE":
            for sess, tm in (("A", "12:00-15:00"), ("B", "19:00-23:00")):
                put(ws, ri, 1, pos[0]); put(ws, ri, 2, pos[1]); put(ws, ri, 3, day, fmt=DATE_FMT)
                put(ws, ri, 4, f"ZB-{ymd}-{sess}"); put(ws, ri, 5, tm)
                put(ws, ri, 6, LIVE_THEMES[(di + (0 if sess == "A" else 4)) % len(LIVE_THEMES)])
                put(ws, ri, 7, "正常排期"); ri += 1
        elif pos[0] == "VIDEO":
            put(ws, ri, 1, pos[0]); put(ws, ri, 2, pos[1]); put(ws, ri, 3, day, fmt=DATE_FMT)
            put(ws, ri, 4, f"SP-{ymd}-批次"); put(ws, ri, 5, "全天")
            put(ws, ri, 6, VIDEO_THEMES[di % len(VIDEO_THEMES)]); put(ws, ri, 7, "正常排期"); ri += 1
        else:
            for bt, tm in (("01", "00:00-12:00"), ("02", "12:00-24:00")):
                put(ws, ri, 1, pos[0]); put(ws, ri, 2, pos[1]); put(ws, ri, 3, day, fmt=DATE_FMT)
                put(ws, ri, 4, f"SC-{ymd}-{bt}"); put(ws, ri, 5, tm)
                put(ws, ri, 6, MALL_THEMES[(di + (0 if bt == "01" else 2)) % len(MALL_THEMES)])
                put(ws, ri, 7, "正常排期"); ri += 1
# 阵地组合规则块
r1 = ri + 2
ws.cell(row=r1 - 1, column=1, value=f"{ENTITY} · SKU角色-阵地组合规则").font = TITLE_FONT
for ccol, h in enumerate(["SKU角色", "角色编码", "阵地组合", "组合说明"], 1):
    put(ws, r1, ccol, h, bold=True, fill=HDR_FILL)
ri = r1 + 1
for rc, rn in ROLES:
    put(ws, ri, 1, rn); put(ws, ri, 2, rc)
    put(ws, ri, 3, {"TRAFFIC": "直播间+短视频", "MAIN": "直播间+商城", "PROFIT": "直播间+商城",
                     "IMAGE": "短视频", "CLEAR": "直播间+商城"}[rc])
    put(ws, ri, 4, {"TRAFFIC": "引流款全期双阵地，短视频种草直播承接",
                     "MAIN": "主推款直播间转化+商城货架承接",
                     "PROFIT": "利润款直播间讲解+商城高毛利成交",
                     "IMAGE": "形象款短视频内容种草，不直接强转化",
                     "CLEAR": "清仓款直播间逼单+商城清仓会场"}[rc])
    ri += 1
wrap_all(ws)
print("sku sheet done")

# ---- Sheet SKU日阵地覆盖 ----
ws = ws_cov
cov_head = ["SKU编码", "SKU名称", "品类编码", "品类名称", "SKU角色", "监控日",
            "阵地组合", "活跃阵地数", "当日GMV元", "当日订单数", "当日佣金金额元", "当日净毛利额元",
            "含直播间标记", "含短视频标记", "含商城标记"]
for ccol, h in enumerate(cov_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1,
        value=f"{ENTITY} · SKU日阵地覆盖（{N_SKU_DAYS}个SKU×日组合）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cov_head))
for ri, (di, si) in enumerate(SKU_DAYS, V_FIRST):
    s = SKUS[si]
    a = SKU_DAY_AGG[(di, si)]
    day = DAYS[di]
    combo = s["combo"]
    vals = [
        s["code"], s["name"], s["cat"], CAT_BY_CODE[s["cat"]][1], ROLE_BY_CODE[s["role"]][1],
        day, combo, len(s["fp"]),
        (f"=SUMIFS({RL('P')},{RL('E')},$A{ri},{RL('A')},$F{ri})", a["gmv"]),
        (f"=SUMIFS({RL('N')},{RL('E')},$A{ri},{RL('A')},$F{ri})", a["orders"]),
        (f"=SUMIFS({RL('Y')},{RL('E')},$A{ri},{RL('A')},$F{ri})", a["comm"]),
        (f"=SUMIFS({RL('AA')},{RL('E')},$A{ri},{RL('A')},$F{ri})", a["net"]),
        1 if "直播间" in combo else 0,
        1 if "短视频" in combo else 0,
        1 if "商城" in combo else 0,
    ]
    fmts = {6: DATE_FMT, 8: INT_FMT, 9: NUM2_FMT, 10: INT_FMT, 11: NUM2_FMT, 12: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
autowidth(ws, [10, 30, 9, 12, 9, 11, 15, 11, 12, 10, 13, 13, 11, 11, 11])
wrap_all(ws)
print("cov sheet done")

# ---- Sheet SKU日库存监控 ----
ws = ws_stk
stk_head = ["SKU编码", "SKU名称", "监控日", "期初库存件", "目标日均销量", "安全库存天数",
            "当日消耗合计件", "期末库存件", "库存覆盖天数", "库存判定"]
for ccol, h in enumerate(stk_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1,
        value=f"{ENTITY} · SKU日库存监控（{N_SKU_DAYS}个SKU×日，SKU共享库存池）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(stk_head))
for ri, (di, si) in enumerate(SKU_DAYS, V_FIRST):
    s = SKUS[si]
    st = SKU_DAY_STOCK[(di, si)]
    sv = SKU_DAY_STOCK_VERDICT[(di, si)]
    day = DAYS[di]
    vals = [
        s["code"], s["name"], day, st["open"], s["daily"], s["safe"],
        (f"=SUMIFS({RL('V')},{RL('E')},$A{ri},{RL('A')},$C{ri})", st["demand"]),
        (f"=D{ri}-G{ri}", st["close"]),
        (f"=IF(E{ri}>0,ROUND(H{ri}/E{ri},1),0)", sv["cover"]),
        (f'=IF(H{ri}<=0,"缺货",IF(H{ri}<E{ri}*F{ri},"预警","正常"))', sv["verdict"]),
    ]
    fmts = {3: DATE_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT,
            9: "0.0"}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
autowidth(ws, [10, 30, 11, 11, 12, 12, 13, 11, 12, 10])
wrap_all(ws)
print("stk sheet done")

# ---- Sheet SKU日价格冲突 ----
ws = ws_prc
prc_head = ["SKU编码", "SKU名称", "监控日", "到手价最低元", "到手价最高元", "供货底价元",
            "价差率", "冲突判定"]
for ccol, h in enumerate(prc_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1,
        value=f"{ENTITY} · SKU日价格冲突监控（{N_SKU_DAYS}个SKU×日）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(prc_head))
for ri, (di, si) in enumerate(SKU_DAYS, V_FIRST):
    s = SKUS[si]
    pd_ = SKU_DAY_PRICE[(di, si)]
    vals = [
        s["code"], s["name"], DAYS[di], pd_["pmin"], pd_["pmax"], pd_["floor"],
        (f"=IF(D{ri}>0,ROUND((E{ri}-D{ri})/D{ri},6),0)", pd_["spread"]),
        (f'=IF(D{ri}<F{ri},"底价冲突",IF(G{ri}>0.1,"价差冲突","—"))', pd_["verdict"]),
    ]
    fmts = {3: DATE_FMT, 4: NUM2_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: RATIO6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
autowidth(ws, [10, 30, 11, 12, 12, 11, 10, 12])
wrap_all(ws)
print("prc sheet done")

# ---- 日×阵地 聚合与 SKU日计数（供交付物公式缓存）----
DP_AGG = {(di, pos): agg_rows([r for r in ROWS if r["di"] == di and r["pos"] == pos])
          for di in range(PERIOD_DAYS) for pos in POS_CODES}
ROLE_DAY_SKUCOUNT = {(di, role): sum(1 for (dd, si) in SKU_DAYS
                                    if dd == di and SKUS[si]["role"] == role)
                     for di in range(PERIOD_DAYS) for role in ROLE_CODES}
DAY_CONS = {di: sum(DEMAND[(di, si)] for (dd, si) in SKU_DAYS if dd == di)
            for di in range(PERIOD_DAYS)}
assert sum(DAY_CONS.values()) == TOTAL_CONS

# ---- Sheet 每日健康评分 ----
ws = ws_day
day_head = ["监控日", "活跃SKU数", "GMV合计元", "订单合计", "佣金合计元", "净毛利合计元",
            "净毛利率", "千川承接率", "点击转化率", "流量承接得分", "券后净毛利得分",
            "库存预警SKU日数", "库存安全得分", "价格冲突SKU日数", "价格冲突得分",
            "阵地互补得分", "角色覆盖分", "综合健康评分", "健康分级", "当日库存消耗合计件"]
for ccol, h in enumerate(day_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 每日货盘健康评分（{PERIOD_DAYS}天，权重：角色20/承接20/毛利25/库存15/冲突10/互补10）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(day_head))
for ri, di in enumerate(range(PERIOD_DAYS), D_FIRST):
    dc = DAY_CELL[di]
    cr = P_FIRST + di * len(PAIR_LIST)          # 该日3个阵地对行
    f_b = f"{COV}!$F${V_FIRST}:${V_LAST}"
    lp = f"{LED}!$P${L_FIRST}:${L_LAST}"
    la = f"{LED}!$A${L_FIRST}:${L_LAST}"
    ln = f"{LED}!$N${L_FIRST}:${L_LAST}"
    ll = f"{LED}!$L${L_FIRST}:${L_LAST}"
    lm = f"{LED}!$M${L_FIRST}:${L_LAST}"
    ly = f"{LED}!$Y${L_FIRST}:${L_LAST}"
    laa = f"{LED}!$AA${L_FIRST}:${L_LAST}"
    sc = f"{STK}!$C${V_FIRST}:${V_LAST}"
    sj = f"{STK}!$J${V_FIRST}:${V_LAST}"
    sg = f"{STK}!$G${V_FIRST}:${V_LAST}"
    pc = f"{PRC}!$C${V_FIRST}:${V_LAST}"
    ph = f"{PRC}!$H${V_FIRST}:${V_LAST}"
    ra = f"{ROLE}!$A${R_FIRST}:${R_LAST}"
    rj = f"{ROLE}!$J${R_FIRST}:${R_LAST}"
    vals = [
        DAYS[di],
        (f"=COUNTIFS({f_b},$A{ri})", dc["B"]),
        (f"=SUMIFS({lp},{la},$A{ri})", dc["C"]),
        (f"=SUMIFS({ln},{la},$A{ri})", dc["D"]),
        (f"=SUMIFS({ly},{la},$A{ri})", dc["E"]),
        (f"=SUMIFS({laa},{la},$A{ri})", dc["F"]),
        (f"=IF(C{ri}>0,ROUND(F{ri}/C{ri},6),0)", dc["G"]),
        (f"=IF(SUMIFS({ll},{la},$A{ri})>0,"
         f"ROUND(SUMIFS({ln},{la},$A{ri},{ll},\">0\")/SUMIFS({ll},{la},$A{ri}),6),0)", dc["H"]),
        (f"=IF(SUMIFS({lm},{la},$A{ri})>0,"
         f"ROUND(SUMIFS({ln},{la},$A{ri})/SUMIFS({lm},{la},$A{ri}),6),0)", dc["I"]),
        (f"=ROUND(0.6*MIN(100,H{ri}/0.008*100)+0.4*MIN(100,I{ri}/0.03*100),1)", dc["J"]),
        (f"=ROUND(MIN(100,G{ri}/0.18*100),1)", dc["K"]),
        (f"=COUNTIFS({sc},$A{ri},{sj},\"预警\")+COUNTIFS({sc},$A{ri},{sj},\"缺货\")", dc["L"]),
        (f"=MAX(0,ROUND(100-L{ri}/B{ri}*150,1))", dc["M"]),
        (f"=COUNTIFS({pc},$A{ri},{ph},\"价差冲突\")+COUNTIFS({pc},$A{ri},{ph},\"底价冲突\")", dc["N"]),
        (f"=MAX(0,ROUND(100-N{ri}*8,1))", dc["O"]),
        (f"=ROUND(AVERAGE({COMP}!$F${cr}:{COMP}!$F${cr + 2})*100,1)", dc["P"]),
        (f"=ROUND(COUNTIFS({ra},$A{ri},{rj},\"覆盖\")/5*100,1)", dc["Q"]),
        (f"=ROUND(0.2*Q{ri}+0.2*J{ri}+0.25*K{ri}+0.15*M{ri}+0.1*O{ri}+0.1*P{ri},1)", dc["R"]),
        (f'=IF(R{ri}>=85,"健康",IF(R{ri}>=75,"关注",IF(R{ri}>=60,"预警","危险")))', dc["S"]),
        (f"=SUMIFS({sg},{sc},$A{ri})", DAY_CONS[di]),
    ]
    fmts = {1: DATE_FMT, 2: INT_FMT, 3: NUM2_FMT, 4: INT_FMT, 5: NUM2_FMT, 6: NUM2_FMT,
            7: PCT6_FMT, 8: PCT6_FMT, 9: PCT6_FMT, 10: "0.0", 11: "0.0", 12: INT_FMT,
            13: "0.0", 14: INT_FMT, 15: "0.0", 16: "0.0", 17: "0.0", 18: "0.0", 20: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
# 合计/均值行
ar = D_LAST + 1
put(ws, ar, 1, "合计/均值", bold=True)
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None),
        (f"=SUM(C{D_FIRST}:C{D_LAST})", TOTAL_GMV, NUM2_FMT),
        (f"=SUM(D{D_FIRST}:D{D_LAST})", TOTAL_ORDERS, INT_FMT),
        (f"=SUM(E{D_FIRST}:E{D_LAST})", TOTAL_COMM, NUM2_FMT),
        (f"=SUM(F{D_FIRST}:F{D_LAST})", TOTAL_NET, NUM2_FMT),
        (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None),
        (f"=SUM(L{D_FIRST}:L{D_LAST})", sum(DAY_CELL[di]["L"] for di in range(PERIOD_DAYS)), INT_FMT),
        (None, None, None),
        (f"=SUM(N{D_FIRST}:N{D_LAST})", sum(DAY_CELL[di]["N"] for di in range(PERIOD_DAYS)), INT_FMT),
        (None, None, None),
        (f"=ROUND(AVERAGE(P{D_FIRST}:P{D_LAST}),1)",
         xl_round(sum(DAY_CELL[di]["P"] for di in range(PERIOD_DAYS)) / PERIOD_DAYS, 1), "0.0"),
        (f"=ROUND(AVERAGE(Q{D_FIRST}:Q{D_LAST}),1)",
         xl_round(sum(DAY_CELL[di]["Q"] for di in range(PERIOD_DAYS)) / PERIOD_DAYS, 1), "0.0"),
        (f"=ROUND(AVERAGE(R{D_FIRST}:R{D_LAST}),1)",
         xl_round(sum(DAY_CELL[di]["R"] for di in range(PERIOD_DAYS)) / PERIOD_DAYS, 1), "0.0"),
        (None, None, None),
        (f"=SUM(T{D_FIRST}:T{D_LAST})", TOTAL_CONS, INT_FMT),
], 1):
    if f:
        put(ws, ar, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws, ar, col, "", bold=True)
autowidth(ws, [11, 9, 12, 9, 12, 12, 10, 10, 10, 10, 12, 12, 10, 12, 10, 10, 10, 10, 10, 12])
wrap_all(ws)
print("day score sheet done")

# ---- Sheet 角色覆盖分析 ----
ws = ws_role
role_head = ["监控日", "角色编码", "角色名称", "在售SKU数", "当日GMV元", "当日订单数",
             "当日佣金金额元", "当日净毛利额元", "GMV占比", "覆盖标记"]
for ccol, h in enumerate(role_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 货盘角色覆盖分析（{PERIOD_DAYS}天×{N_ROLES}角色）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(role_head))
ri = R_FIRST
for di in range(PERIOD_DAYS):
    day = DAYS[di]
    day_gmv = float(DAY_AGG[di]["gmv"])
    for role in ROLE_CODES:
        a = ROLE_DAY_AGG[(di, role)]
        cnt = ROLE_DAY_SKUCOUNT[(di, role)]
        vals = [
            day, role, ROLE_BY_CODE[role][1],
            (f"=COUNTIFS({COV}!$F${V_FIRST}:${V_LAST},$A{ri},{COV}!$E${V_FIRST}:${V_LAST},$B{ri})", cnt),
            (f"=SUMIFS({COV}!$I${V_FIRST}:${V_LAST},{COV}!$F${V_FIRST}:${V_LAST},$A{ri},{COV}!$E${V_FIRST}:${V_LAST},$B{ri})", a["gmv"]),
            (f"=SUMIFS({COV}!$J${V_FIRST}:${V_LAST},{COV}!$F${V_FIRST}:${V_LAST},$A{ri},{COV}!$E${V_FIRST}:${V_LAST},$B{ri})", a["orders"]),
            (f"=SUMIFS({COV}!$K${V_FIRST}:${V_LAST},{COV}!$F${V_FIRST}:${V_LAST},$A{ri},{COV}!$E${V_FIRST}:${V_LAST},$B{ri})", a["comm"]),
            (f"=SUMIFS({COV}!$L${V_FIRST}:${V_LAST},{COV}!$F${V_FIRST}:${V_LAST},$A{ri},{COV}!$E${V_FIRST}:${V_LAST},$B{ri})", a["net"]),
            (f"=IF(SUMIFS({COV}!$I${V_FIRST}:${V_LAST},{COV}!$F${V_FIRST}:${V_LAST},$A{ri})>0,"
             f"ROUND(E{ri}/SUMIFS({COV}!$I${V_FIRST}:${V_LAST},{COV}!$F${V_FIRST}:${V_LAST},$A{ri}),6),0)",
             xl_round_div(float(a["gmv"]), day_gmv, 6) if day_gmv > 0 else 0.0),
            (f'=IF(D{ri}>0,"覆盖","缺失")', "覆盖" if cnt > 0 else "缺失"),
        ]
        fmts = {1: DATE_FMT, 4: INT_FMT, 5: NUM2_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: NUM2_FMT,
                9: PCT6_FMT}
        for col, val in enumerate(vals, 1):
            put(ws, ri, col, val, fmt=fmts.get(col))
        ri += 1
autowidth(ws, [11, 10, 10, 10, 12, 10, 13, 13, 10, 10])
wrap_all(ws)
print("role sheet done")

# ---- Sheet 流量承接与毛利分析 ----
ws = ws_flow
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 阵地维度流量承接与佣金后毛利").font = TITLE_FONT
# Block1 阵地汇总
for ccol, h in enumerate(["阵地编码", "阵地名称", "监控行数", "千川UV合计", "点击量合计",
                          "订单合计", "GMV合计元", "佣金合计元", "券后毛利合计元",
                          "千川消耗合计元", "净毛利合计元", "千川承接率", "点击转化率",
                          "净毛利率", "库存消耗合计件"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for ri, pos in enumerate(POS_CODES, 4):
    a = POS_AGG[pos]
    pname = POS_BY_CODE[pos][1]
    lp = f"{LED}!$C${L_FIRST}:${L_LAST}"
    vals = [
        pos, pname,
        (f"=COUNTIFS({lp},$A{ri})", a["n"]),
        (f"=SUMIFS({LED}!$L${L_FIRST}:${L_LAST},{lp},$A{ri})", a["uv"]),
        (f"=SUMIFS({LED}!$M${L_FIRST}:${L_LAST},{lp},$A{ri})", a["clicks"]),
        (f"=SUMIFS({LED}!$N${L_FIRST}:${L_LAST},{lp},$A{ri})", a["orders"]),
        (f"=SUMIFS({LED}!$P${L_FIRST}:${L_LAST},{lp},$A{ri})", a["gmv"]),
        (f"=SUMIFS({LED}!$Y${L_FIRST}:${L_LAST},{lp},$A{ri})", a["comm"]),
        (f"=SUMIFS({LED}!$Z${L_FIRST}:${L_LAST},{lp},$A{ri})", a["margin"]),
        (f"=SUMIFS({LED}!$S${L_FIRST}:${L_LAST},{lp},$A{ri})", a["qc"]),
        (f"=SUMIFS({LED}!$AA${L_FIRST}:${L_LAST},{lp},$A{ri})", a["net"]),
        (f"=IF(D{ri}>0,ROUND(F{ri}/D{ri},6),0)",
         xl_round_div(a["orders"], a["uv"], 6) if a["uv"] > 0 else 0.0),
        (f"=IF(E{ri}>0,ROUND(F{ri}/E{ri},6),0)",
         xl_round_div(a["orders"], a["clicks"], 6) if a["clicks"] > 0 else 0.0),
        (f"=IF(G{ri}>0,ROUND(K{ri}/G{ri},6),0)",
         xl_round_div(float(a["net"]), float(a["gmv"]), 6) if a["gmv"] > 0 else 0.0),
        (f"=SUMIFS({LED}!$V${L_FIRST}:${L_LAST},{lp},$A{ri})", a["cons"]),
    ]
    fmts = {3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: NUM2_FMT,
            9: NUM2_FMT, 10: NUM2_FMT, 11: NUM2_FMT, 12: PCT6_FMT, 13: PCT6_FMT,
            14: PCT6_FMT, 15: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
# Block2 日×阵地明细
r0 = 11
ws.cell(row=r0, column=1, value=f"{ENTITY} · 日×阵地经营明细（{PERIOD_DAYS}天×{len(POS_CODES)}阵地）").font = TITLE_FONT
r1 = r0 + 2
for ccol, h in enumerate(["监控日", "阵地编码", "监控行数", "千川UV", "点击量", "订单数",
                          "GMV元", "佣金金额元", "净毛利额元", "库存消耗件"], 1):
    put(ws, r1, ccol, h, bold=True, fill=HDR_FILL)
ri = r1 + 1
for di in range(PERIOD_DAYS):
    for pos in POS_CODES:
        a = DP_AGG[(di, pos)]
        la2 = f"{LED}!$A${L_FIRST}:${L_LAST}"
        lc2 = f"{LED}!$C${L_FIRST}:${L_LAST}"
        vals = [
            DAYS[di], pos,
            (f"=COUNTIFS({la2},$A{ri},{lc2},$B{ri})", a["n"]),
            (f"=SUMIFS({LED}!$L${L_FIRST}:${L_LAST},{la2},$A{ri},{lc2},$B{ri})", a["uv"]),
            (f"=SUMIFS({LED}!$M${L_FIRST}:${L_LAST},{la2},$A{ri},{lc2},$B{ri})", a["clicks"]),
            (f"=SUMIFS({LED}!$N${L_FIRST}:${L_LAST},{la2},$A{ri},{lc2},$B{ri})", a["orders"]),
            (f"=SUMIFS({LED}!$P${L_FIRST}:${L_LAST},{la2},$A{ri},{lc2},$B{ri})", a["gmv"]),
            (f"=SUMIFS({LED}!$Y${L_FIRST}:${L_LAST},{la2},$A{ri},{lc2},$B{ri})", a["comm"]),
            (f"=SUMIFS({LED}!$AA${L_FIRST}:${L_LAST},{la2},$A{ri},{lc2},$B{ri})", a["net"]),
            (f"=SUMIFS({LED}!$V${L_FIRST}:${L_LAST},{la2},$A{ri},{lc2},$B{ri})", a["cons"]),
        ]
        fmts = {1: DATE_FMT, 3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT,
                7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: INT_FMT}
        for col, val in enumerate(vals, 1):
            put(ws, ri, col, val, fmt=fmts.get(col))
        ri += 1
autowidth(ws, [10, 12, 10, 11, 10, 10, 12, 12, 12, 13, 12, 11, 11, 11, 12])
wrap_all(ws)
print("flow sheet done")

# ---- Sheet 阵地互补性分析 ----
ws = ws_cmp
# 阵地对 -> (名称, COV标记列M/N/O 对应的两个标记列号)
PAIR_FLAG_COL = {("LIVE", "VIDEO"): (13, 14), ("LIVE", "MALL"): (13, 15),
                 ("VIDEO", "MALL"): (14, 15)}
PAIR_CODE = {("LIVE", "VIDEO"): "LV", ("LIVE", "MALL"): "LM", ("VIDEO", "MALL"): "VM"}
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 阵地互补性分析（{PERIOD_DAYS}天×{len(PAIR_LIST)}组阵地对）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
for ccol, h in enumerate(["监控日", "阵地对", "交集SKU日数", "并集SKU日数", "重叠率", "互补度"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ri = P_FIRST
for di in range(PERIOD_DAYS):
    for p in PAIR_LIST:
        pm = PAIR_DAY[(di, p)]
        c1, c2 = PAIR_FLAG_COL[p]
        col1 = get_column_letter(c1)
        col2 = get_column_letter(c2)
        cf = f"{COV}!$F${V_FIRST}:${V_LAST}"
        g1 = f"{COV}!${col1}${V_FIRST}:${col1}${V_LAST}"
        g2 = f"{COV}!${col2}${V_FIRST}:${col2}${V_LAST}"
        e_val = xl_round_div(pm["inter"], pm["union"], 6) if pm["union"] > 0 else 0.0
        f_val = xl_round(1.0 - e_val, 6)
        vals = [
            DAYS[di], PAIR_NAME[p],
            (f"=COUNTIFS({cf},$A{ri},{g1},1,{g2},1)", pm["inter"]),
            (f"=COUNTIFS({cf},$A{ri},{g1},1)+COUNTIFS({cf},$A{ri},{g2},1)"
             f"-COUNTIFS({cf},$A{ri},{g1},1,{g2},1)", pm["union"]),
            (f"=IF(D{ri}>0,ROUND(C{ri}/D{ri},6),0)", e_val),
            (f"=ROUND(1-E{ri},6)", f_val),
        ]
        fmts = {1: DATE_FMT, 3: INT_FMT, 4: INT_FMT, 5: RATIO6_FMT, 6: RATIO6_FMT}
        for col, val in enumerate(vals, 1):
            put(ws, ri, col, val, fmt=fmts.get(col))
        ri += 1
# 期间汇总块
r0 = ri + 1
ws.cell(row=r0, column=1, value=f"{ENTITY} · 阵地对期间互补性汇总").font = TITLE_FONT
for ccol, h in enumerate(["阵地对", "期间交集SKU日合计", "期间并集SKU日合计", "期间重叠率", "期间互补度"], 1):
    put(ws, r0 + 1, ccol, h, bold=True, fill=HDR_FILL)
ri = r0 + 2
for p in PAIR_LIST:
    pt = PAIR_TOTAL[p]
    pname = PAIR_NAME[p]
    e_val = xl_round_div(pt["inter"], pt["union"], 6) if pt["union"] > 0 else 0.0
    f_val = xl_round(1.0 - e_val, 6)
    vals = [
        pname,
        (f'=SUMIF($B${P_FIRST}:$B${P_LAST},"{pname}",$C${P_FIRST}:$C${P_LAST})', pt["inter"]),
        (f'=SUMIF($B${P_FIRST}:$B${P_LAST},"{pname}",$D${P_FIRST}:$D${P_LAST})', pt["union"]),
        (f"=IF(C{ri}>0,ROUND(B{ri}/C{ri},6),0)", e_val),
        (f"=ROUND(1-D{ri},6)", f_val),
    ]
    fmts = {2: INT_FMT, 3: INT_FMT, 4: RATIO6_FMT, 5: RATIO6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
    ri += 1
COMP_PERIOD_ROWS = {PAIR_NAME[p]: ri - len(PAIR_LIST) + PAIR_LIST.index(p)
                    for p in PAIR_LIST}
autowidth(ws, [11, 16, 13, 13, 10, 10])
wrap_all(ws)
print("comp sheet done")

# ---- Sheet 调整清单与次日排品 ----
ws = ws_adv
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 双12货盘下播后调整清单与次日排品建议").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
ws.cell(row=2, column=1,
        value="口径：问题与建议由每日健康评分分项、SKU日库存判定、SKU日价格冲突判定与角色覆盖逐项触发；"
              "SKU编码与判定值可回查「SKU日库存监控」「SKU日价格冲突」「每日健康评分」工作表。").font = NOTE_FONT
ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=6)


def day_advice(di):
    """返回 (主要问题, 下播后调整项, 次日排品建议) 三段文本。"""
    dc = DAY_CELL[di]
    dm = DAY_METRICS[di]
    problems, adjusts, nexts = [], [], []
    missing = [r for r in ROLE_CODES if r not in DAY_ACTIVE_ROLES[di]]
    if missing:
        names = "、".join(ROLE_BY_CODE[r][1] for r in missing)
        problems.append(f"角色覆盖缺失{names}（{len(DAY_ACTIVE_ROLES[di])}/5）")
        adjusts.append(f"次日排品补齐{names}角色SKU，避免货盘结构单一")
    warn_pairs = [(si, SKU_DAY_STOCK_VERDICT[(di, si)], SKU_DAY_STOCK[(di, si)]["close"])
                  for (dd, si) in SKU_DAYS
                  if dd == di and SKU_DAY_STOCK_VERDICT[(dd, si)]["verdict"] in ("预警", "缺货")]
    if warn_pairs:
        problems.append(f"库存预警{len(warn_pairs)}个SKU日（含缺货）")
        adjusts.append("对覆盖天数不足安全天数的SKU启动补货评估；缺货SKU次日下架或替换同价位SKU")
        worst = sorted(warn_pairs, key=lambda t: (t[1]["cover"], t[2]))[:3]
        nexts.append("库存处置：" + "、".join(
            f"{SKUS[si]['code']}({v['verdict']},覆盖{v['cover']}天)" for si, v, _ in worst))
    conf_pairs = [(si, SKU_DAY_PRICE[(di, si)])
                  for (dd, si) in SKU_DAYS
                  if dd == di and SKU_DAY_PRICE[(dd, si)]["verdict"] != "—"]
    if conf_pairs:
        problems.append(f"价格冲突{len(conf_pairs)}个SKU日")
        adjusts.append("统一冲突SKU各阵地到手价口径；清仓款设置渠道专属价避免直播间深折传导商城")
        nexts.append("价格治理：" + "、".join(SKUS[si]["code"] for si, _ in conf_pairs[:3]))
    if dc["J"] < 70:
        problems.append(f"流量承接得分{dc['J']:.1f}偏低")
        adjusts.append("千川流量向承接率高的SKU与坑位倾斜，压低低效投放时长")
    if dc["K"] < 70:
        problems.append(f"净毛利得分{dc['K']:.1f}偏低")
        adjusts.append("提高券后毛利率坑位占比，压降达人佣金率偏高的坑位")
    if dc["O"] < 80 and not conf_pairs:
        problems.append(f"价格冲突得分{dc['O']:.1f}偏低")
        adjusts.append("复核各阵地券后口径，提前消除潜在价差")
    if dc["P"] < 70:
        problems.append(f"阵地互补得分{dc['P']:.1f}偏低")
        adjusts.append("检查SKU阵地组合重叠，错峰排品提升阵地互补")
    if not problems:
        problems.append("无显著异常")
        adjusts.append("维持当日排品结构，关注库存水位与价格口径")
    # 次日排品：角色窗口变化 + 重点SKU
    if di + 1 < PERIOD_DAYS:
        new_roles = DAY_ACTIVE_ROLES[di + 1] - DAY_ACTIVE_ROLES[di]
        lost_roles = DAY_ACTIVE_ROLES[di] - DAY_ACTIVE_ROLES[di + 1]
        if new_roles:
            nexts.append("次日新增" + "/".join(ROLE_BY_CODE[r][1] for r in new_roles) + "角色排品")
            for r in sorted(new_roles):
                cand = [si for (dd, si) in SKU_DAYS if dd == di + 1 and SKUS[si]["role"] == r]
                if cand:
                    top = max(cand, key=lambda si: SKUS[si]["daily"])
                    nexts.append(f"  └ {SKUS[top]['code']} {SKUS[top]['name'][:14]}（{ROLE_BY_CODE[r][1]}）")
        if lost_roles:
            nexts.append("次日" + "/".join(ROLE_BY_CODE[r][1] for r in lost_roles) + "角色退出排期（窗口结束）")
    else:
        nexts.append("双12活动结束，输出全期复盘并沉淀次月排品模板")
    return "；".join(problems), "；".join(adjusts), "\n".join(nexts)


r0 = 4
for ccol, h in enumerate(["监控日", "综合评分", "健康分级", "主要问题", "下播后调整项", "次日排品建议"], 1):
    put(ws, r0, ccol, h, bold=True, fill=HDR_FILL)
ri = r0 + 1
for di in range(PERIOD_DAYS):
    prob, adj, nxt = day_advice(di)
    vals = [DAYS[di], DAY_CELL[di]["R"], DAY_CELL[di]["S"], prob, adj, nxt]
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=DATE_FMT if col == 1 else ("0.0" if col == 2 else None))
    ri += 1
ADV_DAY_LAST = ri - 1
# 库存预警清单
r0 = ri + 2
ws.cell(row=r0, column=1, value=f"{ENTITY} · 库存预警与缺货SKU日清单（{PERIOD_DAYS}天全量）").font = TITLE_FONT
ws.merge_cells(start_row=r0, start_column=1, end_row=r0, end_column=8)
r1 = r0 + 2
for ccol, h in enumerate(["SKU编码", "SKU名称", "监控日", "期末库存件", "库存覆盖天数", "库存判定", "SKU角色", "处置建议"], 1):
    put(ws, r1, ccol, h, bold=True, fill=HDR_FILL)
warn_rows = [(di, si) for (di, si) in SKU_DAYS
             if SKU_DAY_STOCK_VERDICT[(di, si)]["verdict"] in ("预警", "缺货")]
warn_rows.sort(key=lambda t: (SKU_DAY_STOCK_VERDICT[t]["cover"], DAYS[t[0]]))
ri = r1 + 1
for di, si in warn_rows:
    s = SKUS[si]
    sv = SKU_DAY_STOCK_VERDICT[(di, si)]
    st = SKU_DAY_STOCK[(di, si)]
    if sv["verdict"] == "缺货":
        act = "次日下架止损或紧急补货，恢复销售前不排入直播讲解坑"
    elif s["role"] == "CLEAR":
        act = "清仓款见底属预期，监控清仓进度并准备末端清仓会场"
    else:
        act = "评估补货或下调排品权重，覆盖天数<3天的SKU优先处理"
    vals = [s["code"], s["name"], DAYS[di], st["close"], sv["cover"], sv["verdict"],
            ROLE_BY_CODE[s["role"]][1], act]
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val,
            fmt=DATE_FMT if col == 3 else (INT_FMT if col == 4 else ("0.0" if col == 5 else None)))
    ri += 1
ADV_STK_LAST = ri - 1
# 价格冲突清单
r0 = ri + 2
ws.cell(row=r0, column=1, value=f"{ENTITY} · 价格冲突SKU日清单（{PERIOD_DAYS}天全量）").font = TITLE_FONT
ws.merge_cells(start_row=r0, start_column=1, end_row=r0, end_column=9)
r1 = r0 + 2
for ccol, h in enumerate(["SKU编码", "SKU名称", "监控日", "到手价最低元", "到手价最高元",
                          "价差率", "冲突判定", "涉及阵地", "处置建议"], 1):
    put(ws, r1, ccol, h, bold=True, fill=HDR_FILL)
conf_rows = [(di, si) for (di, si) in SKU_DAYS if SKU_DAY_PRICE[(di, si)]["verdict"] != "—"]
conf_rows.sort(key=lambda t: (SKUS[t[1]]["code"], DAYS[t[0]]))
ri = r1 + 1
for di, si in conf_rows:
    s = SKUS[si]
    pd_ = SKU_DAY_PRICE[(di, si)]
    poss = sorted({r["pos_name"] for r in ROWS if r["di"] == di and r["si"] == si})
    if pd_["verdict"] == "底价冲突":
        act = "直播间/短视频折扣让利压至供货底价之下，收紧折扣或上调底价管控"
    else:
        act = "统一各阵地券后到手价口径，跨阵地价差控制在10%以内"
    vals = [s["code"], s["name"], DAYS[di], pd_["pmin"], pd_["pmax"], pd_["spread"],
            pd_["verdict"], "、".join(poss), act]
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val,
            fmt=DATE_FMT if col == 3 else (NUM2_FMT if col in (4, 5) else (RATIO6_FMT if col == 6 else None)))
    ri += 1
ADV_PRC_LAST = ri - 1
# 阵地层面运营建议
r0 = ri + 2
ws.cell(row=r0, column=1, value=f"{ENTITY} · 阵地层面运营建议").font = TITLE_FONT
live_a = POS_AGG["LIVE"]
vid_a = POS_AGG["VIDEO"]
mall_a = POS_AGG["MALL"]
adv_notes = [
    f"1. 直播间：全期GMV {float(live_a['gmv']):,.2f}元、订单{live_a['orders']:,}单、净毛利{float(live_a['net']):,.2f}元，"
    f"承担主要转化与毛利；千川承接率{pct6_percent(live_a['orders'], live_a['uv'])}，投放向高承接SKU集中。",
    f"2. 短视频：全期GMV {float(vid_a['gmv']):,.2f}元、订单{vid_a['orders']:,}单，承担种草与长尾承接；"
    f"形象款仅在短视频阵地排期（12-04起），点击转化率{pct6_percent(vid_a['orders'], vid_a['clicks'])}。",
    f"3. 商城：全期GMV {float(mall_a['gmv']):,.2f}元、订单{mall_a['orders']:,}单、净毛利{float(mall_a['net']):,.2f}元，"
    "承担货架承接与搜索收割；千川UV=0属正常（无投放），关注货架坑点击转化。",
    f"4. 阵地互补：直播间×短视频重叠率最低（引流款双阵地承接、其余角色不重叠），"
    f"短视频×商城互补度最高；排品时避免同SKU同日多阵地重复讲解。",
    "5. 价格治理：清仓款直播间深折与商城标价价差是主要冲突来源，建议清仓期设置渠道专属券后价。",
]
for i, t in enumerate(adv_notes):
    c = ws.cell(row=r0 + 1 + i, column=1, value=t)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=r0 + 1 + i, start_column=1, end_row=r0 + 1 + i, end_column=9)
autowidth(ws, [10, 30, 11, 14, 40, 60])
wrap_all(ws)
print("adv sheet done")

# ---- Sheet 归集闭合校验 ----
ws = ws_cls
cls_head = ["校验项目", "明细层", "SKU日层", "日层", "阵地层", "角色层",
            "最大绝对差", "判定"]
for ccol, h in enumerate(cls_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 货盘监控归集闭合校验（五层归集）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cls_head))
# 层定义：B=明细台账 C=SKU日覆盖 D=每日评分 E=阵地承接 F=角色覆盖
# 行: (项目, [(列号,公式,缓存,fmt)...], diff公式, diff缓存, diff_fmt)
CLS_ROWS = [
    ("SKU日覆盖数",
     [(3, f"=COUNTA({COV}!$A${V_FIRST}:${V_LAST})", N_SKU_DAYS, INT_FMT),
      (4, f"=SUM({DAY}!$B${D_FIRST}:${D_LAST})", N_SKU_DAYS, INT_FMT),
      (6, f"=SUM({ROLE}!$D${R_FIRST}:${R_LAST})", N_SKU_DAYS, INT_FMT)],
     f"=MAX(ABS(C{{r}}-D{{r}}),ABS(C{{r}}-F{{r}}),ABS(D{{r}}-F{{r}}))", 0, INT_FMT),
    ("GMV合计元",
     [(2, f"=SUM({RL('P')})", TOTAL_GMV, NUM2_FMT),
      (3, f"=SUM({COV}!$I${V_FIRST}:${V_LAST})", TOTAL_GMV, NUM2_FMT),
      (4, f"=SUM({DAY}!$C${D_FIRST}:${D_LAST})", TOTAL_GMV, NUM2_FMT),
      (5, f"=SUM({FLOW}!$G$4:$G$6)", TOTAL_GMV, NUM2_FMT),
      (6, f"=SUM({ROLE}!$E${R_FIRST}:${R_LAST})", TOTAL_GMV, NUM2_FMT)],
     f"=ROUND(MAX(ABS(B{{r}}-C{{r}}),ABS(B{{r}}-D{{r}}),ABS(B{{r}}-E{{r}}),ABS(B{{r}}-F{{r}})),2)",
     Decimal("0"), NUM2_FMT),
    ("订单合计",
     [(2, f"=SUM({RL('N')})", TOTAL_ORDERS, INT_FMT),
      (3, f"=SUM({COV}!$J${V_FIRST}:${V_LAST})", TOTAL_ORDERS, INT_FMT),
      (4, f"=SUM({DAY}!$D${D_FIRST}:${D_LAST})", TOTAL_ORDERS, INT_FMT),
      (5, f"=SUM({FLOW}!$F$4:$F$6)", TOTAL_ORDERS, INT_FMT),
      (6, f"=SUM({ROLE}!$F${R_FIRST}:${R_LAST})", TOTAL_ORDERS, INT_FMT)],
     f"=MAX(ABS(B{{r}}-C{{r}}),ABS(B{{r}}-D{{r}}),ABS(B{{r}}-E{{r}}),ABS(B{{r}}-F{{r}}))",
     0, INT_FMT),
    ("达人佣金额元",
     [(2, f"=SUM({RL('Y')})", TOTAL_COMM, NUM2_FMT),
      (3, f"=SUM({COV}!$K${V_FIRST}:${V_LAST})", TOTAL_COMM, NUM2_FMT),
      (4, f"=SUM({DAY}!$E${D_FIRST}:${D_LAST})", TOTAL_COMM, NUM2_FMT),
      (5, f"=SUM({FLOW}!$H$4:$H$6)", TOTAL_COMM, NUM2_FMT),
      (6, f"=SUM({ROLE}!$G${R_FIRST}:${R_LAST})", TOTAL_COMM, NUM2_FMT)],
     f"=ROUND(MAX(ABS(B{{r}}-C{{r}}),ABS(B{{r}}-D{{r}}),ABS(B{{r}}-E{{r}}),ABS(B{{r}}-F{{r}})),2)",
     Decimal("0"), NUM2_FMT),
    ("净毛利额元",
     [(2, f"=SUM({RL('AA')})", TOTAL_NET, NUM2_FMT),
      (3, f"=SUM({COV}!$L${V_FIRST}:${V_LAST})", TOTAL_NET, NUM2_FMT),
      (4, f"=SUM({DAY}!$F${D_FIRST}:${D_LAST})", TOTAL_NET, NUM2_FMT),
      (5, f"=SUM({FLOW}!$K$4:$K$6)", TOTAL_NET, NUM2_FMT),
      (6, f"=SUM({ROLE}!$H${R_FIRST}:${R_LAST})", TOTAL_NET, NUM2_FMT)],
     f"=ROUND(MAX(ABS(B{{r}}-C{{r}}),ABS(B{{r}}-D{{r}}),ABS(B{{r}}-E{{r}}),ABS(B{{r}}-F{{r}})),2)",
     Decimal("0"), NUM2_FMT),
    ("库存消耗件合计",
     [(2, f"=SUM({RL('V')})", TOTAL_CONS, INT_FMT),
      (3, f"=SUM({STK}!$G${V_FIRST}:${V_LAST})", TOTAL_CONS, INT_FMT),
      (4, f"=SUM({DAY}!$T${D_FIRST}:${D_LAST})", TOTAL_CONS, INT_FMT),
      (5, f"=SUM({FLOW}!$O$4:$O$6)", TOTAL_CONS, INT_FMT)],
     f"=MAX(ABS(B{{r}}-C{{r}}),ABS(B{{r}}-D{{r}}),ABS(B{{r}}-E{{r}}))", 0, INT_FMT),
    ("监控明细行数",
     [(2, f"=COUNTA({LED}!$A${L_FIRST}:${L_LAST})", N_ROWS, INT_FMT),
      (5, f"=SUM({FLOW}!$C$4:$C$6)", N_ROWS, INT_FMT)],
     f"=ABS(B{{r}}-E{{r}})", 0, INT_FMT),
]
CLS_LAST = 3 + len(CLS_ROWS)
for idx, (name, cells, diff_f, diff_cache, diff_fmt) in enumerate(CLS_ROWS):
    ri = 4 + idx
    put(ws, ri, 1, name)
    for col, f, cache, fmt in cells:
        put(ws, ri, col, (f, cache), fmt=fmt)
    put(ws, ri, 7, (diff_f.format(r=ri), diff_cache), fmt=diff_fmt)
    put(ws, ri, 8, (f'=IF(G{ri}=0,"闭合","不闭合")', "闭合"))
autowidth(ws, [16, 13, 13, 13, 13, 13, 12, 10])
wrap_all(ws)
print("closure sheet done")

# ---- Sheet 货盘健康结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 双12抖音直播货盘健康监控结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
warn_total = sum(1 for (di, si) in SKU_DAYS
                 if SKU_DAY_STOCK_VERDICT[(di, si)]["verdict"] in ("预警", "缺货"))
conf_total = sum(1 for (di, si) in SKU_DAYS if SKU_DAY_PRICE[(di, si)]["verdict"] != "—")
floor_conf = sum(1 for (di, si) in SKU_DAYS if SKU_DAY_PRICE[(di, si)]["verdict"] == "底价冲突")
spread_conf = conf_total - floor_conf
boundary_cnt = sum(1 for (di, si) in SKU_DAYS
                   if SKU_DAY_STOCK_VERDICT[(di, si)]["cover"] == float(SKUS[si]["safe"]))
min_di = min(range(PERIOD_DAYS), key=lambda d: DAY_CELL[d]["R"])
max_di = max(range(PERIOD_DAYS), key=lambda d: DAY_CELL[d]["R"])
summary_rows = [
    ("监控天数", (f"=DATE({PERIOD_END.year},{PERIOD_END.month},{PERIOD_END.day})"
                 f"-DATE({PERIOD_START.year},{PERIOD_START.month},{PERIOD_START.day})+1",
                 PERIOD_DAYS), "天", "2026-12-01至2026-12-12含首尾"),
    ("活动SKU数", (f"=COUNTA({SKU}!$A$4:$A${3 + len(SKUS)})", len(SKUS)), "个", "附件04SKU档案"),
    ("SKU日覆盖数", (f"=COUNTA({COV}!$A${V_FIRST}:${V_LAST})", N_SKU_DAYS), "个", "SKU×监控日组合"),
    ("监控明细行数", (f"=COUNTA({LED}!$A${L_FIRST}:${L_LAST})", N_ROWS), "行", "SKU×日×阵地台账"),
    ("阵地数", (f"=COUNTA({FLOW}!$A$4:$A$6)", len(POS_CODES)), "个", "直播间/短视频/商城"),
    ("货盘角色数", 5, "类", "引流/主推/利润/形象/清仓"),
    ("GMV合计", (f"=SUM({RL('P')})", TOTAL_GMV), "元", "台账登记口径"),
    ("订单合计", (f"=SUM({RL('N')})", TOTAL_ORDERS), "单", "成交订单数合计"),
    ("达人佣金合计", (f"=SUM({RL('Y')})", TOTAL_COMM), "元", "ROUND(GMV×佣金率,2)逐行加总"),
    ("券后毛利合计", (f"=SUM({RL('Z')})", TOTAL_MARGIN), "元", "ROUND(GMV×券后毛利率,2)逐行加总"),
    ("净毛利合计", (f"=SUM({RL('AA')})", TOTAL_NET), "元", "券后毛利-佣金-千川消耗"),
    ("千川消耗合计", (f"=SUM({RL('S')})", TOTAL_QC), "元", "千川UV×投放单价"),
    ("退货预估合计", (f"=SUM({RL('AB')})", TOTAL_RET), "元", "ROUND(GMV×退货率,2)逐行加总"),
    ("连带销售额合计", (f"=SUM({RL('U')})", TOTAL_ATTACH), "元", "坑位带动关联SKU成交"),
    ("库存消耗合计", (f"=SUM({RL('V')})", TOTAL_CONS), "件", "SKU日需求按阵地权重拆分"),
    ("全期净毛利率", ("=IF(B10>0,ROUND(B14/B10,6),0)",
                    pct6_ratio(TOTAL_NET, TOTAL_GMV)), "比例", "净毛利额÷GMV"),
    ("全期千川承接率", (f"=IF(SUM({RL('L')})>0,"
                       f"ROUND(SUMIFS({RL('N')},{RL('L')},\">0\")/SUM({RL('L')}),6),0)",
                       pct6_ratio(TOTAL_ORDERS - sum(r["orders"] for r in ROWS if r["uv"] == 0), TOTAL_UV)),
     "比例", "千川UV>0行订单÷千川UV"),
    ("全期点击转化率", (f"=IF(SUM({RL('M')})>0,ROUND(SUM({RL('N')})/SUM({RL('M')}),6),0)",
                        pct6_ratio(TOTAL_ORDERS, TOTAL_CLICKS)), "比例", "订单÷点击"),
    ("库存预警SKU日数", (f'=COUNTIFS({STK}!$J${V_FIRST}:${V_LAST},"预警")'
                         f'+COUNTIFS({STK}!$J${V_FIRST}:${V_LAST},"缺货")', warn_total),
     "个", "预警+缺货两档"),
    ("库存缺货SKU日数", (f'=COUNTIFS({STK}!$J${V_FIRST}:${V_LAST},"缺货")',
                        sum(1 for (di, si) in SKU_DAYS if SKU_DAY_STOCK_VERDICT[(di, si)]["verdict"] == "缺货")),
     "个", "期末库存≤0"),
    ("价格冲突SKU日数", (f'=COUNTIFS({PRC}!$H${V_FIRST}:${V_LAST},"价差冲突")'
                         f'+COUNTIFS({PRC}!$H${V_FIRST}:${V_LAST},"底价冲突")', conf_total),
     "个", "价差+底价两档"),
    ("底价冲突SKU日数", (f'=COUNTIFS({PRC}!$H${V_FIRST}:${V_LAST},"底价冲突")', floor_conf),
     "个", "最低到手价<供货底价"),
    ("价差冲突SKU日数", (f'=COUNTIFS({PRC}!$H${V_FIRST}:${V_LAST},"价差冲突")', spread_conf),
     "个", "跨阵地价差率>10%"),
    ("健康天数", (f'=COUNTIF({DAY}!$S${D_FIRST}:${D_LAST},"健康")',
                  SCORE_DIST.get("健康", 0)), "天", "综合评分≥85"),
    ("关注天数", (f'=COUNTIF({DAY}!$S${D_FIRST}:${D_LAST},"关注")',
                  SCORE_DIST.get("关注", 0)), "天", "75≤评分<85"),
    ("预警天数", (f'=COUNTIF({DAY}!$S${D_FIRST}:${D_LAST},"预警")',
                  SCORE_DIST.get("预警", 0)), "天", "60≤评分<75"),
    ("危险天数", (f'=COUNTIF({DAY}!$S${D_FIRST}:${D_LAST},"危险")',
                  SCORE_DIST.get("危险", 0)), "天", "评分<60"),
    ("平均健康评分", (f"=ROUND(AVERAGE({DAY}!$R${D_FIRST}:${D_LAST}),1)",
                     xl_round(sum(DAY_CELL[d]["R"] for d in range(PERIOD_DAYS)) / PERIOD_DAYS, 1)),
     "分", "12天综合评分均值"),
    ("最低评分日", (f"=INDEX({DAY}!$A${D_FIRST}:${D_LAST},"
                    f"MATCH(MIN({DAY}!$R${D_FIRST}:${D_LAST}),{DAY}!$R${D_FIRST}:${D_LAST},0))",
                    excel_serial(DAYS[min_di])), "日期", "综合评分最低日"),
    ("最低健康评分", (f"=MIN({DAY}!$R${D_FIRST}:${D_LAST})", DAY_CELL[min_di]["R"]),
     "分", f"{DAYS[min_di].isoformat()}当日"),
    ("最高评分日", (f"=INDEX({DAY}!$A${D_FIRST}:${D_LAST},"
                    f"MATCH(MAX({DAY}!$R${D_FIRST}:${D_LAST}),{DAY}!$R${D_FIRST}:${D_LAST},0))",
                    excel_serial(DAYS[max_di])), "日期", "综合评分最高日"),
    ("最高健康评分", (f"=MAX({DAY}!$R${D_FIRST}:${D_LAST})", DAY_CELL[max_di]["R"]),
     "分", f"{DAYS[max_di].isoformat()}当日"),
    ("阵地互补度-直播间×短视频",
     (f"={COMP}!$F${COMP_PERIOD_ROWS[PAIR_NAME[('LIVE','VIDEO')]]}",
      xl_round(1.0 - xl_round_div(PAIR_TOTAL[("LIVE", "VIDEO")]["inter"],
                                  PAIR_TOTAL[("LIVE", "VIDEO")]["union"], 6), 6)), "比例", "期间互补度=1-重叠率"),
    ("阵地互补度-直播间×商城",
     (f"={COMP}!$F${COMP_PERIOD_ROWS[PAIR_NAME[('LIVE','MALL')]]}",
      xl_round(1.0 - xl_round_div(PAIR_TOTAL[("LIVE", "MALL")]["inter"],
                                  PAIR_TOTAL[("LIVE", "MALL")]["union"], 6), 6)), "比例", "期间互补度=1-重叠率"),
    ("阵地互补度-短视频×商城",
     (f"={COMP}!$F${COMP_PERIOD_ROWS[PAIR_NAME[('VIDEO','MALL')]]}",
      xl_round(1.0 - xl_round_div(PAIR_TOTAL[("VIDEO", "MALL")]["inter"],
                                  PAIR_TOTAL[("VIDEO", "MALL")]["union"], 6), 6)), "比例", "期间互补度=1-重叠率"),
    ("库存覆盖恰=安全天数SKU日数",
     (f"=SUMPRODUCT(({STK}!$I${V_FIRST}:${V_LAST}={STK}!$F${V_FIRST}:${V_LAST})*1)",
      boundary_cnt), "个", "覆盖天数恰=安全库存天数（含恰压线判例）"),
    ("最大归集闭合差",
     (f"=MAX({CLS}!$G$4:$G${CLS_LAST})", Decimal("0")), "元", "五层归集差异最大值"),
]
# 「全部闭合」行引用「最大归集闭合差」所在行（列表构建完成后才能定位）
_cls_diff_row = 4 + len(summary_rows) - 1
summary_rows.append(
    ("全部闭合", (f"=IF(B{_cls_diff_row}=0,\"是\",\"否\")", "是"), "判定", "闭合差=0即全部闭合"))
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if row[0] in ("最低评分日", "最高评分日"):
                fmt = DATE_FMT
            elif row[0] in ("监控天数", "活动SKU数", "SKU日覆盖数", "监控明细行数",
                            "阵地数", "货盘角色数", "订单合计", "库存消耗合计",
                            "库存预警SKU日数", "库存缺货SKU日数", "价格冲突SKU日数",
                            "底价冲突SKU日数", "价差冲突SKU日数", "健康天数", "关注天数",
                            "预警天数", "危险天数", "库存覆盖恰=安全天数SKU日数"):
                fmt = INT_FMT
            elif row[0] in ("平均健康评分", "最低健康评分", "最高健康评分"):
                fmt = "0.0"
            elif isinstance(val[1], (int, float, Decimal)) and not isinstance(val[1], str):
                fmt = NUM2_FMT if abs(D(val[1])) >= 100 else "0.000000"
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [24, 20, 8, 56])
wrap_all(ws)
print("summary sheet done")

# ============================================================
# 十五、保存交付物并做公式缓存回写与语义复核
# ============================================================
DELIV = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV, exist_ok=True)
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_双12抖音直播货盘健康监控底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核：重读交付物，对公式单元格缓存值做层级一致性核对
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_led_v = wbv["监控明细台账"]
ws_cov_v = wbv["SKU日阵地覆盖"]
ws_day_v = wbv["每日健康评分"]
ws_flow_v = wbv["流量承接与毛利分析"]
ws_cls_v = wbv["归集闭合校验"]
ws_sum_v = wbv["货盘健康结论总览"]
ws_cmp_v = wbv["阵地互补性分析"]
errors = []
# 1) 台账行数
n_led = sum(1 for i in range(L_FIRST, L_LAST + 1)
            if ws_led_v.cell(row=i, column=1).value is not None)
if n_led != N_ROWS:
    errors.append(f"台账行数 {n_led} != {N_ROWS}")
# 2) GMV 五层闭合（缓存值直接加总比对）
gmv_led = sum(D(ws_led_v.cell(row=i, column=16).value or 0) for i in range(L_FIRST, L_LAST + 1))
gmv_cov = sum(D(ws_cov_v.cell(row=i, column=9).value or 0) for i in range(V_FIRST, V_LAST + 1))
gmv_day = sum(D(ws_day_v.cell(row=i, column=3).value or 0) for i in range(D_FIRST, D_LAST + 1))
gmv_flow = sum(D(ws_flow_v.cell(row=i, column=7).value or 0) for i in range(4, 7))
if max(abs(gmv_led - gmv_cov), abs(gmv_led - gmv_day), abs(gmv_led - gmv_flow)) > Decimal("0.01"):
    errors.append(f"GMV层级不闭合: {gmv_led} vs {gmv_cov} vs {gmv_day} vs {gmv_flow}")
# 3) 闭合校验表 G 列全 0
for i in range(4, CLS_LAST + 1):
    v = ws_cls_v.cell(row=i, column=7).value
    if v is None or abs(D(v)) > Decimal("0.005"):
        errors.append(f"闭合校验行{i}差异非零: {v}")
        break
# 4) 总览关键值（B10=GMV B11=订单 B14=净毛利）
sum_checks = [(10, TOTAL_GMV), (11, TOTAL_ORDERS), (14, TOTAL_NET)]
for rr, exp in sum_checks:
    v = ws_sum_v.cell(row=rr, column=2).value
    if v is None or abs(D(v) - D(exp)) > Decimal("0.01"):
        errors.append(f"总览B{rr}={v} 期望{exp}")
# 5) 互补性期间汇总：短视频×商城互补度应=1（无SKU同含两阵地）
vm_row = COMP_PERIOD_ROWS[PAIR_NAME[("VIDEO", "MALL")]]
vm_comp = ws_cmp_v.cell(row=vm_row, column=5).value
if vm_comp is None or abs(D(vm_comp) - D("1")) > Decimal("0.000001"):
    errors.append(f"短视频×商城互补度={vm_comp} 期望1")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十六、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "generated": PERIOD_END.isoformat(),
    "period": f"{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}",
    "period_days": PERIOD_DAYS,
    "skus": len(SKUS),
    "roles": N_ROLES,
    "positions": len(POSITIONS),
    "sku_days": N_SKU_DAYS,
    "ledger_rows": N_ROWS,
    "total_gmv": float(TOTAL_GMV),
    "total_orders": TOTAL_ORDERS,
    "total_commission": float(TOTAL_COMM),
    "total_margin": float(TOTAL_MARGIN),
    "total_qc_cost": float(TOTAL_QC),
    "total_net": float(TOTAL_NET),
    "net_rate": pct6_ratio(TOTAL_NET, TOTAL_GMV),
    "total_cons": TOTAL_CONS,
    "day_scores": {DAYS[di].isoformat(): {"score": DAY_CELL[di]["R"], "grade": DAY_CELL[di]["S"]}
                   for di in range(PERIOD_DAYS)},
    "score_dist": dict(SCORE_DIST),
    "avg_score": xl_round(sum(DAY_CELL[d]["R"] for d in range(PERIOD_DAYS)) / PERIOD_DAYS, 1),
    "min_score_day": DAYS[min_di].isoformat(),
    "max_score_day": DAYS[max_di].isoformat(),
    "warn_sku_days": warn_total,
    "stockout_sku_days": sum(1 for (di, si) in SKU_DAYS
                             if SKU_DAY_STOCK_VERDICT[(di, si)]["verdict"] == "缺货"),
    "conflict_sku_days": conf_total,
    "floor_conflicts": floor_conf,
    "spread_conflicts": spread_conf,
    "boundary_cover_eq_safe": boundary_cnt,
    "exact_boundary_case": EXACT_CASE,
    "pair_period": {PAIR_NAME[p]: {"inter": PAIR_TOTAL[p]["inter"],
                                  "union": PAIR_TOTAL[p]["union"],
                                  "overlap": float(PAIR_TOTAL[p]["overlap"]),
                                  "comp": float(PAIR_TOTAL[p]["comp"])}
                     for p in PAIR_LIST},
    "attachments": [
        "附件01_双12货盘监控任务总账.xlsx",
        "附件02_货盘角色坑位与指标口径规范.xlsx",
        "附件03_每日货盘监控明细台账.xlsx",
        "附件04_SKU档案与阵地排期.xlsx",
        "附件05_健康评分与判定规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_双12抖音直播货盘健康监控底稿.xlsx",
    "assertions": {
        "period_days_eq_12": PERIOD_DAYS == 12,
        "skus_eq_32": len(SKUS) == 32,
        "sku_days_eq_356": N_SKU_DAYS == 356,
        "ledger_rows_eq_676": N_ROWS == 676,
        "roles_all_days_ge_4": all(len(DAY_ACTIVE_ROLES[di]) >= 4 for di in range(PERIOD_DAYS)),
        "full_roles_mid_days": all(len(DAY_ACTIVE_ROLES[di]) == 5 for di in range(3, 8)),
        "gmv_closure_lt_001": max(abs(gmv_led - gmv_cov), abs(gmv_led - gmv_day),
                                  abs(gmv_led - gmv_flow)) <= Decimal("0.01"),
        "closure_sheet_all_zero": all(
            ws_cls_v.cell(row=i, column=7).value is not None
            and abs(D(ws_cls_v.cell(row=i, column=7).value)) <= Decimal("0.005")
            for i in range(4, CLS_LAST + 1)),
        "warn_exists": warn_total > 0,
        "stockout_exists": any(SKU_DAY_STOCK_VERDICT[(di, si)]["verdict"] == "缺货"
                               for (di, si) in SKU_DAYS),
        "conflict_exists": conf_total > 0,
        "floor_conflict_exists": floor_conf > 0,
        "boundary_case_exact": SKU_DAY_STOCK[(EXACT_DI, EXACT_SI)]["close"]
                              == SKUS[EXACT_SI]["daily"] * SKUS[EXACT_SI]["safe"],
        "vm_pair_fully_complementary": PAIR_TOTAL[("VIDEO", "MALL")]["inter"] == 0,
        "all_scores_in_range": all(0 <= DAY_CELL[d]["R"] <= 100 for d in range(PERIOD_DAYS)),
        "grades_valid": set(SCORE_DIST) <= {"健康", "关注", "预警", "危险"},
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
att_files = [os.path.join(ATT, f) for f in sorted(os.listdir(ATT)) if f.endswith(".xlsx")]
for _p in att_files + [deliv_path]:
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
