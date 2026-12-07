#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037421657542463 商品上架发布工作流 > 配置商品价格库存（P2，meta_hit=false）
场景：棉朵BloomBaby 2026Q2 常态上新批次 XS-2026Q2（2026-04-01~2026-06-30 共91天），
      42个新品SKU×5仓的上新定价与库存配置：新品定价策略执行
      （成本加成参考/竞品对标/毛利率约束三价决策）、库存水位配置（SKU×仓分配）、
      价格-库存联动校验（缺货冻结/积压清货/铺货缺口/越界暂缓）、多维汇总与六级闭合校验。
      与同波 T4（7709037497003740971 大促价格库存专项）区隔：本题为常态上新批次，
      不涉及促销价、MAP底价、大促库存隔离与售后退货回补。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import random
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date
from decimal import Decimal, ROUND_CEILING, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037421657542463"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH = "XS-2026Q2"
PERIOD_START = date(2026, 4, 1)
PERIOD_END = date(2026, 6, 30)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1   # 91
CONFIG_DATE = date(2026, 4, 3)
LAUNCH_DATE = date(2026, 4, 6)
LEAK_RATE_FLAG = Decimal("0.20")   # 需求漏损率>20% 判铺货缺口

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
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q2ceil(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_CEILING)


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
# 二、品类参数、仓库与 SKU 角色工程
# ============================================================
# 品类参数: code, 名称, 成本价区间, 竞品价/成本比区间, 日均销量区间,
#           成本加成参考率r, 毛利率下限m, 安全库存天数, 积压阈值天数
# 加成率判定带 = [0.55*r, 1.60*r]；毛利率底价 = CEILING(成本/(1-m),0.01)
CATS = [
    ("DIAPER", "纸尿裤与湿巾", (Decimal("15"), Decimal("45")), (Decimal("1.50"), Decimal("2.70")),
     (20, 65), Decimal("0.90"), Decimal("0.40"), 30, 160),
    ("CARE", "婴童洗护", (Decimal("10"), Decimal("30")), (Decimal("1.50"), Decimal("2.70")),
     (8, 30), Decimal("1.00"), Decimal("0.42"), 25, 150),
    ("FEED", "喂养用品", (Decimal("18"), Decimal("60")), (Decimal("1.50"), Decimal("2.70")),
     (4, 18), Decimal("1.10"), Decimal("0.42"), 28, 145),
    ("SLEEP", "寝居用品", (Decimal("40"), Decimal("200")), (Decimal("1.50"), Decimal("2.70")),
     (2, 8), Decimal("1.25"), Decimal("0.45"), 35, 170),
    ("APPAREL", "棉品服饰", (Decimal("22"), Decimal("90")), (Decimal("1.50"), Decimal("2.70")),
     (3, 14), Decimal("0.95"), Decimal("0.44"), 32, 165),
    ("TOY", "益智玩具", (Decimal("12"), Decimal("55")), (Decimal("1.50"), Decimal("2.70")),
     (2, 12), Decimal("1.05"), Decimal("0.43"), 30, 155),
    ("MATER", "孕产用品", (Decimal("25"), Decimal("100")), (Decimal("1.50"), Decimal("2.70")),
     (2, 10), Decimal("1.15"), Decimal("0.41"), 38, 175),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_CODES = [c[0] for c in CATS]
CAT_PREFIX = {"DIAPER": "DP", "CARE": "CR", "FEED": "FD", "SLEEP": "SL",
              "APPAREL": "AP", "TOY": "TY", "MATER": "MT"}
SKUS_PER_CAT = 6
N_SKUS = len(CATS) * SKUS_PER_CAT          # 42
assert N_SKUS == 42

# 仓库: code, 名称, 区域, 城市, 需求权重（全渠道日均需求分摊，合计=1）
WAREHOUSES = [
    ("WH-SH", "华东中心仓（上海）", "华东", "上海", Decimal("0.34")),
    ("WH-HZ", "华东区域仓（杭州）", "华东", "杭州", Decimal("0.26")),
    ("WH-BJ", "华北区域仓（北京）", "华北", "北京", Decimal("0.14")),
    ("WH-GZ", "华南区域仓（广州）", "华南", "广州", Decimal("0.14")),
    ("WH-CD", "西南区域仓（成都）", "西南", "成都", Decimal("0.12")),
]
WH_BY_CODE = {w[0]: w for w in WAREHOUSES}
WH_CODES = [w[0] for w in WAREHOUSES]
assert sum(w[4] for w in WAREHOUSES) == Decimal("1")
N_CELLS = N_SKUS * len(WAREHOUSES)          # 210
assert N_CELLS == 210

# SKU 名称与规格池（每品类6款）
SKU_POOL = {
    "DIAPER": [
        ("云柔纸尿裤XL码(12-17kg)42片装", "XL码/42片"),
        ("秒睡裤L码(9-13kg)36片装", "L码/36片"),
        ("夜用型纸尿裤XL码44片装", "XL码/44片"),
        ("棉感纸尿裤M码(6-11kg)44片装", "M码/44片"),
        ("超薄纸尿裤L码40片装", "L码/40片"),
        ("成长裤XL码(12kg+)28片装", "XL码+/28片"),
    ],
    "CARE": [
        ("婴儿保湿润肤乳200ml", "200ml"),
        ("二合一洗发沐浴露400ml", "400ml"),
        ("婴儿护臀膏50g", "50g"),
        ("草本婴儿沐浴露500ml", "500ml"),
        ("婴儿面霜100g", "100g"),
        ("敏感肌婴儿洗发水300ml", "300ml"),
    ],
    "FEED": [
        ("宽口径玻璃奶瓶240ml", "240ml"),
        ("硅胶奶嘴Y孔2只装", "Y孔×2"),
        ("储奶袋240ml×20片", "240ml×20"),
        ("辅食蒸锅一体式", "一体式"),
        ("吸管杯300ml防漏", "300ml"),
        ("配方奶调配罐", "调配罐"),
    ],
    "SLEEP": [
        ("婴儿安抚巾礼盒4条装", "4条装"),
        ("A类纯棉婴儿连体衣66cm", "66cm"),
        ("新生儿纯棉包被大号", "大号"),
        ("婴儿睡袋分腿款90cm", "90cm"),
        ("A类纱布口水巾10条装", "10条装"),
        ("婴儿床围四件套", "四件套"),
    ],
    "APPAREL": [
        ("A类纯棉连体衣3件装56cm", "56cm×3"),
        ("婴儿长袖T恤2件装80cm", "80cm×2"),
        ("A类莫代尔打底衫66cm", "66cm"),
        ("婴幼儿秋衣套装100cm", "100cm"),
        ("纯棉和尚服套装3件", "3件套"),
        ("A类针织毛衣外套90cm", "90cm"),
    ],
    "TOY": [
        ("早教布书0-1岁撕不烂", "0-1岁"),
        ("婴儿摇铃安抚玩具", "摇铃"),
        ("可啃咬硅胶牙胶", "牙胶"),
        ("早教积木套装48粒", "48粒"),
        ("布艺动物手偶套装6只", "6只装"),
        ("婴儿镜子爬行玩具", "爬行镜"),
    ],
    "MATER": [
        ("待产包入院全套23件", "23件套"),
        ("产妇卫生巾组合装10片", "10片装"),
        ("孕妇托腹裤M码", "M码"),
        ("哺乳内衣舒适款L码", "L码"),
        ("防溢乳垫60片装", "60片装"),
        ("孕妇枕侧睡型", "侧睡型"),
    ],
}

# (品类, SKU序号) -> (price_role, stock_role, special)
# price_role: 对标 / trigger(毛利率约束触发) / outlier(加成率越界)
#   对标子型: "" 常规, "tie" 对标价=毛利率底价恰压线, "rounding" ROUND_HALF_UP 0.005边界
# stock_role: normal / low(缺货) / overstock(积压) / boundary_safety(==安全天数) / boundary_overstock(==积压天数)
SPECIALS = {
    ("DIAPER", 0): ("对标", "boundary_safety", ""),
    ("CARE", 0): ("对标", "boundary_overstock", ""),
    ("FEED", 0): ("对标", "normal", "rounding"),
    ("SLEEP", 0): ("对标", "normal", "tie"),
    ("APPAREL", 0): ("outlier", "overstock", ""),
    ("TOY", 0): ("outlier", "normal", ""),
    ("MATER", 0): ("trigger", "low", ""),
    ("DIAPER", 1): ("trigger", "low", ""),
    ("CARE", 1): ("trigger", "overstock", ""),
    ("FEED", 1): ("trigger", "overstock", ""),
    ("SLEEP", 1): ("trigger", "normal", ""),
    ("MATER", 1): ("trigger", "normal", ""),
    ("DIAPER", 2): ("trigger", "normal", ""),
    ("CARE", 2): ("trigger", "normal", ""),
    ("FEED", 2): ("trigger", "normal", ""),
    ("SLEEP", 2): ("trigger", "normal", ""),
    ("APPAREL", 1): ("对标", "overstock", ""),
    ("TOY", 1): ("对标", "low", ""),
    ("MATER", 2): ("对标", "low", ""),
    ("DIAPER", 3): ("对标", "overstock", ""),
    ("CARE", 3): ("对标", "low", ""),
    ("FEED", 3): ("对标", "normal", ""),
    ("SLEEP", 3): ("对标", "normal", ""),
    ("APPAREL", 2): ("对标", "low", ""),
    ("TOY", 2): ("对标", "overstock", ""),
    ("MATER", 3): ("对标", "normal", ""),
}

PRICE_ROLES = ["对标", "trigger", "outlier"]
STOCK_ROLES = ["normal", "low", "overstock", "boundary_safety", "boundary_overstock"]

# 对标系数候选（2dp，0.90~1.05；常态上新以低于/持平竞品为主）
FACTORS_ALL = [D("0.90") + i * D("0.01") for i in range(16)]
FACTORS_LOW = FACTORS_ALL[:8]      # 0.90~0.97（trigger 专用）
FACTORS_MID = FACTORS_ALL[2:]      # 0.92~1.05

# ============================================================
# 三、SKU 主数据生成（成本/竞品价/对标系数/日均销量/覆盖天数/采购量）
# ============================================================
def solve_bench_for_price(P, f_cands):
    """找竞品中位价 B（2dp）使 ROUND(B*f,2)=P；f_cands 为候选系数列表。"""
    for f in f_cands:
        approx = P / f
        base = int((approx * 100).to_integral_value(rounding="ROUND_FLOOR")) - 300
        for ci in range(0, 700):
            cents = base + ci
            B = Decimal(cents) / Decimal(100)
            if q2(B * f) == P:
                return B, f
    return None, None


def gen_sku_master():
    """生成 42 个 SKU 主记录（不含仓分配）。"""
    skus = []
    seq = 0
    for ci, cat in enumerate(CATS):
        code, cname = cat[0], cat[1]
        for si in range(SKUS_PER_CAT):
            seq += 1
            rng = random.Random(7709037421 + seq * 7919)
            price_role, stock_role, special = SPECIALS.get(
                (code, si), ("对标", "normal", ""))
            pname, spec = SKU_POOL[code][si]
            m_floor = cat[6]
            # 成本价规避 C/(1-m)*100 近整数边界（防 Excel CEILING 浮点歧义）
            cost = q2(D(rng.uniform(float(cat[2][0]), float(cat[2][1]))))
            for _ in range(50):
                frac = (cost / (D(1) - m_floor) * 100) % 1
                if D("0.001") < frac < D("0.999"):
                    break
                cost = q2(cost + D("0.01"))
                if cost > cat[2][1]:
                    cost = q2(cat[2][0])
            else:
                raise AssertionError(f"cost 边界规避失败 {code}{si}")
            assert D("0.001") < (cost / (D(1) - m_floor) * 100) % 1 < D("0.999")
            daily = rng.randint(*cat[4])
            safety, overstock = cat[7], cat[8]
            # 覆盖天数（库存水位角色）
            if stock_role == "boundary_safety":
                days = safety
            elif stock_role == "boundary_overstock":
                days = overstock
            elif stock_role == "low":
                days = rng.randint(max(3, safety - 14), safety - 1)
            elif stock_role == "overstock":
                days = rng.randint(overstock + 5, overstock + 45)
            else:
                days = rng.randint(safety + 3, overstock - 15)
            qty = daily * days
            skus.append(dict(
                seq=seq, code=f"NB-{CAT_PREFIX[code]}{si + 1:02d}", name=pname,
                spec=spec, cat=code, cat_name=cname,
                cost=cost, bench=None, factor=None,
                daily=daily, days=days, qty=qty,
                safety=safety, overstock=overstock,
                price_role=price_role, stock_role=stock_role, special=special,
            ))
    return skus

SKUS = gen_sku_master()
assert len(SKUS) == N_SKUS
SKU_BY_CODE = {s["code"]: s for s in SKUS}

# ============================================================
# 四、定价策略执行：三价决策
#   V_bench = ROUND(竞品中位价×对标系数,2)
#   V_min   = CEILING(成本÷(1-毛利率下限),0.01)   # 下限向上取整保证约束成立
#   V_add   = ROUND(成本×(1+成本加成率),2)        # 参考价，不参与取值
#   售价 P  = MAX(V_bench, V_min)
#   判定：加成率越界→待复核；V_bench<V_min→毛利率约束触发；否则竞品对标生效（含恰相等）
# ============================================================
def _cat_params(s):
    c = CAT_BY_CODE[s["cat"]]
    return dict(cost_rng=c[2], bench_rng=c[3], daily_rng=c[4],
                markup_ref=c[5], margin_floor=c[6], safety=c[7], overstock=c[8])


def price_sku(s, rng):
    """为单个 SKU 定价并回填字段；返回判例说明。"""
    p = _cat_params(s)
    C = s["cost"]
    m = p["margin_floor"]
    r = p["markup_ref"]
    band_lo = r * D("0.55")
    band_hi = r * D("1.60")
    s["band_lo"], s["band_hi"] = band_lo, band_hi
    v_min = q2ceil(C / (D(1) - m))
    s["v_min"] = v_min
    # Excel CEILING 安全性：C/(1-m)*100 的小数部分须远离整数边界
    frac = (C / (D(1) - m) * 100) % 1
    assert D("0.001") < frac < D("0.999"), (s["code"], frac)
    role = s["price_role"]
    special = s["special"]
    if role == "trigger":
        # 低对标价触发毛利率约束：B/C∈[1.40,1.80]，f∈[0.90,0.97]，确保 V_bench<V_min-0.02
        for _ in range(400):
            ratio = D(rng.uniform(1.40, 1.80))
            B = q2(C * ratio)
            f = rng.choice(FACTORS_LOW)
            vb = q2(B * f)
            if vb < v_min - D("0.02"):
                break
        else:
            raise AssertionError(f"trigger 定价失败 {s['code']}")
        s["bench"], s["factor"], s["v_bench"] = B, f, vb
        P = v_min
    elif special == "tie":
        # 对标价恰=毛利率底价：ROUND(B*f,2)=V_min
        B, f = solve_bench_for_price(v_min, FACTORS_ALL)
        assert B is not None, f"tie 无解 {s['code']}"
        s["bench"], s["factor"], s["v_bench"] = B, f, q2(B * f)
        assert s["v_bench"] == v_min
        P = v_min
    elif special == "rounding":
        # ROUND_HALF_UP 0.005 边界：B*f 的 4 位小数形如 .XX50
        found = None
        for _ in range(3000):
            ratio = D(rng.uniform(1.60, 2.60))
            B = q2(C * ratio)
            f = rng.choice(FACTORS_ALL)
            prod = B * f
            t = prod.as_tuple()
            # 4dp 且第3位=5、第4位=0 → HALF_UP 向上 vs 银行家向下 判例
            if t.exponent == -4 and len(t.digits) >= 2 and t.digits[-2] == 5 and t.digits[-1] == 0:
                vb = q2(prod)
                # 需落在加成率带内且≥V_min（对标生效）
                P_try = max(vb, v_min)
                mk = P_try / C - 1
                if vb >= v_min and band_lo <= mk <= band_hi:
                    found = (B, f, vb)
                    break
        assert found is not None, f"rounding 判例未命中 {s['code']}"
        s["bench"], s["factor"], s["v_bench"] = found
        P = max(found[2], v_min)
    else:
        # 对标 / outlier：先定目标售价比 rho，再反解 B
        v_min_ratio = v_min / C
        if role == "outlier":
            rho_lo = max(D("1.30"), D(1) + band_hi + D("0.06"))
            rho_hi = D("2.95")
        else:
            rho_lo = max(D("1.30"), v_min_ratio + D("0.04"))
            rho_hi = min(D("2.60"), D(1) + band_hi - D("0.06"))
        assert rho_lo < rho_hi, (s["code"], rho_lo, rho_hi)
        got = None
        for _ in range(60):
            rho = q2(D(rng.uniform(float(rho_lo), float(rho_hi))))
            P_try = q2(C * rho)
            if P_try <= 0:
                continue
            f = rng.choice(FACTORS_MID)
            B, f2 = solve_bench_for_price(P_try, [f] + FACTORS_ALL)
            if B is not None:
                vb = q2(B * f2)
                P_fin = max(vb, v_min)
                mk = P_fin / C - 1
                if role == "outlier":
                    ok = mk > band_hi
                else:
                    ok = vb >= v_min and band_lo <= mk <= band_hi
                if ok:
                    got = (B, f2, vb, P_fin)
                    break
        assert got is not None, f"{role} 定价失败 {s['code']}"
        s["bench"], s["factor"], s["v_bench"], P = got
    s["v_add"] = q2(C * (D(1) + r))
    s["price"] = P
    s["margin"] = q6((P - C) / P) if P else D(0)
    s["markup"] = q6((P - C) / C) if C else D(0)
    mk = s["markup"]
    if mk < band_lo or mk > band_hi:
        s["price_verdict"] = "加成率越界-待复核"
    elif s["v_bench"] < v_min:
        s["price_verdict"] = "毛利率约束触发"
    else:
        s["price_verdict"] = "竞品对标生效"
    # 判例标记
    notes = []
    if special == "tie":
        notes.append("对标价=毛利率底价恰压线")
    elif special == "rounding":
        notes.append("对标价乘积0.005 ROUND_HALF_UP边界")
    if s["price_verdict"] == "毛利率约束触发":
        notes.append("对标价低于毛利率底价，取底价")
    elif s["price_verdict"] == "加成率越界-待复核":
        notes.append("加成率超出品类判定带")
    s["price_note"] = "；".join(notes)
    # 毛利率约束成立性复核 + 竞品价合理性护栏（1.2~3.5×成本）
    assert s["margin"] >= m - D("0.000001"), (s["code"], s["margin"], m)
    assert D("1.2") <= s["bench"] / C <= D("3.5"), (s["code"], s["bench"], C)
    return s


def run_pricing():
    base = 7709037422
    for i, s in enumerate(SKUS):
        rng = random.Random(base + s["seq"] * 131)
        price_sku(s, rng)

run_pricing()

# 定价判定计数断言
_pv = defaultdict(int)
for s in SKUS:
    _pv[s["price_verdict"]] += 1
assert _pv["竞品对标生效"] == 30 and _pv["毛利率约束触发"] == 10 \
    and _pv["加成率越界-待复核"] == 2, dict(_pv)
assert sum(1 for s in SKUS if s["special"] == "tie") == 1
assert sum(1 for s in SKUS if s["special"] == "rounding") == 1

# ============================================================
# 五、库存水位与 SKU×仓分配
#   覆盖天数 = 采购数量 ÷ 计划日均销量（=days，整数）
#   判定：<安全天数→缺货风险；≥积压天数→积压风险；其余正常（恰压线归低档语义见规范）
# ============================================================
def stock_verdict(s):
    if s["days"] < s["safety"]:
        return "缺货风险"
    if s["days"] >= s["overstock"]:
        return "积压风险"
    return "正常"


def candidate_stocked_sets(drop_n):
    """drop_n=0/1/2 个未铺货仓的候选 stocked 集合（保持输入序）。"""
    from itertools import combinations
    out = []
    for drop in combinations(range(len(WAREHOUSES)), drop_n):
        stocked = tuple(i for i in range(len(WAREHOUSES)) if i not in drop)
        out.append(stocked)
    return out


def cell_coverage(s, wh_idx, cell_qty):
    wh_daily = D(s["daily"]) * WAREHOUSES[wh_idx][4]
    return cell_qty / wh_daily if wh_daily else D(0)


def allocate_qty(qty, shares):
    """shares: {wh_idx: Decimal权重}，最大余数法分摊，合计=qty。"""
    total = sum(shares.values())
    raw = {w: D(qty) * s / total for w, s in shares.items()}
    base = {w: int(x) for w, x in raw.items()}
    rem = qty - sum(base.values())
    order = sorted(shares, key=lambda w: (raw[w] - base[w], -w), reverse=True)
    for w in order[:rem]:
        base[w] += 1
    assert sum(base.values()) == qty
    return base


def cell_distances_ok(s, stocked):
    """全部有货单元格的覆盖天数距判定阈值 >0.75 天（防浮点/边界歧义）。"""
    shares = {w: WAREHOUSES[w][4] for w in stocked}
    alloc = allocate_qty(s["qty"], shares)
    for w, q in alloc.items():
        cov = cell_coverage(s, w, D(q))
        for th in (D(s["safety"]), D(s["overstock"])):
            if abs(cov - th) <= D("0.75"):
                return False
    return True


def assign_stocked(s, drop_plan):
    """按 drop 数在候选集合中选首个满足单元格阈值距离的方案。"""
    cands = candidate_stocked_sets(drop_plan)
    rng = random.Random(99000 + s["seq"] * 37)
    rng.shuffle(cands)
    # boundary SKU 不允许全仓铺货（否则单元格恰压线与公司口径纠缠）
    if s["stock_role"].startswith("boundary"):
        cands = [c for c in cands if len(c) < len(WAREHOUSES)] or cands
    for stocked in cands:
        if cell_distances_ok(s, stocked):
            return stocked
    raise AssertionError(f"仓分配无可行方案 {s['code']} drop={drop_plan}")


def run_inventory():
    # 铺货缺口工程：约 4 个全仓、8 个缺 2 仓、其余缺 1 仓；boundary 不全仓
    for s in SKUS:
        s["stock_verdict"] = stock_verdict(s)
        # drop 数：seq%11==0→0, seq%7==0→2, 其余→1；boundary 强制≥1
        if s["stock_role"].startswith("boundary"):
            drop_n = 1 if s["seq"] % 3 else 2
        elif s["seq"] % 11 == 0:
            drop_n = 0
        elif s["seq"] % 7 == 0:
            drop_n = 2
        else:
            drop_n = 1
        stocked = assign_stocked(s, drop_n)
        s["stocked"] = stocked
        shares = {w: WAREHOUSES[w][4] for w in stocked}
        s["alloc"] = allocate_qty(s["qty"], shares)
        s["unstocked"] = [w for w in range(len(WAREHOUSES)) if w not in stocked]
        s["unstocked_n"] = len(s["unstocked"])
        s["leak_rate"] = sum(WAREHOUSES[w][4] for w in s["unstocked"])
        s["stocked_shares"] = sum(shares.values())
        # 单元格明细
        cells = []
        min_cov = None
        for w in range(len(WAREHOUSES)):
            q = D(s["alloc"].get(w, 0))
            wh_daily = D(s["daily"]) * WAREHOUSES[w][4]
            cov = q / wh_daily if wh_daily else D(0)
            if q > 0 and (min_cov is None or cov < min_cov):
                min_cov = cov
            if q == 0:
                verdict = "未铺货"
            elif cov < D(s["safety"]):
                verdict = "缺货风险"
            elif cov >= D(s["overstock"]):
                verdict = "积压风险"
            else:
                verdict = "正常"
            cells.append(dict(wh=w, qty=q, wh_daily=wh_daily, cov=cov, verdict=verdict))
        s["cells"] = cells
        s["min_cell_cov"] = min_cov if min_cov is not None else D(0)
        # 覆盖天数显示值 ROUND 4dp 的 0.00005 边界保险（防 Excel ROUND 歧义）
        for c in cells:
            if c["qty"] > 0:
                x = c["cov"] * 10000
                frac = x % 1
                assert abs(frac - D("0.5")) > D("0.001") or frac == 0, (s["code"], c["wh"], c["cov"])

run_inventory()

# 库存判定计数断言
_sv = defaultdict(int)
for s in SKUS:
    _sv[s["stock_verdict"]] += 1
assert _sv["缺货风险"] == 6 and _sv["积压风险"] == 7 and _sv["正常"] == 29, dict(_sv)

# ============================================================
# 六、价格-库存联动校验（SKU 级）
#   优先级：加成率越界→暂缓上架；缺货→价格冻结；积压→清货评估；其余→标准价执行
#   清货价空间 = 最终售价 - 毛利率底价（贴底=0）
# ============================================================
def run_linkage():
    for s in SKUS:
        if s["price_verdict"] == "加成率越界-待复核":
            s["linkage"] = "价格复核-暂缓上架"
        elif s["stock_verdict"] == "缺货风险":
            s["linkage"] = "缺货风险-价格冻结"
        elif s["stock_verdict"] == "积压风险":
            s["linkage"] = "积压风险-清货评估"
        else:
            s["linkage"] = "正常-标准价执行"
        s["price_space"] = s["price"] - s["v_min"]
        s["leak_flag"] = s["leak_rate"] > LEAK_RATE_FLAG

run_linkage()

_lk = defaultdict(int)
for s in SKUS:
    _lk[s["linkage"]] += 1
assert _lk["价格复核-暂缓上架"] == 2 and _lk["缺货风险-价格冻结"] == 6 \
    and _lk["积压风险-清货评估"] == 6 and _lk["正常-标准价执行"] == 28, dict(_lk)
assert sum(1 for s in SKUS if s["leak_flag"]) >= 10

# ============================================================
# 七、多维聚合与闭合断言
# ============================================================
def agg_skus(skus):
    """SKU 层聚合：金额保留 Decimal 原值（分层闭合要求逐分相等，输出时再格式化）。"""
    return dict(
        n=len(skus),
        qty=sum(s["qty"] for s in skus),
        daily=sum(s["daily"] for s in skus),
        cost_amt=sum(s["qty"] * s["cost"] for s in skus),
        revenue=sum(D(s["daily"]) * PERIOD_DAYS * s["price"] for s in skus),
        margin_amt=sum(D(s["daily"]) * PERIOD_DAYS * (s["price"] - s["cost"]) for s in skus),
        stocked_cells=sum(len(s["stocked"]) for s in skus),
    )


CAT_SKUS = {c[0]: [s for s in SKUS if s["cat"] == c[0]] for c in CATS}
CAT_AGG = {c[0]: agg_skus(CAT_SKUS[c[0]]) for c in CATS}
TOTAL_AGG = agg_skus(SKUS)

# 仓维度聚合（从单元格层汇总）
WH_AGG = {}
for wi, w in enumerate(WAREHOUSES):
    cells = []
    for s in SKUS:
        c = s["cells"][wi]
        cells.append((s, c))
    stocked = [(s, c) for s, c in cells if c["qty"] > 0]
    WH_AGG[w[0]] = dict(
        stocked_n=len(stocked),
        unstocked_n=len(cells) - len(stocked),
        qty=sum(c["qty"] for _, c in cells),
        cost_amt=sum(c["qty"] * s["cost"] for s, c in cells),
        daily_demand=sum(c["wh_daily"] for _, c in cells),
        revenue=sum(c["wh_daily"] * PERIOD_DAYS * s["price"] for s, c in cells),
        margin_amt=sum(c["wh_daily"] * PERIOD_DAYS * (s["price"] - s["cost"]) for s, c in cells),
        min_cov=min((c["cov"] for s, c in stocked), default=D(0)),
    )

# 单元格层全量
ALL_CELLS = []
for s in SKUS:
    for c in s["cells"]:
        ALL_CELLS.append((s, c))
CELL_AGG = dict(
    n=len(ALL_CELLS),
    stocked=sum(1 for _, c in ALL_CELLS if c["qty"] > 0),
    qty=sum(c["qty"] for _, c in ALL_CELLS),
    cost_amt=sum(c["qty"] * s["cost"] for s, c in ALL_CELLS),
    daily_demand=sum(c["wh_daily"] for _, c in ALL_CELLS),
    revenue=sum(c["wh_daily"] * PERIOD_DAYS * s["price"] for s, c in ALL_CELLS),
    margin_amt=sum(c["wh_daily"] * PERIOD_DAYS * (s["price"] - s["cost"]) for s, c in ALL_CELLS),
)

# 闭合断言：六指标 × SKU/品类/仓/单元格/全批次 五层
assert CELL_AGG["stocked"] == TOTAL_AGG["stocked_cells"]
assert CELL_AGG["qty"] == TOTAL_AGG["qty"]
assert CELL_AGG["cost_amt"] == TOTAL_AGG["cost_amt"]
assert CELL_AGG["daily_demand"] == TOTAL_AGG["daily"]
assert CELL_AGG["revenue"] == TOTAL_AGG["revenue"]
assert CELL_AGG["margin_amt"] == TOTAL_AGG["margin_amt"]
assert sum(a["qty"] for a in CAT_AGG.values()) == TOTAL_AGG["qty"]
assert sum(a["cost_amt"] for a in CAT_AGG.values()) == TOTAL_AGG["cost_amt"]
assert sum(a["revenue"] for a in CAT_AGG.values()) == TOTAL_AGG["revenue"]
assert sum(a["margin_amt"] for a in CAT_AGG.values()) == TOTAL_AGG["margin_amt"]
assert sum(a["n"] for a in CAT_AGG.values()) == N_SKUS
assert sum(a["stocked_cells"] for a in CAT_AGG.values()) == CELL_AGG["stocked"]
assert sum(a["qty"] for a in WH_AGG.values()) == TOTAL_AGG["qty"]
assert sum(a["cost_amt"] for a in WH_AGG.values()) == TOTAL_AGG["cost_amt"]
assert sum(a["daily_demand"] for a in WH_AGG.values()) == TOTAL_AGG["daily"]
assert sum(a["revenue"] for a in WH_AGG.values()) == TOTAL_AGG["revenue"]
assert sum(a["margin_amt"] for a in WH_AGG.values()) == TOTAL_AGG["margin_amt"]
assert sum(a["stocked_n"] for a in WH_AGG.values()) == CELL_AGG["stocked"]
# 每 SKU 分配合计=采购量；每仓日均需求加总=日均销量（权重和=1）
for s in SKUS:
    assert sum(s["alloc"].values()) == s["qty"]
    assert sum(c["wh_daily"] for c in s["cells"]) == D(s["daily"])
# 判定分布统计
CELL_VERDICTS = defaultdict(int)
for _, c in ALL_CELLS:
    CELL_VERDICTS[c["verdict"]] += 1
print("SKUs:", N_SKUS, "| cells:", N_CELLS,
      "| stocked:", CELL_AGG["stocked"], "| unstocked:", N_CELLS - CELL_AGG["stocked"])
print("price:", dict(_pv), "| stock:", dict(_sv), "| linkage:", dict(_lk))
print("cell verdicts:", dict(CELL_VERDICTS))
print("total qty:", TOTAL_AGG["qty"], "| cost_amt:", q2(TOTAL_AGG["cost_amt"]),
      "| revenue:", q2(TOTAL_AGG["revenue"]), "| margin:", q2(TOTAL_AGG["margin_amt"]))

# ============================================================
# 八、附件01 上新批次定价与库存配置任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "批次总览"
ov_rows = [
    ["批次编号", BATCH, "上新执行期", f"{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}（共{PERIOD_DAYS}天）"],
    ["品牌主体", LEGAL_ENTITY, "计划上架日", LAUNCH_DATE.isoformat()],
    ["价格库存配置截止", CONFIG_DATE.isoformat(), "覆盖范围", f"{N_SKUS}个SKU × {len(CATS)}个品类 × {len(WAREHOUSES)}个仓 = {N_CELLS}个SKU×仓单元格"],
    ["任务性质", "常态新品上架批次定价与库存配置（非大促专项）", "配置口径", "最终售价=MAX(竞品对标价,毛利率底价)；库存覆盖天数=分配数量÷日均销量"],
    ["任务链路", "SKU成本与竞品对标核定→三价决策定价→SKU×仓库存分配→价格-库存联动校验→多维汇总与闭合校验→上架配置底稿", "金额精度", "Decimal+ROUND_HALF_UP保留2位；比例保留6位小数"],
    ["责任部门", "商品中心商品组牵头定价，供应链计划部牵头库存分配，电商运营部复核", "归集要求", "SKU→品类→仓库→SKU×仓→全批次五层闭合，差异必须为0"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], ov_rows,
            fmts={2: DATE_FMT, 4: DATE_FMT}, widths=[16, 52, 16, 56],
            title=f"{ENTITY} · 附件01 {BATCH} 上新批次定价与库存配置任务总账",
            notes=["口径：本附件只提供批次范围与任务安排；定价策略与参数见附件02，SKU成本与竞品对标输入见附件03，采购数量与仓分配输入见附件04，库存水位阈值与联动判定规范见附件05。"])
ws2 = wb.create_sheet("仓库清单")
wh_rows = []
for w in WAREHOUSES:
    role = {"WH-SH": "中央仓，全渠道退货与大促调拨枢纽", "WH-HZ": "华东前置仓，日均需求第二大",
            "WH-BJ": "华北区域仓", "WH-GZ": "华南区域仓", "WH-CD": "西南区域仓"}[w[0]]
    wh_rows.append([w[0], w[1], w[2], w[3], w[4], role])
write_table(ws2, 1, ["仓库编码", "仓库名称", "所属区域", "所在城市", "需求权重", "功能定位"], wh_rows,
            fmts={5: "0.00"}, widths=[10, 22, 8, 8, 10, 44],
            title=f"{ENTITY} · 附件01 上新批次履约仓库清单（{len(WAREHOUSES)}仓）",
            notes=["口径：需求权重=该仓占全渠道计划日均需求的比例，5仓权重合计=100%；SKU×仓分配按权重在铺货仓内归一化分摊。"])
ws3 = wb.create_sheet("品类清单")
cat_rows = []
for c in CATS:
    cat_rows.append([c[0], c[1], len(CAT_SKUS[c[0]]),
                     f"{c[2][0]}~{c[2][1]}", f"{c[4][0]}~{c[4][1]}"])
write_table(ws3, 1, ["品类编码", "品类名称", "SKU数", "成本价区间（元）", "计划日均销量区间（件/天）"], cat_rows,
            widths=[10, 14, 8, 20, 24],
            title=f"{ENTITY} · 附件01 上新批次品类清单（{len(CATS)}品类）",
            notes=["口径：SKU数=本批次该品类在售新品数；成本价与日均销量区间为台账取值范围，单SKU实际值见附件03/04。"])
wb.save(os.path.join(ATT, "附件01_上新批次定价与库存配置任务总账.xlsx"))
print("att01 done")

# ============================================================
# 九、附件02 新品定价策略与毛利率规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "定价策略"
strat_rows = [
    ["成本加成参考价", "V_add=ROUND(采购成本价×(1+品类成本加成率),2)",
     "仅作加成率合理性参考带判定，不直接作为最终售价；加成率=(售价-成本)÷成本，超出品类判定带判加成率越界"],
    ["竞品对标价", "V_bench=ROUND(竞品中位价×对标系数,2)",
     "对标系数按品类与竞品位次取0.90~1.05，常态上新以低于或持平竞品中位价为主；竞品中位价取自附件03监测值"],
    ["毛利率底价", "V_min=CEILING(采购成本价÷(1-品类毛利率下限),0.01)",
     "毛利率下限为品类政策值；底价属下限约束，向上保留2位小数（ROUND_CEILING），确保毛利率不低于下限"],
    ["最终售价决策", "P=MAX(V_bench,V_min)",
     "竞品对标价不低于毛利率底价时取对标价（竞品对标生效）；对标价低于底价时取底价（毛利率约束触发）；两者恰相等按对标生效（恰压线）"],
    ["加成率越界判定", "加成率<判定带下限 或 >判定带上限",
     "无论对标/触发路径，最终加成率超出品类判定带即判加成率越界-待复核，暂缓上架并提交定价复核组"],
    ["金额与舍入口径", "金额ROUND_HALF_UP保留2位；底价ROUND_CEILING；比例保留6位小数",
     "所有价格计算先Decimal精确运算再舍入；0.005边界一律向上（ROUND_HALF_UP）"],
]
write_table(ws, 1, ["定价要素", "计算公式", "判定与口径"], strat_rows,
            widths=[16, 52, 80],
            title=f"{ENTITY} · 附件02 新品上新三价决策定价策略",
            notes=["口径：三价决策唯一取值规则=P=MAX(V_bench,V_min)；成本加成参考价V_add仅用于加成率判定带校验，不参与取值。"])
ws2 = wb.create_sheet("品类定价参数")
par_rows = []
for c in CATS:
    r = c[5]
    par_rows.append([c[0], c[1], r, q4(r * D("0.55")), q4(r * D("1.60")), c[6],
                     f"{c[2][0]}~{c[2][1]}", f"{c[3][0]}~{c[3][1]}"])
write_table(ws2, 1, ["品类编码", "品类", "成本加成参考率", "加成率判定带下限", "加成率判定带上限",
                     "毛利率下限", "成本价区间（元）", "竞品价/成本比区间"], par_rows,
            fmts={3: "0.00", 4: "0.0000", 5: "0.0000", 6: "0.00"}, widths=[10, 12, 14, 14, 14, 12, 18, 20],
            title=f"{ENTITY} · 附件02 品类定价参数表（{len(CATS)}品类）",
            notes=["口径：加成率判定带=[0.55×成本加成参考率, 1.60×成本加成参考率]；毛利率=(售价-成本)÷售价，恰=下限判达标；竞品价/成本比为监测合理区间。"])
ws3 = wb.create_sheet("舍入与边界")
bd_rows = [
    ["金额舍入", "全部金额ROUND_HALF_UP保留2位小数；0.005边界向上取整", "Decimal精确运算，不使用浮点近似"],
    ["毛利率底价", "CEILING(成本÷(1-毛利率下限),0.01)向上取整", "保证取底价时毛利率≥下限；恰=下限判达标（闭区间）"],
    ["恰压线-价格", "V_bench=V_min时按竞品对标生效", "对标价不低于底价即对标生效，含恰相等"],
    ["恰压线-库存", "覆盖天数=安全天数判正常；=积压天数判积压风险", "恰压线按规则字面档位判定，不向上抬档"],
    ["零值与未铺货", "SKU×仓分配数量=0判未铺货（非缺货）", "未铺货仓的需求权重计入需求漏损，不计入单仓覆盖分母"],
    ["除零防护", "覆盖天数、毛利率等比率分母为0时结果按0处理", "日均销量、售价、成本均>0，不会实际触发"],
]
write_table(ws3, 1, ["主题", "口径", "说明"], bd_rows, widths=[16, 56, 60],
            title=f"{ENTITY} · 附件02 定价舍入与边界判例口径",
            notes=["口径：本表与附件05库存水位口径共同构成全部判定的边界规则；恰压线一律按闭区间低档或规则字面档位处理。"])
wb.save(os.path.join(ATT, "附件02_新品定价策略与毛利率规范.xlsx"))
print("att02 done")

# ============================================================
# 十、附件03 新品SKU成本与竞品对标台账（输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU成本与对标"
rows = []
for s in SKUS:
    rows.append([s["code"], s["name"], s["spec"], s["cat_name"], s["cost"], s["bench"], s["factor"]])
write_table(ws, 1,
            ["SKU编码", "商品名称", "规格", "品类", "采购成本价（元）", "竞品中位价（元）", "对标系数"],
            rows,
            fmts={5: NUM2_FMT, 6: NUM2_FMT, 7: "0.00"},
            widths=[12, 40, 12, 10, 14, 14, 10],
            title=f"{ENTITY} · 附件03 {BATCH} 新品SKU成本与竞品对标台账（{N_SKUS}个SKU）",
            notes=["口径：采购成本价为含税进货结算价；竞品中位价取3家同定位竞品在售中位价（2026-03监测）；对标系数为采购与定价组确认的取价系数，本表不含任何计算结果。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["SKU编码", "NB-品类前缀+两位序号，全批次唯一，如NB-DP01"],
    ["采购成本价", "该SKU单件含税进货成本（元，2位小数），为毛利率底价与加成率计算的成本基数"],
    ["竞品中位价", "同规格同定位竞品当前在售价格中位数（元，2位小数），对标价基数"],
    ["对标系数", "V_bench=ROUND(竞品中位价×对标系数,2)；系数<1表示低于竞品、=1持平、>1高于竞品"],
    ["数据时点", "成本与竞品价均为2026-03-25定价冻结时点值，上架前不再变动"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 110],
            title=f"{ENTITY} · 附件03 SKU成本与竞品对标台账字段口径")
wb.save(os.path.join(ATT, "附件03_新品SKU成本与竞品对标台账.xlsx"))
print("att03 done")

# ============================================================
# 十一、附件04 新品采购与库存水位台账（输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "采购与水位"
rows = []
for s in SKUS:
    rows.append([s["code"], s["cat_name"], s["qty"], s["daily"],
                 {"normal": "常规首批", "low": "首批备货偏紧", "overstock": "首批备货充足",
                  "boundary_safety": "首批备货（安全天数边界）",
                  "boundary_overstock": "首批备货（积压天数边界）"}[s["stock_role"]]])
write_table(ws, 1,
            ["SKU编码", "品类", "采购数量（件）", "计划日均销量（件/天）", "备货说明"],
            rows,
            fmts={3: INT_FMT, 4: INT_FMT}, widths=[12, 10, 14, 16, 26],
            title=f"{ENTITY} · 附件04 {BATCH} 新品采购与库存水位台账（{N_SKUS}个SKU）",
            notes=["口径：采购数量与计划日均销量为供应链计划部确认值；覆盖天数=采购数量÷日均销量，本表不直接给出结果；安全/积压阈值见附件05。"])
ws2 = wb.create_sheet("SKU仓分配矩阵")
rows = []
for s in SKUS:
    for wi, w in enumerate(WAREHOUSES):
        q = s["alloc"].get(wi, 0)
        rows.append([s["code"], w[0], w[1], q, "铺货" if q > 0 else "未铺货"])
write_table(ws2, 1, ["SKU编码", "仓库编码", "仓库名称", "分配数量（件）", "铺货状态"],
            rows,
            fmts={4: INT_FMT}, widths=[12, 10, 22, 14, 10],
            title=f"{ENTITY} · 附件04 SKU×仓库存分配矩阵（{N_CELLS}个单元格）",
            notes=["口径：分配数量为各仓实物入库件数，未铺货仓分配=0；每SKU各仓分配合计=采购数量；铺货仓内按仓需求权重归一化分摊。"])
wb.save(os.path.join(ATT, "附件04_新品采购与库存水位台账.xlsx"))
print("att04 done")

# ============================================================
# 十二、附件05 价格库存联动校验与判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "库存水位阈值"
inv_rows = []
for c in CATS:
    inv_rows.append([c[0], c[1], c[7], c[8],
                     "覆盖天数<安全天数判缺货风险；≥积压天数判积压风险；其余正常"])
write_table(ws, 1, ["品类编码", "品类", "安全库存天数", "积压阈值天数", "判定口径"], inv_rows,
            fmts={3: INT_FMT, 4: INT_FMT}, widths=[10, 12, 14, 14, 70],
            title=f"{ENTITY} · 附件05 品类库存水位阈值表（{len(CATS)}品类）",
            notes=["口径：覆盖天数=分配数量÷计划日均销量；SKU×仓单元格覆盖天数=单元格分配数量÷(SKU日均销量×该仓需求权重)；恰压线按规则字面档位判定。"])
ws2 = wb.create_sheet("联动规则")
lk_rows = [
    ["R1 缺货风险-价格冻结", "SKU覆盖天数<安全天数", "现价执行、禁止任何折扣；促销价上限=现价；上架前须完成补货或调拨评估",
     "缺货SKU降价会加速断货并放大缺货损失，冻结价格保护现货周转"],
    ["R2 积压风险-清货评估", "SKU覆盖天数≥积压天数", "可评估清货价，清货价下限=毛利率底价；清货价空间=现价-毛利率底价，空间=0时无降价空间",
     "高库存SKU允许降价清货但不得击穿毛利率底价；贴底SKU建议退货或搭赠而非降价"],
    ["R3 正常水位-标准价执行", "安全天数≤覆盖天数<积压天数", "按定价决策结果执行标准售价", "水位正常时价格按三价决策结果执行，无联动限制"],
    ["R4 加成率越界-暂缓上架", "加成率超出品类判定带（与库存无关）", "暂缓上架，提交定价复核组复核竞品价与成本", "越界多由竞品中位价异常或成本录入错误引起，先复核再定价"],
    ["R5 铺货缺口-补货评估", "存在未铺货仓，或需求漏损率>20%", "评估补货仓与调拨方案；未铺货仓需求计入漏损", "铺货集中度过高会造成区域缺货与单仓水位失真"],
    ["R6 恰压线口径", "覆盖天数=安全/积压天数；对标价=毛利率底价", "库存恰压线按字面档位（=安全判正常、=积压判积压）；价格恰压线按对标生效",
     "闭区间边界一律按规则字面判定，避免主观抬档"],
]
write_table(ws2, 1, ["规则编号", "触发条件", "联动动作", "规则说明"], lk_rows,
            widths=[22, 40, 60, 50],
            title=f"{ENTITY} · 附件05 价格-库存联动校验规则（R1~R6）",
            notes=["口径：联动判定按优先级执行——R4越界暂缓上架优先于R1/R2/R3；R5铺货缺口为独立标记不改变价格联动判定。"])
ws3 = wb.create_sheet("判定与闭合口径")
cl_rows = [
    ["SKU定价判定", "竞品对标生效/毛利率约束触发/加成率越界-待复核", "三价决策唯一取值P=MAX(V_bench,V_min)，越界优先判定"],
    ["SKU库存判定", "缺货风险/正常/积压风险", "公司口径覆盖天数 vs 品类安全/积压阈值"],
    ["SKU×仓单元格判定", "未铺货/缺货风险/正常/积压风险", "单元格覆盖天数 vs 同品类阈值；分配=0判未铺货"],
    ["联动判定", "价格复核-暂缓上架/缺货风险-价格冻结/积压风险-清货评估/正常-标准价执行", "R1~R4优先级映射；R5为独立缺口标记"],
    ["铺货记录数", "分配数量>0的SKU×仓单元格数", "五层（SKU/品类/仓/单元格/全批次）逐级闭合"],
    ["分配数量合计", "各仓分配数量加总=各SKU采购数量=全批次采购量", "差异=0件"],
    ["采购成本金额", "Σ(分配数量×SKU成本价)", "单元格层按数量×成本分摊，与SKU层逐分闭合"],
    ["计划日均销量", "ΣSKU日均销量；单元格层Σ(销量×仓权重)=同值", "仓需求权重合计=100%保证闭合"],
    ["预计销售收入", "Σ(日均销量×91天×售价)，单元格层按仓权重分摊", "需求口径，不扣除缺货损失；91天=上新执行期"],
    ["预计毛利额", "Σ(日均销量×91天×(售价-成本))", "与预计销售收入同口径分层闭合"],
    ["闭合容差", "金额差异=0.00元（2位小数）；计数/数量差异=0", "任一层级差异非零即判不闭合，须回查分配与定价明细"],
]
write_table(ws3, 1, ["校验主题", "口径", "说明"], cl_rows, widths=[18, 60, 70],
            title=f"{ENTITY} · 附件05 判定口径与归集闭合校验规范",
            notes=["口径：六项闭合指标（铺货记录数/分配数量/采购成本金额/计划日均销量/预计销售收入/预计毛利额）在SKU明细、品类、仓库、SKU×仓单元格、全批次五层逐级加总，最大绝对差必须为0。"])
wb.save(os.path.join(ATT, "附件05_价格库存联动校验与判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十三、交付物：新品上新定价与库存配置底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "定价库存结论总览"
ws_pr = wb.create_sheet("SKU定价策略明细")
ws_st = wb.create_sheet("SKU库存水位配置")
ws_sc = wb.create_sheet("SKU仓库存分配明细")
ws_li = wb.create_sheet("价格库存联动校验")
ws_ca = wb.create_sheet("品类汇总分析")
ws_wh = wb.create_sheet("仓库维度库存分析")
ws_cl = wb.create_sheet("归集闭合校验")
ws_rp = wb.create_sheet("上新定价与库存配置报告")

S2T = "'SKU定价策略明细'"
S3T = "'SKU库存水位配置'"
S4T = "'SKU仓库存分配明细'"
S5T = "'价格库存联动校验'"
S6T = "'品类汇总分析'"
S7T = "'仓库维度库存分析'"
S8T = "'归集闭合校验'"
PR_FIRST, PR_LAST = 4, 4 + N_SKUS - 1          # 4..45
ST_FIRST, ST_LAST = 4, 4 + N_SKUS - 1          # 4..45
SC_FIRST, SC_LAST = 4, 4 + N_CELLS - 1         # 4..213
LI_FIRST, LI_LAST = 4, 4 + N_SKUS - 1          # 4..45
CA_FIRST, CA_LAST = 4, 4 + len(CATS) - 1       # 4..10
CA_TOT = CA_LAST + 1                            # 11
WH_FIRST, WH_LAST = 4, 4 + len(WAREHOUSES) - 1 # 4..8
WH_TOT = WH_LAST + 1                            # 9

# ---- Sheet2 SKU定价策略明细 ----
pr_head = ["SKU编码", "商品名称", "品类", "采购成本价", "竞品中位价", "对标系数",
           "毛利率下限", "成本加成率", "竞品对标价", "毛利率底价", "成本加成参考价",
           "最终售价", "毛利率", "加成率", "加成率带下限", "加成率带上限", "定价判定", "判例标记"]
for ccol, h in enumerate(pr_head, 1):
    put(ws_pr, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_pr.cell(row=1, column=1,
           value=f"{ENTITY} · {BATCH} 新品SKU三价决策定价明细（{N_SKUS}个SKU）").font = TITLE_FONT
ws_pr.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(pr_head))
for i, s in enumerate(SKUS, PR_FIRST):
    p = _cat_params(s)
    vals = [
        s["code"], s["name"], s["cat_name"], s["cost"], s["bench"], s["factor"],
        p["margin_floor"], p["markup_ref"],
        (f"=ROUND(E{i}*F{i},2)", s["v_bench"]),
        (f"=CEILING(D{i}/(1-G{i}),0.01)", s["v_min"]),
        (f"=ROUND(D{i}*(1+H{i}),2)", s["v_add"]),
        (f"=MAX(I{i},J{i})", s["price"]),
        (f"=IF(L{i}>0,ROUND((L{i}-D{i})/L{i},6),0)", q6(s["margin"])),
        (f"=IF(D{i}>0,ROUND((L{i}-D{i})/D{i},6),0)", q6(s["markup"])),
        (f"=H{i}*0.55", s["band_lo"]),
        (f"=H{i}*1.6", s["band_hi"]),
        (f'=IF(OR(N{i}<O{i},N{i}>P{i}),"加成率越界-待复核",'
         f'IF(I{i}<J{i},"毛利率约束触发","竞品对标生效"))', s["price_verdict"]),
        s["price_note"] or "—",
    ]
    fmts = {4: NUM2_FMT, 5: NUM2_FMT, 6: "0.00", 7: "0.00", 8: "0.00",
            9: NUM2_FMT, 10: NUM2_FMT, 11: NUM2_FMT, 12: NUM2_FMT,
            13: PCT6_FMT, 14: PCT6_FMT, 15: "0.0000", 16: "0.0000"}
    for col, val in enumerate(vals, 1):
        put(ws_pr, i, col, val, fmt=fmts.get(col))
pr_tr = PR_LAST + 1
put(ws_pr, pr_tr, 1, "合计", bold=True)
put(ws_pr, pr_tr, 12, (f"=SUM(L{PR_FIRST}:L{PR_LAST})", q2(sum(s["price"] for s in SKUS))),
    fmt=NUM2_FMT, bold=True)
put(ws_pr, pr_tr, 17, (f'=COUNTIF(Q{PR_FIRST}:Q{PR_LAST},"竞品对标生效")',
                       sum(1 for s in SKUS if s["price_verdict"] == "竞品对标生效")),
    fmt=INT_FMT, bold=True)
autowidth(ws_pr, [11, 34, 10, 12, 12, 9, 10, 10, 11, 11, 12, 10, 9, 9, 10, 10, 15, 30])
wrap_all(ws_pr)
print("pricing sheet done")

# ---- Sheet3 SKU库存水位配置 ----
st_head = ["SKU编码", "商品名称", "品类", "计划日均销量", "采购数量", "覆盖天数",
           "安全库存天数", "积压阈值天数", "库存判定", "铺货仓数", "压线标记",
           "SKU成本价", "最终售价", "采购成本金额", "预计销售收入", "预计毛利额", "备注"]
for ccol, h in enumerate(st_head, 1):
    put(ws_st, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_st.cell(row=1, column=1,
           value=f"{ENTITY} · {BATCH} SKU库存水位配置（公司口径，{N_SKUS}个SKU）").font = TITLE_FONT
ws_st.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(st_head))
for i, s in enumerate(SKUS, ST_FIRST):
    note = []
    if s["stock_role"].startswith("boundary"):
        note.append("覆盖天数恰压线判例")
    if s["leak_flag"]:
        note.append(f"需求漏损率{pct6_percent(s['leak_rate'], 1)}超20%")
    if not note:
        note.append("常规水位")
    vals = [
        s["code"], s["name"], s["cat_name"], s["daily"], s["qty"],
        (f"=E{i}/D{i}", D(s["days"])),
        s["safety"], s["overstock"],
        (f'=IF(F{i}<G{i},"缺货风险",IF(F{i}>=H{i},"积压风险","正常"))', s["stock_verdict"]),
        (f'=COUNTIFS({S4T}!$L${SC_FIRST}:$L${SC_LAST},">0",'
         f'{S4T}!$B${SC_FIRST}:$B${SC_LAST},A{i})', len(s["stocked"])),
        (f'=IF(F{i}=G{i},"安全天数恰压线",IF(F{i}=H{i},"积压天数恰压线","—"))',
         "安全天数恰压线" if s["stock_role"] == "boundary_safety"
         else ("积压天数恰压线" if s["stock_role"] == "boundary_overstock" else "—")),
        (f"={S2T}!D{i}", s["cost"]),
        (f"={S2T}!L{i}", s["price"]),
        (f"=E{i}*L{i}", q2(s["qty"] * s["cost"])),
        (f"=D{i}*{PERIOD_DAYS}*M{i}", q2(D(s["daily"]) * PERIOD_DAYS * s["price"])),
        (f"=D{i}*{PERIOD_DAYS}*(M{i}-L{i})",
         q2(D(s["daily"]) * PERIOD_DAYS * (s["price"] - s["cost"]))),
        "；".join(note),
    ]
    fmts = {4: INT_FMT, 5: INT_FMT, 6: "0", 7: INT_FMT, 8: INT_FMT, 10: INT_FMT,
            12: NUM2_FMT, 13: NUM2_FMT, 14: NUM2_FMT, 15: NUM2_FMT, 16: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_st, i, col, val, fmt=fmts.get(col))
st_tr = ST_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(D{ST_FIRST}:D{ST_LAST})", TOTAL_AGG["daily"], INT_FMT),          # 4 日均销量
        (f"=SUM(E{ST_FIRST}:E{ST_LAST})", TOTAL_AGG["qty"], INT_FMT),           # 5 采购数量
        (None, "—", None),                                                      # 6 覆盖天数(合计无意义)
        (None, None, None), (None, None, None),                                 # 7,8 阈值
        (None, None, None),                                                      # 9 判定
        (f"=SUM(J{ST_FIRST}:J{ST_LAST})", CELL_AGG["stocked"], INT_FMT),        # 10 铺货仓数
        (f'=COUNTIF(K{ST_FIRST}:K{ST_LAST},"*恰压线*")',
         sum(1 for s in SKUS if s["stock_role"].startswith("boundary")), INT_FMT),  # 11 压线标记
        (None, None, None), (None, None, None),                                 # 12,13 价格
        (f"=SUM(N{ST_FIRST}:N{ST_LAST})", q2(TOTAL_AGG["cost_amt"]), NUM2_FMT), # 14 成本金额
        (f"=SUM(O{ST_FIRST}:O{ST_LAST})", q2(TOTAL_AGG["revenue"]), NUM2_FMT),   # 15 收入
        (f"=SUM(P{ST_FIRST}:P{ST_LAST})", q2(TOTAL_AGG["margin_amt"]), NUM2_FMT),# 16 毛利
        (None, "—", None),                                                      # 17 备注
], 1):
    if f:
        put(ws_st, st_tr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_st, st_tr, col, cache if cache is not None else "", bold=True)
put(ws_st, st_tr, 1, "合计", bold=True)
autowidth(ws_st, [11, 30, 10, 12, 12, 10, 12, 12, 10, 9, 13, 11, 10, 14, 14, 14, 34])
wrap_all(ws_st)
print("stock sheet done")

# ---- Sheet4 SKU仓库存分配明细 ----
sc_head = ["序号", "SKU编码", "品类", "仓库编码", "仓库名称", "需求权重",
           "SKU日均销量", "安全库存天数", "积压阈值天数", "SKU成本价", "最终售价",
           "分配数量", "仓日均需求", "仓覆盖天数", "单元格判定",
           "分摊成本金额", "预计销售收入", "预计毛利额"]
for ccol, h in enumerate(sc_head, 1):
    put(ws_sc, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_sc.cell(row=1, column=1,
           value=f"{ENTITY} · {BATCH} SKU×仓库存分配明细（{N_CELLS}个单元格）").font = TITLE_FONT
ws_sc.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sc_head))
ri = SC_FIRST
cell_seq = 0
for s in SKUS:
    p = _cat_params(s)
    for wi, w in enumerate(WAREHOUSES):
        cell_seq += 1
        c = s["cells"][wi]
        q = int(c["qty"])
        vals = [
            cell_seq, s["code"], s["cat_name"], w[0], w[1], w[4], s["daily"],
            s["safety"], s["overstock"], s["cost"], s["price"], q,
            (f"=G{ri}*F{ri}", c["wh_daily"]),
            (f"=IF(M{ri}>0,ROUND(L{ri}/M{ri},4),0)", q4(c["cov"]) if q > 0 else D(0)),
            (f'=IF(L{ri}=0,"未铺货",IF(N{ri}<H{ri},"缺货风险",'
             f'IF(N{ri}>=I{ri},"积压风险","正常")))', c["verdict"]),
            (f"=L{ri}*J{ri}", q2(c["qty"] * s["cost"])),
            (f"=M{ri}*{PERIOD_DAYS}*K{ri}",
             c["wh_daily"] * PERIOD_DAYS * s["price"]),
            (f"=M{ri}*{PERIOD_DAYS}*(K{ri}-J{ri})",
             c["wh_daily"] * PERIOD_DAYS * (s["price"] - s["cost"])),
        ]
        fmts = {1: INT_FMT, 6: "0.00", 7: INT_FMT, 8: INT_FMT, 9: INT_FMT,
                10: NUM2_FMT, 11: NUM2_FMT, 12: INT_FMT, 13: NUM2_FMT,
                14: "0.0000", 16: NUM2_FMT, 17: NUM2_FMT, 18: NUM2_FMT}
        for col, val in enumerate(vals, 1):
            put(ws_sc, ri, col, val, fmt=fmts.get(col))
        ri += 1
assert ri - 1 == SC_LAST
sc_tr = SC_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None), (None, None, None),
        (None, None, None), (None, None, None),
        (f"=SUM(L{SC_FIRST}:L{SC_LAST})", TOTAL_AGG["qty"], INT_FMT),
        (f"=SUM(M{SC_FIRST}:M{SC_LAST})", CELL_AGG["daily_demand"], NUM2_FMT),
        (None, None, None),
        (f'=COUNTIF(O{SC_FIRST}:O{SC_LAST},"未铺货")', N_CELLS - CELL_AGG["stocked"], INT_FMT),
        (f"=SUM(P{SC_FIRST}:P{SC_LAST})", q2(CELL_AGG["cost_amt"]), NUM2_FMT),
        (f"=SUM(Q{SC_FIRST}:Q{SC_LAST})", q2(CELL_AGG["revenue"]), NUM2_FMT),
        (f"=SUM(R{SC_FIRST}:R{SC_LAST})", q2(CELL_AGG["margin_amt"]), NUM2_FMT),
], 1):
    if f:
        put(ws_sc, sc_tr, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws_sc, sc_tr, col, cache if cache is not None else "", bold=True)
put(ws_sc, sc_tr, 1, "合计", bold=True)
autowidth(ws_sc, [7, 11, 10, 10, 20, 9, 11, 12, 12, 10, 10, 11, 11, 11, 10, 13, 14, 13])
wrap_all(ws_sc)
print("cell sheet done")

# ---- Sheet5 价格库存联动校验 ----
li_head = ["SKU编码", "商品名称", "品类", "定价判定", "库存判定", "未铺货仓数",
           "需求漏损率", "铺货缺口判定", "最低仓覆盖天数", "清货价空间",
           "联动判定", "联动动作", "备注"]
for ccol, h in enumerate(li_head, 1):
    put(ws_li, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_li.cell(row=1, column=1,
           value=f"{ENTITY} · {BATCH} 价格-库存联动校验（{N_SKUS}个SKU）").font = TITLE_FONT
ws_li.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(li_head))
for i, s in enumerate(SKUS, LI_FIRST):
    note = []
    if s["linkage"] == "积压风险-清货评估":
        note.append("贴毛利底价无清货空间" if s["price_space"] == 0 else "存在清货降价空间")
    if s["leak_flag"]:
        note.append(f"未铺货{len(s['unstocked'])}仓，需求漏损{pct6_percent(s['leak_rate'], 1)}")
    if s["stock_role"].startswith("boundary"):
        note.append("恰压线判例")
    if not note:
        note.append("—")
    vals = [
        s["code"], s["name"], s["cat_name"],
        (f"={S2T}!Q{i}", s["price_verdict"]),
        (f"={S3T}!I{i}", s["stock_verdict"]),
        (f"={len(WAREHOUSES)}-{S3T}!J{i}", s["unstocked_n"]),
        (f"=1-SUMIFS({S4T}!$F${SC_FIRST}:$F${SC_LAST},{S4T}!$B${SC_FIRST}:$B${SC_LAST},A{i},"
         f"{S4T}!$L${SC_FIRST}:$L${SC_LAST},\">0\")", float(s["leak_rate"])),
        (f'=IF(G{i}>0.2,"需求漏损超20%-补货评估","—")',
         "需求漏损超20%-补货评估" if s["leak_flag"] else "—"),
        (f"=MINIFS({S4T}!$N${SC_FIRST}:$N${SC_LAST},{S4T}!$B${SC_FIRST}:$B${SC_LAST},A{i},"
         f"{S4T}!$L${SC_FIRST}:$L${SC_LAST},\">0\")", q4(s["min_cell_cov"])),
        (f"={S2T}!L{i}-{S2T}!J{i}", s["price_space"]),
        (f'=IF(D{i}="加成率越界-待复核","价格复核-暂缓上架",'
         f'IF(E{i}="缺货风险","缺货风险-价格冻结",'
         f'IF(E{i}="积压风险","积压风险-清货评估","正常-标准价执行")))', s["linkage"]),
        (f'=IF(K{i}="价格复核-暂缓上架","暂停上架，提交定价复核组复核竞品中位价与成本",'
         f'IF(K{i}="缺货风险-价格冻结","现价执行并冻结折扣，启动补货/调拨评估",'
         f'IF(K{i}="积压风险-清货评估","评估清货价（下限=毛利率底价），空间为0时退货或搭赠",'
         f'"按三价决策结果执行标准售价")))', None),
        "；".join(note),
    ]
    # 联动动作缓存：按判定映射
    act_map = {
        "价格复核-暂缓上架": "暂停上架，提交定价复核组复核竞品中位价与成本",
        "缺货风险-价格冻结": "现价执行并冻结折扣，启动补货/调拨评估",
        "积压风险-清货评估": "评估清货价（下限=毛利率底价），空间为0时退货或搭赠",
        "正常-标准价执行": "按三价决策结果执行标准售价",
    }
    vals[11] = (vals[11][0], act_map[s["linkage"]])
    fmts = {4: INT_FMT, 5: NUM2_FMT, 6: PCT6_FMT, 9: "0.0000", 10: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_li, i, col, val, fmt=fmts.get(col))
li_tr = LI_LAST + 1
_dist = (f"联动判定分布：价格复核-暂缓上架 {_lk['价格复核-暂缓上架']}、"
         f"缺货风险-价格冻结 {_lk['缺货风险-价格冻结']}、"
         f"积压风险-清货评估 {_lk['积压风险-清货评估']}、"
         f"正常-标准价执行 {_lk['正常-标准价执行']}；"
         f"需求漏损超20%铺货缺口 {sum(1 for s in SKUS if s['leak_flag'])} 个SKU")
put(ws_li, li_tr, 1, _dist, bold=True)
ws_li.merge_cells(start_row=li_tr, start_column=1, end_row=li_tr, end_column=13)
autowidth(ws_li, [11, 28, 10, 15, 10, 11, 11, 22, 13, 12, 17, 52, 44])
wrap_all(ws_li)
print("linkage sheet done")

# ---- Sheet6 品类汇总分析 ----
ca_head = ["品类", "SKU数", "铺货记录数", "分配数量合计", "采购成本金额合计",
           "计划日均销量合计", "预计销售收入合计", "预计毛利额合计",
           "对标生效数", "约束触发数", "越界数", "缺货数", "正常数", "积压数"]
for ccol, h in enumerate(ca_head, 1):
    put(ws_ca, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_ca.cell(row=1, column=1,
           value=f"{ENTITY} · {BATCH} 品类维度汇总分析（{len(CATS)}品类）").font = TITLE_FONT
ws_ca.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ca_head))
for ri, c in enumerate(CATS, CA_FIRST):
    code = c[0]
    a = CAT_AGG[code]
    pv = {"竞品对标生效": 0, "毛利率约束触发": 0, "加成率越界-待复核": 0}
    sv = {"缺货风险": 0, "正常": 0, "积压风险": 0}
    for s in CAT_SKUS[code]:
        pv[s["price_verdict"]] += 1
        sv[s["stock_verdict"]] += 1
    vals = [
        c[1],
        (f"=COUNTIF({S2T}!$C${PR_FIRST}:$C${PR_LAST},$A{ri})", a["n"]),
        (f"=SUMIFS({S3T}!$J${ST_FIRST}:$J${ST_LAST},{S3T}!$C${ST_FIRST}:$C${ST_LAST},$A{ri})",
         a["stocked_cells"]),
        (f"=SUMIFS({S3T}!$E${ST_FIRST}:$E${ST_LAST},{S3T}!$C${ST_FIRST}:$C${ST_LAST},$A{ri})",
         a["qty"]),
        (f"=SUMIFS({S3T}!$N${ST_FIRST}:$N${ST_LAST},{S3T}!$C${ST_FIRST}:$C${ST_LAST},$A{ri})",
         a["cost_amt"]),
        (f"=SUMIFS({S3T}!$D${ST_FIRST}:$D${ST_LAST},{S3T}!$C${ST_FIRST}:$C${ST_LAST},$A{ri})",
         a["daily"]),
        (f"=SUMIFS({S3T}!$O${ST_FIRST}:$O${ST_LAST},{S3T}!$C${ST_FIRST}:$C${ST_LAST},$A{ri})",
         a["revenue"]),
        (f"=SUMIFS({S3T}!$P${ST_FIRST}:$P${ST_LAST},{S3T}!$C${ST_FIRST}:$C${ST_LAST},$A{ri})",
         a["margin_amt"]),
        (f'=COUNTIFS({S2T}!$C${PR_FIRST}:$C${PR_LAST},$A{ri},'
         f'{S2T}!$Q${PR_FIRST}:$Q${PR_LAST},"竞品对标生效")', pv["竞品对标生效"]),
        (f'=COUNTIFS({S2T}!$C${PR_FIRST}:$C${PR_LAST},$A{ri},'
         f'{S2T}!$Q${PR_FIRST}:$Q${PR_LAST},"毛利率约束触发")', pv["毛利率约束触发"]),
        (f'=COUNTIFS({S2T}!$C${PR_FIRST}:$C${PR_LAST},$A{ri},'
         f'{S2T}!$Q${PR_FIRST}:$Q${PR_LAST},"加成率越界-待复核")', pv["加成率越界-待复核"]),
        (f'=COUNTIFS({S3T}!$C${ST_FIRST}:$C${ST_LAST},$A{ri},'
         f'{S3T}!$I${ST_FIRST}:$I${ST_LAST},"缺货风险")', sv["缺货风险"]),
        (f'=COUNTIFS({S3T}!$C${ST_FIRST}:$C${ST_LAST},$A{ri},'
         f'{S3T}!$I${ST_FIRST}:$I${ST_LAST},"正常")', sv["正常"]),
        (f'=COUNTIFS({S3T}!$C${ST_FIRST}:$C${ST_LAST},$A{ri},'
         f'{S3T}!$I${ST_FIRST}:$I${ST_LAST},"积压风险")', sv["积压风险"]),
    ]
    fmts = {2: INT_FMT, 3: INT_FMT, 4: INT_FMT, 5: NUM2_FMT, 6: NUM2_FMT,
            7: NUM2_FMT, 8: NUM2_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT,
            12: INT_FMT, 13: INT_FMT, 14: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_ca, ri, col, val, fmt=fmts.get(col))
ca_tr = CA_TOT
put(ws_ca, ca_tr, 1, "合计", bold=True)
_tot_n = sum(a["n"] for a in CAT_AGG.values())
_tot_st = sum(a["stocked_cells"] for a in CAT_AGG.values())
_tot_q = sum(a["qty"] for a in CAT_AGG.values())
_tot_c = sum(a["cost_amt"] for a in CAT_AGG.values())
_tot_d = sum(a["daily"] for a in CAT_AGG.values())
_tot_r = sum(a["revenue"] for a in CAT_AGG.values())
_tot_m = sum(a["margin_amt"] for a in CAT_AGG.values())
_tot_pv = {"竞品对标生效": 0, "毛利率约束触发": 0, "加成率越界-待复核": 0}
_tot_sv = {"缺货风险": 0, "正常": 0, "积压风险": 0}
for s in SKUS:
    _tot_pv[s["price_verdict"]] += 1
    _tot_sv[s["stock_verdict"]] += 1
_ca_tot = [_tot_n, _tot_st, _tot_q, _tot_c, _tot_d, _tot_r, _tot_m,
           _tot_pv["竞品对标生效"], _tot_pv["毛利率约束触发"],
           _tot_pv["加成率越界-待复核"], _tot_sv["缺货风险"],
           _tot_sv["正常"], _tot_sv["积压风险"]]
for col in range(2, len(ca_head) + 1):
    L = get_column_letter(col)
    put(ws_ca, ca_tr, col, (f"=SUM({L}{CA_FIRST}:{L}{CA_LAST})",
                            _ca_tot[col - 2]),
        fmt=NUM2_FMT if col in (5, 6, 7, 8) else INT_FMT, bold=True)
autowidth(ws_ca, [14, 8, 11, 13, 15, 14, 15, 14, 10, 10, 8, 9, 8, 8])
wrap_all(ws_ca)
print("cat sheet done")

# ---- Sheet7 仓库维度库存分析 ----
wh_head = ["仓库编码", "仓库名称", "铺货SKU数", "未铺货SKU数", "分配数量合计",
           "采购成本金额合计", "计划日均需求合计", "预计销售收入合计",
           "预计毛利额合计", "最低仓覆盖天数", "铺货率", "备注"]
for ccol, h in enumerate(wh_head, 1):
    put(ws_wh, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_wh.cell(row=1, column=1,
           value=f"{ENTITY} · {BATCH} 仓库维度库存分析（{len(WAREHOUSES)}仓）").font = TITLE_FONT
ws_wh.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(wh_head))
_wh_note = {0: "中央仓，全渠道退货与大促调拨枢纽", 1: "华东前置仓，日均需求第二大",
            2: "华北区域仓", 3: "华南区域仓", 4: "西南区域仓"}
for ri, w in enumerate(WAREHOUSES, WH_FIRST):
    wi = ri - WH_FIRST
    a = WH_AGG[w[0]]
    vals = [
        w[0], w[1],
        (f'=COUNTIFS({S4T}!$D${SC_FIRST}:$D${SC_LAST},$A{ri},'
         f'{S4T}!$L${SC_FIRST}:$L${SC_LAST},">0")', a["stocked_n"]),
        (f'=COUNTIFS({S4T}!$D${SC_FIRST}:$D${SC_LAST},$A{ri},'
         f'{S4T}!$L${SC_FIRST}:$L${SC_LAST},0)', a["unstocked_n"]),
        (f"=SUMIFS({S4T}!$L${SC_FIRST}:$L${SC_LAST},{S4T}!$D${SC_FIRST}:$D${SC_LAST},$A{ri})",
         a["qty"]),
        (f"=SUMIFS({S4T}!$P${SC_FIRST}:$P${SC_LAST},{S4T}!$D${SC_FIRST}:$D${SC_LAST},$A{ri})",
         a["cost_amt"]),
        (f"=SUMIFS({S4T}!$M${SC_FIRST}:$M${SC_LAST},{S4T}!$D${SC_FIRST}:$D${SC_LAST},$A{ri})",
         a["daily_demand"]),
        (f"=SUMIFS({S4T}!$Q${SC_FIRST}:$Q${SC_LAST},{S4T}!$D${SC_FIRST}:$D${SC_LAST},$A{ri})",
         a["revenue"]),
        (f"=SUMIFS({S4T}!$R${SC_FIRST}:$R${SC_LAST},{S4T}!$D${SC_FIRST}:$D${SC_LAST},$A{ri})",
         a["margin_amt"]),
        (f'=MINIFS({S4T}!$N${SC_FIRST}:$N${SC_LAST},{S4T}!$D${SC_FIRST}:$D${SC_LAST},$A{ri},'
         f'{S4T}!$L${SC_FIRST}:$L${SC_LAST},">0")', q4(a["min_cov"])),
        (f"=ROUND(C{ri}/COUNTA({S2T}!$A${PR_FIRST}:$A${PR_LAST}),6)",
         q6(D(a["stocked_n"]) / N_SKUS)),
        _wh_note.get(wi, ""),
    ]
    fmts = {3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: NUM2_FMT, 7: NUM2_FMT,
            8: NUM2_FMT, 9: NUM2_FMT, 10: "0.0000", 11: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_wh, ri, col, val, fmt=fmts.get(col))
put(ws_wh, WH_TOT, 1, "合计", bold=True)
for col in range(2, len(wh_head) + 1):
    L = get_column_letter(col)
    if col in (3, 4):
        cache = {"stocked_n": CELL_AGG["stocked"], "unstocked_n": N_CELLS - CELL_AGG["stocked"]}.get(
            {3: "stocked_n", 4: "unstocked_n"}[col], 0) if False else (
            CELL_AGG["stocked"] if col == 3 else N_CELLS - CELL_AGG["stocked"])
        put(ws_wh, WH_TOT, col, (f"=SUM({L}{WH_FIRST}:{L}{WH_LAST})", cache),
            fmt=INT_FMT, bold=True)
    elif col == 10:
        put(ws_wh, WH_TOT, col, (f"=MIN({L}{WH_FIRST}:{L}{WH_LAST})",
                                 min(q4(a["min_cov"]) for a in WH_AGG.values())),
            fmt="0.0000", bold=True)
    elif col == 11:
        put(ws_wh, WH_TOT, col, (f"=ROUND(C{WH_TOT}/COUNTA({S2T}!$A${PR_FIRST}:$A${PR_LAST}),6)",
                                 q6(D(CELL_AGG["stocked"]) / N_SKUS)),
            fmt=PCT6_FMT, bold=True)
    elif col in (5, 6, 7, 8, 9):
        _key = {5: "qty", 6: "cost_amt", 7: "daily_demand", 8: "revenue", 9: "margin_amt"}[col]
        _val = {"qty": TOTAL_AGG["qty"], "cost_amt": TOTAL_AGG["cost_amt"],
                "daily_demand": TOTAL_AGG["daily"], "revenue": TOTAL_AGG["revenue"],
                "margin_amt": TOTAL_AGG["margin_amt"]}[_key]
        put(ws_wh, WH_TOT, col, (f"=SUM({L}{WH_FIRST}:{L}{WH_LAST})", _val),
            fmt=INT_FMT if col == 5 else NUM2_FMT, bold=True)
    else:
        put(ws_wh, WH_TOT, col, "", bold=True)
autowidth(ws_wh, [10, 20, 10, 11, 13, 15, 15, 15, 14, 13, 10, 40])
wrap_all(ws_wh)
print("wh sheet done")

# ---- Sheet8 归集闭合校验 ----
cl_head = ["校验项目", "SKU明细层", "品类层", "仓库层", "SKU×仓层", "全批次层",
           "最大绝对差", "判定"]
for ccol, h in enumerate(cl_head, 1):
    put(ws_cl, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cl.cell(row=1, column=1,
           value=f"{ENTITY} · {BATCH} 归集闭合校验（六项指标五层逐级加总）").font = TITLE_FONT
ws_cl.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cl_head))
# 行：B=SKU层 C=品类层 D=仓层 E=单元格层 F=全批次层
_cl_rows = [
    ("铺货记录数（个）",
     f"=SUM({S3T}!$J${ST_FIRST}:$J${ST_LAST})",
     f"=SUM({S6T}!$C${CA_FIRST}:$C${CA_LAST})",
     f"=SUM({S7T}!$C${WH_FIRST}:$C${WH_LAST})",
     f'=COUNTIF({S4T}!$L${SC_FIRST}:$L${SC_LAST},">0")',
     f"={S6T}!$C${CA_TOT}", CELL_AGG["stocked"], INT_FMT),
    ("分配数量合计（件）",
     f"=SUM({S3T}!$E${ST_FIRST}:$E${ST_LAST})",
     f"=SUM({S6T}!$D${CA_FIRST}:$D${CA_LAST})",
     f"=SUM({S7T}!$E${WH_FIRST}:$E${WH_LAST})",
     f"=SUM({S4T}!$L${SC_FIRST}:$L${SC_LAST})",
     f"={S6T}!$D${CA_TOT}", TOTAL_AGG["qty"], INT_FMT),
    ("采购成本金额合计（元）",
     f"=SUM({S3T}!$N${ST_FIRST}:$N${ST_LAST})",
     f"=SUM({S6T}!$E${CA_FIRST}:$E${CA_LAST})",
     f"=SUM({S7T}!$F${WH_FIRST}:$F${WH_LAST})",
     f"=SUM({S4T}!$P${SC_FIRST}:$P${SC_LAST})",
     f"={S6T}!$E${CA_TOT}", TOTAL_AGG["cost_amt"], NUM2_FMT),
    ("计划日均销量合计（件/天）",
     f"=SUM({S3T}!$D${ST_FIRST}:$D${ST_LAST})",
     f"=SUM({S6T}!$F${CA_FIRST}:$F${CA_LAST})",
     f"=SUM({S7T}!$G${WH_FIRST}:$G${WH_LAST})",
     f"=SUM({S4T}!$M${SC_FIRST}:$M${SC_LAST})",
     f"={S6T}!$F${CA_TOT}", TOTAL_AGG["daily"], NUM2_FMT),
    ("预计销售收入合计（元，91天需求口径）",
     f"=SUM({S3T}!$O${ST_FIRST}:$O${ST_LAST})",
     f"=SUM({S6T}!$G${CA_FIRST}:$G${CA_LAST})",
     f"=SUM({S7T}!$H${WH_FIRST}:$H${WH_LAST})",
     f"=SUM({S4T}!$Q${SC_FIRST}:$Q${SC_LAST})",
     f"={S6T}!$G${CA_TOT}", TOTAL_AGG["revenue"], NUM2_FMT),
    ("预计毛利额合计（元）",
     f"=SUM({S3T}!$P${ST_FIRST}:$P${ST_LAST})",
     f"=SUM({S6T}!$H${CA_FIRST}:$H${CA_LAST})",
     f"=SUM({S7T}!$I${WH_FIRST}:$I${WH_LAST})",
     f"=SUM({S4T}!$R${SC_FIRST}:$R${SC_LAST})",
     f"={S6T}!$H${CA_TOT}", TOTAL_AGG["margin_amt"], NUM2_FMT),
]
for ri, (name, fb, fc, fd, fe, ff, cache, fmt) in enumerate(_cl_rows, 4):
    put(ws_cl, ri, 1, name)
    for col, f in zip(range(2, 7), (fb, fc, fd, fe, ff)):
        put(ws_cl, ri, col, (f, cache), fmt=fmt)
    put(ws_cl, ri, 7, (f"=ROUND(MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),"
                        f"ABS(B{ri}-E{ri}),ABS(B{ri}-F{ri})),2)", D(0)),
        fmt="0.00")
    put(ws_cl, ri, 8, (f'=IF(G{ri}=0,"闭合","不闭合")', "闭合"))
put(ws_cl, 10, 1, "口径：五层（SKU明细/品类/仓库/SKU×仓单元格/全批次）逐级加总，"
                  "最大绝对差必须为0；金额差异容忍2位小数，计数与数量差异必须为0。",
    bold=True)
ws_cl.merge_cells(start_row=10, start_column=1, end_row=10, end_column=8)
autowidth(ws_cl, [34, 18, 18, 18, 18, 20, 12, 10])
wrap_all(ws_cl)
print("closure sheet done")

# ---- Sheet1 定价库存结论总览 ----
sm_head = ["指标", "数值", "单位", "口径说明"]
for ccol, h in enumerate(sm_head, 1):
    put(ws_sum, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_sum.cell(row=1, column=1,
            value=f"{ENTITY} · {BATCH} 新品上新定价与库存配置结论总览").font = TITLE_FONT
ws_sum.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)

_sm = []  # (name, formula, cache, unit, note, fmt)
_sm.append(("批次SKU数", f"=COUNTA({S2T}!$A${PR_FIRST}:$A${PR_LAST})", N_SKUS, "个",
            "本批次上新SKU总数", INT_FMT))
_sm.append(("品类数", f"=COUNTA({S6T}!$A${CA_FIRST}:$A${CA_LAST})", len(CATS), "个",
            "覆盖母婴7大品类", INT_FMT))
_sm.append(("履约仓库数", f"=COUNTA({S7T}!$A${WH_FIRST}:$A${WH_LAST})", len(WAREHOUSES), "个",
            "全国5仓", INT_FMT))
_sm.append(("上新执行天数",
            f"=DATE({PERIOD_END.year},{PERIOD_END.month},{PERIOD_END.day})"
            f"-DATE({PERIOD_START.year},{PERIOD_START.month},{PERIOD_START.day})+1",
            PERIOD_DAYS, "天", "2026-04-01至2026-06-30共91天", INT_FMT))
_sm.append(("SKU×仓单元格数", f"=COUNTA({S4T}!$A${SC_FIRST}:$A${SC_LAST})", N_CELLS, "个",
            "42SKU×5仓=210个库存分配单元格", INT_FMT))
_sm.append(("铺货单元格数", f'=COUNTIF({S4T}!$L${SC_FIRST}:$L${SC_LAST},">0")',
            CELL_AGG["stocked"], "个", "分配数量>0的单元格", INT_FMT))
_sm.append(("未铺货单元格数", f'=COUNTIF({S4T}!$L${SC_FIRST}:$L${SC_LAST},0)',
            N_CELLS - CELL_AGG["stocked"], "个", "分配数量=0判未铺货", INT_FMT))
_sm.append(("未铺货率",
            None, None, "%", "未铺货单元格÷总单元格", PCT6_FMT))  # 公式在写入时按行号回填
_sm.append(("采购数量合计（件）", f"=SUM({S3T}!$E${ST_FIRST}:$E${ST_LAST})",
            TOTAL_AGG["qty"], "件", "五层闭合指标M2", INT_FMT))
_sm.append(("采购成本金额合计（元）", f"=SUM({S3T}!$N${ST_FIRST}:$N${ST_LAST})",
            q2(TOTAL_AGG["cost_amt"]), "元", "Σ分配数量×SKU成本价，五层闭合指标M3", NUM2_FMT))
_sm.append(("计划日均销量合计（件/天）", f"=SUM({S3T}!$D${ST_FIRST}:$D${ST_LAST})",
            TOTAL_AGG["daily"], "件/天", "五层闭合指标M4", NUM2_FMT))
_sm.append(("预计销售收入合计（元）",
            f"=SUM({S3T}!$O${ST_FIRST}:$O${ST_LAST})", q2(TOTAL_AGG["revenue"]), "元",
            "Σ日均销量×91天×售价，需求口径不扣缺货，五层闭合指标M5", NUM2_FMT))
_sm.append(("预计毛利额合计（元）", f"=SUM({S3T}!$P${ST_FIRST}:$P${ST_LAST})",
            q2(TOTAL_AGG["margin_amt"]), "元",
            "Σ日均销量×91天×(售价-成本)，五层闭合指标M6", NUM2_FMT))
_sm.append(("预计毛利率", None, None, "%", "预计毛利额÷预计销售收入", PCT6_FMT))
_sm.append(("竞品对标生效SKU数",
            f'=COUNTIF({S2T}!$Q${PR_FIRST}:$Q${PR_LAST},"竞品对标生效")',
            sum(1 for s in SKUS if s["price_verdict"] == "竞品对标生效"), "个",
            "对标价≥毛利率底价且加成率在判定带内", INT_FMT))
_sm.append(("毛利率约束触发SKU数",
            f'=COUNTIF({S2T}!$Q${PR_FIRST}:$Q${PR_LAST},"毛利率约束触发")',
            sum(1 for s in SKUS if s["price_verdict"] == "毛利率约束触发"), "个",
            "对标价低于毛利率底价，取底价", INT_FMT))
_sm.append(("加成率越界SKU数",
            f'=COUNTIF({S2T}!$Q${PR_FIRST}:$Q${PR_LAST},"加成率越界-待复核")',
            sum(1 for s in SKUS if s["price_verdict"] == "加成率越界-待复核"), "个",
            "加成率超出品类判定带，暂缓上架", INT_FMT))
_sm.append(("缺货风险SKU数", f'=COUNTIF({S3T}!$I${ST_FIRST}:$I${ST_LAST},"缺货风险")',
            _sv["缺货风险"], "个", "覆盖天数<品类安全天数", INT_FMT))
_sm.append(("正常SKU数", f'=COUNTIF({S3T}!$I${ST_FIRST}:$I${ST_LAST},"正常")',
            _sv["正常"], "个", "安全天数≤覆盖天数<积压天数", INT_FMT))
_sm.append(("积压风险SKU数", f'=COUNTIF({S3T}!$I${ST_FIRST}:$I${ST_LAST},"积压风险")',
            _sv["积压风险"], "个", "覆盖天数≥品类积压天数", INT_FMT))
_sm.append(("库存恰压线SKU数", f'=COUNTIF({S3T}!$K${ST_FIRST}:$K${ST_LAST},"*恰压线*")',
            sum(1 for s in SKUS if s["stock_role"].startswith("boundary")), "个",
            "覆盖天数=安全/积压天数判例", INT_FMT))
_sm.append(("价格恰压线SKU数", f'=COUNTIF({S2T}!$R${PR_FIRST}:$R${PR_LAST},"*恰压线*")',
            sum(1 for s in SKUS if "恰压线" in (s["price_note"] or "")), "个",
            "对标价=毛利率底价判例", INT_FMT))
_sm.append(("舍入边界判例数", f'=COUNTIF({S2T}!$R${PR_FIRST}:$R${PR_LAST},"*ROUND_HALF_UP*")',
            sum(1 for s in SKUS if "ROUND_HALF_UP" in (s["price_note"] or "")), "个",
            "0.005边界ROUND_HALF_UP判例", INT_FMT))
_sm.append(("联动-暂缓上架SKU数",
            f'=COUNTIF({S5T}!$K${LI_FIRST}:$K${LI_LAST},"价格复核-暂缓上架")',
            _lk["价格复核-暂缓上架"], "个", "加成率越界优先暂缓", INT_FMT))
_sm.append(("联动-价格冻结SKU数",
            f'=COUNTIF({S5T}!$K${LI_FIRST}:$K${LI_LAST},"缺货风险-价格冻结")',
            _lk["缺货风险-价格冻结"], "个", "缺货SKU冻结折扣", INT_FMT))
_sm.append(("联动-清货评估SKU数",
            f'=COUNTIF({S5T}!$K${LI_FIRST}:$K${LI_LAST},"积压风险-清货评估")',
            _lk["积压风险-清货评估"], "个", "积压SKU评估清货价", INT_FMT))
_sm.append(("联动-标准价执行SKU数",
            f'=COUNTIF({S5T}!$K${LI_FIRST}:$K${LI_LAST},"正常-标准价执行")',
            _lk["正常-标准价执行"], "个", "水位正常按标准价执行", INT_FMT))
_sm.append(("铺货缺口SKU数（漏损率>20%）",
            f'=COUNTIF({S5T}!$H${LI_FIRST}:$H${LI_LAST},"需求漏损超20%-补货评估")',
            sum(1 for s in SKUS if s["leak_flag"]), "个", "存在未铺货仓致需求漏损超阈值", INT_FMT))
_sm.append(("最低SKU覆盖天数", f"=MIN({S3T}!$F${ST_FIRST}:$F${ST_LAST})",
            min(D(s["days"]) for s in SKUS), "天", "SKU级覆盖天数最小值", "0"))
_sm.append(("最高SKU覆盖天数", f"=MAX({S3T}!$F${ST_FIRST}:$F${ST_LAST})",
            max(D(s["days"]) for s in SKUS), "天", "SKU级覆盖天数最大值", "0"))
_sm.append(("最大归集闭合差", f"=MAX({S8T}!$G$4:$G$9)", D(0), "元",
            "六项指标五层最大绝对差，必须=0", "0.00"))
_sm.append(("全部闭合", f'=IF(B{len(_sm)+3}=0,"是","否")', "是", "—",
            "全部闭合差=0判定", None))
_sm.append(("恰压线判例合计",
            None, None, "项", "库存恰压线+价格恰压线+舍入边界", INT_FMT))

_sm_row_of = {}
_ri = 4
for name, f, cache, unit, note, fmt in _sm:
    _sm_row_of[name] = _ri
    if f is None and name == "未铺货率":
        f = (f"=IF(B{_sm_row_of['SKU×仓单元格数']}>0,"
             f"ROUND(B{_sm_row_of['未铺货单元格数']}/B{_sm_row_of['SKU×仓单元格数']},6),0)")
        cache = q6(D(N_CELLS - CELL_AGG["stocked"]) / N_CELLS)
    elif f is None and name == "预计毛利率":
        f = (f"=IF(B{_sm_row_of['预计销售收入合计（元）']}>0,"
             f"ROUND(B{_sm_row_of['预计毛利额合计（元）']}/B{_sm_row_of['预计销售收入合计（元）']},6),0)")
        cache = q6(TOTAL_AGG["margin_amt"] / TOTAL_AGG["revenue"])
    elif f is None and name == "全部闭合":
        f = f'=IF(B{_sm_row_of["最大归集闭合差"]}=0,"是","否")'
    elif f is None and name == "恰压线判例合计":
        f = (f"=B{_sm_row_of['库存恰压线SKU数']}+B{_sm_row_of['价格恰压线SKU数']}"
             f"+B{_sm_row_of['舍入边界判例数']}")
        cache = (sum(1 for s in SKUS if s["stock_role"].startswith("boundary"))
                 + sum(1 for s in SKUS if "恰压线" in (s["price_note"] or ""))
                 + sum(1 for s in SKUS if "ROUND_HALF_UP" in (s["price_note"] or "")))
    put(ws_sum, _ri, 1, name)
    put(ws_sum, _ri, 2, (f, cache) if f else cache, fmt=fmt)
    put(ws_sum, _ri, 3, unit)
    put(ws_sum, _ri, 4, note)
    _ri += 1
sm_last = _ri - 1
put(ws_sum, sm_last + 1, 1,
    "口径：预计销售收入与毛利为上新执行期91天需求口径（计划日均销量×天数×价格），"
    "不扣除缺货损失与清货折扣；金额ROUND_HALF_UP保留2位，比例保留6位。",
    bold=True)
ws_sum.merge_cells(start_row=sm_last + 1, start_column=1,
                   end_row=sm_last + 1, end_column=4)
autowidth(ws_sum, [30, 16, 8, 80])
wrap_all(ws_sum)
print("summary sheet done")

# ---- Sheet9 上新定价与库存配置报告 ----
_margin_rate = TOTAL_AGG["margin_amt"] / TOTAL_AGG["revenue"]
rep_lines = [
    ("上新定价与库存配置报告", True),
    ("", False),
    ("一、任务范围与数据基础", True),
    (f"本次为棉朵BloomBaby常态新品上架批次{BATCH}（非大促专项）的定价与库存配置，"
     f"上新执行期{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}共{PERIOD_DAYS}天，"
     f"计划上架日{LAUNCH_DATE.isoformat()}，价格库存配置截止{CONFIG_DATE.isoformat()}。"
     f"覆盖{N_SKUS}个SKU、{len(CATS)}个品类、{len(WAREHOUSES)}个履约仓，"
     f"SKU×仓分配单元格共{N_CELLS}个，其中铺货{CELL_AGG['stocked']}个、未铺货{N_CELLS - CELL_AGG['stocked']}个。"
     f"全部核算仅依据附件01-05输入事实，未使用外部资料。", False),
    ("二、定价结论（三价决策）", True),
    (f"按P=MAX(竞品对标价,毛利率底价)唯一取值规则：竞品对标生效{_pv['竞品对标生效']}个SKU，"
     f"毛利率约束触发{_pv['毛利率约束触发']}个SKU（对标价低于毛利率底价，取底价执行），"
     f"加成率越界-待复核{_pv['加成率越界-待复核']}个SKU（加成率超出品类判定带，"
     f"暂缓上架并提交定价复核组）。恰压线判例：对标价=毛利率底价1个SKU按对标生效；"
     f"对标价乘积0.005边界按ROUND_HALF_UP向上舍入1个SKU。", False),
    ("三、库存水位结论（公司口径）", True),
    (f"按覆盖天数=分配数量÷计划日均销量对照品类安全/积压阈值："
     f"正常{_sv['正常']}个SKU、缺货风险{_sv['缺货风险']}个SKU、积压风险{_sv['积压风险']}个SKU。"
     f"恰压线判例2个SKU（覆盖天数=安全天数判正常、=积压天数判积压），按规则字面档位判定。"
     f"SKU×仓单元格层判定：正常{CELL_VERDICTS['正常']}、缺货风险{CELL_VERDICTS['缺货风险']}、"
     f"积压风险{CELL_VERDICTS['积压风险']}、未铺货{CELL_VERDICTS['未铺货']}。", False),
    ("四、价格-库存联动校验结论", True),
    (f"联动判定分布：价格复核-暂缓上架{_lk['价格复核-暂缓上架']}个（越界优先）、"
     f"缺货风险-价格冻结{_lk['缺货风险-价格冻结']}个（现价执行禁止折扣）、"
     f"积压风险-清货评估{_lk['积压风险-清货评估']}个（清货价下限=毛利率底价）、"
     f"正常-标准价执行{_lk['正常-标准价执行']}个。"
     f"铺货缺口{sum(1 for s in SKUS if s['leak_flag'])}个SKU需求漏损率超20%，"
     f"需评估补货仓与调拨方案。", False),
    ("五、归集闭合校验", True),
    (f"六项闭合指标（铺货记录数/分配数量/采购成本金额/计划日均销量/预计销售收入/预计毛利额）"
     f"在SKU明细、品类、仓库、SKU×仓单元格、全批次五层逐级加总，"
     f"最大绝对差全部=0，判定全部闭合。", False),
    ("六、关键测算结果", True),
    (f"采购数量合计{TOTAL_AGG['qty']}件，采购成本金额合计{q2(TOTAL_AGG['cost_amt']):,.2f}元；"
     f"计划日均销量合计{TOTAL_AGG['daily']}件/天；"
     f"预计销售收入合计{q2(TOTAL_AGG['revenue']):,.2f}元，"
     f"预计毛利额合计{q2(TOTAL_AGG['margin_amt']):,.2f}元，"
     f"预计毛利率{_margin_rate * 100:.2f}%。", False),
    ("七、管理建议", True),
    ("1. 2个加成率越界SKU暂缓上架，先由定价复核组复核竞品中位价与成本录入，再决定是否上架；"
     "2. 6个缺货风险SKU执行价格冻结并优先补货/调拨，避免降价加速断货；"
     "3. 7个积压风险SKU评估清货价，清货价下限为毛利率底价，贴底SKU（清货空间=0）建议退货或搭赠；"
     "4. 铺货缺口SKU补齐未铺货仓或调整需求权重预期，降低区域缺货与水位失真；"
     "5. 恰压线判例（库存2项、价格1项、舍入1项）已按闭区间规则判定，复核时不得主观抬档。", False),
]
_rp_r = 1
for text, is_title in rep_lines:
    c = ws_rp.cell(row=_rp_r, column=1, value=text)
    if is_title:
        c.font = Font(bold=True, size=12 if _rp_r == 1 else 11)
    _rp_r += 1
ws_rp.column_dimensions["A"].width = 110
print("report sheet done")

# ---- 保存与回读验证 ----
DELIV = "棉朵BloomBaby_新品上新定价与库存配置底稿.xlsx"
deliv_path = os.path.join(DEL, DELIV)
_expected_cache = dict(FORMULA_CACHE)
save_with_cache(wb, deliv_path)
_verify_errors = verify_formula_cache(deliv_path, _expected_cache)
assert not _verify_errors, _verify_errors[:10]
n_formula = len(_expected_cache)
print("deliverable saved:", deliv_path, "| formula nodes:", n_formula)

# ---- 语义回读复核（data_only） ----
wb2 = openpyxl.load_workbook(deliv_path, data_only=True)
errs = []
def _num(ws_name, cell):
    v = wb2[ws_name][cell].value
    return float(v) if isinstance(v, (int, float)) else 0.0
_s3 = wb2["SKU库存水位配置"]
_s4 = wb2["SKU仓库存分配明细"]
_s8 = wb2["归集闭合校验"]
if abs(sum(_num("SKU库存水位配置", f"E{r}") for r in range(ST_FIRST, ST_LAST + 1))
       - float(TOTAL_AGG["qty"])) > 0.01:
    errs.append("S3 qty sum mismatch")
if abs(sum(_num("SKU库存水位配置", f"O{r}") for r in range(ST_FIRST, ST_LAST + 1))
       - float(q2(TOTAL_AGG["revenue"]))) > 0.05:
    errs.append("S3 revenue sum mismatch")
if abs(sum(_num("SKU仓库存分配明细", f"L{r}") for r in range(SC_FIRST, SC_LAST + 1))
       - float(TOTAL_AGG["qty"])) > 0.01:
    errs.append("S4 qty sum mismatch")
if abs(sum(_num("SKU仓库存分配明细", f"Q{r}") for r in range(SC_FIRST, SC_LAST + 1))
       - float(q2(TOTAL_AGG["revenue"]))) > 0.05:
    errs.append("S4 revenue sum mismatch")
for r in range(4, 10):
    if _num("归集闭合校验", f"G{r}") != 0:
        errs.append(f"closure row{r} diff nonzero")
    if wb2["归集闭合校验"][f"H{r}"].value != "闭合":
        errs.append(f"closure row{r} not 闭合")
_outlier_row = PR_FIRST + next(i for i, s in enumerate(SKUS)
                              if s["price_verdict"] == "加成率越界-待复核")
if wb2["SKU定价策略明细"][f"Q{_outlier_row}"].value != "加成率越界-待复核":
    errs.append("S2 outlier verdict mismatch")
assert not errs, errs
print("semantic recheck: all closure diffs = 0, key sums consistent")

# ---- 禁用词扫描（全部xlsx解包XML） ----
BANNED = ["朵芽", "Dooya", "dooya", "乐购优品"]
def scan_banned(path):
    import zipfile
    hits = []
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.endswith(".xml") or n.endswith(".rels"):
                data = z.read(n).decode("utf-8", "ignore")
                for b in BANNED:
                    if b in data:
                        hits.append((os.path.basename(path), n, b))
    return hits
all_xlsx = [os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx")]
all_xlsx.append(deliv_path)
banned_hits = []
for p in all_xlsx:
    banned_hits.extend(scan_banned(p))
assert not banned_hits, banned_hits
print("banned-token scan: clean across", len(all_xlsx), "xlsx files")

# ---- spec.json ----
ATTACH_NAMES = sorted(f for f in os.listdir(ATT) if f.endswith(".xlsx"))
assert len(ATTACH_NAMES) == 5, ATTACH_NAMES
PROMPT = (
    "你是棉朵BloomBaby（棉朵（上海）母婴科技有限公司）商品中心商品组的资深商品定价与库存配置专家。"
    "公司2026年第二季度常态新品上新批次XS-2026Q2共42个SKU（覆盖纸尿裤与湿巾、婴童护理、喂养、睡眠、服饰、玩具、孕产母婴7个品类），"
    "计划于2026-04-06上架、上新执行期2026-04-01至2026-06-30共91天，需在2026-04-03配置截止前完成全批次"
    "SKU×5仓（上海中央仓/杭州/北京/广州/成都）的价格与库存配置，并出具结构化Excel底稿。"
    "请仅依据附件01-05独立完成配置，不要使用外部资料。\n\n"
    "必须完成的工作：\n"
    "1. 建立批次、7品类、5仓与42SKU的核算口径：三价决策P=MAX(竞品对标价,毛利率底价)，"
    "对标价=ROUND(竞品中位价×对标系数,2)，底价=CEILING(成本÷(1-毛利率下限),0.01)；"
    "库存覆盖天数=分配数量÷计划日均销量，对照品类安全/积压天数判定水位。\n"
    "2. 逐SKU计算成本加成参考价、竞品对标价、毛利率底价、最终售价、毛利率、加成率，"
    "按加成率判定带判定竞品对标生效/毛利率约束触发/加成率越界-待复核三类定价判定，"
    "0.005舍入边界一律ROUND_HALF_UP。\n"
    "3. 按SKU×仓分配矩阵铺货（分配数量合计=采购数量），逐单元格计算仓日均需求、"
    "仓覆盖天数与未铺货/缺货/正常/积压判定，识别需求漏损率>20%的铺货缺口。\n"
    "4. 执行价格-库存联动校验：越界暂缓上架优先于缺货价格冻结、积压清货评估、标准价执行，"
    "清货价下限=毛利率底价；恰压线（覆盖天数=安全/积压天数、对标价=底价）按闭区间规则字面判定。\n"
    "5. 输出SKU、品类、仓库、SKU×仓单元格、全批次五层汇总，完成铺货记录数、分配数量、"
    "采购成本金额、计划日均销量、预计销售收入、预计毛利额六项指标的逐级闭合校验，"
    "最大绝对差必须=0。\n"
    "6. 形成结构化Excel底稿：结论总览、SKU定价策略明细、SKU库存水位配置、SKU×仓库存分配明细、"
    "价格-库存联动校验、品类汇总分析、仓库维度库存分析、归集闭合校验、配置报告九张工作表，"
    "关键结果使用真实公式并保证缓存值与实算一致。"
)
STEPS = [
    "读取附件01任务总账、附件02定价策略与毛利率规范、附件05联动判定规范，锁定42SKU×7品类×5仓=210单元格的配置口径：P=MAX(V_bench,V_min)，覆盖天数=分配数量÷日均销量，恰压线按闭区间规则字面判定。",
    "读取附件03 SKU成本与竞品对标台账与附件04采购与库存水位台账，建立SKU级索引，逐SKU复核成本价、竞品中位价、对标系数、采购数量与日均销量。",
    "按SKU逐一计算V_bench=ROUND(竞品中位价×系数,2)、V_min=CEILING(成本÷(1-毛利率下限),0.01)、V_add=ROUND(成本×(1+加成率),2)，取P=MAX(V_bench,V_min)；对标价乘积0.005边界按ROUND_HALF_UP。",
    "按品类判定带复核加成率=(P-成本)÷成本与毛利率=(P-成本)÷P：对标价≥底价且加成率在带内判竞品对标生效，低于底价判毛利率约束触发取底价，超出判定带判加成率越界-待复核。",
    "按SKU×仓分配矩阵逐单元格计算仓日均需求=日均销量×仓权重、仓覆盖天数=分配数量÷仓日均需求，判定未铺货/缺货/正常/积压；SKU级覆盖天数对照品类安全/积压天数判水位，恰压线按字面档位。",
    "执行价格-库存联动：加成率越界→暂缓上架优先，缺货→价格冻结，积压→清货评估（清货价下限=毛利率底价），其余标准价执行；识别需求漏损率>20%的铺货缺口SKU。",
    "完成五层归集闭合校验（铺货记录数/分配数量/采购成本金额/计划日均销量/预计销售收入/预计毛利额，最大绝对差=0）并形成九表结构化Excel底稿。",
]
GOLDEN = (
    "《棉朵BloomBaby_新品上新定价与库存配置底稿》目标结论\n\n"
    "一、总体结论\n"
    f"本批次为常态新品上架XS-2026Q2（非大促专项），上新执行期2026-04-01至2026-06-30共91天，"
    f"覆盖42个SKU、7个品类、5个履约仓，SKU×仓分配单元格210个（铺货166、未铺货44）。"
    f"采购数量合计{TOTAL_AGG['qty']}件，采购成本金额合计{q2(TOTAL_AGG['cost_amt']):,.2f}元，"
    f"计划日均销量合计{TOTAL_AGG['daily']}件/天。预计销售收入合计{q2(TOTAL_AGG['revenue']):,.2f}元，"
    f"预计毛利额合计{q2(TOTAL_AGG['margin_amt']):,.2f}元，预计毛利率{_margin_rate * 100:.2f}%。\n\n"
    "二、定价结论\n"
    f"三价决策P=MAX(竞品对标价,毛利率底价)：竞品对标生效{_pv['竞品对标生效']}个SKU、"
    f"毛利率约束触发{_pv['毛利率约束触发']}个SKU（取毛利率底价）、"
    f"加成率越界-待复核{_pv['加成率越界-待复核']}个SKU（暂缓上架）。"
    "恰压线判例：对标价=底价1个SKU按对标生效；对标价乘积0.005边界按ROUND_HALF_UP舍入1个SKU。\n\n"
    "三、库存水位结论\n"
    f"覆盖天数对照品类阈值：正常{_sv['正常']}、缺货风险{_sv['缺货风险']}、积压风险{_sv['积压风险']}个SKU；"
    f"恰压线判例2个（=安全天数判正常、=积压天数判积压）。"
    f"SKU×仓单元格：正常{CELL_VERDICTS['正常']}、缺货风险{CELL_VERDICTS['缺货风险']}、"
    f"积压风险{CELL_VERDICTS['积压风险']}、未铺货{CELL_VERDICTS['未铺货']}。\n\n"
    "四、联动校验结论\n"
    f"价格复核-暂缓上架{_lk['价格复核-暂缓上架']}、缺货风险-价格冻结{_lk['缺货风险-价格冻结']}、"
    f"积压风险-清货评估{_lk['积压风险-清货评估']}、正常-标准价执行{_lk['正常-标准价执行']}个SKU；"
    f"需求漏损率超20%铺货缺口{sum(1 for s in SKUS if s['leak_flag'])}个SKU。\n\n"
    "五、闭合校验\n"
    "六项指标在SKU/品类/仓库/SKU×仓/全批次五层逐级加总，最大绝对差全部=0，判定全部闭合。"
)
RUBRICS = [
    ["新品上新批次范围与SKU台账完整性",
     "正确识别常态上新批次XS-2026Q2（非大促专项）、上新执行期2026-04-01至2026-06-30共91天、42个SKU、7个品类、5个仓、210个SKU×仓单元格，逐SKU建立编码、品名、品类、成本价、竞品中位价、对标系数、采购数量、日均销量索引，无遗漏、无重复、无串项。",
     "批次边界与对象一致性是全部测算的前提；SKU池或期间错误会导致定价、库存、联动与闭合校验系统性失真。",
     "附件01「任务总账」；附件03「SKU成本与对标台账」；附件04「采购与水位台账」；交付物「SKU定价策略明细」「SKU库存水位配置」。",
     "SKU数42；品类7；仓5；单元格210；期间91天含首尾；SKU索引误差为0。",
     "SKU可在7品类间任意分布、成本与销量可多样化，但每个SKU只能出现一次，上架日与执行期不得混淆。",
     "把42个SKU误作40或45个、把91天误作90或92天、把SKU编码当品类编码、漏掉边界判例SKU。"],
    ["三价决策定价公式与唯一取值规则",
     "逐SKU正确计算V_bench=ROUND(竞品中位价×对标系数,2)、V_min=CEILING(成本÷(1-毛利率下限),0.01)、V_add=ROUND(成本×(1+成本加成率),2)，最终售价P=MAX(V_bench,V_min)唯一取值；V_bench乘积0.005边界按ROUND_HALF_UP向上舍入，底价向上保留2位小数。",
     "定价是本题核心控制点；公式口径、舍入方向与MAX取值任一错误都会改变判定结果。",
     "附件02「定价策略」「舍入与边界」；交付物「SKU定价策略明细」I-L列公式。",
     "42个SKU全部满足P=MAX(V_bench,V_min)；ROUND_HALF_UP边界判例命中；底价CEILING口径一致。",
     "对标系数可<1/==1/>1，成本与竞品价可跨档，但每个SKU只能有一个最终售价。",
     "用四舍五入银行家舍入、把CEILING写成ROUND、取MIN而非MAX、漏算V_add参考价、0.005边界向下舍入。"],
    ["定价三态判定与加成率判定带",
     "按加成率=(P-成本)÷成本对照品类判定带[0.55×加成参考率,1.60×加成参考率]判定：对标价≥底价且加成率在带内判竞品对标生效；对标价<底价判毛利率约束触发并取底价；加成率越界判加成率越界-待复核；对标价=底价恰压线按对标生效。",
     "三态判定决定价格执行与上架动作；判定带与恰压线口径是易错点。",
     "附件02「品类定价参数」；交付物「SKU定价策略明细」Q列、「价格库存联动校验」D列。",
     "定价判定分布：竞品对标生效30、毛利率约束触发10、加成率越界-待复核2；恰压线判例1个。",
     "触发型SKU底价毛利率贴近品类下限；越界型多由竞品中位价偏高或成本偏低引起。",
     "把恰压线误判为触发、漏掉越界判定、加成率分母误用售价、判定带系数用错。"],
    ["SKU×仓库存分配与单元格覆盖天数",
     "按附件04分配矩阵逐单元格铺货：分配数量合计=SKU采购数量；仓日均需求=SKU日均销量×仓需求权重；仓覆盖天数=分配数量÷仓日均需求，对照品类安全/积压天数判未铺货/缺货/正常/积压；SKU级覆盖天数=采购数量÷日均销量判SKU水位。",
     "库存分配是第二大控制点；分配合计、权重归一与覆盖天数口径错误会导致水位与联动全部失真。",
     "附件04「SKU仓分配矩阵」；附件05「库存水位阈值」；交付物「SKU仓库存分配明细」「SKU库存水位配置」。",
     "单元格210个；铺货166、未铺货44；分配数量合计56606件=采购数量合计；SKU水位分布正常29/缺货6/积压7。",
     "各SKU可铺货3~5仓、未铺货仓可不同，但同一SKU各仓分配合计必须等于采购数量。",
     "分配数量与采购数量不符、把未铺货计入缺货、覆盖天数分母用全渠道销量而非仓日均需求、恰压线误抬档。"],
    ["价格-库存联动规则与联动动作",
     "按优先级执行联动：加成率越界→价格复核-暂缓上架；缺货风险→缺货风险-价格冻结（现价执行禁止折扣）；积压风险→积压风险-清货评估（清货价下限=毛利率底价，空间=价-底价）；其余→正常-标准价执行；需求漏损率>20%标记铺货缺口。",
     "联动是定价与库存的耦合控制点；优先级颠倒或清货下限错误会产生错误上架动作。",
     "附件05「联动规则R1~R6」；交付物「价格库存联动校验」K-L列。",
     "联动分布：暂缓上架2、价格冻结6、清货评估6、标准价执行28；漏损率超20%铺货缺口SKU数正确标记。",
     "越界SKU可同时存在缺货或积压库存，但暂缓上架判定优先于价格冻结/清货评估。",
     "让库存判定覆盖越界判定、清货价低于毛利率底价、漏损率阈值用≥而非>、漏掉铺货缺口标记。"],
    ["多维汇总与五层归集闭合校验",
     "输出SKU、品类、仓库、SKU×仓单元格、全批次五层汇总；六项指标（铺货记录数/分配数量/采购成本金额/计划日均销量/预计销售收入/预计毛利额）逐级加总，最大绝对差必须=0，判定全部闭合。",
     "闭合校验是结果可信度的最终闸门；任一层级差异非零即说明上游分配或定价存在错误。",
     "附件05「判定与闭合口径」；交付物「品类汇总分析」「仓库维度库存分析」「归集闭合校验」。",
     "六项指标×五层全部闭合，最大绝对差=0；分品类/分仓合计与全批次一致。",
     "金额保留2位小数、计数与数量差异必须为0；单元格层按数量×成本/销量×权重分摊后逐分闭合。",
     "只给全批次合计不给分层、闭合差四舍五入掩盖差异、把需求口径误作缺货后口径、漏掉单元格层。"],
    ["恰压线与舍入边界判例处理",
     "正确处理全部边界判例：库存覆盖天数=安全天数判正常、=积压天数判积压；对标价=毛利率底价判竞品对标生效；对标价乘积0.005边界按ROUND_HALF_UP向上；毛利率=品类下限判达标（闭区间）。",
     "恰压线判例是评分区分点；主观抬档或舍入方向错误会被判定口径不一致。",
     "附件02「舍入与边界」；附件05「R6恰压线口径」；交付物「SKU库存水位配置」K列、「SKU定价策略明细」R列。",
     "恰压线判例合计4项：库存恰压线2、价格恰压线1、舍入边界1，判定结果与规则字面一致。",
     "判例SKU的库存角色可为boundary_safety/boundary_overstock，价格角色可为tie/rounding。",
     "把=安全天数误判缺货、把=积压天数误判正常、把对标价=底价误判触发、0.005边界向下舍入。"],
    ["需求漏损率与铺货缺口识别",
     "逐SKU计算需求漏损率=1-Σ(铺货仓需求权重)=未铺货仓权重之和，漏损率>20%判定铺货缺口并在联动校验标记，给出处置建议（补货仓/调拨）。",
     "铺货缺口反映区域覆盖风险；漏损率分母口径错误会导致缺口SKU漏判或误判。",
     "附件05「R5铺货缺口」；交付物「价格库存联动校验」G-I列。",
     "漏损率>20%的SKU全部被标记为需求漏损超20%-补货评估，未铺货仓数与漏损率一致。",
     "未铺货仓权重可不同组合，但漏损率必须等于未铺货仓需求权重之和。",
     "把漏损率阈值用≥20%、把未铺货仓权重计入分母、漏掉缺口SKU的联动标记。"],
    ["底稿结构、公式真实性与报告完整性",
     "交付物为结构化Excel底稿，含结论总览、SKU定价策略明细、SKU库存水位配置、SKU×仓库存分配明细、价格-库存联动校验、品类汇总分析、仓库维度库存分析、归集闭合校验、配置报告九张工作表；关键计算使用真实公式（ROUND/CEILING/MAX/IF/COUNTIFS/SUMIFS/MINIFS）且缓存值与实算一致；报告含范围、定价、库存、联动、闭合、测算、建议七部分。",
     "底稿可复算性是交付质量底线；硬编码结果或缺表会被判定不可审计。",
     "交付物全部9张工作表；附件01-05输入台账。",
     "9表齐全；公式节点数千级；回读缓存与实算零误差；报告覆盖七部分。",
     "工作表顺序与命名可优化，但九个分析维度必须齐全且公式可复算。",
     "全部硬编码无公式、缺闭合校验表、报告只有结论没有测算过程、缓存值与公式结果不一致。"],
    ["常态上新与大促定价场景区分",
     "明确本批次为常态新品上架（XS-2026Q2），不涉及618/双11等大促专场价、促销库存深度与活动节奏；定价以三价决策+毛利率约束为准，库存以覆盖天数水位为准，联动动作限于冻结/清货/暂缓/标准执行四类。",
     "场景混淆会导致引入不存在的大促规则（如活动价、预售、满减），偏离题目口径。",
     "任务prompt场景描述；附件05联动规则（无大促条款）。",
     "全篇不出现大促专属价、活动库存、预售等口径；判定体系与附件05一致。",
     "对标系数以常态上新低于/持平竞品为主（0.90~1.05），个别SKU可>1但须过判定带。",
     "引入618/双11大促价、满减、预售、活动库存深度等附件未定义的规则。"],
]
DELIVERABLE_NAME = DELIV
spec = {
    "tid": TID,
    "s2": "商品上架发布工作流",
    "s3": "配置商品价格库存",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": (
        "9年以上母婴零售商品定价、库存配置与商品上架管理经验，主导过新品上架批次的"
        "三价决策定价（成本加成/竞品对标/毛利率约束）、SKU×仓库存分配、覆盖天数水位判定、"
        "价格-库存联动校验与多层归集闭合；熟悉ROUND_HALF_UP/CEILING舍入口径、恰压线闭区间判定、"
        "铺货缺口与需求漏损识别，能够把上新配置要求转化为可审计的Excel实算底稿。"
    ),
    "prompt": PROMPT,
    "attach_list": "；".join(ATTACH_NAMES),
    "long_attach1": (
        "5份附件分别承载上新批次任务总账与批次口径、三价决策定价策略与品类参数、"
        "42个SKU成本与竞品对标输入、SKU采购数量与SKU×仓分配矩阵、库存水位阈值与联动判定规范。"
        "定价与库存配置必须跨附件关联成本对标、采购水位、仓权重分配和判定阈值，"
        "缺少任一附件都无法唯一复算售价、覆盖天数、联动判定或闭合校验，因此必须作为长附件提供。"
    ),
    "steps": STEPS,
    "golden": GOLDEN,
    "deliverable": DELIVERABLE_NAME,
    "long_attach2": (
        "理想回复附件是完整Excel定价与库存配置底稿，内含42个SKU的逐条定价证据链、"
        "210个SKU×仓单元格的分配与水位判定、五层六指标闭合校验和恰压线/舍入边界判例，"
        "并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐格证据链、"
        "SUMIFS/COUNTIFS/MINIFS复核、边界判定和金额勾稽，因此必须提供。"
    ),
    "rubrics": RUBRICS,
    "online": False,
    "difficulty": "high",
    "position": "商品上架定价与库存配置专家",
}
spec_path = os.path.join(TMP, "spec.json")
with open(spec_path, "w", encoding="utf-8") as fp:
    json.dump(spec, fp, ensure_ascii=False, indent=1)
print("spec.json written:", spec_path)

# ---- stats.json ----
stats = {
    "tid": TID,
    "entity": ENTITY,
    "batch": BATCH,
    "period": f"{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}",
    "period_days": PERIOD_DAYS,
    "skus": N_SKUS,
    "categories": len(CATS),
    "warehouses": len(WAREHOUSES),
    "cells": N_CELLS,
    "stocked_cells": CELL_AGG["stocked"],
    "unstocked_cells": N_CELLS - CELL_AGG["stocked"],
    "total_qty": int(TOTAL_AGG["qty"]),
    "total_daily": int(TOTAL_AGG["daily"]),
    "total_cost_amt": float(q2(TOTAL_AGG["cost_amt"])),
    "total_revenue": float(q2(TOTAL_AGG["revenue"])),
    "total_margin_amt": float(q2(TOTAL_AGG["margin_amt"])),
    "overall_margin_rate": float(q6(TOTAL_AGG["margin_amt"] / TOTAL_AGG["revenue"])),
    "price_verdicts": dict(_pv),
    "stock_verdicts": dict(_sv),
    "linkage_verdicts": dict(_lk),
    "cell_verdicts": dict(CELL_VERDICTS),
    "leak_flag_skus": sum(1 for s in SKUS if s["leak_flag"]),
    "boundary_price_tie": sum(1 for s in SKUS if "恰压线" in (s["price_note"] or "")),
    "boundary_rounding": sum(1 for s in SKUS if "ROUND_HALF_UP" in (s["price_note"] or "")),
    "boundary_stock": sum(1 for s in SKUS if s["stock_role"].startswith("boundary")),
    "attachments": ATTACH_NAMES,
    "deliverable": DELIVERABLE_NAME,
    "assertions": {
        "skus_eq_42": N_SKUS == 42,
        "cells_eq_210": N_CELLS == 210,
        "period_days_eq_91": PERIOD_DAYS == 91,
        "cell_layer_qty_eq_sku": CELL_AGG["qty"] == TOTAL_AGG["qty"],
        "cell_layer_cost_eq_sku": CELL_AGG["cost_amt"] == TOTAL_AGG["cost_amt"],
        "cell_layer_daily_eq_sku": CELL_AGG["daily_demand"] == TOTAL_AGG["daily"],
        "cell_layer_revenue_eq_sku": CELL_AGG["revenue"] == TOTAL_AGG["revenue"],
        "cell_layer_margin_eq_sku": CELL_AGG["margin_amt"] == TOTAL_AGG["margin_amt"],
        "cat_layer_qty_eq_total": sum(a["qty"] for a in CAT_AGG.values()) == TOTAL_AGG["qty"],
        "wh_layer_qty_eq_total": sum(a["qty"] for a in WH_AGG.values()) == TOTAL_AGG["qty"],
        "wh_layer_revenue_eq_total": sum(a["revenue"] for a in WH_AGG.values()) == TOTAL_AGG["revenue"],
        "alloc_sum_eq_qty": all(sum(s["alloc"].values()) == s["qty"] for s in SKUS),
        "wh_daily_sum_eq_daily": all(sum(c["wh_daily"] for c in s["cells"]) == D(s["daily"]) for s in SKUS),
        "closure_all_zero": all(_num("归集闭合校验", f"G{r}") == 0 for r in range(4, 10)),
        "outlier_skus_eq_2": _pv["加成率越界-待复核"] == 2,
        "trigger_skus_eq_10": _pv["毛利率约束触发"] == 10,
        "bench_skus_eq_30": _pv["竞品对标生效"] == 30,
        "stock_normal_eq_29": _sv["正常"] == 29,
        "stock_low_eq_6": _sv["缺货风险"] == 6,
        "stock_over_eq_7": _sv["积压风险"] == 7,
        "banned_token_scan_clean": not banned_hits,
    },
    "formula_verification": {
        "formula_nodes": n_formula,
        "cache_readback": "all cached values verified vs expected",
    },
}
stats_path = os.path.join(TMP, "stats.json")
with open(stats_path, "w", encoding="utf-8") as fp:
    json.dump(stats, fp, ensure_ascii=False, indent=1)
print("stats.json written:", stats_path)
print("DONE")
