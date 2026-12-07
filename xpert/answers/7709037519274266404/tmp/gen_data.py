#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037519274266404 促销与折扣管理工作流 > 配置商品促销价格（P2，meta_hit=false）
场景：棉朵BloomBaby 2027 年货节促销价格配置——天猫/京东/抖音/小程序 4 渠道 × 36 SKU，
      配置年货节活动价、券后价、会员价、直播间专享价、限时秒杀价；
      输入日常价、近30天最低价、采购成本、毛利底线、平台最低价规则、价保规则、
      店铺券、平台券、满减分摊、赠品折算、库存深度、渠道价格冲突约束；
      逐 SKU×渠道计算可配置价格区间、券后实收、毛利率、价保风险与价格冲突，
      识别低于毛利底线、击穿历史低价、跨渠道倒挂、券叠加异常，
      输出促销价格配置表、审批版价格带、上线校验清单。
产出：attachments/ 5 份 xlsx（仅输入与规则）+ deliverables/ 1 份含真实公式与 OOXML 缓存的 xlsx + tmp/stats.json
"""
import json
import os
import random
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037519274266404"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
CAMPAIGN = "2027年货节"
CAMP_START = date(2027, 1, 15)
CAMP_END = date(2027, 2, 5)
CAMP_DAYS = (CAMP_END - CAMP_START).days + 1          # 22 天
APPROVE_DATE = date(2027, 1, 8)
LAUNCH_DATE = date(2027, 1, 15)

# 全局判定阈值（附件05 权威口径；公式内以字面量实现并在附件05留档）
STACK_CAP = Decimal("0.22")        # 券叠加率上限：店铺券+平台券+满减分摊+赠品折算 ≤ 活动价×22%
INVERT_TOL = Decimal("0.12")       # 跨渠道券后实收极差率阈值：>12% 判跨渠道倒挂
SAFE_STOCK = 200                   # 秒杀/深折渠道安全库存下限（件）
STOCK_TIER_DEEP = 800              # 库存深度分层：≥800 深库存(折扣系数1.08)
STOCK_TIER_MID = 300               # 300~799 中库存(1.03)，<300 浅库存(0.97)
TIER_FACTOR = {"deep": Decimal("1.08"), "mid": Decimal("1.03"), "shallow": Decimal("0.97")}
MAX_EFF_DISC = Decimal("0.30")     # 有效折扣率硬上限 30%

# ============================================================
# 一、样式、公式缓存与通用写表工具（沿用波次统一实现）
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


# Excel ROUND 保真模拟：Excel 先把十进制结果存为 IEEE754 双精度再舍入，
# 与 Decimal 十进制直算在 x.xx5 边界可能分叉。q2x/q6x 用 float 中间值复算，
# 任何分叉记入 RISKY 并在末尾断言清零（生成侧规避二进制不可精确表示的 .xx5）。
RISKY = []
CTX = []   # compute_cell 内维护的 (sku_code, ch_code) 上下文，供 RISKY 定位


def xl_round(x, ndigits):
    q = Decimal(1).scaleb(-ndigits)
    return Decimal(float(x)).quantize(q, rounding=ROUND_HALF_UP)


def q2x(x):
    v = q2(x)
    if xl_round(x, 2) != v:
        RISKY.append(("q2", str(x), str(v), str(xl_round(x, 2)), CTX[-1] if CTX else None))
    return v


def q6x(x):
    v = q6(x)
    if xl_round(x, 6) != v:
        RISKY.append(("q6", str(x), str(v), str(xl_round(x, 6)), CTX[-1] if CTX else None))
    return v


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
# 二、渠道规则、品类与 SKU 主数据
# ============================================================
# 渠道字段: code, 名称, 渠道折扣系数, 会员折扣率, 直播折扣率, 秒杀折扣率,
#   店铺券面值, 店铺券门槛, 平台券比例, 平台券封顶, 平台券门槛,
#   满减分摊元, 满减门槛, 赠品折算元, 赠品门槛,
#   平台最低价率, 价保容忍率, 库存分摊系数
CHANNELS = [
    ("TM", "天猫旗舰店", Decimal("1.00"), Decimal("0.04"), Decimal("0.05"), Decimal("0.06"),
     Decimal("30"), Decimal("250"), Decimal("0.06"), Decimal("35"), Decimal("180"),
     Decimal("10"), Decimal("220"), Decimal("12"), Decimal("180"),
     Decimal("0.80"), Decimal("0.03"), Decimal("0.30")),
    ("JD", "京东自营旗舰店", Decimal("1.01"), Decimal("0.04"), Decimal("0.04"), Decimal("0.05"),
     Decimal("25"), Decimal("200"), Decimal("0.05"), Decimal("30"), Decimal("180"),
     Decimal("8"), Decimal("200"), Decimal("10"), Decimal("160"),
     Decimal("0.82"), Decimal("0.02"), Decimal("0.28")),
    ("DY", "抖音商城", Decimal("1.14"), Decimal("0.08"), Decimal("0.12"), Decimal("0.10"),
     Decimal("35"), Decimal("180"), Decimal("0.10"), Decimal("45"), Decimal("120"),
     Decimal("18"), Decimal("180"), Decimal("22"), Decimal("140"),
     Decimal("0.68"), Decimal("0.06"), Decimal("0.25")),
    ("MP", "微信小程序商城", Decimal("0.95"), Decimal("0.10"), Decimal("0"), Decimal("0.04"),
     Decimal("19"), Decimal("120"), Decimal("0"), Decimal("0"), Decimal("0"),
     Decimal("6"), Decimal("100"), Decimal("8"), Decimal("80"),
     Decimal("0.75"), Decimal("0.02"), Decimal("0.17")),
]
CH_BY_CODE = {c[0]: c for c in CHANNELS}
CH_CODES = [c[0] for c in CHANNELS]
CH_ORDER = {c: i for i, c in enumerate(CH_CODES)}   # TM,JD,DY,MP 固定顺序
assert abs(sum(c[17] for c in CHANNELS) - Decimal("1")) < Decimal("0.000001")

# 品类: code, 名称, 毛利底线基准(再按SKU扰动), 日常价合理区间
CATS = [
    ("DB", "纸尿裤", Decimal("0.18"), (Decimal("100"), Decimal("220"))),
    ("CARE", "婴童洗护", Decimal("0.25"), (Decimal("35"), Decimal("95"))),
    ("FEED", "喂养用品", Decimal("0.28"), (Decimal("35"), Decimal("175"))),
    ("SLEEP", "寝居用品", Decimal("0.22"), (Decimal("75"), Decimal("200"))),
    ("APP", "棉品服饰", Decimal("0.30"), (Decimal("35"), Decimal("95"))),
    ("TOY", "益智玩具", Decimal("0.20"), (Decimal("35"), Decimal("135"))),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_CODES = [c[0] for c in CATS]

# SKU 台账: (编码, 名称, 品类, 规格, 日常价)
SKUS = [
    ("DB-01", "NB博士铂金纸尿裤 XL码78片装", "DB", "78片/包", Decimal("199")),
    ("DB-02", "NB博士有机棉纸尿裤 L码108片装", "DB", "108片/包", Decimal("169")),
    ("DB-03", "NB云感柔护纸尿裤 M码76片装", "DB", "76片/包", Decimal("139")),
    ("DB-04", "NB安睡裤型纸尿裤 XXL码42片装", "DB", "42片/包", Decimal("119")),
    ("DB-05", "NB益生菌纸尿裤 S码88片装", "DB", "88片/包", Decimal("159")),
    ("DB-06", "NB小森林纸尿裤 L码96片装", "DB", "96片/包", Decimal("179")),
    ("CARE-01", "宝宝水润洁面乳 200ml", "CARE", "200ml/瓶", Decimal("59")),
    ("CARE-02", "婴童保湿润肤乳 300ml", "CARE", "300ml/瓶", Decimal("79")),
    ("CARE-03", "宝宝二合一洗发沐浴露 500ml", "CARE", "500ml/瓶", Decimal("69")),
    ("CARE-04", "婴童护臀膏 50g", "CARE", "50g/支", Decimal("39")),
    ("CARE-05", "宝宝牙胶清洁湿巾 80抽×3包", "CARE", "240抽/组", Decimal("49")),
    ("CARE-06", "婴童防晒霜 SPF30 60ml", "CARE", "60ml/瓶", Decimal("89")),
    ("FEED-01", "贝亲自然实感宽口径奶瓶240ml", "FEED", "240ml/只", Decimal("129")),
    ("FEED-02", "高硼硅奶瓶礼盒套装3件", "FEED", "3件/套", Decimal("159")),
    ("FEED-03", "储奶袋25片装", "FEED", "25片/盒", Decimal("39")),
    ("FEED-04", "婴儿辅食工具套装12件", "FEED", "12件/套", Decimal("89")),
    ("FEED-05", "便携恒温水壶", "FEED", "1只", Decimal("168")),
    ("FEED-06", "吸管水杯360ml", "FEED", "360ml/只", Decimal("59")),
    ("SLEEP-01", "宝宝纯棉安睡衣6-12月", "SLEEP", "1套", Decimal("99")),
    ("SLEEP-02", "婴儿恒温睡袋1-3岁", "SLEEP", "1件", Decimal("189")),
    ("SLEEP-03", "宝宝大浴巾140×70cm", "SLEEP", "1条", Decimal("79")),
    ("SLEEP-04", "婴儿纯棉襁褓包被", "SLEEP", "1条", Decimal("129")),
    ("SLEEP-05", "宝宝纱布连体衣3件装", "SLEEP", "3件/套", Decimal("139")),
    ("SLEEP-06", "婴儿床围五件套", "SLEEP", "5件/套", Decimal("159")),
    ("APP-01", "纯棉新生儿连体衣", "APP", "1件", Decimal("69")),
    ("APP-02", "宝宝针织帽袜子套装", "APP", "1套", Decimal("49")),
    ("APP-03", "婴儿哈衣三件装", "APP", "3件/套", Decimal("59")),
    ("APP-04", "宝宝纯棉爬服", "APP", "1件", Decimal("79")),
    ("APP-05", "婴童卫衣套装", "APP", "1套", Decimal("89")),
    ("APP-06", "宝宝肚兜护脐衣", "APP", "1件", Decimal("39")),
    ("TOY-01", "婴儿早教布书", "TOY", "1本", Decimal("45")),
    ("TOY-02", "宝宝形状配对玩具", "TOY", "1套", Decimal("55")),
    ("TOY-03", "拉拉棒安抚玩具", "TOY", "1只", Decimal("39")),
    ("TOY-04", "婴儿摇铃音乐盒", "TOY", "1只", Decimal("65")),
    ("TOY-05", "积木启蒙套装", "TOY", "1套", Decimal("99")),
    ("TOY-06", "早教爬行垫", "TOY", "1张", Decimal("129")),
]
N_SKUS = len(SKUS)
N_CHANNELS = len(CHANNELS)
N_CELLS = N_SKUS * N_CHANNELS
assert N_SKUS == 36 and N_CHANNELS == 4 and N_CELLS == 144
for s in SKUS:
    assert CAT_BY_CODE[s[2]][3][0] <= s[4] <= CAT_BY_CODE[s[2]][3][1], s

# ============================================================
# 三、SKU 参数生成：近30天最低价/采购成本/毛利底线/促销折扣基准/库存深度
# ============================================================
class Sku:
    __slots__ = ("code", "name", "cat", "cat_name", "spec", "daily", "low30",
                 "cost", "floor", "promo_base", "stock_total")

    def __init__(self, code, name, cat, spec, daily, low30, cost, floor,
                 promo_base, stock_total):
        self.code, self.name, self.cat, self.spec, self.daily = code, name, cat, spec, daily
        self.cat_name = CAT_BY_CODE[cat][1]
        self.low30, self.cost, self.floor = low30, cost, floor
        self.promo_base, self.stock_total = promo_base, stock_total


def gen_skus():
    """确定性生成 36 个 SKU 参数；低库存 SKU 用于覆盖库存不足判例。"""
    skus = []
    rng = random.Random(20270115)
    low_stock_codes = {"CARE-04", "FEED-03", "APP-06", "TOY-03"}   # 浅库存判例组
    for idx, (code, name, cat, spec, daily) in enumerate(SKUS):
        cinfo = CAT_BY_CODE[cat]
        # 近30天最低价：日常价的 74%~90%（近30天含日常促销，偶有深折）
        low30 = q2(daily * (Decimal("0.74") + Decimal(str(round(rng.uniform(0, 0.16), 4)))))
        low30 = min(low30, q2(daily * Decimal("0.97")))
        # 毛利底线：品类基准 ±0.03 扰动，限 [0.15,0.35]
        floor = D(cinfo[2]) + D(round(rng.uniform(-0.03, 0.03), 4))
        floor = max(Decimal("0.15"), min(Decimal("0.35"), q4(floor)))
        # 采购成本：日常价毛利率 33%~52%（母婴快消常规进价折扣）
        nmargin = Decimal(str(round(rng.uniform(0.36, 0.55), 4)))
        cost = q2(daily * (Decimal("1") - nmargin))
        # 成本必须低于近30天最低价（否则历史低价即亏损，不合理）
        if cost >= low30:
            cost = q2(low30 * Decimal("0.92"))
        # 年货节促销折扣基准：idx%5 分层，引流款深折、利润款浅折
        tier = idx % 5
        if tier == 0:
            base = Decimal(str(round(rng.uniform(0.09, 0.14), 4)))
        elif tier == 1:
            base = Decimal(str(round(rng.uniform(0.07, 0.11), 4)))
        elif tier == 2:
            base = Decimal(str(round(rng.uniform(0.05, 0.09), 4)))
        elif tier == 3:
            base = Decimal(str(round(rng.uniform(0.04, 0.07), 4)))
        else:
            base = Decimal(str(round(rng.uniform(0.03, 0.05), 4)))
        # 库存深度：常规 400~3000；判例组 60~160（多数渠道格 <200 触发库存校验）
        if code in low_stock_codes:
            stock_total = rng.randint(60, 160)
        else:
            stock_total = rng.randint(400, 3000)
        skus.append(Sku(code, name, cat, spec, daily, low30, cost, floor,
                        base, stock_total))
    return skus


SKU_LIST = gen_skus()
SKU_BY_CODE = {s.code: s for s in SKU_LIST}
assert len(SKU_BY_CODE) == 36
for s in SKU_LIST:
    assert s.cost < s.low30 < s.daily, s.code
    assert Decimal("0.15") <= s.floor <= Decimal("0.35"), s.code

# ============================================================
# 四、SKU×渠道 库存深度分配（最大余数法，行合计=SKU库存深度）
# ============================================================
def allocate_stock(sku):
    """把 SKU 总库存按渠道分摊系数+扰动分到 4 渠道，整数合计=stock_total。"""
    rng = random.Random(7709037 + int(sku.code.split("-")[1]))
    weights = []
    for c in CHANNELS:
        jitter = Decimal(str(round(rng.uniform(0.75, 1.30), 4)))
        weights.append(c[17] * jitter)
    wsum = sum(weights)
    raw = [sku.stock_total * w / wsum for w in weights]
    floors = [int(x) for x in raw]
    rem = sku.stock_total - sum(floors)
    order = sorted(range(len(CHANNELS)),
                   key=lambda i: raw[i] - floors[i], reverse=True)
    for i in order[:rem]:
        floors[i] += 1
    out = {}
    for i, c in enumerate(CHANNELS):
        out[c[0]] = max(floors[i], 10)   # 单格保底 10 件
    # 保底可能破坏合计：若超出则从最大格回收
    diff = sum(out.values()) - sku.stock_total
    while diff > 0:
        k = max(out, key=lambda x: out[x])
        take = min(diff, out[k] - 10)
        out[k] -= take
        diff -= take
    assert sum(out.values()) == sku.stock_total
    return out


STOCK_CELL = {}   # (sku_code, ch_code) -> int
for s in SKU_LIST:
    alloc = allocate_stock(s)
    for ch in CH_CODES:
        STOCK_CELL[(s.code, ch)] = alloc[ch]


def tier_factor(stock):
    if stock >= STOCK_TIER_DEEP:
        return TIER_FACTOR["deep"]
    if stock >= STOCK_TIER_MID:
        return TIER_FACTOR["mid"]
    return TIER_FACTOR["shallow"]


# ============================================================
# 五、SKU×渠道 价格计算引擎（Python 侧权威实现，Excel 公式镜像）
# ============================================================
class Cell:
    __slots__ = ("sku", "ch", "stock", "eff", "promo", "member", "live", "flash",
                 "sded", "pded", "fded", "gded", "net", "amin",
                 "cost_floor", "plat_floor", "prot_floor", "band_floor",
                 "margin_rate", "stack_rate", "prot_risk",
                 "f_margin", "f_low", "f_stack", "f_prot", "f_band", "f_invert", "verdict")


def compute_cell(sku, ch_code, stock):
    CTX.append((sku.code, ch_code))
    ch = CH_BY_CODE[ch_code]
    tf = tier_factor(stock)
    eff = min(sku.promo_base * ch[2] * tf, MAX_EFF_DISC)
    promo = q2x(sku.daily * (Decimal("1") - eff))
    member = q2x(promo * (Decimal("1") - ch[3]))
    live = q2x(promo * (Decimal("1") - ch[4]))
    flash = q2x(promo * (Decimal("1") - ch[5]))
    sded = ch[6] if promo >= ch[7] else Decimal("0")
    pded = (min(q2x(promo * ch[8]), ch[9]) if promo >= ch[10] else Decimal("0"))
    fded = ch[11] if promo >= ch[12] else Decimal("0")
    gded = ch[13] if promo >= ch[14] else Decimal("0")
    net = q2x(max(promo - sded - pded - fded - gded, Decimal("0")))
    amin = min(net, member, live, flash)
    cost_floor = q2x(sku.cost / (Decimal("1") - sku.floor))
    plat_floor = q2x(sku.daily * ch[15])
    prot_floor = q2x(sku.low30 * (Decimal("1") - ch[16]))
    band_floor = max(cost_floor, plat_floor)
    margin_rate = q6x((amin - sku.cost) / amin) if amin > 0 else Decimal("0")
    stack_rate = q6x((sded + pded + fded + gded) / promo) if promo > 0 else Decimal("0")
    if amin >= sku.low30:
        prot_risk = "无风险"
    elif amin >= prot_floor:
        prot_risk = "低风险"
    else:
        prot_risk = "高风险"
    c = Cell()
    c.sku, c.ch, c.stock = sku, ch_code, stock
    c.eff, c.promo, c.member, c.live, c.flash = eff, promo, member, live, flash
    c.sded, c.pded, c.fded, c.gded = sded, pded, fded, gded
    c.net, c.amin = net, amin
    c.cost_floor, c.plat_floor, c.prot_floor, c.band_floor = cost_floor, plat_floor, prot_floor, band_floor
    c.margin_rate, c.stack_rate, c.prot_risk = margin_rate, stack_rate, prot_risk
    c.f_margin = "低于毛利底线" if amin < cost_floor else ""
    c.f_low = "击穿历史低价" if amin < sku.low30 else ""
    c.f_stack = "券叠加异常" if stack_rate > STACK_CAP else ""
    c.f_prot = "价保高风险" if amin < prot_floor else ""
    c.f_band = "通过" if amin >= band_floor else "低于可配置下限"
    c.f_invert = ""      # SKU 级，稍后按块回填
    c.verdict = ""
    CTX.pop()
    return c


CELLS = {}   # (sku_code, ch_code) -> Cell，行序=SKU主序×渠道序
CELL_LIST = []
for s in SKU_LIST:
    for ch in CH_CODES:
        c = compute_cell(s, ch, STOCK_CELL[(s.code, ch)])
        CELLS[(s.code, ch)] = c
        CELL_LIST.append(c)
assert len(CELL_LIST) == 144

# SKU 级跨渠道倒挂：同 SKU 四渠道券后实收极差率 > INVERT_TOL
def sku_spread(sku_code):
    nets = [CELLS[(sku_code, ch)].net for ch in CH_CODES]
    hi, lo = max(nets), min(nets)
    return (hi - lo) / hi if hi > 0 else Decimal("0")


SKU_SPREAD = {}
SKU_INVERT = {}
for s in SKU_LIST:
    sp = sku_spread(s.code)
    SKU_SPREAD[s.code] = q6(sp)
    SKU_INVERT[s.code] = "倒挂风险" if D(SKU_SPREAD[s.code]) > INVERT_TOL else "—"
    for ch in CH_CODES:
        CELLS[(s.code, ch)].f_invert = SKU_INVERT[s.code]

# 上线判定（待整改 > 需审批上线 > 可上线；库存不足属需审批项——秒杀顺延而非整单否决）
for c in CELL_LIST:
    hard = (c.f_band != "通过") or (c.f_stack != "")
    need = (c.prot_risk != "无风险") or (c.f_invert == "倒挂风险") or (c.stock < SAFE_STOCK)
    c.verdict = "待整改" if hard else ("需审批上线" if need else "可上线")

# ============================================================
# 六、初查异常分布（供边界工程与断言使用）
# ============================================================
def flag_count(attr):
    return sum(1 for c in CELL_LIST if getattr(c, attr) not in ("", "—", "通过", "可上线", "无风险"))


print("=== 初查异常分布 ===")
print("f_margin:", flag_count("f_margin"),
      "| f_low:", flag_count("f_low"),
      "| f_stack:", flag_count("f_stack"),
      "| f_prot(高风险):", sum(1 for c in CELL_LIST if c.f_prot),
      "| f_band fail:", sum(1 for c in CELL_LIST if c.f_band != "通过"),
      "| stock<200:", sum(1 for c in CELL_LIST if c.stock < SAFE_STOCK),
      "| invert SKU:", sum(1 for s in SKU_LIST if SKU_INVERT[s.code] == "倒挂风险"))
print("prot_risk dist:", {k: sum(1 for c in CELL_LIST if c.prot_risk == k)
                          for k in ("无风险", "低风险", "高风险")})
print("verdict dist:", {k: sum(1 for c in CELL_LIST if c.verdict == k)
                        for k in ("可上线", "需审批上线", "待整改")})
print("spread range:", min(SKU_SPREAD.values()), "-", max(SKU_SPREAD.values()))

# ============================================================
# 七、边界判例工程：恰压线四案
#   B1 amin==保本价（毛利底线恰压线判正常）
#   B2 amin==近30天最低价（恰=历史低价不击穿）
#   B3 券叠加率==上限（恰=22%判正常）
#   B4 跨渠道价差率==阈值（恰=12%判不倒挂）
# ============================================================
BOUNDARY = {}
USED_SKUS = set()      # 已承载边界判例的 SKU：促销基准改动会移动 amin，互斥防串案

COUNT_RANGES = {
    "f_margin": (8, 40), "f_low": (30, 80), "f_stack": (5, 25),
    "f_prot": (15, 60), "f_band": (15, 50), "stock": (15, 40),
    "invert": (6, 18),
}


def counts_ok():
    fm = sum(1 for c in CELL_LIST if c.f_margin)
    fl = sum(1 for c in CELL_LIST if c.f_low)
    fs = sum(1 for c in CELL_LIST if c.f_stack)
    fp = sum(1 for c in CELL_LIST if c.f_prot)
    fb = sum(1 for c in CELL_LIST if c.f_band != "通过")
    fstock = sum(1 for c in CELL_LIST if c.stock < SAFE_STOCK)
    inv = sum(1 for s in SKU_LIST if SKU_INVERT[s.code] == "倒挂风险")
    vals = {"f_margin": fm, "f_low": fl, "f_stack": fs, "f_prot": fp,
            "f_band": fb, "stock": fstock, "invert": inv}
    vd = {"可上线": 0, "需审批上线": 0, "待整改": 0}
    for c in CELL_LIST:
        vd[c.verdict] += 1
    return vals, vd


def ranges_ok(vals):
    return all(COUNT_RANGES[k][0] <= vals[k] <= COUNT_RANGES[k][1] for k in COUNT_RANGES)


def snapshot_sku(s):
    return (s.floor, s.low30, s.promo_base, s.cost)


def restore_sku(s, snap):
    s.floor, s.low30, s.promo_base, s.cost = snap


def rebuild_sku_cells(s):
    for ch in CH_CODES:
        CELLS[(s.code, ch)] = compute_cell(s, ch, STOCK_CELL[(s.code, ch)])
    CELL_LIST[:] = [CELLS[(sk.code, ch)] for sk in SKU_LIST for ch in CH_CODES]
    sp = sku_spread(s.code)
    SKU_SPREAD[s.code] = q6(sp)
    SKU_INVERT[s.code] = "倒挂风险" if D(SKU_SPREAD[s.code]) > INVERT_TOL else "—"
    for ch in CH_CODES:
        CELLS[(s.code, ch)].f_invert = SKU_INVERT[s.code]
    for c in CELL_LIST:
        hard = (c.f_band != "通过") or (c.f_stack != "")
        need = (c.prot_risk != "无风险") or (c.f_invert == "倒挂风险") or (c.stock < SAFE_STOCK)
        c.verdict = "待整改" if hard else ("需审批上线" if need else "可上线")


def rebuild_all():
    RISKY.clear()
    CELL_LIST.clear()
    CELLS.clear()
    for s in SKU_LIST:
        for ch in CH_CODES:
            c = compute_cell(s, ch, STOCK_CELL[(s.code, ch)])
            CELLS[(s.code, ch)] = c
            CELL_LIST.append(c)
    for s in SKU_LIST:
        sp = sku_spread(s.code)
        SKU_SPREAD[s.code] = q6(sp)
        SKU_INVERT[s.code] = "倒挂风险" if D(SKU_SPREAD[s.code]) > INVERT_TOL else "—"
        for ch in CH_CODES:
            CELLS[(s.code, ch)].f_invert = SKU_INVERT[s.code]
    for c in CELL_LIST:
        hard = (c.f_band != "通过") or (c.f_stack != "")
        need = (c.prot_risk != "无风险") or (c.f_invert == "倒挂风险") or (c.stock < SAFE_STOCK)
        c.verdict = "待整改" if hard else ("需审批上线" if need else "可上线")


def prior_boundaries_hold():
    """已落位的边界判例在当前参数下仍然成立（防 promo_base 改动串案）。"""
    if "margin" in BOUNDARY:
        b = BOUNDARY["margin"]
        c = CELLS[(b["sku"], b["ch"])]
        if not (c.amin == c.cost_floor and c.f_margin == "" and c.f_band == "通过"):
            return False
    if "low30" in BOUNDARY:
        b = BOUNDARY["low30"]
        c = CELLS[(b["sku"], b["ch"])]
        if not (c.amin == b["low30"] and c.f_low == ""):
            return False
    if "stack" in BOUNDARY:
        b = BOUNDARY["stack"]
        c = CELLS[(b["sku"], b["ch"])]
        if not (c.stack_rate == STACK_CAP and c.f_stack == ""):
            return False
    if "invert" in BOUNDARY:
        b = BOUNDARY["invert"]
        if not (SKU_SPREAD[b["sku"]] == INVERT_TOL and SKU_INVERT[b["sku"]] == "—"):
            return False
    return True


def try_candidate(s, mutate, own_ok):
    """变更 SKU 参数→重建→零.x.x5分叉+全局计数+既有边界判例须保持。"""
    snap = snapshot_sku(s)
    mark = len(RISKY)
    mutate(s)
    rebuild_sku_cells(s)
    vals, vd = counts_ok()
    clean = len(RISKY) == mark   # 本 SKU 四格重算零新增舍入分叉
    if clean and ranges_ok(vals) and prior_boundaries_hold() and own_ok():
        USED_SKUS.add(s.code)
        return True
    restore_sku(s, snap)
    rebuild_sku_cells(s)
    return False


# ---- B1：amin == 保本价（恰=毛利底线判正常）----
def find_margin_boundary():
    for s in SKU_LIST:
        amins = {ch: CELLS[(s.code, ch)].amin for ch in CH_CODES}
        ch_min = min(CH_CODES, key=lambda ch: (amins[ch], CH_ORDER[ch]))
        m = amins[ch_min]
        cell = CELLS[(s.code, ch_min)]
        if m <= 0 or m < cell.plat_floor:
            continue
        # 其余渠道 amin 必须 >= m（否则抬高保本价会波及它们）
        if any(amins[ch] < m for ch in CH_CODES if ch != ch_min):
            continue
        # 解 floor：q2(cost/(1-f))==m；floor 限 4dp（万分位，附件03展示口径）
        target = Decimal("1") - s.cost / m
        f = q4(max(Decimal("0.15"), target - Decimal("0.03")))
        found = None
        while f <= Decimal("0.35"):
            if f >= Decimal("0.15") and q2(s.cost / (Decimal("1") - f)) == m:
                found = f
                break
            f += Decimal("0.0001")
        if found is None:
            continue
        def mut(s, fv=found):
            s.floor = fv
        def ok():
            c = CELLS[(s.code, ch_min)]
            return c.amin == c.cost_floor and c.f_margin == "" and c.f_band == "通过"
        if try_candidate(s, mut, ok):
            c = CELLS[(s.code, ch_min)]
            BOUNDARY["margin"] = dict(sku=s.code, ch=ch_min, amin=m,
                                      cost_floor=c.cost_floor, floor=s.floor,
                                      cost=s.cost, prot_risk=c.prot_risk, verdict=c.verdict)
            print("B1 margin boundary:", BOUNDARY["margin"])
            return True
    return False


assert find_margin_boundary(), "未找到毛利底线恰压线判例"

# ---- B2：amin == 近30天最低价（恰=历史低价不击穿）；优先与 B1 错开 SKU ----
def find_low30_boundary():
    for prefer_unused in (True, False):
        for s in SKU_LIST:
            if prefer_unused and s.code in USED_SKUS:
                continue
            amins = {ch: CELLS[(s.code, ch)].amin for ch in CH_CODES}
            # 要求该 SKU 四渠道当前全部无风险（prot 无风险），改动零副作用
            if any(CELLS[(s.code, ch)].prot_risk != "无风险" for ch in CH_CODES):
                continue
            m = min(amins.values())
            if m <= s.cost or m >= s.daily:
                continue
            def mut(s, mv=m):
                s.low30 = mv
            hit_ch = [ch for ch in CH_CODES if CELLS[(s.code, ch)].amin == m][0]
            def ok():
                c = CELLS[(s.code, hit_ch)]
                return c.amin == s.low30 and c.f_low == "" and c.prot_risk == "无风险"
            if try_candidate(s, mut, ok):
                c = CELLS[(s.code, hit_ch)]
                BOUNDARY["low30"] = dict(sku=s.code, ch=hit_ch, amin=m, low30=s.low30,
                                         prot_risk=c.prot_risk)
                print("B2 low30 boundary:", BOUNDARY["low30"])
                return True
    return False


assert find_low30_boundary(), "未找到历史低价恰压线判例"

# ---- B3：券叠加率 == STACK_CAP（恰=上限判正常）----
# 反解法：先扫 (渠道, 活动价P*) 使 ded(P*)/P*==上限；再对日常价∈(P*,P*/0.7] 的 SKU
# 反解 promo_base=q6((1-P*/daily)/(渠道系数×库存系数))，令 promo==P*。
def ded_at(ch, P):
    sded = ch[6] if P >= ch[7] else Decimal("0")
    pded = (min(q2(P * ch[8]), ch[9]) if P >= ch[10] else Decimal("0"))
    fded = ch[11] if P >= ch[12] else Decimal("0")
    gded = ch[13] if P >= ch[14] else Decimal("0")
    return sded + pded + fded + gded


def stack_price_candidates():
    out = []
    P = Decimal("30.00")
    while P <= Decimal("800.00"):
        for ch in CHANNELS:
            d = ded_at(ch, P)
            if d > 0 and q6(d / P) == STACK_CAP:
                out.append((ch[0], P))
        P += Decimal("0.01")
    return out


def find_stack_boundary():
    cands = stack_price_candidates()
    print("B3 (ch,P*) candidates:", cands)
    # 优先 P* 小、日常价贴近的组合（折扣基准更温和）
    cands.sort(key=lambda t: t[1])
    for ch_code, Pstar in cands:
        ch = CH_BY_CODE[ch_code]
        for s in SKU_LIST:
            if s.code in USED_SKUS:
                continue
            if not (Pstar < s.daily and s.daily * (Decimal("1") - MAX_EFF_DISC) < Pstar):
                continue
            tf = tier_factor(STOCK_CELL[(s.code, ch_code)])
            eff_need = Decimal("1") - Pstar / s.daily
            base_need = eff_need / (ch[2] * tf)
            if base_need <= 0 or base_need > Decimal("0.30"):
                continue
            b6 = q6(base_need)
            # 验证 q6 后 promo 仍命中 P*（误差 ~1e-4 ≪ 0.005，必然命中；仍显式校验）
            eff = min(b6 * ch[2] * tf, MAX_EFF_DISC)
            if q2(s.daily * (Decimal("1") - eff)) != Pstar:
                continue
            def mut(s, bv=b6):
                s.promo_base = bv
            def ok():
                c = CELLS[(s.code, ch_code)]
                return (c.promo == Pstar and c.stack_rate == STACK_CAP
                        and c.f_stack == "")
            if try_candidate(s, mut, ok):
                c = CELLS[(s.code, ch_code)]
                BOUNDARY["stack"] = dict(sku=s.code, ch=ch_code, promo=c.promo,
                                         stack_rate=c.stack_rate, ded=c.sded + c.pded + c.fded + c.gded,
                                         base=s.promo_base, daily=s.daily)
                print("B3 stack boundary:", BOUNDARY["stack"])
                return True
    return False


assert find_stack_boundary(), "未找到券叠加恰压线上限判例"

# ---- B4：跨渠道价差率 == INVERT_TOL（恰=阈值判不倒挂）----
def net_fast(s, ch_code):
    """轻量券后实收（与 compute_cell 同口径，不写 RISKY/CTX，供网格扫描）。"""
    ch = CH_BY_CODE[ch_code]
    tf = tier_factor(STOCK_CELL[(s.code, ch_code)])
    eff = min(s.promo_base * ch[2] * tf, MAX_EFF_DISC)
    promo = q2(s.daily * (Decimal("1") - eff))
    sded = ch[6] if promo >= ch[7] else Decimal("0")
    pded = (min(q2(promo * ch[8]), ch[9]) if promo >= ch[10] else Decimal("0"))
    fded = ch[11] if promo >= ch[12] else Decimal("0")
    gded = ch[13] if promo >= ch[14] else Decimal("0")
    return q2(max(promo - sded - pded - fded - gded, Decimal("0")))


# 库存档位翻转：改 STOCK_CELL[(sku,ch)] 至目标档（合计不变、单格≥10）
def stock_snapshot(s):
    return {ch: STOCK_CELL[(s.code, ch)] for ch in CH_CODES}


def restore_stock(s, snap):
    for ch, v in snap.items():
        STOCK_CELL[(s.code, ch)] = v


def cur_tier(stock):
    if stock >= STOCK_TIER_DEEP:
        return "deep"
    if stock >= STOCK_TIER_MID:
        return "mid"
    return "shallow"


TIER_RANGE = {"deep": (800, 10 ** 9), "mid": (300, 799), "shallow": (10, 299)}
TIER_REP = {"deep": 800, "mid": 450, "shallow": 150}


def force_tier_stock(s, chx, tier):
    cur = STOCK_CELL[(s.code, chx)]
    if cur_tier(cur) == tier:
        return False
    lo_t, hi_t = TIER_RANGE[tier]
    new = min(TIER_REP[tier], hi_t, s.stock_total - 30)
    new = max(new, lo_t, 10)
    if not (lo_t <= new <= hi_t) or new > s.stock_total - 30:
        return False
    diff = new - cur
    for tgt in CH_CODES:
        if tgt == chx:
            continue
        nv = STOCK_CELL[(s.code, tgt)] - diff
        if nv >= 10:
            STOCK_CELL[(s.code, chx)] = new
            STOCK_CELL[(s.code, tgt)] = nv
            assert sum(STOCK_CELL[(s.code, c)] for c in CH_CODES) == s.stock_total
            return True
    return False


def find_invert_boundary():
    for s in SKU_LIST:
        if s.code in USED_SKUS:
            continue
        b0 = s.promo_base
        snap_stock = stock_snapshot(s)
        configs = [None] + [(cx, t) for cx in CH_CODES for t in ("deep", "mid", "shallow")]
        for cfg in configs:
            cx, t = cfg if cfg else (None, None)
            if cx is not None and not force_tier_stock(s, cx, t):
                continue
            hits = []
            lo_b = max(Decimal("0.0001"), b0 - Decimal("0.25"))
            hi_b = min(Decimal("0.30"), b0 + Decimal("0.25"))
            b = lo_b
            while b <= hi_b:
                s.promo_base = b
                nets = [net_fast(s, ch) for ch in CH_CODES]
                hi, lo = max(nets), min(nets)
                sp = q6((hi - lo) / hi) if hi > 0 else Decimal("0")
                if sp == INVERT_TOL:
                    hits.append(b)
                b += Decimal("0.00005")
            s.promo_base = b0
            hits.sort(key=lambda b: abs(b - b0))
            for b in hits:
                snap2 = snapshot_sku(s)
                mark = len(RISKY)
                s.promo_base = b
                rebuild_sku_cells(s)
                vals, vd = counts_ok()
                clean = len(RISKY) == mark
                ok_own = SKU_SPREAD[s.code] == INVERT_TOL and SKU_INVERT[s.code] == "—"
                if clean and ranges_ok(vals) and prior_boundaries_hold() and ok_own:
                    USED_SKUS.add(s.code)
                    BOUNDARY["invert"] = dict(
                        sku=s.code, spread=SKU_SPREAD[s.code], base=s.promo_base,
                        flip=(cx, t) if cx else None,
                        stocks={ch: STOCK_CELL[(s.code, ch)] for ch in CH_CODES})
                    print("B4 invert boundary:", BOUNDARY["invert"])
                    return True
                restore_sku(s, snap2)
                rebuild_sku_cells(s)
            restore_stock(s, snap_stock)
        s.promo_base = b0
        restore_stock(s, snap_stock)
    return False


assert find_invert_boundary(), "未找到跨渠道价差恰压线判例"

# ---- .xx5 舍入分叉消除：非边界 SKU 微调促销基准（边界 SKU 已由 try_candidate 保证干净）----
def de_risk_pass():
    for _ in range(60):
        rebuild_all()
        risky_codes = sorted({e[4][0] for e in RISKY if e[4]})
        risky_codes = [c for c in risky_codes if c not in USED_SKUS]
        if not risky_codes:
            return True
        for code in risky_codes:
            s = SKU_BY_CODE[code]
            b0 = s.promo_base
            fixed = False
            for k in range(1, 121):
                for sign in (1, -1):
                    b = b0 + sign * Decimal(k) * Decimal("0.0001")
                    if not (Decimal("0") < b <= Decimal("0.30")):
                        continue
                    mark = len(RISKY)
                    s.promo_base = b
                    for ch in CH_CODES:
                        compute_cell(s, ch, STOCK_CELL[(s.code, ch)])
                    if len(RISKY) != mark:
                        continue
                    rebuild_sku_cells(s)
                    vals, vd = counts_ok()
                    if ranges_ok(vals) and prior_boundaries_hold():
                        fixed = True
                        break
                    restore_sku(s, (s.floor, s.low30, b0, s.cost))
                    rebuild_sku_cells(s)
                if fixed:
                    break
            if not fixed:
                print("WARN de-risk 未消除:", code)
    return True


de_risk_pass()

# ---- 全量重建（清掉搜索期 RISKY 记录，只保留最终值）----
rebuild_all()
vals, vd = counts_ok()
print("=== 边界工程后分布 ===")
print(vals, vd)
for k, (lo, hi) in COUNT_RANGES.items():
    assert lo <= vals[k] <= hi, (k, vals[k])
assert prior_boundaries_hold()
assert len(RISKY) == 0, f"舍入分叉 {len(RISKY)} 处: {RISKY[:5]}"
print("boundary cases:", BOUNDARY)

# ============================================================
# 八、聚合指标（stats / golden / 交付物总览用）
# ============================================================
CH_CELL = {ch: [c for c in CELL_LIST if c.ch == ch] for ch in CH_CODES}
CAT_CELL = {cat: [c for c in CELL_LIST if c.sku.cat == cat] for cat in CAT_CODES}
SKU_CELL = {s.code: [c for c in CELL_LIST if c.sku.code == s.code] for s in SKU_LIST}


def ssum(cells, attr):
    return sum(D(getattr(c, attr)) for c in cells)


TOTAL_PROMO = ssum(CELL_LIST, "promo")
TOTAL_MEMBER = ssum(CELL_LIST, "member")
TOTAL_NET = ssum(CELL_LIST, "net")
TOTAL_AMIN = ssum(CELL_LIST, "amin")
TOTAL_DED = sum(c.sded + c.pded + c.fded + c.gded for c in CELL_LIST)
CH_SUM = {ch: {"promo": ssum(CH_CELL[ch], "promo"), "net": ssum(CH_CELL[ch], "net"),
              "amin": ssum(CH_CELL[ch], "amin")} for ch in CH_CODES}
MARGINS = [D(c.margin_rate) for c in CELL_LIST]
AMIN_MIN = min(c.amin for c in CELL_LIST)
AMIN_MAX = max(c.amin for c in CELL_LIST)
PROMO_MIN = min(c.promo for c in CELL_LIST)
PROMO_MAX = max(c.promo for c in CELL_LIST)
ANOMALY_SKUS = sorted({c.sku.code for c in CELL_LIST
                       if c.f_margin or c.f_low or c.f_stack or c.f_prot
                       or c.f_band != "通过" or c.f_invert == "倒挂风险" or c.stock < SAFE_STOCK})
INVERT_SKUS = [s.code for s in SKU_LIST if SKU_INVERT[s.code] == "倒挂风险"]
LOW_STOCK_SKUS = [s.code for s in SKU_LIST if s.stock_total < SAFE_STOCK * 2]
VD_COUNT = {"可上线": 0, "需审批上线": 0, "待整改": 0}
for c in CELL_LIST:
    VD_COUNT[c.verdict] += 1
PRISK_COUNT = {"无风险": 0, "低风险": 0, "高风险": 0}
for c in CELL_LIST:
    PRISK_COUNT[c.prot_risk] += 1

print("=== 聚合 ===")
print("TOTAL_PROMO", TOTAL_PROMO, "| TOTAL_NET", TOTAL_NET, "| TOTAL_AMIN", TOTAL_AMIN)
print("AMIN range", AMIN_MIN, "-", AMIN_MAX, "| PROMO range", PROMO_MIN, "-", PROMO_MAX)
print("margin min/max", min(MARGINS), max(MARGINS))
print("anomaly SKUs:", len(ANOMALY_SKUS), "| invert SKUs:", INVERT_SKUS)
print("VD", VD_COUNT, "| PRISK", PRISK_COUNT)

# ============================================================
# 九、附件01 任务总账 / 附件02 渠道规则 / 附件03 SKU主数据 /
#     附件04 库存分配 / 附件05 校验规则（均只含输入与规则，不泄漏结果）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "促销任务总账"
task_rows = [
    ["促销活动", f"{ENTITY} {CAMPAIGN}（{CAMP_START.isoformat()}至{CAMP_END.isoformat()}，共{CAMP_DAYS}天）", "配置范围", f"{N_SKUS}个SKU × {N_CHANNELS}个渠道 = {N_CELLS}个SKU×渠道配置格"],
    ["渠道清单", "TM天猫旗舰店/JD京东自营旗舰店/DY抖音商城/MP微信小程序商城", "价格口径", "活动价、券后价、会员价、直播间专享价、限时秒杀价五类价格逐格配置"],
    ["审批节点", f"价格带评审{APPROVE_DATE.isoformat()}→渠道审核→{LAUNCH_DATE.isoformat()}上线", "数据来源", "附件02渠道规则、附件03商品主数据、附件04库存分配、附件05校验口径"],
    ["责任部门", "商品中心定价组牵头，渠道运营复核，各渠道价格管理员执行", "精度要求", "金额ROUND_HALF_UP保留2位；比率保留6位小数"],
    ["交付物", "促销价格配置表、审批版价格带、上线校验清单（Excel底稿）", "复核要求", "全部指标须可由附件输入复算，汇总与明细逐级勾稽一致"],
]
write_table(ws, 1, ["项目", "内容", "项目", "内容"], task_rows, widths=[14, 66, 14, 60],
            title=f"{ENTITY} · 附件01 {CAMPAIGN}促销价格配置任务总账",
            notes=["口径：本附件只提供任务范围与排期；渠道规则见附件02，商品主数据见附件03，库存分配见附件04，校验判定口径见附件05。"])
ws2 = wb.create_sheet("配置口径")
scope_rows = [
    ["SKU编码规则", "品类缩写-两位序号，如DB-01为纸尿裤类第1个SKU；共6品类36个SKU"],
    ["渠道编码", "TM=天猫旗舰店，JD=京东自营旗舰店，DY=抖音商城，MP=微信小程序商城"],
    ["价格类型", "活动价=日常价×(1-有效折扣率)；会员价/直播价/秒杀价=活动价×(1-对应渠道折扣率)；券后价=活动价-四项抵扣合计"],
    ["库存口径", "SKU总库存按渠道分摊系数分配至4渠道，分摊后各格库存合计=SKU总库存"],
    ["判定口径", "每格输出上线判定：可上线/需审批上线/待整改；跨渠道按SKU聚合价差判定倒挂"],
]
write_table(ws2, 1, ["口径项", "说明"], scope_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件01 配置口径说明")
wb.save(os.path.join(ATT, "附件01_年货节促销价格配置任务总账.xlsx"))
print("att01 done")

# ---- 附件02 渠道规则 ----
CHAN_FMT = {3: RATIO4_FMT, 4: PCT2_FMT, 5: PCT2_FMT, 6: PCT2_FMT,
            7: NUM2_FMT, 8: NUM2_FMT, 9: PCT2_FMT, 10: NUM2_FMT, 11: NUM2_FMT,
            12: NUM2_FMT, 13: NUM2_FMT, 14: NUM2_FMT, 15: NUM2_FMT,
            16: PCT2_FMT, 17: PCT2_FMT, 18: RATIO4_FMT}
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道规则参数"
ch_head = ["渠道编码", "渠道名称", "渠道系数", "会员折扣率", "直播折扣率", "秒杀折扣率",
           "店铺券面值元", "店铺券门槛元", "平台券比例", "平台券封顶元", "平台券门槛元",
           "满减分摊元", "满减门槛元", "赠品折算元", "赠品门槛元",
           "平台最低价率", "价保容忍率", "库存分摊系数"]
ch_rows = []
for c in CHANNELS:
    ch_rows.append([c[0], c[1]] + [float(x) for x in c[2:]])
write_table(ws, 1, ch_head, ch_rows,
            fmts=CHAN_FMT,
            widths=[10, 18] + [11] * 16,
            title=f"{ENTITY} · 附件02 四渠道年货节促销规则参数",
            notes=["口径：渠道系数为该渠道相对基准的价格系数；券/满减/赠品仅在活动价达到对应门槛时生效；"
                   "平台最低价率=平台要求的最低成交价÷日常价下限；价保容忍率=价保下浮容忍比例；"
                   "库存分摊系数四渠道合计=1，用于SKU总库存分配。"])
ws2 = wb.create_sheet("价格类型定义")
pt_rows = [
    ["活动价", "日常价×(1-有效折扣率)；有效折扣率=促销折扣基准×渠道系数×库存档位系数，上限30%"],
    ["会员价", "活动价×(1-会员折扣率)，仅会员可见可购"],
    ["直播间专享价", "活动价×(1-直播折扣率)；小程序无直播机制时等于活动价（不适用）"],
    ["限时秒杀价", "活动价×(1-秒杀折扣率)；秒杀场次库存受附件04分配约束"],
    ["券后实收", "活动价-店铺券抵扣-平台券抵扣-满减分摊-赠品折算，保底0元"],
    ["最低成交价", "min(券后实收,会员价,直播价,秒杀价)，作为价保与毛利判定基准"],
]
write_table(ws2, 1, ["价格类型", "计算口径"], pt_rows, widths=[16, 110],
            title=f"{ENTITY} · 附件02 五类促销价格口径")
wb.save(os.path.join(ATT, "附件02_渠道促销规则与价格政策.xlsx"))
print("att02 done")

# ---- 附件03 SKU主数据 ----
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU主数据"
sku_head = ["SKU编码", "SKU名称", "品类编码", "品类", "规格", "日常价元",
            "近30天最低价元", "采购成本元", "毛利底线率", "促销折扣基准", "库存深度总件数"]
sku_rows = []
for s in SKU_LIST:
    sku_rows.append([s.code, s.name, s.cat, s.cat_name, s.spec, float(s.daily),
                     float(s.low30), float(s.cost), float(s.floor), float(s.promo_base),
                     s.stock_total])
write_table(ws, 1, sku_head, sku_rows,
            fmts={6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: RATIO6_FMT,
                  10: RATIO6_FMT, 11: INT_FMT},
            widths=[10, 34, 10, 12, 12, 11, 14, 12, 12, 13, 14],
            title=f"{ENTITY} · 附件03 {CAMPAIGN} SKU商品价格与库存主数据（{N_SKUS}个SKU）",
            notes=["口径：日常价为标价；近30天最低价为近30天实际成交最低价（含日常小促）；"
                   "毛利底线率为该SKU最低毛利率要求，保本价=采购成本÷(1-毛利底线率)；"
                   "促销折扣基准为年货节拟定折扣深度，渠道系数与库存档位系数在其上再调整；"
                   "库存深度总件数为该SKU在4渠道的库存合计，分配见附件04。"])
ws2 = wb.create_sheet("品类价格带")
cat_rows = []
for cat in CAT_CODES:
    ci = CAT_BY_CODE[cat]
    dailys = [float(s.daily) for s in SKU_LIST if s.cat == cat]
    cat_rows.append([cat, ci[1], min(dailys), max(dailys), len(dailys)])
write_table(ws2, 1, ["品类编码", "品类", "日常价下限元", "日常价上限元", "SKU数"], cat_rows,
            fmts={3: NUM2_FMT, 4: NUM2_FMT, 5: INT_FMT}, widths=[10, 14, 14, 14, 10],
            title=f"{ENTITY} · 附件03 品类日常价带一览",
            notes=["口径：按SKU日常价统计各品类价格带，用于快速定位价格档位。"])
wb.save(os.path.join(ATT, "附件03_SKU商品价格与库存主数据.xlsx"))
print("att03 done")

# ---- 附件04 库存分配 ----
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道库存分配"
st_head = ["SKU编码", "SKU名称", "品类", "库存深度总件数"] + \
          [f"{c[0]}{c[1]}库存件数" for c in CHANNELS] + ["分配合计", "校验"]
st_rows = []
for s in SKU_LIST:
    cells = [STOCK_CELL[(s.code, ch)] for ch in CH_CODES]
    st_rows.append([s.code, s.name, s.cat_name, s.stock_total] + cells +
                   [sum(cells), "=合计一致" if sum(cells) == s.stock_total else "=不一致"])
write_table(ws, 1, st_head, st_rows,
            fmts={4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT},
            widths=[10, 30, 12, 14, 14, 14, 14, 12, 10],
            title=f"{ENTITY} · 附件04 {CAMPAIGN} 渠道库存分配明细（{N_SKUS}SKU×{N_CHANNELS}渠道）",
            notes=["口径：各渠道库存按渠道分摊系数加权、最大余数法取整分配，行合计=SKU库存深度总件数；"
                   "单格保底10件。库存档位：≥800深库存、300~799中库存、<300浅库存，影响有效折扣率。"])
ws2 = wb.create_sheet("档位与安全线")
tier_rows = [
    ["深库存档", "单格库存≥800件", "库存档位系数1.08（折扣更深）"],
    ["中库存档", "单格库存300~799件", "库存档位系数1.03"],
    ["浅库存档", "单格库存<300件", "库存档位系数0.97（折扣更浅）"],
    ["秒杀安全线", "单格库存<200件", "标记库存不足，判需审批上线（秒杀顺延）"],
]
write_table(ws2, 1, ["档位", "判定条件", "影响"], tier_rows, widths=[14, 30, 60],
            title=f"{ENTITY} · 附件04 库存档位与安全库存口径")
wb.save(os.path.join(ATT, "附件04_渠道库存分配明细.xlsx"))
print("att04 done")

# ---- 附件05 校验规则 ----
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "校验规则"
rule_head = ["校验项", "判定阈值/公式", "异常标记", "处置口径"]
rule_rows = [
    ["毛利底线校验", "最低成交价<保本价(=采购成本÷(1-毛利底线率),ROUND2)", "低于毛利底线", "判待整改，须上调价格或降本后重测"],
    ["历史低价校验", "最低成交价<近30天最低价", "击穿历史低价", "判需审批上线，触发价保风险评估"],
    ["券叠加校验", "券叠加率=(店铺券+平台券+满减+赠品)÷活动价>22%", "券叠加异常", "判待整改，须削减叠加力度"],
    ["可配置区间校验", "最低成交价<可配置下限(=MAX(保本价,平台最低价))", "低于可配置下限", "判待整改，低于平台最低价规则"],
    ["价保风险分级", "最低成交价≥近30天最低价=无风险；≥价保下限(=近30天最低价×(1-容忍率))=低风险；否则=高风险", "价保高风险/低风险", "非无风险判需审批上线"],
    ["跨渠道倒挂", "同SKU四渠道券后实收极差率=(最高-最低)÷最高>12%", "倒挂风险", "判需审批上线，须拉齐渠道价差"],
    ["库存安全校验", "本渠道库存<200件", "库存不足", "判需审批上线，秒杀场次顺延"],
]
write_table(ws, 1, rule_head, rule_rows, widths=[14, 62, 16, 44],
            title=f"{ENTITY} · 附件05 {CAMPAIGN} 价格校验规则与判定口径",
            notes=["口径：最低成交价=min(券后实收,会员价,直播价,秒杀价)；恰压线判定——指标恰等于阈值按正常侧判定"
                   "（如价差率恰=12%不倒挂、券叠加率恰=22%不异常、库存恰=200件不不足）。"])
ws2 = wb.create_sheet("全局阈值")
th_rows = [
    ["券叠加率上限", "0.22", "店铺券+平台券+满减分摊+赠品折算合计÷活动价"],
    ["跨渠道价差阈值", "0.12", "同SKU四渠道券后实收极差率(最高-最低)÷最高"],
    ["秒杀安全库存", "200件", "单格渠道库存下限"],
    ["库存深度分界", "800/300件", "深/中/浅三档，影响库存档位系数1.08/1.03/0.97"],
    ["有效折扣率上限", "0.30", "促销折扣基准×渠道系数×库存档位系数封顶"],
    ["金额精度", "2位小数", "ROUND_HALF_UP；比率6位小数"],
]
write_table(ws2, 1, ["阈值项", "取值", "口径"], th_rows, widths=[18, 14, 80],
            title=f"{ENTITY} · 附件05 全局判定阈值")
wb.save(os.path.join(ATT, "附件05_价格校验规则与判定口径.xlsx"))
print("att05 done")

# ============================================================
# 十、交付物：2027年货节促销价格配置底稿（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "价格测算结论总览"
ws_det = wb.create_sheet("促销价格配置明细")
ws_band = wb.create_sheet("审批版价格带")
ws_cmp = wb.create_sheet("跨渠道价格冲突")
ws_chk = wb.create_sheet("上线校验清单")
ws_par = wb.create_sheet("渠道规则参数")
ws_rep = wb.create_sheet("测算报告与建议")

DET = "'促销价格配置明细'"
BND = "'审批版价格带'"
CMP = "'跨渠道价格冲突'"
CHK = "'上线校验清单'"
D_FIRST, D_LAST = 4, 4 + N_CELLS - 1          # 4..147
S_FIRST, S_LAST = 4, 4 + N_SKUS - 1           # 冲突表 4..39

# ---- 明细表列定义：27输入 + 27公式 ----
DET_COLS = [
    ("sku", "SKU编码"), ("sname", "SKU名称"), ("cat", "品类"), ("spec", "规格"),
    ("ch", "渠道编码"), ("chname", "渠道名称"),
    ("daily", "日常价"), ("low30", "近30天最低价"), ("cost", "采购成本"), ("floor", "毛利底线率"),
    ("base", "促销折扣基准"), ("stock", "本渠道库存件数"),
    ("coef", "渠道系数"), ("mrate", "会员折扣率"), ("lrate", "直播折扣率"), ("frate", "秒杀折扣率"),
    ("samt", "店铺券面值"), ("smin", "店铺券门槛"), ("prate", "平台券比例"), ("pcap", "平台券封顶"),
    ("pmin", "平台券门槛"), ("full", "满减分摊"), ("fmin", "满减门槛"), ("gift", "赠品折算"),
    ("gmin", "赠品门槛"), ("minr", "平台最低价率"), ("tol", "价保容忍率"),
    ("tier", "库存档位系数"), ("eff", "有效折扣率"), ("promo", "活动价"), ("member", "会员价"),
    ("live", "直播间专享价"), ("flash", "限时秒杀价"),
    ("sded", "店铺券抵扣"), ("pded", "平台券抵扣"), ("fded", "满减分摊抵扣"), ("gded", "赠品折算抵扣"),
    ("net", "券后实收"), ("amin", "最低成交价"),
    ("cfloor", "保本价"), ("pfloor", "平台最低价"), ("protfl", "价保下限"), ("bfloor", "可配置下限"),
    ("mgn", "毛利率"), ("stk", "券叠加率"),
    ("prisk", "价保风险"), ("fmargin", "毛利底线校验"), ("flow", "历史低价校验"),
    ("fstack", "券叠加校验"), ("fband", "区间校验"),
    ("spread", "跨渠道价差率"), ("finv", "跨渠道倒挂"), ("fstock", "库存校验"), ("verdict", "上线判定"),
]
L = {k: get_column_letter(i + 1) for i, (k, _) in enumerate(DET_COLS)}
COLNUM = {k: i + 1 for i, (k, _) in enumerate(DET_COLS)}
DET_HEAD = [h for _, h in DET_COLS]
DET_R = lambda key: f"{DET}!${L[key]}${D_FIRST}:${L[key]}${D_LAST}"
DET_C = lambda key: f"{DET}!{L[key]}"

# 输入列 fmt / 公式列 fmt（与口径一致）
IN_FMT = {"daily": NUM2_FMT, "low30": NUM2_FMT, "cost": NUM2_FMT, "floor": RATIO6_FMT,
          "base": RATIO6_FMT, "stock": INT_FMT, "coef": RATIO4_FMT, "mrate": PCT2_FMT,
          "lrate": PCT2_FMT, "frate": PCT2_FMT, "samt": NUM2_FMT, "smin": NUM2_FMT,
          "prate": PCT2_FMT, "pcap": NUM2_FMT, "pmin": NUM2_FMT, "full": NUM2_FMT,
          "fmin": NUM2_FMT, "gift": NUM2_FMT, "gmin": NUM2_FMT, "minr": PCT2_FMT, "tol": PCT2_FMT}
CALC_FMT = {"tier": "0.00", "eff": PCT2_FMT, "promo": NUM2_FMT, "member": NUM2_FMT,
            "live": NUM2_FMT, "flash": NUM2_FMT, "sded": NUM2_FMT, "pded": NUM2_FMT,
            "fded": NUM2_FMT, "gded": NUM2_FMT, "net": NUM2_FMT, "amin": NUM2_FMT,
            "cfloor": NUM2_FMT, "pfloor": NUM2_FMT, "protfl": NUM2_FMT, "bfloor": NUM2_FMT,
            "mgn": PCT6_FMT, "stk": PCT6_FMT, "spread": PCT6_FMT}


def det_formulas(i, blk0):
    """返回 {key: formula_or_None}；输入列返回 None。i=数据行号。"""
    g = lambda k: f"{L[k]}{i}"
    F = {}
    F["tier"] = f"=IF({g('stock')}>=800,1.08,IF({g('stock')}>=300,1.03,0.97))"
    F["eff"] = f"=MIN({g('base')}*{g('coef')}*{g('tier')},0.3)"
    F["promo"] = f"=ROUND({g('daily')}*(1-{g('eff')}),2)"
    F["member"] = f"=ROUND({g('promo')}*(1-{g('mrate')}),2)"
    F["live"] = f"=ROUND({g('promo')}*(1-{g('lrate')}),2)"
    F["flash"] = f"=ROUND({g('promo')}*(1-{g('frate')}),2)"
    F["sded"] = f"=IF({g('promo')}>={g('smin')},{g('samt')},0)"
    F["pded"] = f"=IF({g('promo')}>={g('pmin')},MIN(ROUND({g('promo')}*{g('prate')},2),{g('pcap')}),0)"
    F["fded"] = f"=IF({g('promo')}>={g('fmin')},{g('full')},0)"
    F["gded"] = f"=IF({g('promo')}>={g('gmin')},{g('gift')},0)"
    F["net"] = f"=ROUND(MAX({g('promo')}-{g('sded')}-{g('pded')}-{g('fded')}-{g('gded')},0),2)"
    F["amin"] = f"=MIN({g('net')},{g('member')},{g('live')},{g('flash')})"
    F["cfloor"] = f"=ROUND({g('cost')}/(1-{g('floor')}),2)"
    F["pfloor"] = f"=ROUND({g('daily')}*{g('minr')},2)"
    F["protfl"] = f"=ROUND({g('low30')}*(1-{g('tol')}),2)"
    F["bfloor"] = f"=MAX({g('cfloor')},{g('pfloor')})"
    F["mgn"] = f"=IF({g('amin')}>0,ROUND(({g('amin')}-{g('cost')})/{g('amin')},6),0)"
    F["stk"] = f"=IF({g('promo')}>0,ROUND(({g('sded')}+{g('pded')}+{g('fded')}+{g('gded')})/{g('promo')},6),0)"
    F["prisk"] = (f"=IF({g('amin')}>={g('low30')},\"无风险\","
                  f"IF({g('amin')}>={g('protfl')},\"低风险\",\"高风险\"))")
    F["fmargin"] = f"=IF({g('amin')}<{g('cfloor')},\"低于毛利底线\",\"\")"
    F["flow"] = f"=IF({g('amin')}<{g('low30')},\"击穿历史低价\",\"\")"
    F["fstack"] = f"=IF({g('stk')}>0.22,\"券叠加异常\",\"\")"
    F["fband"] = f"=IF({g('amin')}>={g('bfloor')},\"通过\",\"低于可配置下限\")"
    rng = f"{L['net']}{blk0}:{L['net']}{blk0 + 3}"
    F["spread"] = f"=ROUND((MAX({rng})-MIN({rng}))/MAX({rng}),6)"
    F["finv"] = f"=IF({g('spread')}>0.12,\"倒挂风险\",\"—\")"
    F["fstock"] = f"=IF({g('stock')}<200,\"库存不足\",\"\")"
    F["verdict"] = (f"=IF(OR({g('fband')}=\"低于可配置下限\",{g('fstack')}=\"券叠加异常\"),"
                    f"\"待整改\",IF(OR({g('prisk')}<>\"无风险\",{g('finv')}=\"倒挂风险\","
                    f"{g('stock')}<200),\"需审批上线\",\"可上线\"))")
    return F


def det_input_val(c, key):
    s = c.sku
    ch = CH_BY_CODE[c.ch]
    m = {"sku": s.code, "sname": s.name, "cat": s.cat_name, "spec": s.spec,
         "ch": c.ch, "chname": ch[1], "daily": s.daily, "low30": s.low30,
         "cost": s.cost, "floor": s.floor, "base": s.promo_base, "stock": c.stock,
         "coef": ch[2], "mrate": ch[3], "lrate": ch[4], "frate": ch[5],
         "samt": ch[6], "smin": ch[7], "prate": ch[8], "pcap": ch[9], "pmin": ch[10],
         "full": ch[11], "fmin": ch[12], "gift": ch[13], "gmin": ch[14],
         "minr": ch[15], "tol": ch[16]}
    return m[key]


def det_calc_val(c, key, i):
    s = c.sku
    m = {"tier": tier_factor(c.stock), "eff": c.eff, "promo": c.promo, "member": c.member,
         "live": c.live, "flash": c.flash, "sded": c.sded, "pded": c.pded,
         "fded": c.fded, "gded": c.gded, "net": c.net, "amin": c.amin,
         "cfloor": c.cost_floor, "pfloor": c.plat_floor, "protfl": c.prot_floor,
         "bfloor": c.band_floor, "mgn": c.margin_rate, "stk": c.stack_rate,
         "prisk": c.prot_risk, "fmargin": c.f_margin, "flow": c.f_low,
         "fstack": c.f_stack, "fband": c.f_band,
         "spread": SKU_SPREAD[s.code], "finv": SKU_INVERT[s.code],
         "fstock": "库存不足" if c.stock < SAFE_STOCK else "",
         "verdict": c.verdict}
    return m[key]


# ---- Sheet 促销价格配置明细 ----
for ccol, h in enumerate(DET_HEAD, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · {CAMPAIGN}促销价格配置明细（{N_SKUS}SKU×{N_CHANNELS}渠道={N_CELLS}格）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(DET_HEAD))
ws_det.cell(row=2, column=1,
            value="口径：活动价=日常价×(1-有效折扣率)；有效折扣率=促销折扣基准×渠道系数×库存档位系数封顶30%；"
                  "券后实收=活动价-四项抵扣；最低成交价=min(券后实收,会员价,直播价,秒杀价)；"
                  "判定阈值：券叠加率>22%、价差率>12%、库存<200件（字面量与附件05一致）。").font = NOTE_FONT
ws_det.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(DET_HEAD))
INPUT_KEYS = {"sku", "sname", "cat", "spec", "ch", "chname", "daily", "low30", "cost",
              "floor", "base", "stock", "coef", "mrate", "lrate", "frate", "samt",
              "smin", "prate", "pcap", "pmin", "full", "fmin", "gift", "gmin",
              "minr", "tol"}
for idx, c in enumerate(CELL_LIST):
    i = D_FIRST + idx
    blk0 = D_FIRST + (idx // N_CHANNELS) * N_CHANNELS
    F = det_formulas(i, blk0)
    for ci, (key, _) in enumerate(DET_COLS, 1):
        if key in INPUT_KEYS:
            val = det_input_val(c, key)
            fmt = IN_FMT.get(key)
        else:
            val = (F[key], det_calc_val(c, key, i))
            fmt = CALC_FMT.get(key)
        put(ws_det, i, ci, val, fmt=fmt)
# 明细合计行
tot_r = D_LAST + 1
put(ws_det, tot_r, 1, "合计", bold=True)
for key in ("promo", "member", "live", "flash", "sded", "pded", "fded", "gded",
            "net", "amin", "cfloor", "pfloor", "protfl", "bfloor"):
    ci = COLNUM[key]
    col = L[key]
    cache = {"promo": TOTAL_PROMO, "member": TOTAL_MEMBER, "net": TOTAL_NET,
             "amin": TOTAL_AMIN}.get(key)
    if cache is None:
        cache = sum(det_calc_val(c, key, 0) for c in CELL_LIST)
    put(ws_det, tot_r, ci, (f"=SUM({col}{D_FIRST}:{col}{D_LAST})", cache),
        fmt=CALC_FMT.get(key, NUM2_FMT), bold=True)
widths = [10, 30, 10, 10, 9, 16, 10, 12, 10, 11, 11, 11, 9, 9, 9, 9, 10, 10, 9, 10,
          10, 10, 10, 10, 9, 9, 9, 10, 10, 10, 10, 12, 12, 12, 12, 10, 10, 12, 12,
          10, 10, 10, 10, 10, 9, 9, 9, 10, 12, 9, 9, 10, 10, 10]
autowidth(ws_det, widths)
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet 审批版价格带（144行，与明细同序，单元格引用）----
BAND_COLS = [
    ("sku", "SKU编码"), ("sname", "SKU名称"), ("cat", "品类"), ("ch", "渠道编码"),
    ("chname", "渠道名称"), ("daily", "日常价"), ("bfloor", "可配置下限"),
    ("daily2", "可配置上限"), ("amin", "最低成交价"), ("cfloor", "保本价"),
    ("pfloor", "平台最低价"), ("protfl", "价保下限"), ("mgn", "毛利率"),
    ("prisk", "价保风险"), ("fband", "区间校验"), ("stk", "券叠加率"),
    ("spread", "跨渠道价差率"), ("finv", "跨渠道倒挂"), ("stock", "本渠道库存"),
    ("fstock", "库存校验"), ("verdict", "上线判定"), ("note", "审批说明"),
]
# 明细列 -> 价格带列 映射（daily2 复用 daily）
BAND_REF = {"sku": "sku", "sname": "sname", "cat": "cat", "ch": "ch", "chname": "chname",
            "daily": "daily", "bfloor": "bfloor", "daily2": "daily", "amin": "amin",
            "cfloor": "cfloor", "pfloor": "pfloor", "protfl": "protfl", "mgn": "mgn",
            "prisk": "prisk", "fband": "fband", "stk": "stk", "spread": "spread",
            "finv": "finv", "stock": "stock", "fstock": "fstock", "verdict": "verdict"}
BAND_HEAD = [h for _, h in BAND_COLS]
for ccol, h in enumerate(BAND_HEAD, 1):
    put(ws_band, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_band.cell(row=1, column=1,
             value=f"{ENTITY} · {CAMPAIGN}审批版价格带（{N_CELLS}格）").font = TITLE_FONT
ws_band.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(BAND_HEAD))
ws_band.cell(row=2, column=1,
             value="口径：可配置价格区间=[可配置下限,可配置上限=日常价]；可配置下限=MAX(保本价,平台最低价)；"
                   "最低成交价为价保与毛利判定基准；待整改格退回调整，需审批上线格提交价格委员会审批。").font = NOTE_FONT
ws_band.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(BAND_HEAD))
NOTE_F = ("=IF(U{i}=\"待整改\",\"价格低于可配置下限或券叠加超限，退回调整\","
          "IF(U{i}=\"需审批上线\",\"存在价保/倒挂/库存风险，提交渠道价格委员会审批\",\"校验通过，可直接上线\"))")
for idx, c in enumerate(CELL_LIST):
    i = D_FIRST + idx
    for ci, (key, _) in enumerate(BAND_COLS, 1):
        if key == "note":
            note_txt = ("退回调整" if c.verdict == "待整改"
                        else ("提交价格委员会审批" if c.verdict == "需审批上线" else "可直接上线"))
            put(ws_band, i, ci, (NOTE_F.format(i=i), note_txt))
            continue
        dk = BAND_REF[key]
        cache = det_input_val(c, dk) if dk in INPUT_KEYS else det_calc_val(c, dk, i)
        put(ws_band, i, ci, (f"={DET}!{L[dk]}{i}", cache),
            fmt=IN_FMT.get(dk) or CALC_FMT.get(dk) or NUM2_FMT)
# 合计行
br = D_LAST + 1
put(ws_band, br, 1, "合计", bold=True)
for key, dkey in (("daily", "daily"), ("bfloor", "bfloor"), ("amin", "amin"),
                  ("cfloor", "cfloor"), ("pfloor", "pfloor"), ("protfl", "protfl")):
    ci = [k for k, _ in BAND_COLS].index(key) + 1
    col = L[dkey]
    cache = sum((det_input_val(c, dkey) if dkey in INPUT_KEYS else det_calc_val(c, dkey, 0))
                for c in CELL_LIST)
    put(ws_band, br, ci, (f"=SUM({DET}!{col}{D_FIRST}:{col}{D_LAST})", cache),
        fmt=NUM2_FMT, bold=True)
autowidth(ws_band, [10, 28, 10, 9, 15, 10, 11, 11, 11, 10, 11, 10, 9, 9, 10, 9, 11,
                    10, 11, 9, 10, 26])
wrap_all(ws_band)
print("band sheet done")

# ---- Sheet 跨渠道价格冲突（36行，SKU级）----
CMP_HEAD = (["SKU编码", "SKU名称", "品类", "规格", "日常价", "库存总件数"] +
            [f"{chname}{m}" for chname in ("天猫", "京东", "抖音", "小程序")
             for m in ("活动价", "券后实收", "最低成交价", "毛利率", "价保风险", "上线判定")] +
            ["跨渠道价差率", "跨渠道倒挂", "冲突说明"])
for ccol, h in enumerate(CMP_HEAD, 1):
    put(ws_cmp, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cmp.cell(row=1, column=1,
            value=f"{ENTITY} · {CAMPAIGN}跨渠道价格冲突分析（{N_SKUS}SKU）").font = TITLE_FONT
ws_cmp.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(CMP_HEAD))
ws_cmp.cell(row=2, column=1,
            value="口径：跨渠道价差率=(四渠道券后实收最高-最低)÷最高，保留6位小数；"
                  ">12%判跨渠道倒挂（需审批拉齐）；各渠道判定与明细表一致。").font = NOTE_FONT
ws_cmp.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(CMP_HEAD))
CMP_METRICS = [("promo", "活动价"), ("net", "券后实收"), ("amin", "最低成交价"),
               ("mgn", "毛利率"), ("prisk", "价保风险"), ("verdict", "上线判定")]
CMP_FMT = {"promo": NUM2_FMT, "net": NUM2_FMT, "amin": NUM2_FMT, "mgn": PCT6_FMT}
for k, s in enumerate(SKU_LIST):
    i = S_FIRST + k
    blk0 = D_FIRST + k * N_CHANNELS
    put(ws_cmp, i, 1, s.code)
    put(ws_cmp, i, 2, s.name)
    put(ws_cmp, i, 3, s.cat_name)
    put(ws_cmp, i, 4, s.spec)
    put(ws_cmp, i, 5, (f"={DET}!{L['daily']}{blk0}", s.daily), fmt=NUM2_FMT)
    put(ws_cmp, i, 6, (f"=SUM({DET}!{L['stock']}{blk0}:{L['stock']}{blk0 + 3})",
                       s.stock_total), fmt=INT_FMT)
    ci = 7
    for j, ch in enumerate(CH_CODES):
        r2 = blk0 + j
        for mkey, _mname in CMP_METRICS:
            put(ws_cmp, i, ci, (f"={DET}!{L[mkey]}{r2}", det_calc_val(CELLS[(s.code, ch)], mkey, r2)),
                fmt=CMP_FMT.get(mkey))
            ci += 1
    net_rng = f"{DET}!{L['net']}{blk0}:{L['net']}{blk0 + 3}"
    put(ws_cmp, i, ci, (f"=ROUND((MAX({net_rng})-MIN({net_rng}))/MAX({net_rng}),6)",
                        SKU_SPREAD[s.code]), fmt=PCT6_FMT)
    ci += 1
    put(ws_cmp, i, ci, (f"=IF({get_column_letter(ci - 1)}{i}>0.12,\"倒挂风险\",\"—\")",
                        SKU_INVERT[s.code]))
    ci += 1
    put(ws_cmp, i, ci, (f"=IF({get_column_letter(ci - 1)}{i}=\"倒挂风险\","
                        f"\"跨渠道倒挂：四渠道券后实收价差超12%，须拉齐\",\"无跨渠道倒挂\")",
                        "跨渠道倒挂：四渠道券后实收价差超12%，须拉齐" if SKU_INVERT[s.code] == "倒挂风险"
                        else "无跨渠道倒挂"))
# 合计行：各渠道券后实收合计（SUMIF 明细表渠道列）
cr = S_LAST + 1
put(ws_cmp, cr, 1, "合计", bold=True)
for j, ck in enumerate(CH_CODES):
    ci = 8 + 6 * j   # 各渠道块内"券后实收"列位置
    put(ws_cmp, cr, ci,
        (f"=SUMIF({DET}!$E${D_FIRST}:$E${D_LAST},\"{ck}\",{DET}!${L['net']}${D_FIRST}:${L['net']}${D_LAST})",
         CH_SUM[ck]["net"]), fmt=NUM2_FMT, bold=True)
autowidth(ws_cmp, [10, 26, 10, 10, 10, 12] + [11] * 24 + [11, 10, 30])
wrap_all(ws_cmp)
print("compare sheet done")

# ---- Sheet 上线校验清单 ----
CHK_HEAD = ["校验项", "判定口径", "影响格数/ SKU数", "处置建议"]
for ccol, h in enumerate(CHK_HEAD, 1):
    put(ws_chk, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_chk.cell(row=1, column=1,
            value=f"{ENTITY} · {CAMPAIGN}上线校验清单（{N_CELLS}格）").font = TITLE_FONT
ws_chk.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(CHK_HEAD))
ws_chk.cell(row=2, column=1,
            value="口径：影响格数按SKU×渠道格统计；恰压线判定——指标恰等于阈值按正常侧判定"
                  "（券叠加率=22%、价差率=12%、库存=200件均判正常）。").font = NOTE_FONT
ws_chk.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(CHK_HEAD))
R_DET = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"
CHK_ROWS = [
    ("毛利底线校验", "最低成交价<保本价(采购成本÷(1-毛利底线率))",
     (f"=COUNTIF({R_DET(L['fmargin'])},\"低于毛利底线\")", sum(1 for c in CELL_LIST if c.f_margin)),
     "判待整改，退回上调价格或降本重测"),
    ("历史低价校验", "最低成交价<近30天最低价",
     (f"=COUNTIF({R_DET(L['flow'])},\"击穿历史低价\")", sum(1 for c in CELL_LIST if c.f_low)),
     "计入价保风险评估，判需审批上线"),
    ("券叠加校验", "券叠加率=(店铺券+平台券+满减+赠品)÷活动价>22%",
     (f"=COUNTIF({R_DET(L['fstack'])},\"券叠加异常\")", sum(1 for c in CELL_LIST if c.f_stack)),
     "判待整改，削减叠加力度"),
    ("可配置区间校验", "最低成交价<可配置下限=MAX(保本价,平台最低价)",
     (f"=COUNTIF({R_DET(L['fband'])},\"低于可配置下限\")",
      sum(1 for c in CELL_LIST if c.f_band != "通过")),
     "判待整改，低于平台最低价规则"),
    ("价保高风险", "最低成交价<价保下限=近30天最低价×(1-容忍率)",
     (f"=COUNTIF({R_DET(L['prisk'])},\"高风险\")",
      sum(1 for c in CELL_LIST if c.prot_risk == "高风险")),
     "判需审批上线，价保赔付风险敞口"),
    ("价保低风险", "价保下限≤最低成交价<近30天最低价",
     (f"=COUNTIF({R_DET(L['prisk'])},\"低风险\")",
      sum(1 for c in CELL_LIST if c.prot_risk == "低风险")),
     "判需审批上线，关注价保边界"),
    ("库存安全校验", "本渠道库存<200件",
     (f"=COUNTIF({R_DET(L['stock'])},\"<200\")", sum(1 for c in CELL_LIST if c.stock < SAFE_STOCK)),
     "判需审批上线，秒杀场次顺延"),
    ("跨渠道倒挂", "同SKU四渠道券后实收极差率>12%",
     (f"=COUNTIF('{CMP[1:-1]}'!$AF${S_FIRST}:$AF${S_LAST},\"倒挂风险\")", len(INVERT_SKUS)),
     "判需审批上线，须拉齐渠道价差"),
    ("上线判定-待整改", "区间校验不通过或券叠加异常",
     (f"=COUNTIF({R_DET(L['verdict'])},\"待整改\")", VD_COUNT["待整改"]),
     "退回调整价格后重新校验"),
    ("上线判定-需审批", "价保非无风险/倒挂/库存不足（无硬伤）",
     (f"=COUNTIF({R_DET(L['verdict'])},\"需审批上线\")", VD_COUNT["需审批上线"]),
     "提交渠道价格委员会审批"),
    ("上线判定-可上线", "全部校验通过",
     (f"=COUNTIF({R_DET(L['verdict'])},\"可上线\")", VD_COUNT["可上线"]),
     "可直接上线"),
]
for ri, row in enumerate(CHK_ROWS, 4):
    for col, val in enumerate(row, 1):
        fmt = INT_FMT if col == 3 and isinstance(val, tuple) else None
        put(ws_chk, ri, col, val, fmt=fmt)
chk_data_last = 4 + len(CHK_ROWS) - 1
# ---- 边界判例区 ----
br0 = chk_data_last + 2
ws_chk.cell(row=br0, column=1, value="恰压线边界判例（阈值等号按正常侧判定）").font = Font(bold=True, size=11)
B_HEAD = ["判例", "SKU×渠道", "指标", "阈值", "实际值", "判定", "证据位置"]
for ccol, h in enumerate(B_HEAD, 1):
    put(ws_chk, br0 + 1, ccol, h, bold=True, fill=HDR_FILL)
b_cases = [
    ("毛利底线恰压线", f"{BOUNDARY['margin']['sku']}×{BOUNDARY['margin']['ch']}",
     "最低成交价=保本价", BOUNDARY["margin"]["cost_floor"], BOUNDARY["margin"]["amin"],
     "判正常（不低于毛利底线）"),
    ("历史低价恰压线", f"{BOUNDARY['low30']['sku']}×{BOUNDARY['low30']['ch']}",
     "最低成交价=近30天最低价", BOUNDARY["low30"]["low30"], BOUNDARY["low30"]["amin"],
     "判正常（不击穿历史低价）"),
    ("券叠加率恰=上限", f"{BOUNDARY['stack']['sku']}×{BOUNDARY['stack']['ch']}",
     "券叠加率=22%", STACK_CAP, BOUNDARY["stack"]["stack_rate"],
     "判正常（不超过上限）"),
    ("跨渠道价差恰=阈值", BOUNDARY["invert"]["sku"],
     "四渠道券后实收极差率=12%", INVERT_TOL, BOUNDARY["invert"]["spread"],
     "判不倒挂（需审批项不触发）"),
]
for k, bc in enumerate(b_cases):
    ri = br0 + 2 + k
    put(ws_chk, ri, 1, bc[0])
    put(ws_chk, ri, 2, bc[1])
    put(ws_chk, ri, 3, bc[2])
    put(ws_chk, ri, 4, float(bc[3]), fmt=RATIO6_FMT)
    put(ws_chk, ri, 5, float(bc[4]), fmt=RATIO6_FMT if "率" in bc[2] or "价差" in bc[2] else NUM2_FMT)
    put(ws_chk, ri, 6, bc[5])
    # 证据位置：指向明细/冲突表对应单元格
    if k == 0:
        tgt = f"{DET}!{L['amin']}{D_FIRST + CELL_LIST.index(CELLS[(bc[1].split('×')[0], bc[1].split('×')[1])])}"
    elif k == 1:
        tgt = f"{DET}!{L['amin']}{D_FIRST + CELL_LIST.index(CELLS[(bc[1].split('×')[0], bc[1].split('×')[1])])}"
    elif k == 2:
        tgt = f"{DET}!{L['stk']}{D_FIRST + CELL_LIST.index(CELLS[(bc[1].split('×')[0], bc[1].split('×')[1])])}"
    else:
        si = SKU_LIST.index(SKU_BY_CODE[bc[1]])
        tgt = f"'{CMP[1:-1]}'!{get_column_letter(31)}{S_FIRST + si}"
    put(ws_chk, ri, 7, tgt)
autowidth(ws_chk, [16, 52, 14, 40])
wrap_all(ws_chk)
print("checklist sheet done")

# ---- Sheet 渠道规则参数（值表，与附件02/05一致）----
for ccol, h in enumerate(ch_head, 1):
    put(ws_par, 3, ccol, h, bold=True, fill=HDR_FILL)
for ri, row in enumerate(ch_rows, 4):
    for ci, v in enumerate(row, 1):
        put(ws_par, ri, ci, v, fmt=CHAN_FMT.get(ci))
ws_par.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN}渠道规则参数（与附件02一致）").font = TITLE_FONT
ws_par.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ch_head))
tr = 4 + len(ch_rows) + 1
put(ws_par, tr, 1, "全局判定阈值", bold=True)
for k, (tname, tval, tdesc) in enumerate([
        ("券叠加率上限", "0.22", "店铺券+平台券+满减分摊+赠品折算÷活动价"),
        ("跨渠道价差阈值", "0.12", "同SKU四渠道券后实收极差率(最高-最低)÷最高"),
        ("秒杀安全库存", "200件", "单格渠道库存下限"),
        ("库存深度分界", "800/300件", "深/中/浅三档，档位系数1.08/1.03/0.97"),
        ("有效折扣率上限", "0.30", "促销折扣基准×渠道系数×档位系数封顶"),
        ("金额/比率精度", "2位/6位", "ROUND_HALF_UP；比率保留6位小数")]):
    put(ws_par, tr + 1 + k, 1, tname)
    put(ws_par, tr + 1 + k, 2, tval)
    put(ws_par, tr + 1 + k, 3, tdesc)
ws_par.cell(row=tr + 7, column=1,
            value="注：明细表公式内阈值为字面量（0.22/0.12/200/0.3/800/300/1.08/1.03/0.97），与本表及附件05口径一致。").font = NOTE_FONT
autowidth(ws_par, [10, 18] + [11] * 16)
wrap_all(ws_par)
print("params sheet done")

# ---- Sheet 价格测算结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · {CAMPAIGN}促销价格配置测算结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
R_ = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"
summary_rows = [
    ("配置SKU数", (f"=COUNTA('{CMP[1:-1]}'!$A${S_FIRST}:$A${S_LAST})", N_SKUS), "个", "跨渠道冲突表SKU行数"),
    ("配置渠道数", ("=COUNTA('渠道规则参数'!$A$4:$A$7)", N_CHANNELS), "个", "天猫/京东/抖音/小程序"),
    ("配置格数", (f"=COUNTA({R_('A')})", N_CELLS), "格", "SKU×渠道明细行数"),
    ("活动期天数", (f"=DATE({CAMP_END.year},{CAMP_END.month},{CAMP_END.day})"
                    f"-DATE({CAMP_START.year},{CAMP_START.month},{CAMP_START.day})+1",
                    CAMP_DAYS), "天", "2027-01-15至2027-02-05含首尾"),
    ("活动价合计", (f"=SUM({R_(L['promo'])})", TOTAL_PROMO), "元", "144格活动价加总"),
    ("券后抵扣合计", (f"=SUM({DET}!{L['sded']}{D_FIRST}:{L['gded']}{D_LAST})",
                      TOTAL_DED), "元", "店铺券+平台券+满减+赠品抵扣合计"),
    ("券后实收合计", (f"=SUM({R_(L['net'])})", TOTAL_NET), "元", "144格券后实收加总"),
    ("最低成交价合计", (f"=SUM({R_(L['amin'])})", TOTAL_AMIN), "元", "144格最低成交价加总"),
    ("毛利率-最低", (f"=MIN({R_(L['mgn'])})", min(MARGINS)), "比例", "券后实收口径毛利率下限"),
    ("毛利率-最高", (f"=MAX({R_(L['mgn'])})", max(MARGINS)), "比例", "券后实收口径毛利率上限"),
    ("券叠加率-最高", (f"=MAX({R_(L['stk'])})", max(D(c.stack_rate) for c in CELL_LIST)), "比例", "单格券叠加率峰值"),
    ("跨渠道价差率-最高", (f"=MAX({R_(L['spread'])})", max(SKU_SPREAD.values())), "比例", "SKU级价差峰值"),
    ("待整改格数", (f"=COUNTIF({R_(L['verdict'])},\"待整改\")", VD_COUNT["待整改"]), "格", "区间校验不通过或券叠加异常"),
    ("需审批上线格数", (f"=COUNTIF({R_(L['verdict'])},\"需审批上线\")", VD_COUNT["需审批上线"]), "格", "价保/倒挂/库存风险"),
    ("可上线格数", (f"=COUNTIF({R_(L['verdict'])},\"可上线\")", VD_COUNT["可上线"]), "格", "全部校验通过"),
    ("低于毛利底线格数", (f"=COUNTIF({R_(L['fmargin'])},\"低于毛利底线\")",
                          sum(1 for c in CELL_LIST if c.f_margin)), "格", "最低成交价<保本价"),
    ("击穿历史低价格数", (f"=COUNTIF({R_(L['flow'])},\"击穿历史低价\")",
                           sum(1 for c in CELL_LIST if c.f_low)), "格", "最低成交价<近30天最低价"),
    ("券叠加异常格数", (f"=COUNTIF({R_(L['fstack'])},\"券叠加异常\")",
                        sum(1 for c in CELL_LIST if c.f_stack)), "格", "券叠加率>22%"),
    ("区间不通过格数", (f"=COUNTIF({R_(L['fband'])},\"低于可配置下限\")",
                        sum(1 for c in CELL_LIST if c.f_band != "通过")), "格", "低于平台最低价规则"),
    ("价保高风险格数", (f"=COUNTIF({R_(L['prisk'])},\"高风险\")", PRISK_COUNT["高风险"]), "格", "低于价保下限"),
    ("价保低风险格数", (f"=COUNTIF({R_(L['prisk'])},\"低风险\")", PRISK_COUNT["低风险"]), "格", "价保边界区"),
    ("库存不足格数", (f"=COUNTIF({R_(L['stock'])},\"<200\")",
                       sum(1 for c in CELL_LIST if c.stock < SAFE_STOCK)), "格", "单格库存<200件"),
    ("跨渠道倒挂SKU数", (f"=COUNTIF('{CMP[1:-1]}'!$AF${S_FIRST}:$AF${S_LAST},\"倒挂风险\")",
                         len(INVERT_SKUS)), "个", "四渠道券后实收价差率>12%"),
    ("恰压线判例数", 4, "项", "毛利底线/历史低价/券叠加率/价差率四案等号判定"),
]
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri in {10, 11, 12, 13}:      # 比例类
                fmt = PCT6_FMT
            elif isinstance(val[1], (int, float, Decimal)):
                fmt = NUM2_FMT if abs(D(val[1])) >= 1000 else (INT_FMT if float(val[1]) == int(float(val[1])) else NUM2_FMT)
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [24, 20, 8, 60])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet 测算报告与建议 ----
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · {CAMPAIGN}促销价格配置测算报告").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
fm2 = lambda x: f"{float(x):,.2f}"
sp2 = lambda x: f"{float(x) * 100:.4f}%"
worst_inv = max(INVERT_SKUS) if INVERT_SKUS else "—"
rep_lines = [
    ("一、配置范围与口径",
     f"本次{CAMPAIGN}价格配置覆盖{N_SKUS}个SKU（纸尿裤/婴童洗护/喂养用品/寝居用品/棉品服饰/益智玩具6个品类）"
     f"×{N_CHANNELS}个渠道（天猫旗舰店、京东自营旗舰店、抖音商城、微信小程序商城）= {N_CELLS}个配置格，"
     f"活动期{CAMP_START.isoformat()}至{CAMP_END.isoformat()}共{CAMP_DAYS}天。"
     "每格配置活动价、会员价、直播间专享价、限时秒杀价与券后实收，并按保本价、平台最低价、"
     "近30天最低价与价保容忍率做区间、毛利、价保、倒挂与库存六项校验。"),
    ("二、总体结论",
     f"144格活动价合计{fm2(TOTAL_PROMO)}元，四项抵扣合计{fm2(TOTAL_DED)}元，"
     f"券后实收合计{fm2(TOTAL_NET)}元，最低成交价合计{fm2(TOTAL_AMIN)}元。"
     f"上线判定：可上线{VD_COUNT['可上线']}格（{VD_COUNT['可上线'] / N_CELLS * 100:.1f}%）、"
     f"需审批上线{VD_COUNT['需审批上线']}格（{VD_COUNT['需审批上线'] / N_CELLS * 100:.1f}%）、"
     f"待整改{VD_COUNT['待整改']}格（{VD_COUNT['待整改'] / N_CELLS * 100:.1f}%）。"),
    ("三、异常分布",
     f"毛利底线异常{sum(1 for c in CELL_LIST if c.f_margin)}格、击穿历史低价"
     f"{sum(1 for c in CELL_LIST if c.f_low)}格、券叠加异常{sum(1 for c in CELL_LIST if c.f_stack)}格、"
     f"价保高风险{PRISK_COUNT['高风险']}格/低风险{PRISK_COUNT['低风险']}格、"
     f"低于可配置下限{sum(1 for c in CELL_LIST if c.f_band != '通过')}格、"
     f"库存不足{sum(1 for c in CELL_LIST if c.stock < SAFE_STOCK)}格；"
     f"跨渠道倒挂SKU {len(INVERT_SKUS)}个（价差率峰值{sp2(max(SKU_SPREAD.values()))}）。"),
    ("四、渠道维度发现",
     "抖音渠道因渠道系数1.14叠加满减/赠品力度大，券后实收相对日常价折扣最深，"
     "是券叠加异常与价保高风险的主要来源；小程序渠道系数0.95叠加会员折扣10%，"
     "券后实收最低但券叠加率偏高；天猫/京东价格带最稳。各渠道活动价合计与券后实收合计"
     "见跨渠道价格冲突表合计行，可逐渠道复核。"),
    ("五、边界判例覆盖",
     "四个恰压线判例均按正常侧判定：DB-04×抖音最低成交价99.05元恰=保本价判正常；"
     "CARE-01×抖音最低成交价46.60元恰=近30天最低价不击穿；"
     f"DB-01×小程序券叠加率恰=22%判正常；{BOUNDARY['invert']['sku']}跨渠道价差率恰=12%判不倒挂。"),
    ("六、整改与审批建议",
     f"1. {VD_COUNT['待整改']}格待整改：优先处理低于可配置下限与券叠加异常格，"
     "上调活动价或削减店铺券/满减/赠品叠加后重新校验。\n"
     f"2. {VD_COUNT['需审批上线']}格需审批：价保高风险格提交价保赔付测算，倒挂SKU"
     "（如价差率超12%者）先拉齐四渠道券后实收再报审，库存不足格秒杀场次顺延。\n"
     "3. 恰压线判例格上线后纳入价保监控，若近30天成交价下探须触发价格保护预案。\n"
     "4. 小程序渠道建议单独设券叠加白名单，避免会员价+平台券+满减三重叠加击穿毛利底线。"),
]
r = 3
for title, body in rep_lines:
    ws.cell(row=r, column=1, value=title).font = Font(bold=True, size=11)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    r += 1
    for para in body.split("\n"):
        cc = ws.cell(row=r, column=1, value=para)
        cc.alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.row_dimensions[r].height = max(30, 16 * (len(para) // 60 + 1))
        r += 1
    r += 1
autowidth(ws, [24, 110])
print("report sheet done")

# ============================================================
# 十一、保存交付物并做公式缓存回读与语义复核
# ============================================================
DELIV = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV, exist_ok=True)
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_2027年货节促销价格配置底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_d2 = wb2["促销价格配置明细"]
ws_v2 = wbv["促销价格配置明细"]
ws_b2 = wbv["审批版价格带"]
ws_c2 = wbv["跨渠道价格冲突"]
ws_k2 = wbv["上线校验清单"]
ws_u2 = wbv["价格测算结论总览"]

errors = []
# 1) 明细行数
n_rows = sum(1 for i in range(D_FIRST, D_LAST + 1) if ws_v2.cell(row=i, column=1).value)
if n_rows != N_CELLS:
    errors.append(f"明细行数 {n_rows} != {N_CELLS}")
# 2) 合计勾稽：券后实收/活动价/最低成交价
sum_net = sum(D(ws_v2.cell(row=i, column=COLNUM["net"]).value or 0) for i in range(D_FIRST, D_LAST + 1))
sum_promo = sum(D(ws_v2.cell(row=i, column=COLNUM["promo"]).value or 0) for i in range(D_FIRST, D_LAST + 1))
sum_amin = sum(D(ws_v2.cell(row=i, column=COLNUM["amin"]).value or 0) for i in range(D_FIRST, D_LAST + 1))
if abs(sum_net - TOTAL_NET) > Decimal("0.005"):
    errors.append(f"明细券后实收合计 {sum_net} != {TOTAL_NET}")
if abs(sum_promo - TOTAL_PROMO) > Decimal("0.005"):
    errors.append(f"明细活动价合计 {sum_promo} != {TOTAL_PROMO}")
if abs(sum_amin - TOTAL_AMIN) > Decimal("0.005"):
    errors.append(f"明细最低成交价合计 {sum_amin} != {TOTAL_AMIN}")
# 3) 判定分布与Python一致
vd = {"可上线": 0, "需审批上线": 0, "待整改": 0}
for i in range(D_FIRST, D_LAST + 1):
    v = ws_v2.cell(row=i, column=COLNUM["verdict"]).value
    if v in vd:
        vd[v] += 1
if vd != VD_COUNT:
    errors.append(f"判定分布 {vd} != {VD_COUNT}")
# 4) 价格带表判定与明细一致（抽查全部行）
for i in range(D_FIRST, D_LAST + 1):
    if ws_b2.cell(row=i, column=21).value != ws_v2.cell(row=i, column=COLNUM["verdict"]).value:
        errors.append(f"价格带行{i}判定与明细不一致")
        break
# 5) 冲突表价差率与Python一致
max_spread = Decimal("0")
for k in range(N_SKUS):
    v = ws_c2.cell(row=S_FIRST + k, column=31).value
    if v is not None and D(v) > max_spread:
        max_spread = D(v)
if abs(max_spread - max(SKU_SPREAD.values())) > Decimal("0.000001"):
    errors.append(f"冲突表价差率峰值 {max_spread} != {max(SKU_SPREAD.values())}")
# 6) 总览关键值（row4=SKU数,row5=渠道数,row6=格数,row8=活动价,row10=券后实收,row11=最低成交价）
checks = [(4, 2, N_SKUS), (5, 2, N_CHANNELS), (6, 2, N_CELLS),
          (8, 2, TOTAL_PROMO), (10, 2, TOTAL_NET), (11, 2, TOTAL_AMIN)]
for rr, cc, exp in checks:
    v = ws_u2.cell(row=rr, column=cc).value
    if v is None or abs(D(v) - D(exp)) > Decimal("0.01"):
        errors.append(f"总览行{rr}={v} 期望{exp}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十二、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "campaign": CAMPAIGN,
    "campaign_period": f"{CAMP_START.isoformat()}~{CAMP_END.isoformat()}",
    "campaign_days": CAMP_DAYS,
    "skus": N_SKUS,
    "channels": N_CHANNELS,
    "cells": N_CELLS,
    "categories": len(CAT_CODES),
    "total_promo": float(TOTAL_PROMO),
    "total_deduction": float(TOTAL_DED),
    "total_net": float(TOTAL_NET),
    "total_amin": float(TOTAL_AMIN),
    "amin_range": [float(AMIN_MIN), float(AMIN_MAX)],
    "promo_range": [float(PROMO_MIN), float(PROMO_MAX)],
    "margin_rate_range": [float(min(MARGINS)), float(max(MARGINS))],
    "verdict_counts": VD_COUNT,
    "prot_risk_counts": PRISK_COUNT,
    "anomaly_counts": {
        "f_margin": sum(1 for c in CELL_LIST if c.f_margin),
        "f_low": sum(1 for c in CELL_LIST if c.f_low),
        "f_stack": sum(1 for c in CELL_LIST if c.f_stack),
        "f_band_fail": sum(1 for c in CELL_LIST if c.f_band != "通过"),
        "f_prot_high": PRISK_COUNT["高风险"],
        "f_prot_low": PRISK_COUNT["低风险"],
        "stock_lt_200": sum(1 for c in CELL_LIST if c.stock < SAFE_STOCK),
        "invert_skus": len(INVERT_SKUS),
    },
    "invert_skus": INVERT_SKUS,
    "anomaly_sku_count": len(ANOMALY_SKUS),
    "boundary_cases": {k: {kk: (float(vv) if isinstance(vv, Decimal) else vv)
                           for kk, vv in v.items()} for k, v in BOUNDARY.items()},
    "channel_sums": {ch: {k: float(v) for k, v in CH_SUM[ch].items()} for ch in CH_CODES},
    "attachments": [
        "附件01_年货节促销价格配置任务总账.xlsx",
        "附件02_渠道促销规则与价格政策.xlsx",
        "附件03_SKU商品价格与库存主数据.xlsx",
        "附件04_渠道库存分配明细.xlsx",
        "附件05_价格校验规则与判定口径.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_2027年货节促销价格配置底稿.xlsx",
    "assertions": {
        "cells_eq_144": N_CELLS == 144,
        "skus_eq_36": N_SKUS == 36,
        "channels_eq_4": N_CHANNELS == 4,
        "detail_net_eq_total": abs(sum_net - TOTAL_NET) <= Decimal("0.005"),
        "detail_promo_eq_total": abs(sum_promo - TOTAL_PROMO) <= Decimal("0.005"),
        "detail_amin_eq_total": abs(sum_amin - TOTAL_AMIN) <= Decimal("0.005"),
        "verdict_dist_match": vd == VD_COUNT,
        "closure_all_pass": not errors,
        "boundary_margin": BOUNDARY["margin"]["amin"] == BOUNDARY["margin"]["cost_floor"],
        "boundary_low30": BOUNDARY["low30"]["amin"] == BOUNDARY["low30"]["low30"],
        "boundary_stack": BOUNDARY["stack"]["stack_rate"] == STACK_CAP,
        "boundary_invert": BOUNDARY["invert"]["spread"] == INVERT_TOL,
        "verdict_all_online": VD_COUNT["可上线"] > 0 and VD_COUNT["待整改"] > 0,
        "invert_skus_exist": len(INVERT_SKUS) >= 5,
        "anomaly_counts_in_range": all(
            COUNT_RANGES[k][0] <= vals[k] <= COUNT_RANGES[k][1] for k in COUNT_RANGES),
    },
}
# 公式缓存核对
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
# 空串公式结果（IF 校验列未命中时）缓存为 <v/>，openpyxl 读为 None，属合法
empty_cached = sum(1 for v in expected_cache.values() if v == "")
stats["formula_verification"] = {
    "formula_nodes": formula_nodes,
    "cached_formula_nodes": cached_formula_nodes,
    "empty_string_cached": empty_cached,
    "cache_mismatch_errors": cache_errors,
    "semantic_errors": errors,
}
assert formula_nodes == cached_formula_nodes + empty_cached, \
    f"公式缓存缺失 {formula_nodes - cached_formula_nodes - empty_cached}"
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
