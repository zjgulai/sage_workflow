#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037473922027327 商品可售率管理工作流 > 识别商品缺货异常（P2，meta_hit=false，wave_86 T3）
场景：棉朵BloomBaby 2026-10 常规销售期（非大促）5 渠道 × 36 SKU 按日粒度缺货监测，
      扫描库存归零/负库存/有销量无可售库存/连续缺货时长/缺货销售损失/异常需求突增，
      归因区分真实缺货/系统超卖/库存同步延迟/渠道库存被锁/需求异常放大，
      输出常规缺货异常清单与优先级。
      与 T4 双12预热专项区隔：本题是常规日销监控（日粒度、无活动库存预留、无48h峰值预测）。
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

TID = "7709037473922027327"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD_START = date(2026, 10, 1)
PERIOD_END = date(2026, 10, 31)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1   # 31
BASE_DATE = date(2026, 11, 2)     # 监测出具/复核基准日
REPORT_DATE = date(2026, 11, 3)

SPIKE_MULT = Decimal("2.0")     # 需求突增：当日销量 > 需求基线×2.0 且 ≥3件
SPIKE_MIN_QTY = 3
PRIO_P0_LOSS = Decimal("8000.00")   # 缺货损失≥8000 → P0
PRIO_P0_CONSEC = 7                 # 最长连续缺货≥7天 → P0
PRIO_P1_LOSS = Decimal("3000.00")   # 缺货损失≥3000 → P1
PRIO_P1_CONSEC = 3                 # 最长连续缺货≥3天 → P1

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
NUM4_FMT = "#,##0.0000"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q4(x):
    return Decimal(x).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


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
# 二、渠道与 SKU 主数据（36 SKU = 6 品类 × 6）
# ============================================================
CHANNELS = [
    # code, 名称, 类型, 需求系数
    ("CH-TM", "天猫", "B2C平台", 1.00),
    ("CH-JD", "京东", "B2C平台", 0.82),
    ("CH-DY", "抖音", "内容电商", 0.68),
    ("CH-MP", "微信小程序", "私域渠道", 0.55),
    ("CH-MT", "美团闪购", "本地生活", 0.42),
]
CH_BY_CODE = {c[0]: c for c in CHANNELS}
CH_CODES = [c[0] for c in CHANNELS]

CATS = [
    ("MILK", "乳粉奶粉"),
    ("DIAPER", "纸尿裤"),
    ("WET", "湿巾"),
    ("CARE", "洗护"),
    ("FOOD", "辅食"),
    ("FEED", "喂养器具"),
]
CAT_NAME = dict(CATS)

# code, 名称, 品类编码, 单价元, 参考成本元, SKU等级(A/B/C), 备注
SKUS = [
    ("SKU-MF01", "棉朵有机A2α-乳蛋白奶粉3段800g", "MILK", Decimal("268.00"), Decimal("150.00"), "A", "常规核心单品"),
    ("SKU-MF02", "棉朵菁英Pro金装奶粉2段900g", "MILK", Decimal("358.00"), Decimal("205.00"), "A", "高端主推"),
    ("SKU-MF03", "棉朵深度水解蛋白奶粉400g", "MILK", Decimal("200.00"), Decimal("118.00"), "A", "特殊配方粉"),
    ("SKU-MF04", "棉朵羊奶粉3段700g", "MILK", Decimal("198.00"), Decimal("115.00"), "B", "细分人群"),
    ("SKU-MF05", "棉朵有机配方奶粉1段900g", "MILK", Decimal("299.00"), Decimal("172.00"), "A", "新生儿段"),
    ("SKU-MF06", "棉朵儿童奶粉4-8岁800g", "MILK", Decimal("168.00"), Decimal("98.00"), "C", "大童延伸"),
    ("SKU-DP01", "棉朵云柔纸尿裤NB码40片", "DIAPER", Decimal("79.00"), Decimal("46.00"), "A", "新生儿高频复购"),
    ("SKU-DP02", "棉朵云柔纸尿裤S码52片", "DIAPER", Decimal("89.00"), Decimal("52.00"), "A", "常规主力"),
    ("SKU-DP03", "棉朵云柔纸尿裤M码48片", "DIAPER", Decimal("99.00"), Decimal("58.00"), "A", "主力码段"),
    ("SKU-DP04", "棉朵云柔纸尿裤L码42片", "DIAPER", Decimal("109.00"), Decimal("64.00"), "B", "大码段"),
    ("SKU-DP05", "棉朵云柔纸尿裤XL码36片", "DIAPER", Decimal("119.00"), Decimal("70.00"), "B", "大码段"),
    ("SKU-DP06", "棉朵夜用裤型纸尿裤L-XL码", "DIAPER", Decimal("129.00"), Decimal("76.00"), "C", "夜用细分"),
    ("SKU-WH01", "棉朵纯水婴儿湿巾80抽", "WET", Decimal("39.00"), Decimal("21.00"), "A", "高频消耗"),
    ("SKU-WH02", "棉朵厚型婴儿湿巾60抽", "WET", Decimal("45.00"), Decimal("25.00"), "A", "厚型升级"),
    ("SKU-WH03", "棉朵婴儿手口湿巾25抽×3", "WET", Decimal("29.00"), Decimal("16.00"), "B", "便携装"),
    ("SKU-WH04", "棉朵特厚大包装湿巾200抽", "WET", Decimal("75.00"), Decimal("42.00"), "B", "家庭囤货装"),
    ("SKU-WH05", "棉朵旅行装湿巾10抽×5", "WET", Decimal("19.00"), Decimal("10.00"), "C", "长尾便携"),
    ("SKU-WH06", "棉朵益生菌湿巾70抽", "WET", Decimal("42.00"), Decimal("23.00"), "C", "功效细分"),
    ("SKU-CR01", "棉朵二合一洗发沐浴露500ml", "CARE", Decimal("69.00"), Decimal("38.00"), "A", "洗护主力"),
    ("SKU-CR02", "棉朵婴儿护肤霜100g", "CARE", Decimal("89.00"), Decimal("48.00"), "A", "面部护理"),
    ("SKU-CR03", "棉朵润肤乳200ml", "CARE", Decimal("59.00"), Decimal("33.00"), "B", "身体护理"),
    ("SKU-CR04", "棉朵婴儿洗衣液1L", "CARE", Decimal("45.00"), Decimal("25.00"), "B", "洗涤用品"),
    ("SKU-CR05", "棉朵驱蚊乳120ml", "CARE", Decimal("35.00"), Decimal("19.00"), "C", "季节性单品"),
    ("SKU-CR06", "棉朵婴儿面霜50g", "CARE", Decimal("79.00"), Decimal("44.00"), "C", "面部细分"),
    ("SKU-FD01", "棉朵有机婴儿米粉225g", "FOOD", Decimal("32.00"), Decimal("17.00"), "A", "辅食主力"),
    ("SKU-FD02", "棉朵果泥吸吸袋120g×3", "FOOD", Decimal("28.00"), Decimal("15.00"), "B", "即食辅食"),
    ("SKU-FD03", "棉朵肉泥吸吸袋100g×2", "FOOD", Decimal("26.00"), Decimal("14.00"), "B", "即食辅食"),
    ("SKU-FD04", "棉朵婴儿磨牙棒饼干30g×6", "FOOD", Decimal("22.00"), Decimal("12.00"), "C", "零食细分"),
    ("SKU-FD05", "棉朵益生元米糊300g", "FOOD", Decimal("75.00"), Decimal("40.00"), "B", "益生元配方"),
    ("SKU-FD06", "棉朵西梅果泥130g", "FOOD", Decimal("24.00"), Decimal("13.00"), "C", "便秘调理"),
    ("SKU-FW01", "棉朵防胀气奶瓶240ml", "FEED", Decimal("88.00"), Decimal("48.00"), "A", "喂养主力"),
    ("SKU-FW02", "棉朵硅胶奶嘴Y孔×2", "FEED", Decimal("29.00"), Decimal("16.00"), "B", "易损复购"),
    ("SKU-FW03", "棉朵吸管杯330ml", "FEED", Decimal("56.00"), Decimal("31.00"), "B", "转杯过渡"),
    ("SKU-FW04", "棉朵辅食碗+硅胶勺套装", "FEED", Decimal("42.00"), Decimal("23.00"), "C", "辅食工具"),
    ("SKU-FW05", "棉朵防水围兜2条", "FEED", Decimal("33.00"), Decimal("18.00"), "C", "围兜细分"),
    ("SKU-FW06", "棉朵便携餐椅配件包", "FEED", Decimal("68.00"), Decimal("37.00"), "C", "配件长尾"),
]
SKU_BY_CODE = {s[0]: s for s in SKUS}
SKU_CODES = [s[0] for s in SKUS]
assert len(SKUS) == 36 and len({s[0] for s in SKUS}) == 36
assert len(CATS) == 6

LEVEL_BASE = {"A": (6.5, 13.0), "B": (3.2, 6.8), "C": (1.2, 2.8)}

# ============================================================
# 三、异常对工程规格（24 对 = 8 真实缺货 + 4 超卖 + 4 同步延迟 + 4 锁定 + 4 需求突增）
#    day 为 0 基日序（0=2026-10-01，30=2026-10-31）
# ============================================================
# (ci, si) -> (类型, 参数dict)
ANOMALY_SPECS = {
    # ---- 真实缺货 REAL（6+2 边界）----
    (0, 0): ("REAL", dict(tag="R1", stockout=9, oos_days=5, resume=14)),     # TM×MF01 高损失→P0
    (1, 7): ("REAL", dict(tag="R2", open_zero=True, oos_days=3, resume=3)),  # JD×DP02 期间首日缺货
    (2, 14): ("REAL", dict(tag="R3", stockout=25, resume=None)),             # DY×WH03 期间末日仍缺货
    (3, 25): ("REAL", dict(tag="R4", stockout=14, oos_days=3, resume=18)),  # MP×FD02
    (4, 19): ("REAL", dict(tag="R5", stockout=18, oos_days=2, resume=21)),  # MT×CR02 →P2
    (0, 30): ("REAL", dict(tag="R6", stockout=9, delist=16, relist=25)),     # TM×FW01 下架判例→P0
    (3, 15): ("REAL", dict(tag="R7", split=True)),                           # MP×WH04 恰=3000.00→P1
    (1, 2): ("REAL", dict(tag="R8", stockout=11, oos_days=5, resume=16)),   # JD×MF03 恰=8000.00→P0
    # ---- 系统超卖 OVER（负库存→P0）----
    (0, 9): ("OVER", dict(tag="O1", neg_start=10, neg_days=2, resume=13)),   # TM×DP04
    (1, 3): ("OVER", dict(tag="O2", neg_start=15, neg_days=1, resume=17)),   # JD×MF04
    (2, 21): ("OVER", dict(tag="O3", neg_start=8, neg_days=3, resume=12)),   # DY×CR04
    (3, 16): ("OVER", dict(tag="O4", neg_start=20, neg_days=1, resume=22)),  # MP×WH05
    # ---- 库存同步延迟 SYNC ----
    (0, 28): ("SYNC", dict(tag="S1", fail=10, fail_days=2)),                 # TM×FD05 →P2
    (1, 31): ("SYNC", dict(tag="S2", fail=14, fail_days=1)),                 # JD×FW02 →P2
    (2, 13): ("SYNC", dict(tag="S3", fail=12, fail_days=3)),                 # DY×WH02 连续3→P1
    (4, 10): ("SYNC", dict(tag="S4", fail=20, fail_days=2)),                 # MT×DP05 →P2
    # ---- 渠道库存被锁 LOCK ----
    (3, 1): ("LOCK", dict(tag="L1", lock_start=9, lock_days=4)),             # MP×MF02 高损失→P0
    (0, 13): ("LOCK", dict(tag="L2", lock_start=15, lock_days=3)),           # TM×WH02 连续3→P1
    (1, 26): ("LOCK", dict(tag="L3", lock_start=7, lock_days=5)),            # JD×FD03 连续5→P1
    (2, 32): ("LOCK", dict(tag="L4", lock_start=22, lock_days=2)),           # DY×FW03 →P2
    # ---- 需求异常放大 SPIKE ----
    (0, 6): ("SPIKE", dict(tag="P1", spike_start=10, spike_days=2, oos_days=3)),  # TM×DP01 →P1
    (1, 12): ("SPIKE", dict(tag="P2", spike_start=18, spike_days=1, oos_days=2)), # JD×WH01 →P2
    (2, 18): ("SPIKE", dict(tag="P3", spike_start=7, spike_days=2, oos_days=4)),  # DY×CR01 →P1
    (4, 24): ("SPIKE", dict(tag="P4", spike_start=25, spike_days=1, oos_days=2)), # MT×FD01 →P2
}
TYPE_CN = {
    "REAL": "真实缺货", "OVER": "系统超卖", "SYNC": "库存同步延迟",
    "LOCK": "渠道库存被锁", "SPIKE": "需求异常放大",
}
EXPECTED_TYPE = {k: v[0] for k, v in ANOMALY_SPECS.items()}

# 良性事件对（正常对上的锁定/下架/取消/延迟自愈，不构成缺货异常）
BENIGN_LOCK_PAIRS = [
    (0, 20), (1, 8), (2, 26), (4, 5), (0, 33), (3, 10),
]
BENIGN_SHELF_PAIRS = [(1, 21), (4, 15)]
BENIGN_DEL_PAIR = (2, 7)
BENIGN_CANCEL_PAIRS = [(0, 4), (4, 28)]

EVENTS = []   # 附件04 事件台账行
_evid = [0]


def next_eid():
    _evid[0] += 1
    return f"EVT-{_evid[0]:04d}"


def add_event(etype, ci, si, dt, qty, reason, status, erp=None, note=""):
    EVENTS.append(dict(
        eid=next_eid(), etype=etype, ch=CH_CODES[ci], ch_name=CHANNELS[ci][1],
        sku=SKU_CODES[si], sku_name=SKUS[si][1], date=dt, qty=qty,
        erp=erp, reason=reason, status=status, note=note))

# ============================================================
# 四、日粒度数据生成引擎
#    每对 31 天记录：期初可售G/当日销量H/期末可售I/锁定库存J/在途到货K/上架状态/搜索指数/取消数量/需求基线
#    库存恒等式（非同步延迟日）：I = G + K - H - ΔJ；可售下界 0（缺货日销量按可售封顶，超卖对除外）
# ============================================================
DOW_F = {0: 0.96, 1: 0.96, 2: 0.96, 3: 0.97, 4: 1.05, 5: 1.15, 6: 1.12}  # 周一~周日
DATES = [PERIOD_START + timedelta(days=d) for d in range(PERIOD_DAYS)]


def dow_factor(d):
    return DOW_F[DATES[d].weekday()]


def gen_H_base(rng, base_t, const=None):
    """常规日需求（想要销量）；const 时全期恒定（边界判例对）。"""
    if const is not None:
        return [const] * PERIOD_DAYS
    out = []
    for d in range(PERIOD_DAYS):
        v = base_t * dow_factor(d) * rng.uniform(0.78, 1.27)
        out.append(int(round(v)))
    return out


def apply_spike(H, base_t, rng, start, days, mult_lo=2.8, mult_hi=4.2):
    """在 [start, start+days) 窗口把需求放大到基线 2.8~4.2 倍。"""
    H = list(H)
    for d in range(start, min(start + days, PERIOD_DAYS)):
        H[d] = int(round(base_t * rng.uniform(mult_lo, mult_hi)))
    return H


def gen_K_schedule(rng, base_t, cover=(8.0, 11.0)):
    """常规补货计划：每 7~9 天一批，到货量约覆盖 cover 指定天数需求。
    异常对用偏小 cover（5.5~7.5）使库存缓冲可耗尽，正常对用默认值保持高库存。"""
    K = [0] * PERIOD_DAYS
    d = rng.choice([4, 5, 6])
    qty_base = max(4, int(round(base_t * rng.uniform(*cover))))
    while d < PERIOD_DAYS:
        K[d] = qty_base + rng.randint(0, max(2, int(base_t)))
        d += rng.choice([7, 8, 9])
    return K


def simulate(open_stock, H, K, J, status, cap=True):
    """库存推演。cap=True 时销量按可售封顶（真实渠道无货不成交）；
    cap=False 用于系统超卖对（负库存允许）。返回 (G,H_eff,I)。"""
    n = len(H)
    G, He, I = [], [], []
    Jp = 0
    Ip = open_stock
    for d in range(n):
        Jd = J[d]
        dJ = Jd - Jp
        avail = Ip + K[d] - max(0, dJ)
        want = H[d] if status[d] == "在售" else 0
        h = min(want, max(0, avail)) if cap else want
        i = Ip + K[d] - h - dJ
        G.append(Ip)
        He.append(h)
        I.append(i)
        Jp = Jd
        Ip = i
    return G, He, I


def first_oos_day(I, status):
    for d in range(len(I)):
        if status[d] == "在售" and I[d] <= 0:
            return d
    return None


def first_neg_day(I):
    for d in range(len(I)):
        if I[d] < 0:
            return d
    return None


def tune_open_capped(H, K, J, status, target_day, lo=0, hi=400):
    """二分/扫描找 open 使首个缺货日尽量接近 target_day。返回 (open,(G,H,I))。"""
    best = None
    best_diff = 10 ** 9
    for op in range(lo, hi + 1):
        G, He, I = simulate(op, H, K, J, status, cap=True)
        fo = first_oos_day(I, status)
        if fo is None:
            continue
        diff = abs(fo - target_day)
        if diff < best_diff:
            best_diff = diff
            best = (op, (G, He, I), fo)
            if diff == 0:
                break
    return best


def zero_range(K, a, b):
    """把 K[a:b] 清零（b=None 表示到末日）。"""
    K = list(K)
    for d in range(a, PERIOD_DAYS if b is None else min(b, PERIOD_DAYS)):
        K[d] = 0
    return K


def build_normal_pair(rng, ci, si, base_t):
    """正常对：常规需求+常规补货，期末可售全程>0。"""
    status = ["在售"] * PERIOD_DAYS
    for _try in range(60):
        open_stock = int(round(base_t * rng.uniform(13.0, 18.0))) + rng.randint(2, 8)
        H = gen_H_base(rng, base_t)
        K = gen_K_schedule(rng, base_t)
        J = [0] * PERIOD_DAYS
        G, He, I = simulate(open_stock, H, K, J, status, cap=True)
        if min(I) > 0:
            return dict(open=open_stock, H=H, He=He, I=I, K=K, J=J, G=G, status=status)
    raise AssertionError(f"normal pair {CH_CODES[ci]}x{SKU_CODES[si]} 无法保持正库存")


def build_real_pair(rng, ci, si, base_t, spec):
    """真实缺货：断货期无到货、需求落空（销量封顶为0），恢复日大批到货。"""
    tag = spec["tag"]
    status = ["在售"] * PERIOD_DAYS
    K = gen_K_schedule(rng, base_t, cover=(5.5, 7.5))
    H = gen_H_base(rng, base_t)
    if tag in ("R7", "R8"):
        H = gen_H_base(rng, base_t, const=8)   # 恰压线对：健康日销量恒=8 → 基线=8.0000
        base_t = 8.0
    if tag == "R2":
        # 期间首日即缺货：期初=0，前3天无到货，第4天到货恢复
        open_stock = 0
        K = zero_range(K, 0, 3)
        K[3] = int(round(base_t * 12)) + 10
        G, He, I = simulate(open_stock, H, K, [0] * 31, status, cap=True)
        return dict(open=open_stock, H=H, He=He, I=I, K=K, J=[0] * 31, G=G, status=status)
    if tag == "R6":
        # 下架判例：缺货后渠道下架9天，第25天（idx25）重新上架并到货
        # 显式编排：期初库存精确覆盖至 stockout-1 日末（无断档期前置到货，保证首缺货日精确）
        stockout, delist, relist = spec["stockout"], spec["delist"], spec["relist"]
        open_stock = sum(H[:stockout]) + max(2, H[stockout] // 2)
        K = [0] * PERIOD_DAYS
        K[relist] = int(round(base_t * 12)) + 30
        d = relist + 4
        while d < PERIOD_DAYS:
            K[d] = int(round(base_t * 8)) + 10
            d += 4
        for dd in range(delist, relist):
            status[dd] = "下架"
        status[relist] = "在售"
        G, He, I = simulate(open_stock, H, K, [0] * 31, status, cap=True)
        fo = first_oos_day(I, status)
        assert fo == stockout, f"R6 first_oos={fo} != {stockout}"
        return dict(open=open_stock, H=H, He=He, I=I, K=K, J=[0] * 31, G=G, status=status)
    if tag == "R7":
        # 恰=3000.00 判例：两段式短缺货（5个缺货日、最长连续≤2），基线=8.0000、单价75.00
        # 显式编排到货：idx3/6 保供 → idx8-9 缺 → idx10 到货健康 → idx11-12 缺 → idx13 到货 → idx14 缺 → idx15 大批到货
        K = [0] * PERIOD_DAYS
        K[3], K[6] = 20, 20
        K[10], K[13] = 10, 10
        K[15] = 40
        K[19], K[23], K[27] = 32, 32, 32
        tuned = tune_open_capped(H, K, [0] * 31, status, 8)
        assert tuned, "R7 tune failed"
        op, (G, He, I), fo = tuned
        assert fo == 8, f"R7 first_oos={fo}"
        return dict(open=op, H=H, He=He, I=I, K=K, J=[0] * 31, G=G, status=status)
    if tag == "R8":
        # 恰=8000.00 判例：idx11-15 连续缺货5天（streak=5），基线=8.0000、单价200.00
        K = [0] * PERIOD_DAYS
        K[3], K[7] = 24, 24
        K[16] = 40
        K[20], K[24], K[28] = 32, 32, 32
        tuned = tune_open_capped(H, K, [0] * 31, status, 11)
        assert tuned, "R8 tune failed"
        op, (G, He, I), fo = tuned
        assert fo == 11, f"R8 first_oos={fo}"
        return dict(open=op, H=H, He=He, I=I, K=K, J=[0] * 31, G=G, status=status)
    # 常规 REAL：stockout 附近开始断货，resume 日大批到货
    stockout = spec.get("stockout", 12)
    resume = spec.get("resume")
    oos_days = spec.get("oos_days", 4)
    if resume is None:
        resume = PERIOD_DAYS          # R3：期间末日仍缺货，不再到货
    else:
        resume = stockout + oos_days if spec.get("oos_days") else resume
    K = zero_range(K, stockout - 1, resume)
    if resume < PERIOD_DAYS:
        K[resume] = int(round(base_t * 13)) + 15
    # stockout 用实际缺货日校准：先按 stockout 调 open，再按实际首缺货日对齐 gap
    tuned = tune_open_capped(H, K, [0] * 31, status, stockout)
    assert tuned, f"REAL {tag} tune failed"
    op, (G, He, I), fo = tuned
    # 若实际首缺货日早于 gap 起点前 2 天以上，收紧 open 重调（保证断档连续）
    for _ in range(30):
        if fo >= stockout - 2:
            break
        K = zero_range(gen_K_schedule(rng, base_t, cover=(5.5, 7.5)), fo, resume)
        if resume < PERIOD_DAYS:
            K[resume] = int(round(base_t * 13)) + 15
        tuned = tune_open_capped(H, K, [0] * 31, status, stockout)
        assert tuned
        op, (G, He, I), fo = tuned
    return dict(open=op, H=H, He=He, I=I, K=K, J=[0] * 31, G=G, status=status)


def build_over_pair(rng, ci, si, base_t, spec):
    """系统超卖：非封顶推演，订单在可售不足时仍成交 → 负库存。
    前段滚动小库存补给保持正库存；负库存窗口 [ns,resume) 无到货且需求放大；
    resume 日大批到货恢复，后段继续滚动补给。多组参数重试直至窗口全负、前后段为正。"""
    status = ["在售"] * PERIOD_DAYS
    ns, L = spec["neg_start"], spec["neg_days"]
    resume = ns + L
    H = gen_H_base(rng, base_t)
    tiny = base_t < 2.5
    fl = 2 if tiny else 5                     # 滚动库存下限（长尾SKU库存更薄）
    hfloor = 4 if tiny else 0                 # 超卖日销量下限，保证薄库存也能击穿
    for d in range(ns, min(ns + L, PERIOD_DAYS)):
        H[d] = max(int(round(base_t * rng.uniform(1.1, 1.5))), hfloor)
    best = None
    for attempt in range(60):
        open_stock = (4 if tiny else 8) + attempt % 9
        toff = attempt // 9
        K = [0] * PERIOD_DAYS
        Ip = open_stock
        ok = True
        # 前段 d<ns：滚动补给，落点不低于次日需求+2，保证全程非负
        for d in range(ns):
            nxt = H[d + 1] if d + 1 < PERIOD_DAYS else H[d]
            tgt = max(fl + toff + (d % 3), nxt + 2)
            if d == ns - 1:
                tgt = max(0, H[ns] - 2 - toff)
                tgt = min(tgt, fl + 4)
            K[d] = max(0, tgt - Ip + H[d])
            Ip = Ip + K[d] - H[d]
            if Ip < 0:
                ok = False
                break
        if not ok:
            continue
        # 负库存窗口：K=0，H 放大 → Ip 单调下降转负（完整校验在重推演中）
        for d in range(ns, resume):
            Ip = Ip - H[d]
        # resume 日大批到货
        K[resume] = max(1, -Ip) + 30 + (attempt % 7)
        Ip = Ip + K[resume] - H[resume]
        if Ip <= 0:
            continue
        # 后段 d>resume：滚动补给保持正库存
        for d in range(resume + 1, PERIOD_DAYS):
            nxt = H[d + 1] if d + 1 < PERIOD_DAYS else H[d]
            tgt = max(fl + toff + (d % 3), nxt + 2)
            K[d] = max(0, tgt - Ip + H[d])
            Ip = Ip + K[d] - H[d]
            if Ip < 0:
                ok = False
                break
        if not ok:
            continue
        # 完整重推演（非封顶）
        G2, He2, I2 = [], [], []
        Ip2 = open_stock
        for d in range(PERIOD_DAYS):
            h = H[d] if status[d] == "在售" else 0
            i2 = Ip2 + K[d] - h
            G2.append(Ip2)
            He2.append(h)
            I2.append(i2)
            Ip2 = i2
        neg_idx = [d for d in range(PERIOD_DAYS) if I2[d] < 0]
        if not neg_idx:
            continue
        # 约束：窗口内至少1个负库存日；窗口后全正；前段不为负
        if not any(I2[d] < 0 for d in range(ns, resume)):
            continue
        if min(I2[d] for d in range(resume, PERIOD_DAYS)) <= 0:
            continue
        if any(I2[d] <= 0 for d in range(0, ns - 1)):
            continue
        if max(neg_idx) >= resume:
            continue
        best = (open_stock, K, H, G2, He2, I2)
        break
    assert best, f"OVER {spec['tag']} construct failed"
    open_stock, K, H, G, He, I = best
    return dict(open=open_stock, H=H, He=He, I=I, K=K, J=[0] * 31, G=G, status=status)


def build_sync_pair(rng, ci, si, base_t, spec):
    """库存同步延迟：渠道侧可售显示为0的 fail_days 天（ERP侧有货），恢复日库存回传。"""
    status = ["在售"] * PERIOD_DAYS
    f, L = spec["fail"], spec["fail_days"]
    r = f + L
    K = gen_K_schedule(rng, base_t)
    H = gen_H_base(rng, base_t)
    # 段A：fail 前正常推演（期初库存加大缓冲，确保延迟窗口前全程健康）
    KA = list(K[:f])
    openA = int(round(base_t * rng.uniform(16, 22))) + 15
    GA, HA, IA = simulate(openA, H[:f], KA, [0] * f, status[:f], cap=True)
    assert min(IA) > 0, f"SYNC {spec['tag']} fail 前出现自然缺货"
    pre_stock = IA[-1]
    assert pre_stock > 0
    # 段B：恢复日及以后，open=0（渠道侧期末可售为0结转），K[r]=库存回传量
    KB = list(K[r:])
    restore = pre_stock + int(round(base_t * 2)) + 8
    KB[0] = restore
    GB, HB, IB = simulate(0, H[r:], KB, [0] * (PERIOD_DAYS - r), status[r:], cap=True)
    G = GA + [IA[-1]] + [0] * (r - f - 1) + GB
    He = HA + [0] * L + HB
    I = IA + [0] * L + IB
    Kf = KA + [0] * L + KB
    # ERP 侧事件参数（供事件台账）：fail 当日 ERP 可售=pre_stock
    return dict(open=openA, H=H, He=He, I=I,
                K=Kf, J=[0] * 31, G=G, status=status,
                meta=dict(pre_stock=pre_stock, restore=restore, fail=f, fail_days=L))


def build_lock_pair(rng, ci, si, base_t, spec):
    """渠道库存被锁：锁定期渠道可售=0但总库存为正（I+J>0），解锁日恢复。"""
    status = ["在售"] * PERIOD_DAYS
    ls, L = spec["lock_start"], spec["lock_days"]
    u = ls + L
    K = gen_K_schedule(rng, base_t)
    H = gen_H_base(rng, base_t)
    # 先无锁推演取锁定日前一日期末可售 → 全量锁定量；期初加大缓冲避免锁定前自然缺货
    op0 = int(round(base_t * rng.uniform(16, 22))) + 15
    _, _, I0 = simulate(op0, H, K, [0] * 31, status, cap=True)
    assert all(I0[d] > 0 for d in range(ls)), f"LOCK {spec['tag']} 锁定前出现自然缺货"
    Q = I0[ls - 1]
    assert Q > 0
    J = [0] * PERIOD_DAYS
    for d in range(ls, min(u, PERIOD_DAYS)):
        J[d] = Q
    K2 = zero_range(K, ls, u)          # 锁定期不安排到货
    # 若解锁日正好是周期到货日，保留即可（解锁当日 K 允许>0）
    K2[u] = K[u] if u < PERIOD_DAYS else 0
    G, He, I = simulate(op0, H, K2, J, status, cap=True)
    return dict(open=op0, H=H, He=He, I=I, K=K2, J=J, G=G, status=status,
                meta=dict(lock_qty=Q, lock_start=ls, lock_days=L))


def build_spike_pair(rng, ci, si, base_t, spec):
    """需求异常放大：搜索流量+销量短时 2.8~4.2 倍放大，加速断货。
    缺口 [gs,ge) 清零到货（宽度=oos_days+1 容错），ge 日大批到货恢复；
    首缺货日须落在缺口内（突增期全程有货可售，保住突增证据）。"""
    status = ["在售"] * PERIOD_DAYS
    ss, sd = spec["spike_start"], spec["spike_days"]
    gs = ss + sd                        # 缺口起点=突增窗口结束次日
    oos_days = spec.get("oos_days", 2)
    ge = min(gs + oos_days + 1, PERIOD_DAYS)
    H = gen_H_base(rng, base_t)
    H = apply_spike(H, base_t, rng, ss, sd)
    K = gen_K_schedule(rng, base_t, cover=(5.5, 7.5))
    K = zero_range(K, gs, ge)
    if ge < PERIOD_DAYS:
        K[ge] = int(round(base_t * 13)) + 15
    tuned = tune_open_capped(H, K, [0] * 31, status, gs)
    assert tuned, f"SPIKE {spec['tag']} tune failed"
    op, (G, He, I), fo = tuned

    def in_gap(f):
        return f is not None and gs <= f and (f < ge or ge == PERIOD_DAYS)

    if not in_gap(fo):
        # 二阶段精调：期初库存±25 × 突增末日补货量 0~30
        cands = []
        for dop in range(-25, 26):
            for dt in range(0, 31):
                K2 = list(K)
                K2[gs - 1] += dt
                op2 = op + dop
                if op2 < 0:
                    continue
                G2, He2, I2 = simulate(op2, H, K2, [0] * 31, status, cap=True)
                fo2 = first_oos_day(I2, status)
                if in_gap(fo2):
                    cands.append((abs(dop) + dt, dop, dt, op2, K2, G2, He2, I2, fo2))
        if cands:
            cands.sort(key=lambda x: x[0])
            _, dop, dt, op, K, G, He, I, fo = cands[0]
        else:
            assert False, f"SPIKE {spec['tag']} 无法命中缺口 fo={fo} gs={gs} ge={ge}"
    return dict(open=op, H=H, He=He, I=I, K=K, J=[0] * 31, G=G, status=status,
                meta=dict(spike_start=ss, spike_days=sd))


def build_benign_lock(rng, ci, si, base_t):
    """良性锁定：锁定量小于在库量，可售不归零。"""
    status = ["在售"] * PERIOD_DAYS
    ls = rng.choice([6, 9, 12, 15, 18, 21])
    L = rng.choice([2, 3, 4])
    K = gen_K_schedule(rng, base_t)
    H = gen_H_base(rng, base_t)
    op = int(round(base_t * rng.uniform(16, 22))) + 15
    _, _, I0 = simulate(op, H, K, [0] * 31, status, cap=True)
    Q = max(1, int(I0[ls - 1] * rng.uniform(0.25, 0.5)))
    J = [0] * PERIOD_DAYS
    for d in range(ls, min(ls + L, PERIOD_DAYS)):
        J[d] = Q
    G, He, I = simulate(op, H, K, J, status, cap=True)
    return dict(open=op, H=H, He=He, I=I, K=K, J=J, G=G, status=status,
                meta=dict(lock_qty=Q, lock_start=ls, lock_days=L, benign=True))


def build_benign_shelf(rng, ci, si, base_t):
    """良性上下架：短期下架但库存充足（可售>0），不构成缺货。"""
    status = ["在售"] * PERIOD_DAYS
    ls = rng.choice([8, 12, 16, 20])
    L = rng.choice([1, 2])
    for d in range(ls, min(ls + L, PERIOD_DAYS)):
        status[d] = "下架"
    K = gen_K_schedule(rng, base_t)
    H = gen_H_base(rng, base_t)
    op = int(round(base_t * rng.uniform(16, 22))) + 15
    G, He, I = simulate(op, H, K, [0] * 31, status, cap=True)
    return dict(open=op, H=H, He=He, I=I, K=K, J=[0] * 31, G=G, status=status,
                meta=dict(shelf_start=ls, shelf_days=L, benign=True))


# ---- 生成全部 180 对 ----
PAIRS = []          # 每对 dict
for ci in range(len(CHANNELS)):
    for si in range(len(SKUS)):
        sku = SKUS[si]
        chf = CHANNELS[ci][3]
        lo, hi = LEVEL_BASE[sku[5]]
        rng = random.Random(7709037 + ci * 1000 + si * 37)
        jitter = rng.uniform(0.9, 1.1)
        base_t = (lo + rng.random() * (hi - lo)) * chf * jitter
        key = (ci, si)
        if key in ANOMALY_SPECS:
            ptype, spec = ANOMALY_SPECS[key]
            if ptype == "REAL":
                pair = build_real_pair(rng, ci, si, base_t, spec)
            elif ptype == "OVER":
                pair = build_over_pair(rng, ci, si, base_t, spec)
            elif ptype == "SYNC":
                pair = build_sync_pair(rng, ci, si, base_t, spec)
            elif ptype == "LOCK":
                pair = build_lock_pair(rng, ci, si, base_t, spec)
            elif ptype == "SPIKE":
                pair = build_spike_pair(rng, ci, si, base_t, spec)
            else:
                raise AssertionError(ptype)
            pair["atype"] = ptype
            pair["spec"] = spec
        elif key in BENIGN_LOCK_PAIRS:
            pair = build_benign_lock(rng, ci, si, base_t)
            pair["atype"] = "NORMAL"
        elif key in BENIGN_SHELF_PAIRS:
            pair = build_benign_shelf(rng, ci, si, base_t)
            pair["atype"] = "NORMAL"
        elif key == BENIGN_DEL_PAIR:
            pair = build_benign_lock(rng, ci, si, base_t)  # 复用锁定结构做良性占用
            pair["atype"] = "NORMAL"
        else:
            pair = build_normal_pair(rng, ci, si, base_t)
            pair["atype"] = "NORMAL"
        pair.update(ci=ci, si=si, ch=CH_CODES[ci], ch_name=CHANNELS[ci][1],
                    sku=SKU_CODES[si], sku_name=SKUS[si][1], cat=SKU_BY_CODE[SKU_CODES[si]][2],
                    cat_name=CAT_NAME[SKU_BY_CODE[SKU_CODES[si]][2]],
                    price=SKU_BY_CODE[SKU_CODES[si]][3], level=sku[5])
        PAIRS.append(pair)

assert len(PAIRS) == 180

# ============================================================
# 五、逐日指标回填：需求基线、搜索指数、取消数量、四类标志与连续缺货
# ============================================================
def gen_search_cancel(pair):
    ci, si = pair["ci"], pair["si"]
    rng = random.Random(8800100 + ci * 131 + si * 17)
    bs = rng.uniform(55.0, 150.0)
    spike_days = set()
    if pair["atype"] == "SPIKE":
        m = pair["meta"]
        spike_days = set(range(m["spike_start"], min(m["spike_start"] + m["spike_days"], PERIOD_DAYS)))
    search, cancel = [], []
    for d in range(PERIOD_DAYS):
        v = bs * dow_factor(d) * rng.uniform(0.80, 1.25)
        if d in spike_days:
            v *= rng.uniform(2.0, 3.2)
        search.append(int(round(max(5, v))))
        c = 0
        if rng.random() < 0.10:
            c = rng.randint(1, 2)
        if pair["atype"] == "OVER":
            # 超卖窗口及其后 2 天集中取消
            neg_days = [dd for dd in range(PERIOD_DAYS) if pair["I"][dd] < 0]
            if neg_days and (d in neg_days or any(d - nd in (1, 2) for nd in neg_days)):
                c = rng.randint(2, 6)
        cancel.append(c)
    return search, cancel


def finalize_pair(pair):
    """计算需求基线（在售且期末可售>0日的销量均值，4位小数）与逐日标志。"""
    healthy = [d for d in range(PERIOD_DAYS)
               if pair["status"][d] == "在售" and pair["I"][d] > 0]
    assert len(healthy) >= 3, f"{pair['ch']}x{pair['sku']} 健康日在售日不足: {len(healthy)}"
    base_raw = sum(pair["He"][d] for d in healthy) / len(healthy)
    pair["base"] = float(q4(D(base_raw)))
    pair["healthy_days"] = len(healthy)
    pair["search"], pair["cancel"] = gen_search_cancel(pair)
    # 逐日标志（Python 镜像，交付物中由公式重算）
    streak = 0
    for d in range(PERIOD_DAYS):
        oos = 1 if (pair["status"][d] == "在售" and pair["I"][d] <= 0) else 0
        if oos:
            streak += 1
        else:
            streak = 0
        pair.setdefault("flags", []).append(dict(
            oos=oos,
            neg=1 if pair["I"][d] < 0 else 0,
            zero=1 if pair["I"][d] == 0 else 0,
            soldwo=1 if (pair["He"][d] > 0 and pair["I"][d] <= 0) else 0,
            spike=1 if (pair["He"][d] > pair["base"] * 2.0 and pair["He"][d] >= SPIKE_MIN_QTY) else 0,
            streak=streak,
        ))
    fl = pair["flags"]
    pair["oos_days"] = sum(f["oos"] for f in fl)
    pair["neg_days"] = sum(f["neg"] for f in fl)
    pair["zero_days"] = sum(f["zero"] for f in fl)
    pair["soldwo_days"] = sum(f["soldwo"] for f in fl)
    pair["spike_days"] = sum(f["spike"] for f in fl)
    pair["max_streak"] = max((f["streak"] for f in fl), default=0)
    pair["instock_days"] = sum(1 for d in range(PERIOD_DAYS) if pair["status"][d] == "在售")
    pair["sales_sum"] = sum(pair["He"])
    pair["search_sum"] = sum(pair["search"])
    pair["cancel_sum"] = sum(pair["cancel"])
    pair["loss"] = q2(D(pair["base"]) * pair["oos_days"] * pair["price"]) if pair["oos_days"] > 0 else Decimal("0")
    pair["is_anomaly"] = pair["oos_days"] > 0 or pair["neg_days"] > 0
    # 缺货区间
    oos_idx = [d for d in range(PERIOD_DAYS) if fl[d]["oos"]]
    pair["oos_first"] = oos_idx[0] if oos_idx else None
    pair["oos_last"] = oos_idx[-1] if oos_idx else None
    return pair


for p in PAIRS:
    finalize_pair(p)

# ---- 事件台账：锁定/解锁/上下架/同步延迟/批量取消 ----
for p in PAIRS:
    ci, si = p["ci"], p["si"]
    meta = p.get("meta") or {}
    if p["atype"] == "SYNC":
        fday = meta["fail"]
        add_event("库存同步延迟", ci, si, DATES[fday], meta["pre_stock"],
                  "ERP-WMS库存同步中断，渠道侧可售未回传", "已恢复",
                  erp=meta["pre_stock"],
                  note=f"渠道显示可售0；ERP侧可售{meta['pre_stock']}件；"
                       f"{meta['fail_days']}天后库存回传恢复（回传量{meta['restore']}件）")
    if p["atype"] == "LOCK" or (p["atype"] == "NORMAL" and meta.get("benign") and "lock_qty" in meta):
        ls, L = meta["lock_start"], meta["lock_days"]
        reasons = ["平台库存例行冻结校验", "门店自提订单集中锁定", "渠道风控临时锁定",
                   "大客户采购单库存占用", "直播间常规场次库存占用"]
        reason = reasons[(ci * 7 + si) % len(reasons)]
        tag = "（全量锁定致可售归零）" if p["atype"] == "LOCK" else "（部分锁定，可售未归零）"
        add_event("渠道库存锁定", ci, si, DATES[ls], meta["lock_qty"], reason + tag,
                  "已解除" if ls + L <= PERIOD_DAYS else "生效中",
                  note=f"锁定{meta['lock_days']}天；期末锁定余额{meta['lock_qty']}件")
        if ls + L < PERIOD_DAYS:
            add_event("渠道库存解锁", ci, si, DATES[ls + L], meta["lock_qty"],
                      "锁定到期/审核通过自动解锁", "已完成",
                      note="解锁后可售库存恢复")
    if p["atype"] == "NORMAL" and meta.get("benign") and "shelf_start" in meta:
        ls, L = meta["shelf_start"], meta["shelf_days"]
        add_event("渠道上下架", ci, si, DATES[ls], 0, "渠道系统例行整改下架", "已恢复",
                  note=f"下架{L}天后重新上架；期间库存充足")
        if ls + L < PERIOD_DAYS:
            add_event("渠道上下架", ci, si, DATES[ls + L], 0, "整改完成重新上架", "已完成",
                      note="重新上架，库存正常")
    if p["atype"] == "REAL" and p.get("spec", {}).get("tag") == "R6":
        spec = p["spec"]
        add_event("渠道上下架", ci, si, DATES[spec["delist"]], 0,
                  "缺货超7天渠道自动下架", "已恢复",
                  note=f"连续缺货后于{DATES[spec['delist']].isoformat()}下架，"
                       f"{DATES[spec['relist']].isoformat()}到货后重新上架")
        add_event("渠道上下架", ci, si, DATES[spec["relist"]], 0,
                  "补货到货重新上架", "已完成", note="到货入库并恢复销售")
    if p["atype"] == "OVER":
        neg_idx = [d for d in range(PERIOD_DAYS) if p["I"][d] < 0]
        if neg_idx:
            nd = neg_idx[0]
            oversold = sum(max(0, p["He"][d] - max(0, p["G"][d] + p["K"][d])) for d in neg_idx)
            add_event("批量取消单", ci, si, DATES[nd], int(oversold) + 2,
                      "超卖订单集中取消/拒单", "已完成",
                      note=f"负库存{len(neg_idx)}天；取消{int(oversold) + 2}件超卖订单")
EVENTS.sort(key=lambda e: (e["date"], e["eid"]))
for i, e in enumerate(EVENTS, 1):
    e["eid"] = f"EVT-{i:04d}"

# ---- 归因判定（优先级：超卖>同步延迟>锁定>需求突增>真实缺货）----
def attribute(pair):
    if not pair["is_anomaly"]:
        return None
    if pair["neg_days"] > 0:
        return "系统超卖"
    fo, lo = pair["oos_first"], pair["oos_last"]
    # 同步延迟事件落在缺货窗口内
    for e in EVENTS:
        if e["etype"] == "库存同步延迟" and e["ch"] == pair["ch"] and e["sku"] == pair["sku"]:
            ed = (e["date"] - PERIOD_START).days
            if fo - 1 <= ed <= lo + 1:
                return "库存同步延迟"
    # 锁定证据：缺货日存在 J>0 且 I+J>0（有总库存但可售为零）
    for d in range(PERIOD_DAYS):
        if pair["flags"][d]["oos"] and pair["J"][d] > 0 and pair["I"][d] + pair["J"][d] > 0:
            return "渠道库存被锁"
    # 需求突增：缺货起始前3天至缺货期内存在突增日
    for d in range(max(0, fo - 3), lo + 1):
        if pair["flags"][d]["spike"]:
            return "需求异常放大"
    return "真实缺货"


def priority_of(pair):
    if pair["neg_days"] >= 1 or pair["max_streak"] >= PRIO_P0_CONSEC or pair["loss"] >= PRIO_P0_LOSS:
        return "P0"
    if pair["max_streak"] >= PRIO_P1_CONSEC or pair["loss"] >= PRIO_P1_LOSS:
        return "P1"
    return "P2"


for p in PAIRS:
    p["atype_cn"] = TYPE_CN.get(p["atype"], "") if p["is_anomaly"] else ""
    p["attr"] = attribute(p)
    p["prio"] = priority_of(p) if p["is_anomaly"] else "—"

ANOM_PAIRS = [p for p in PAIRS if p["is_anomaly"]]
NORMAL_PAIRS = [p for p in PAIRS if not p["is_anomaly"]]

# ---- 断言 ----
assert len(ANOM_PAIRS) == len(ANOMALY_SPECS) == 24, (len(ANOM_PAIRS), len(ANOMALY_SPECS))
for p in ANOM_PAIRS:
    key = (p["ci"], p["si"])
    assert p["attr"] == TYPE_CN[EXPECTED_TYPE[key]], \
        f"{p['ch']}x{p['sku']} 归因 {p['attr']} != {TYPE_CN[EXPECTED_TYPE[key]]}"
for p in NORMAL_PAIRS:
    assert p["oos_days"] == 0 and p["neg_days"] == 0 and p["spike_days"] == 0, \
        f"正常对 {p['ch']}x{p['sku']} 出现异常信号"
# 边界判例
_r7 = next(p for p in PAIRS if p.get("spec", {}).get("tag") == "R7")
_r8 = next(p for p in PAIRS if p.get("spec", {}).get("tag") == "R8")
_r6 = next(p for p in PAIRS if p.get("spec", {}).get("tag") == "R6")
_s3 = next(p for p in PAIRS if p.get("spec", {}).get("tag") == "S3")
assert _r7["loss"] == Decimal("3000.00") and _r7["max_streak"] <= 2 and _r7["prio"] == "P1", \
    (_r7["loss"], _r7["max_streak"], _r7["prio"])
assert _r8["loss"] == Decimal("8000.00") and _r8["max_streak"] == 5 and _r8["prio"] == "P0", \
    (_r8["loss"], _r8["max_streak"], _r8["prio"])
assert _r6["max_streak"] == 7 and _r6["prio"] == "P0", (_r6["max_streak"], _r6["prio"])
assert _s3["max_streak"] == 3 and _s3["loss"] < Decimal("3000.00") and _s3["prio"] == "P1", \
    (_s3["max_streak"], _s3["loss"], _s3["prio"])
_r2 = next(p for p in PAIRS if p.get("spec", {}).get("tag") == "R2")
_r3 = next(p for p in PAIRS if p.get("spec", {}).get("tag") == "R3")
assert DATES[_r2["oos_first"]] == PERIOD_START
assert DATES[_r3["oos_last"]] == PERIOD_END
# OVER 对必须有负库存
for p in ANOM_PAIRS:
    if p["atype"] == "OVER":
        assert p["neg_days"] >= 1, p["sku"]
# 聚合总计（闭合用）
TOTAL = dict(
    records=len(PAIRS) * PERIOD_DAYS,
    pairs=len(PAIRS),
    instock=sum(p["instock_days"] for p in PAIRS),
    sales=sum(p["sales_sum"] for p in PAIRS),
    search=sum(p["search_sum"] for p in PAIRS),
    cancel=sum(p["cancel_sum"] for p in PAIRS),
    oos=sum(p["oos_days"] for p in PAIRS),
    neg=sum(p["neg_days"] for p in PAIRS),
    zero=sum(p["zero_days"] for p in PAIRS),
    soldwo=sum(p["soldwo_days"] for p in PAIRS),
    spike=sum(p["spike_days"] for p in PAIRS),
    loss=sum(p["loss"] for p in PAIRS),
    anomalies=len(ANOM_PAIRS),
)
assert TOTAL["records"] == 5580
print("pairs:", len(PAIRS), "| anomalies:", len(ANOM_PAIRS),
      "| normals:", len(NORMAL_PAIRS), "| events:", len(EVENTS))
print("totals:", TOTAL)
print("attr counts:", {t: sum(1 for p in ANOM_PAIRS if p["attr"] == t) for t in TYPE_CN.values()})
print("prio counts:", {t: sum(1 for p in ANOM_PAIRS if p["prio"] == t) for t in ("P0", "P1", "P2")})

# ============================================================
# 六、附件01 缺货监测任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "监测范围与覆盖"
scope_rows = []
for c in CHANNELS:
    scope_rows.append([c[0], c[1], c[2], len(SKUS), "全量在售", "纳入本期监测"])
write_table(ws, 1, ["渠道编码", "渠道名称", "渠道类型", "在售SKU数", "监测覆盖", "监测状态"], scope_rows,
            fmts={4: INT_FMT}, widths=[10, 14, 12, 10, 10, 12],
            title=f"{ENTITY} · 附件01 缺货监测渠道覆盖（{len(CHANNELS)}渠道 × {len(SKUS)}SKU）",
            notes=["口径：监测网格为5渠道×36SKU=180个SKU×渠道监测对，按日粒度连续监测31天（2026-10-01至2026-10-31，含首尾）。"])
ws2 = wb.create_sheet("品类SKU分布")
cat_rows = []
for cat, cname in CATS:
    cnt = sum(1 for s in SKUS if s[2] == cat)
    cat_rows.append([cat, cname, cnt])
write_table(ws2, 1, ["品类编码", "品类", "SKU数"], cat_rows,
            fmts={3: INT_FMT}, widths=[10, 14, 10],
            title=f"{ENTITY} · 附件01 监测SKU品类分布（{len(CATS)}品类 × 6SKU）")
ws3 = wb.create_sheet("监测任务")
task_rows = [
    ["监测期间", f"{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}（共{PERIOD_DAYS}天，常规销售期）", "监测对象", f"{len(CHANNELS)}渠道 × {len(SKUS)}SKU = {len(PAIRS)}个监测对"],
    ["监测粒度", "SKU×渠道×日（每日一期末快照）", "监测记录数", f"{TOTAL['records']}条日粒度记录"],
    ["数据来源", "附件03日粒度监测台账（库存快照/销量/锁定/到货/上下架/搜索/取消）", "判定口径", "附件02缺货判定、归因与优先级规范"],
    ["异常事件", "附件04渠道异常事件与库存流水台账（同步延迟/锁定/上下架/批量取消）", "商品主数据", "附件05 SKU主数据与渠道覆盖"],
    ["监测基准日", BASE_DATE.isoformat(), "出具日", REPORT_DATE.isoformat()],
    ["复核节点", f"系统初筛{date(2026,11,1).isoformat()}→渠道复核{date(2026,11,2).isoformat()}→商品中心终审{REPORT_DATE.isoformat()}", "责任部门", "商品中心可售率管理组牵头，渠道运营与仓储协同"],
    ["专项区隔", "本期为常规日销监控：不含大促活动库存预留、直播间秒杀锁库存与峰值销量预测，相关专项另行监测", "输出要求", "常规缺货异常清单+归因+优先级+处置建议"],
]
write_table(ws3, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DATE_FMT}, widths=[14, 78, 14, 46],
            title=f"{ENTITY} · 附件01 常规销售期缺货异常监测任务总账",
            notes=["口径：本附件只提供监测范围与任务安排；判定阈值与归因规则见附件02，日粒度数据见附件03，异常事件见附件04，商品主数据见附件05。"])
wb.save(os.path.join(ATT, "附件01_缺货监测任务总账.xlsx"))
print("att01 done")

# ============================================================
# 七、附件02 缺货判定、归因与优先级规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "缺货信号判定"
sig_rows = [
    ["缺货日", "上架状态=在售 且 期末可售库存≤0", "逐日扫描，计缺货天数"],
    ["库存归零日", "期末可售库存=0", "归零与负库存分开计数"],
    ["负库存日", "期末可售库存<0", "负库存=订单在无可售库存下仍成交的硬证据"],
    ["有销量无可售库存日", "当日销量>0 且 期末可售库存≤0", "卖出货但期末无可售，超卖/断货佐证"],
    ["连续缺货时长", "连续缺货日的最大天数；下架日中断计数", "按SKU×渠道取最大连续段"],
    ["缺货销售损失", "需求基线(件/日)×缺货天数×SKU单价，ROUND_HALF_UP保留2位", "保守口径：按常规需求基线估计未满足需求"],
    ["异常需求突增日", "当日销量>需求基线×2.0 且 当日销量≥3件", "搜索指数列为佐证，不单独构成缺货异常"],
    ["需求基线", "该SKU×渠道监测期内「在售且期末可售>0日」的当日销量算术平均，保留4位小数", "随日粒度台账逐行下发，供突增判定与损失测算共用"],
]
write_table(ws, 1, ["信号", "判定口径", "用途"], sig_rows, widths=[20, 80, 40],
            title=f"{ENTITY} · 附件02 缺货信号判定口径（六项扫描信号）",
            notes=["口径：期末可售库存=期末总库存-锁定库存；下架日不计入缺货天数但计入监测天数；负库存日在可售口径下仍按期末值判定。"])
ws2 = wb.create_sheet("异常归因规则")
attr_rows = [
    ["系统超卖", "缺货窗口内出现负库存日（期末可售<0）", "1", "订单在可售归零后仍成交，负库存为直接证据"],
    ["库存同步延迟", "缺货起始日前1天至缺货结束日后1天内存在库存同步延迟事件，且事件载明ERP侧可售>0", "2", "渠道快照失真：ERP有货但渠道显示0"],
    ["渠道库存被锁", "缺货日存在锁定库存>0且 期末可售+锁定库存>0（有总库存但可售为零）", "3", "锁定/冻结/自提占用导致可售被压至0"],
    ["需求异常放大", "缺货起始日前3天至缺货期内存在需求突增日", "4", "需求短时放大加速断货，属真实需求侧异常"],
    ["真实缺货", "以上四项均不命中", "5", "真实销量超过可供库存且无系统性原因"],
]
write_table(ws2, 1, ["归因类型", "判定条件", "判定优先级", "说明"], attr_rows,
            widths=[16, 78, 10, 44],
            title=f"{ENTITY} · 附件02 五类缺货异常归因规则（按优先级取首个命中项）",
            notes=["口径：每个异常对只给一个主归因；判定顺序=系统超卖→库存同步延迟→渠道库存被锁→需求异常放大→真实缺货；证据明细见附件04事件台账与交付物「异常归因判定」。"])
ws3 = wb.create_sheet("优先级规则")
prio_rows = [
    ["P0 立即处理", "负库存日≥1天，或 最长连续缺货≥7天，或 缺货销售损失≥8,000.00元", "任一命中即P0；恰等于阈值按命中处理"],
    ["P1 优先处理", "最长连续缺货≥3天，或 缺货销售损失≥3,000.00元", "未达P0且任一命中即P1；恰等于阈值按命中处理"],
    ["P2 常规跟进", "列入异常清单但未达P1阈值", "纳入周度监测跟踪"],
]
write_table(ws3, 1, ["优先级", "判定条件", "处置要求"], prio_rows, widths=[16, 78, 30],
            title=f"{ENTITY} · 附件02 缺货异常优先级规则",
            notes=["口径：优先级按P0→P1→P2顺序判定，先命中先定级；非异常对不进入优先级判定。"])
ws4 = wb.create_sheet("损失测算口径")
loss_rows = [
    ["需求基线", "在售且期末可售>0日在售日销量均值（4位小数）", "保守估计口径，不使用突增期销量"],
    ["缺货天数", "上架状态=在售且期末可售≤0的天数", "下架日、监测期外不计"],
    ["缺货销售损失", "需求基线×缺货天数×SKU单价", "ROUND_HALF_UP保留2位（元）"],
    ["单价口径", "附件05 SKU主数据当期零售价", "含税标价口径"],
    ["损失合计", "全部异常对损失之和", "用于资源排序与损失影响评估"],
]
write_table(ws4, 1, ["指标", "口径", "说明"], loss_rows, widths=[16, 60, 50],
            title=f"{ENTITY} · 附件02 缺货销售损失测算口径")
wb.save(os.path.join(ATT, "附件02_缺货判定归因与优先级规范.xlsx"))
print("att02 done")

# ============================================================
# 八、附件03 SKU×渠道日粒度监测台账（5580 行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "日粒度监测台账"
det_head = ["渠道编码", "渠道", "SKU编码", "SKU名称", "品类", "日期", "期初可售库存",
            "当日销量", "期末可售库存", "锁定库存", "在途到货", "上架状态",
            "搜索指数", "取消数量", "需求基线(件/日)"]
rows = []
for p in PAIRS:
    for d in range(PERIOD_DAYS):
        rows.append([p["ch"], p["ch_name"], p["sku"], p["sku_name"], p["cat_name"],
                     DATES[d], p["G"][d], p["He"][d], p["I"][d], p["J"][d], p["K"][d],
                     p["status"][d], p["search"][d], p["cancel"][d], p["base"]])
write_table(ws, 1, det_head, rows,
            fmts={6: DATE_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT,
                  11: INT_FMT, 13: INT_FMT, 14: INT_FMT, 15: NUM4_FMT},
            widths=[10, 12, 11, 34, 10, 12, 11, 9, 12, 9, 10, 9, 9, 9, 13],
            title=f"{ENTITY} · 附件03 SKU×渠道日粒度监测台账（{len(rows)}条，{PERIOD_DAYS}天）",
            notes=["口径：期初可售=前日期末可售（首日期初为期初快照）；期末可售=期初+在途到货-当日销量-锁定净增加；"
                   "锁定库存为期末锁定余额；在途到货含采购到货与库存回传；需求基线为该对监测期健康日销量均值（4位小数）。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["期初可售库存", "当日开始时渠道侧可售库存（件），首日=期初库存快照"],
    ["当日销量", "当日实际成交件数；可售不足时按可售封顶（超卖对除外，见归因）"],
    ["期末可售库存", "当日结束时渠道侧可售库存（件）=期初+到货-销量-锁定净增加"],
    ["锁定库存", "期末处于锁定状态的库存余额（件），含平台冻结/自提占用/活动预留"],
    ["在途到货", "当日入库可售数量（件），含采购到货与库存同步回传"],
    ["上架状态", "在售/下架；下架日不产生销量且不计缺货天数"],
    ["搜索指数", "当日该SKU×渠道搜索流量指数（基准≈100）"],
    ["取消数量", "当日取消/拒单件数"],
    ["需求基线", "该SKU×渠道「在售且期末可售>0日」销量均值，供突增判定与损失测算"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 100],
            title=f"{ENTITY} · 附件03 日粒度监测台账字段口径")
wb.save(os.path.join(ATT, "附件03_SKU渠道日粒度监测台账.xlsx"))
print("att03 done")
# ============================================================
# 九、附件04 渠道异常事件与库存流水台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "异常事件台账"
ev_rows = []
for e in EVENTS:
    ev_rows.append([e["eid"], e["etype"], e["ch"], e["ch_name"], e["sku"], e["sku_name"],
                    e["date"], e["qty"], e["erp"] if e["erp"] is not None else "—",
                    e["reason"], e["status"], e["note"]])
write_table(ws, 1, ["事件编号", "事件类型", "渠道编码", "渠道", "SKU编码", "SKU名称",
                    "发生日期", "影响数量件", "ERP侧可售库存", "事由", "状态", "备注"],
            ev_rows,
            fmts={7: DATE_FMT, 8: INT_FMT},
            widths=[10, 14, 10, 12, 11, 30, 12, 11, 13, 40, 10, 52],
            title=f"{ENTITY} · 附件04 渠道异常事件与库存流水台账（{len(ev_rows)}条）",
            notes=["口径：本表记录影响可售判定的异常事件与库存流水；日粒度库存快照见附件03，二者按渠道+SKU+日期关联。"
                   "库存同步延迟事件的ERP侧可售库存为ERP/WMS口径，渠道侧显示以附件03期末可售为准。"])
ws2 = wb.create_sheet("事件类型口径")
et_rows = [
    ["库存同步延迟", "ERP/WMS库存未及时同步至渠道，渠道侧可售显示失真（含显示为0）", "归因「库存同步延迟」的直接证据"],
    ["渠道库存锁定", "平台冻结/自提占用/风控锁定等导致可售被压减", "锁定余额见附件03锁定库存列"],
    ["渠道库存解锁", "锁定解除，可售恢复", "解锁日可售回升"],
    ["渠道上下架", "渠道侧下架/重新上架；下架日不计缺货天数", "下架≠缺货，但长期下架提示缺货风险"],
    ["批量取消单", "超卖/缺货引发的集中取消或拒单", "系统超卖归因的佐证"],
    ["在途到货", "采购到货或库存回传入库（在附件03在途到货列逐日体现）", "缺货恢复的直接证据"],
]
write_table(ws2, 1, ["事件类型", "定义", "判定用途"], et_rows, widths=[14, 80, 40],
            title=f"{ENTITY} · 附件04 事件类型口径")
wb.save(os.path.join(ATT, "附件04_渠道异常事件与库存流水台账.xlsx"))
print("att04 done")

# ============================================================
# 十、附件05 SKU商品主数据与渠道覆盖
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU商品主数据"
sku_rows = []
for s in SKUS:
    sku_rows.append([s[0], s[1], s[2], CAT_NAME[s[2]], s[3], s[4], s[5], s[6]])
write_table(ws, 1, ["SKU编码", "SKU名称", "品类编码", "品类", "SKU单价元", "参考成本元", "SKU等级", "备注"],
            sku_rows,
            fmts={5: NUM2_FMT, 6: NUM2_FMT},
            widths=[10, 40, 10, 10, 11, 11, 9, 18],
            title=f"{ENTITY} · 附件05 SKU商品主数据（{len(SKUS)}个）",
            notes=["口径：SKU等级按近90天动销划分（A高动销/B中动销/C长尾）；单价为当期含税零售价，用于缺货销售损失测算。"])
ws2 = wb.create_sheet("渠道主数据")
ch_rows = []
for c in CHANNELS:
    ch_rows.append([c[0], c[1], c[2], c[3], len(SKUS), "全量SKU在售"])
write_table(ws2, 1, ["渠道编码", "渠道名称", "渠道类型", "渠道需求系数", "在售SKU数", "备注"],
            ch_rows, fmts={4: "0.00", 5: INT_FMT}, widths=[10, 14, 12, 12, 10, 14],
            title=f"{ENTITY} · 附件05 渠道主数据（{len(CHANNELS)}个）",
            notes=["口径：渠道需求系数为该渠道相对天猫的需求水平参考（天猫=1.00），实际需求基线以附件03逐日监测数据计算为准。"])
ws3 = wb.create_sheet("口径说明")
cal_rows = [
    ["监测网格", "5渠道×36SKU=180个SKU×渠道监测对，全部SKU在全部渠道在售", "覆盖完整性"],
    ["监测期间", "2026-10-01至2026-10-31共31天（常规销售期，非大促）", "期间边界"],
    ["需求基线", "SKU×渠道「在售且期末可售>0日」销量均值（4位小数），附件03逐行下发", "突增判定与损失测算分母"],
    ["SKU等级", "A高动销/B中动销/C长尾，按近90天动销划分", "结构分析维度"],
    ["专项区隔", "本期为常规日销监控，不含大促活动库存预留、直播间锁库存与峰值预测", "与专项监测区隔"],
]
write_table(ws3, 1, ["主题", "口径", "用途"], cal_rows, widths=[14, 90, 30],
            title=f"{ENTITY} · 附件05 主数据与监测口径说明")
wb.save(os.path.join(ATT, "附件05_SKU商品主数据与渠道覆盖.xlsx"))
print("att05 done")

# ============================================================
# 十一、交付物：常规销售期缺货异常监测底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "缺货监测结论总览"
ws_ps = wb.create_sheet("SKU渠道监测汇总")
ws_cl = wb.create_sheet("缺货异常清单")
ws_at = wb.create_sheet("异常归因判定")
ws_dd = wb.create_sheet("日粒度监测明细")
ws_ch = wb.create_sheet("渠道维度汇总")
ws_sk = wb.create_sheet("SKU维度汇总")
ws_cls = wb.create_sheet("归集闭合校验")
ws_rep = wb.create_sheet("监测报告与建议")

DD = "'日粒度监测明细'"
PS = "'SKU渠道监测汇总'"
CL = "'缺货异常清单'"
AT = "'异常归因判定'"
CH = "'渠道维度汇总'"
SK = "'SKU维度汇总'"
CLS = "'归集闭合校验'"
SUM = "'缺货监测结论总览'"
# 数据区行号
DD_FIRST, DD_LAST = 4, 4 + TOTAL["records"] - 1          # 4..5583
PS_FIRST, PS_LAST = 4, 4 + len(PAIRS) - 1                # 4..183
CH_FIRST, CH_LAST = 4, 4 + len(CHANNELS) - 1             # 4..8
SK_FIRST, SK_LAST = 4, 4 + len(SKUS) - 1                 # 4..39
ANOM_SORT = sorted(ANOM_PAIRS,
                   key=lambda p: ({"P0": 0, "P1": 1, "P2": 2}[p["prio"]],
                                  -p["loss"], -p["max_streak"], p["ch"], p["sku"]))
CL_FIRST, CL_LAST = 4, 4 + len(ANOM_SORT) - 1            # 4..27
AT_FIRST, AT_LAST = CL_FIRST, CL_LAST
CLS_FIRST, CLS_LAST = 4, 4 + 11                          # 12 metrics rows 4..15

# ---- Sheet5 日粒度监测明细（5580 行，含 5 个公式标志列）----
dd_head = ["渠道编码", "渠道", "SKU编码", "SKU名称", "品类", "日期", "期初可售库存",
           "当日销量", "期末可售库存", "锁定库存", "在途到货", "上架状态",
           "搜索指数", "取消数量", "需求基线(件/日)", "缺货标志", "负库存标志",
           "有销量无可售标志", "需求突增标志", "连续缺货天数"]
for ccol, h in enumerate(dd_head, 1):
    put(ws_dd, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_dd.cell(row=1, column=1,
           value=f"{ENTITY} · 日粒度监测明细（{TOTAL['records']}条，{PERIOD_DAYS}天）").font = TITLE_FONT
ws_dd.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(dd_head))
ri = DD_FIRST
for p in PAIRS:
    for d in range(PERIOD_DAYS):
        vals = [
            p["ch"], p["ch_name"], p["sku"], p["sku_name"], p["cat_name"], DATES[d],
            p["G"][d], p["He"][d], p["I"][d], p["J"][d], p["K"][d], p["status"][d],
            p["search"][d], p["cancel"][d], p["base"],
            (f'=IF(AND(L{ri}="在售",I{ri}<=0),1,0)', p["flags"][d]["oos"]),
            (f"=IF(I{ri}<0,1,0)", p["flags"][d]["neg"]),
            (f"=IF(AND(H{ri}>0,I{ri}<=0),1,0)", p["flags"][d]["soldwo"]),
            (f"=IF(AND(H{ri}>O{ri}*2,H{ri}>={SPIKE_MIN_QTY}),1,0)", p["flags"][d]["spike"]),
            (f'=IF(P{ri}=1,IF(AND(P{ri-1}=1,A{ri-1}=A{ri},C{ri-1}=C{ri}),T{ri-1}+1,1),0)',
             p["flags"][d]["streak"]),
        ]
        fmts = {6: DATE_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT,
                13: INT_FMT, 14: INT_FMT, 15: NUM4_FMT, 16: INT_FMT, 17: INT_FMT,
                18: INT_FMT, 19: INT_FMT, 20: INT_FMT}
        for col, val in enumerate(vals, 1):
            put(ws_dd, ri, col, val, fmt=fmts.get(col))
        ri += 1
assert ri - 1 == DD_LAST
autowidth(ws_dd, [10, 11, 10, 32, 9, 11, 10, 8, 11, 8, 9, 8, 8, 8, 12, 8, 9, 12, 10, 11])
print("daily detail sheet done")

# ---- Sheet2 SKU渠道监测汇总（180 行，15 个跨表公式列）----
ps_head = ["渠道编码", "渠道", "SKU编码", "SKU名称", "品类", "SKU等级", "SKU单价元",
           "需求基线件每日", "监测天数", "在售天数", "缺货天数", "负库存天数",
           "归零天数", "有销量无可售天数", "需求突增天数", "最长连续缺货天数",
           "期间销量合计", "期间搜索量合计", "取消数量合计", "缺货损失金额元",
           "异常判定", "优先级"]
for ccol, h in enumerate(ps_head, 1):
    put(ws_ps, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_ps.cell(row=1, column=1,
           value=f"{ENTITY} · SKU渠道监测汇总（{len(PAIRS)}个监测对，逐指标公式化）").font = TITLE_FONT
ws_ps.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ps_head))
PS_DD_A = f"{DD}!$A${DD_FIRST}:$A${DD_LAST}"
PS_DD_C = f"{DD}!$C${DD_FIRST}:$C${DD_LAST}"
for i, p in enumerate(PAIRS):
    r = PS_FIRST + i
    b0 = DD_FIRST + i * PERIOD_DAYS
    b1 = b0 + PERIOD_DAYS - 1
    vals = [
        p["ch"], p["ch_name"], p["sku"], p["sku_name"], p["cat_name"], p["level"], p["price"],
        p["base"],
        (f"=COUNTIFS({PS_DD_A},$A{r},{PS_DD_C},$C{r})", PERIOD_DAYS),
        (f'=COUNTIFS({PS_DD_A},$A{r},{PS_DD_C},$C{r},{DD}!$L${DD_FIRST}:$L${DD_LAST},"在售")',
         p["instock_days"]),
        (f"=COUNTIFS({PS_DD_A},$A{r},{PS_DD_C},$C{r},{DD}!$P${DD_FIRST}:$P${DD_LAST},1)",
         p["oos_days"]),
        (f"=COUNTIFS({PS_DD_A},$A{r},{PS_DD_C},$C{r},{DD}!$Q${DD_FIRST}:$Q${DD_LAST},1)",
         p["neg_days"]),
        (f"=COUNTIFS({DD}!$I${DD_FIRST}:$I${DD_LAST},0,{PS_DD_A},$A{r},{PS_DD_C},$C{r})",
         p["zero_days"]),
        (f"=COUNTIFS({PS_DD_A},$A{r},{PS_DD_C},$C{r},{DD}!$R${DD_FIRST}:$R${DD_LAST},1)",
         p["soldwo_days"]),
        (f"=COUNTIFS({PS_DD_A},$A{r},{PS_DD_C},$C{r},{DD}!$S${DD_FIRST}:$S${DD_LAST},1)",
         p["spike_days"]),
        (f"=MAX({DD}!$T${b0}:$T${b1})", p["max_streak"]),
        (f"=SUMIFS({DD}!$H${DD_FIRST}:$H${DD_LAST},{PS_DD_A},$A{r},{PS_DD_C},$C{r})",
         p["sales_sum"]),
        (f"=SUMIFS({DD}!$M${DD_FIRST}:$M${DD_LAST},{PS_DD_A},$A{r},{PS_DD_C},$C{r})",
         p["search_sum"]),
        (f"=SUMIFS({DD}!$N${DD_FIRST}:$N${DD_LAST},{PS_DD_A},$A{r},{PS_DD_C},$C{r})",
         p["cancel_sum"]),
        (f"=IF(K{r}>0,ROUND(H{r}*K{r}*G{r},2),0)", float(p["loss"])),
        (f'=IF(K{r}>0,"异常","正常")', "异常" if p["is_anomaly"] else "正常"),
        (f'=IF(U{r}<>"异常","—",IF(OR(L{r}>=1,P{r}>=7,T{r}>=8000),"P0",'
         f'IF(OR(P{r}>=3,T{r}>=3000),"P1","P2")))', p["prio"] if p["is_anomaly"] else "—"),
    ]
    fmts = {7: NUM2_FMT, 8: NUM4_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT,
            13: INT_FMT, 14: INT_FMT, 15: INT_FMT, 16: INT_FMT, 17: INT_FMT, 18: INT_FMT,
            19: INT_FMT, 20: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_ps, r, col, val, fmt=fmts.get(col))
# 合计行
tr = PS_LAST + 1
put(ws_ps, tr, 1, "合计", bold=True, fill=PatternFill("solid", fgColor="D9E2F3"))
put(ws_ps, tr, 2, f"{len(PAIRS)}个监测对", bold=True, fill=PatternFill("solid", fgColor="D9E2F3"))
for col in range(3, 21):
    letter = get_column_letter(col)
    if col in (17, 18, 19, 20):
        cached = {17: TOTAL["sales"], 18: TOTAL["search"], 19: TOTAL["cancel"],
                  20: fnum(TOTAL["loss"])}[col]
        put(ws_ps, tr, col, (f"=SUM({PS}!${letter}${PS_FIRST}:${letter}${PS_LAST})", cached),
            fmt=NUM2_FMT if col == 20 else INT_FMT,
            bold=True, fill=PatternFill("solid", fgColor="D9E2F3"))
    else:
        put(ws_ps, tr, col, "—", bold=True, fill=PatternFill("solid", fgColor="D9E2F3"))
autowidth(ws_ps, [10, 11, 10, 32, 9, 8, 10, 12, 9, 9, 9, 10, 9, 14, 12, 13, 11, 13, 11, 13, 9, 9])
print("pair summary sheet done")

# ---- Sheet3 缺货异常清单（24 行，静态事实+判定）----
cl_head = ["序号", "渠道编码", "渠道", "SKU编码", "SKU名称", "品类", "缺货起始日",
           "缺货结束日", "缺货天数", "最长连续缺货天数", "负库存天数",
           "缺货销售损失元", "主归因类型", "优先级", "处置建议", "证据说明"]
for ccol, h in enumerate(cl_head, 1):
    put(ws_cl, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cl.cell(row=1, column=1,
           value=f"{ENTITY} · 缺货异常清单（{len(ANOM_SORT)}条，按优先级与损失排序）").font = TITLE_FONT
ws_cl.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cl_head))

SUGGEST = {
    "系统超卖": "立即冻结该SKU×渠道超卖库存口径，核对订单与库存扣减链路，24小时内完成超卖订单取消/补发闭环并回溯库存同步",
    "库存同步延迟": "触发库存重推送与通道库存校准，核对ERP与渠道库存差异，恢复可售后复测并回溯同步中断时段",
    "渠道库存被锁": "核实锁定事由与预计解锁时点，评估提前解锁或追加可售库存，压缩锁定期可售损失",
    "需求异常放大": "核查流量来源（活动/种草/搜索飙升），评估限购、加急补货或分仓调拨，跟踪需求回落",
    "真实缺货": "确认在途到货节点，评估加急到货、邻仓调拨或紧急补货，复核安全库存补货点",
}


def evidence_text(p):
    parts = []
    if p["atype"] == "OVER":
        neg_idx = [d for d in range(PERIOD_DAYS) if p["I"][d] < 0]
        parts.append(f"负库存{p['neg_days']}天（{DATES[neg_idx[0]].isoformat()}~{DATES[neg_idx[-1]].isoformat()}）")
    if p["atype"] == "SYNC":
        m = p["meta"]
        parts.append(f"同步延迟{m['fail_days']}天（ERP可售{m['pre_stock']}件，渠道显示0）")
    if p["atype"] == "LOCK":
        m = p["meta"]
        parts.append(f"锁定{m['lock_qty']}件覆盖缺货{m['lock_days']}天（I+J>0）")
    if p["atype"] == "SPIKE":
        m = p["meta"]
        spk = [d for d in range(m["spike_start"], min(m["spike_start"] + m["spike_days"], PERIOD_DAYS))]
        peak = max(p["He"][d] for d in spk) if spk else 0
        parts.append(f"需求突增{m['spike_days']}天（峰值销量{peak}件）")
    parts.append(f"缺货{p['oos_days']}天/最长连续{p['max_streak']}天")
    if p["cancel_sum"]:
        parts.append(f"取消{p['cancel_sum']}件")
    return "；".join(parts)


for i, p in enumerate(ANOM_SORT):
    r = CL_FIRST + i
    vals = [i + 1, p["ch"], p["ch_name"], p["sku"], p["sku_name"], p["cat_name"],
            DATES[p["oos_first"]], DATES[p["oos_last"]], p["oos_days"], p["max_streak"],
            p["neg_days"], float(p["loss"]), p["attr"], p["prio"],
            SUGGEST[p["attr"]], evidence_text(p)]
    fmts = {7: DATE_FMT, 8: DATE_FMT, 9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_cl, r, col, val, fmt=fmts.get(col))
autowidth(ws_cl, [6, 10, 11, 10, 30, 9, 12, 12, 8, 13, 9, 13, 13, 8, 60, 60])
print("anomaly list sheet done")

# ---- Sheet4 异常归因判定（24 行证据矩阵）----
at_head = ["序号", "渠道编码", "渠道", "SKU编码", "SKU名称", "主归因类型",
           "负库存天数", "锁定覆盖缺货天数", "突增窗口命中", "同步延迟事件数", "判定依据"]
for ccol, h in enumerate(at_head, 1):
    put(ws_at, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_at.cell(row=1, column=1,
           value=f"{ENTITY} · 异常归因判定（{len(ANOM_SORT)}条，按附件02优先级取首个命中）").font = TITLE_FONT
ws_at.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(at_head))

RULE_TEXT = {
    "系统超卖": "缺货窗口内出现负库存日（期末可售<0），订单在无可售下仍成交",
    "库存同步延迟": "缺货起始日前1天至结束日后1天内存在库存同步延迟事件且ERP侧可售>0",
    "渠道库存被锁": "缺货日存在锁定库存>0且期末可售+锁定库存>0（有总库存但可售为零）",
    "需求异常放大": "缺货起始日前3天至缺货期内存在需求突增日（销量>基线×2且≥3件）",
    "真实缺货": "系统超卖/同步延迟/锁定/需求突增四项均不命中",
}
for i, p in enumerate(ANOM_SORT):
    r = AT_FIRST + i
    lock_cov = sum(1 for d in range(PERIOD_DAYS)
                   if p["flags"][d]["oos"] and p["J"][d] > 0 and p["I"][d] + p["J"][d] > 0)
    fo, lo = p["oos_first"], p["oos_last"]
    spike_hit = any(p["flags"][d]["spike"] for d in range(max(0, fo - 3), lo + 1))
    sync_ev = sum(1 for e in EVENTS
                  if e["etype"] == "库存同步延迟" and e["ch"] == p["ch"] and e["sku"] == p["sku"])
    vals = [i + 1, p["ch"], p["ch_name"], p["sku"], p["sku_name"], p["attr"],
            p["neg_days"], lock_cov, 1 if spike_hit else 0, sync_ev, RULE_TEXT[p["attr"]]]
    fmts = {7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_at, r, col, val, fmt=fmts.get(col))
autowidth(ws_at, [6, 10, 11, 10, 30, 13, 10, 14, 12, 14, 70])
print("attribution sheet done")

# ---- Sheet6 渠道维度汇总（5 行）----
ch_head = ["渠道编码", "渠道", "在售SKU数", "监测记录数", "在售天数合计",
           "销量合计", "搜索量合计", "缺货天数合计", "负库存天数合计",
           "归零天数合计", "有销量无可售天数合计", "需求突增天数合计",
           "异常对数", "缺货损失合计元", "P0异常数", "P1异常数", "P2异常数"]
for ccol, h in enumerate(ch_head, 1):
    put(ws_ch, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_ch.cell(row=1, column=1,
           value=f"{ENTITY} · 渠道维度汇总（{len(CHANNELS)}渠道）").font = TITLE_FONT
ws_ch.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ch_head))
PS_A = f"{PS}!$A${PS_FIRST}:$A${PS_LAST}"
PS_C = f"{PS}!$C${PS_FIRST}:$C${PS_LAST}"
for ci, c in enumerate(CHANNELS):
    r = CH_FIRST + ci
    vals = [
        c[0], c[1],
        (f"=COUNTIF({PS_A},$A{r})", len(SKUS)),
        (f"=SUMIFS({PS}!$I${PS_FIRST}:$I${PS_LAST},{PS_A},$A{r})",
         sum(1 for p in PAIRS if p["ci"] == ci) * PERIOD_DAYS),
        (f"=SUMIFS({PS}!$J${PS_FIRST}:$J${PS_LAST},{PS_A},$A{r})",
         sum(p["instock_days"] for p in PAIRS if p["ci"] == ci)),
        (f"=SUMIFS({PS}!$Q${PS_FIRST}:$Q${PS_LAST},{PS_A},$A{r})",
         sum(p["sales_sum"] for p in PAIRS if p["ci"] == ci)),
        (f"=SUMIFS({PS}!$R${PS_FIRST}:$R${PS_LAST},{PS_A},$A{r})",
         sum(p["search_sum"] for p in PAIRS if p["ci"] == ci)),
        (f"=SUMIFS({PS}!$K${PS_FIRST}:$K${PS_LAST},{PS_A},$A{r})",
         sum(p["oos_days"] for p in PAIRS if p["ci"] == ci)),
        (f"=SUMIFS({PS}!$L${PS_FIRST}:$L${PS_LAST},{PS_A},$A{r})",
         sum(p["neg_days"] for p in PAIRS if p["ci"] == ci)),
        (f"=SUMIFS({PS}!$M${PS_FIRST}:$M${PS_LAST},{PS_A},$A{r})",
         sum(p["zero_days"] for p in PAIRS if p["ci"] == ci)),
        (f"=SUMIFS({PS}!$N${PS_FIRST}:$N${PS_LAST},{PS_A},$A{r})",
         sum(p["soldwo_days"] for p in PAIRS if p["ci"] == ci)),
        (f"=SUMIFS({PS}!$O${PS_FIRST}:$O${PS_LAST},{PS_A},$A{r})",
         sum(p["spike_days"] for p in PAIRS if p["ci"] == ci)),
        (f'=COUNTIFS({PS_A},$A{r},{PS}!$U${PS_FIRST}:$U${PS_LAST},"异常")',
         sum(1 for p in PAIRS if p["ci"] == ci and p["is_anomaly"])),
        (f"=SUMIFS({PS}!$T${PS_FIRST}:$T${PS_LAST},{PS_A},$A{r})",
         fnum(sum(p["loss"] for p in PAIRS if p["ci"] == ci))),
        (f'=COUNTIFS({PS_A},$A{r},{PS}!$V${PS_FIRST}:$V${PS_LAST},"P0")',
         sum(1 for p in PAIRS if p["ci"] == ci and p["prio"] == "P0")),
        (f'=COUNTIFS({PS_A},$A{r},{PS}!$V${PS_FIRST}:$V${PS_LAST},"P1")',
         sum(1 for p in PAIRS if p["ci"] == ci and p["prio"] == "P1")),
        (f'=COUNTIFS({PS_A},$A{r},{PS}!$V${PS_FIRST}:$V${PS_LAST},"P2")',
         sum(1 for p in PAIRS if p["ci"] == ci and p["prio"] == "P2")),
    ]
    fmts = {3: INT_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT,
            9: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: INT_FMT,
            14: NUM2_FMT, 15: INT_FMT, 16: INT_FMT, 17: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_ch, r, col, val, fmt=fmts.get(col))
tr = CH_LAST + 1
put(ws_ch, tr, 1, "合计", bold=True, fill=PatternFill("solid", fgColor="D9E2F3"))
put(ws_ch, tr, 2, f"{len(CHANNELS)}渠道", bold=True, fill=PatternFill("solid", fgColor="D9E2F3"))
for col in range(3, 18):
    letter = get_column_letter(col)
    if col in (3,):
        put(ws_ch, tr, col, "—", bold=True, fill=PatternFill("solid", fgColor="D9E2F3"))
    elif col in (15, 16, 17):
        prio_key = {15: "P0", 16: "P1", 17: "P2"}[col]
        cached = sum(1 for p in ANOM_PAIRS if p["prio"] == prio_key)
        put(ws_ch, tr, col, (f"=SUM({CH}!${letter}${CH_FIRST}:${letter}${CH_LAST})", cached),
            fmt=INT_FMT, bold=True, fill=PatternFill("solid", fgColor="D9E2F3"))
    else:
        cached = {4: TOTAL["records"], 5: TOTAL["instock"], 6: TOTAL["sales"],
                  7: TOTAL["search"], 8: TOTAL["oos"], 9: TOTAL["neg"],
                  10: TOTAL["zero"], 11: TOTAL["soldwo"], 12: TOTAL["spike"],
                  13: TOTAL["anomalies"], 14: fnum(TOTAL["loss"])}[col]
        put(ws_ch, tr, col, (f"=SUM({CH}!${letter}${CH_FIRST}:${letter}${CH_LAST})", cached),
            fmt=NUM2_FMT if col == 14 else INT_FMT,
            bold=True, fill=PatternFill("solid", fgColor="D9E2F3"))
autowidth(ws_ch, [10, 12, 9, 10, 10, 10, 11, 10, 11, 10, 15, 12, 9, 13, 9, 9, 9])
print("channel summary sheet done")

# ---- Sheet7 SKU维度汇总（36 行）----
sk_head = ["SKU编码", "SKU名称", "品类", "SKU等级", "SKU单价元", "SKU参考基线件每日",
           "监测渠道数", "监测记录数", "在售天数合计", "销量合计", "搜索量合计",
           "缺货天数合计", "负库存天数合计", "归零天数合计", "有销量无可售天数合计",
           "需求突增天数合计", "缺货损失合计元", "异常渠道数", "备注"]
for ccol, h in enumerate(sk_head, 1):
    put(ws_sk, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_sk.cell(row=1, column=1,
           value=f"{ENTITY} · SKU维度汇总（{len(SKUS)}SKU）").font = TITLE_FONT
ws_sk.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sk_head))
for si, s in enumerate(SKUS):
    r = SK_FIRST + si
    sku_pairs = [p for p in PAIRS if p["si"] == si]
    sku_base = q4(sum(p["base"] for p in sku_pairs) / len(sku_pairs))
    vals = [
        s[0], s[1], CAT_NAME[s[2]], s[5], s[3], float(sku_base),
        (f"=COUNTIF({PS_C},$A{r})", len(CHANNELS)),
        (f"=SUMIFS({PS}!$I${PS_FIRST}:$I${PS_LAST},{PS_C},$A{r})",
         len(CHANNELS) * PERIOD_DAYS),
        (f"=SUMIFS({PS}!$J${PS_FIRST}:$J${PS_LAST},{PS_C},$A{r})",
         sum(p["instock_days"] for p in sku_pairs)),
        (f"=SUMIFS({PS}!$Q${PS_FIRST}:$Q${PS_LAST},{PS_C},$A{r})",
         sum(p["sales_sum"] for p in sku_pairs)),
        (f"=SUMIFS({PS}!$R${PS_FIRST}:$R${PS_LAST},{PS_C},$A{r})",
         sum(p["search_sum"] for p in sku_pairs)),
        (f"=SUMIFS({PS}!$K${PS_FIRST}:$K${PS_LAST},{PS_C},$A{r})",
         sum(p["oos_days"] for p in sku_pairs)),
        (f"=SUMIFS({PS}!$L${PS_FIRST}:$L${PS_LAST},{PS_C},$A{r})",
         sum(p["neg_days"] for p in sku_pairs)),
        (f"=SUMIFS({PS}!$M${PS_FIRST}:$M${PS_LAST},{PS_C},$A{r})",
         sum(p["zero_days"] for p in sku_pairs)),
        (f"=SUMIFS({PS}!$N${PS_FIRST}:$N${PS_LAST},{PS_C},$A{r})",
         sum(p["soldwo_days"] for p in sku_pairs)),
        (f"=SUMIFS({PS}!$O${PS_FIRST}:$O${PS_LAST},{PS_C},$A{r})",
         sum(p["spike_days"] for p in sku_pairs)),
        (f"=SUMIFS({PS}!$T${PS_FIRST}:$T${PS_LAST},{PS_C},$A{r})",
         fnum(sum(p["loss"] for p in sku_pairs))),
        (f'=COUNTIFS({PS_C},$A{r},{PS}!$U${PS_FIRST}:$U${PS_LAST},"异常")',
         sum(1 for p in sku_pairs if p["is_anomaly"])),
        (f'=IF(R{r}>0,"存在缺货异常渠道","—")', "存在缺货异常渠道" if any(p["is_anomaly"] for p in sku_pairs) else "—"),
    ]
    fmts = {5: NUM2_FMT, 6: NUM4_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT,
            11: INT_FMT, 12: INT_FMT, 13: INT_FMT, 14: INT_FMT, 15: INT_FMT,
            16: INT_FMT, 17: NUM2_FMT, 18: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_sk, r, col, val, fmt=fmts.get(col))
tr = SK_LAST + 1
put(ws_sk, tr, 1, "合计", bold=True, fill=PatternFill("solid", fgColor="D9E2F3"))
put(ws_sk, tr, 2, f"{len(SKUS)}个SKU", bold=True, fill=PatternFill("solid", fgColor="D9E2F3"))
for col in range(3, 20):
    letter = get_column_letter(col)
    if col in (3, 4, 5, 6, 19):
        put(ws_sk, tr, col, "—", bold=True, fill=PatternFill("solid", fgColor="D9E2F3"))
    else:
        cached = {7: len(CHANNELS) * len(SKUS), 8: TOTAL["records"], 9: TOTAL["instock"],
                  10: TOTAL["sales"], 11: TOTAL["search"], 12: TOTAL["oos"],
                  13: TOTAL["neg"], 14: TOTAL["zero"], 15: TOTAL["soldwo"],
                  16: TOTAL["spike"], 17: fnum(TOTAL["loss"]),
                  18: TOTAL["anomalies"]}[col]
        put(ws_sk, tr, col, (f"=SUM({SK}!${letter}${SK_FIRST}:${letter}${SK_LAST})", cached),
            fmt=NUM2_FMT if col == 17 else INT_FMT,
            bold=True, fill=PatternFill("solid", fgColor="D9E2F3"))
autowidth(ws_sk, [10, 36, 9, 8, 10, 14, 9, 10, 10, 10, 11, 10, 11, 10, 15, 12, 13, 10, 20])
print("sku summary sheet done")

# ---- Sheet8 归集闭合校验（12 行 × 4 层）----
cls_head = ["校验项目", "日粒度层", "SKU×渠道对层", "渠道层", "SKU层", "最大绝对差", "判定"]
for ccol, h in enumerate(cls_head, 1):
    put(ws_cls, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_cls.cell(row=1, column=1,
            value=f"{ENTITY} · 归集闭合校验（日粒度→监测对→渠道/SKU 四层同口径核对）").font = TITLE_FONT
ws_cls.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cls_head))
CLS_METRICS = [
    # (项目, 日层公式, 对层公式, 渠道层公式, SKU层公式, cache值, fmt)
    ("监测记录数",
     f"=COUNTA({DD}!$A${DD_FIRST}:$A${DD_LAST})",
     f"=SUM({PS}!$I${PS_FIRST}:$I${PS_LAST})",
     f"=SUM({CH}!$D${CH_FIRST}:$D${CH_LAST})",
     f"=SUM({SK}!$H${SK_FIRST}:$H${SK_LAST})", TOTAL["records"], INT_FMT),
    ("在售天数合计",
     f'=COUNTIFS({DD}!$L${DD_FIRST}:$L${DD_LAST},"在售")',
     f"=SUM({PS}!$J${PS_FIRST}:$J${PS_LAST})",
     f"=SUM({CH}!$E${CH_FIRST}:$E${CH_LAST})",
     f"=SUM({SK}!$I${SK_FIRST}:$I${SK_LAST})", TOTAL["instock"], INT_FMT),
    ("销量合计",
     f"=SUM({DD}!$H${DD_FIRST}:$H${DD_LAST})",
     f"=SUM({PS}!$Q${PS_FIRST}:$Q${PS_LAST})",
     f"=SUM({CH}!$F${CH_FIRST}:$F${CH_LAST})",
     f"=SUM({SK}!$J${SK_FIRST}:$J${SK_LAST})", TOTAL["sales"], INT_FMT),
    ("搜索量合计",
     f"=SUM({DD}!$M${DD_FIRST}:$M${DD_LAST})",
     f"=SUM({PS}!$R${PS_FIRST}:$R${PS_LAST})",
     f"=SUM({CH}!$G${CH_FIRST}:$G${CH_LAST})",
     f"=SUM({SK}!$K${SK_FIRST}:$K${SK_LAST})", TOTAL["search"], INT_FMT),
    ("缺货天数合计",
     f"=SUM({DD}!$P${DD_FIRST}:$P${DD_LAST})",
     f"=SUM({PS}!$K${PS_FIRST}:$K${PS_LAST})",
     f"=SUM({CH}!$H${CH_FIRST}:$H${CH_LAST})",
     f"=SUM({SK}!$L${SK_FIRST}:$L${SK_LAST})", TOTAL["oos"], INT_FMT),
    ("负库存天数合计",
     f"=SUM({DD}!$Q${DD_FIRST}:$Q${DD_LAST})",
     f"=SUM({PS}!$L${PS_FIRST}:$L${PS_LAST})",
     f"=SUM({CH}!$I${CH_FIRST}:$I${CH_LAST})",
     f"=SUM({SK}!$M${SK_FIRST}:$M${SK_LAST})", TOTAL["neg"], INT_FMT),
    ("归零天数合计",
     f'=COUNTIFS({DD}!$I${DD_FIRST}:$I${DD_LAST},0)',
     f"=SUM({PS}!$M${PS_FIRST}:$M${PS_LAST})",
     f"=SUM({CH}!$J${CH_FIRST}:$J${CH_LAST})",
     f"=SUM({SK}!$N${SK_FIRST}:$N${SK_LAST})", TOTAL["zero"], INT_FMT),
    ("有销量无可售天数合计",
     f"=SUM({DD}!$R${DD_FIRST}:$R${DD_LAST})",
     f"=SUM({PS}!$N${PS_FIRST}:$N${PS_LAST})",
     f"=SUM({CH}!$K${CH_FIRST}:$K${CH_LAST})",
     f"=SUM({SK}!$O${SK_FIRST}:$O${SK_LAST})", TOTAL["soldwo"], INT_FMT),
    ("需求突增天数合计",
     f"=SUM({DD}!$S${DD_FIRST}:$S${DD_LAST})",
     f"=SUM({PS}!$O${PS_FIRST}:$O${PS_LAST})",
     f"=SUM({CH}!$L${CH_FIRST}:$L${CH_LAST})",
     f"=SUM({SK}!$P${SK_FIRST}:$P${SK_LAST})", TOTAL["spike"], INT_FMT),
    ("缺货损失金额合计",
     "—",
     f"=SUM({PS}!$T${PS_FIRST}:$T${PS_LAST})",
     f"=SUM({CH}!$N${CH_FIRST}:$N${CH_LAST})",
     f"=SUM({SK}!$Q${SK_FIRST}:$Q${SK_LAST})", fnum(TOTAL["loss"]), NUM2_FMT),
    ("异常对数",
     "—",
     f'=COUNTIF({PS}!$U${PS_FIRST}:$U${PS_LAST},"异常")',
     f"=SUM({CH}!$M${CH_FIRST}:$M${CH_LAST})",
     f"=SUM({SK}!$R${SK_FIRST}:$R${SK_LAST})", TOTAL["anomalies"], INT_FMT),
    ("缺货异常清单条数",
     "—",
     f"=COUNTA({CL}!$A${CL_FIRST}:$A${CL_LAST})",
     f"=SUM({CH}!$M${CH_FIRST}:$M${CH_LAST})",
     f"=SUM({SK}!$R${SK_FIRST}:$R${SK_LAST})", TOTAL["anomalies"], INT_FMT),
]
for i, (name, fb, fc, fd, fe, cache, fmt) in enumerate(CLS_METRICS):
    r = CLS_FIRST + i
    put(ws_cls, r, 1, name)
    if fb == "—":
        put(ws_cls, r, 2, "—")
        diff = f"=ROUND(MAX(ABS(C{r}-D{r}),ABS(C{r}-E{r}),ABS(D{r}-E{r})),2)"
    else:
        put(ws_cls, r, 2, (fb, cache))
        diff = f"=ROUND(MAX(ABS(B{r}-C{r}),ABS(B{r}-D{r}),ABS(B{r}-E{r})),2)"
    put(ws_cls, r, 3, (fc, cache))
    put(ws_cls, r, 4, (fd, cache))
    put(ws_cls, r, 5, (fe, cache))
    put(ws_cls, r, 6, (diff, 0), fmt=NUM2_FMT)
    put(ws_cls, r, 7, ('=IF(F{0}=0,"闭合","不闭合")'.format(r), "闭合"))
# 补充校验行
r2 = CLS_LAST + 2
put(ws_cls, r2, 1, "补充校验", bold=True)
put(ws_cls, r2 + 1, 1, "缺货异常清单条数=异常对数")
put(ws_cls, r2 + 1, 3, (f"=COUNTA({CL}!$A${CL_FIRST}:$A${CL_LAST})", TOTAL["anomalies"]), fmt=INT_FMT)
put(ws_cls, r2 + 1, 4, (f"=COUNTIF({PS}!$U${PS_FIRST}:$U${PS_LAST},\"异常\")", TOTAL["anomalies"]), fmt=INT_FMT)
put(ws_cls, r2 + 1, 5, (f"=ABS(C{r2+1}-D{r2+1})", 0), fmt=INT_FMT)
put(ws_cls, r2 + 1, 6, ('=IF(E{0}=0,"一致","不一致")'.format(r2 + 1), "一致"))
put(ws_cls, r2 + 2, 1, "优先级合计=P0+P1+P2")
put(ws_cls, r2 + 2, 3,
    (f'=COUNTIF({PS}!$V${PS_FIRST}:$V${PS_LAST},"P0")+COUNTIF({PS}!$V${PS_FIRST}:$V${PS_LAST},"P1")'
     f'+COUNTIF({PS}!$V${PS_FIRST}:$V${PS_LAST},"P2")', TOTAL["anomalies"]), fmt=INT_FMT)
put(ws_cls, r2 + 2, 4, (f'=COUNTIF({PS}!$U${PS_FIRST}:$U${PS_LAST},"异常")', TOTAL["anomalies"]), fmt=INT_FMT)
put(ws_cls, r2 + 2, 5, (f"=ABS(C{r2+2}-D{r2+2})", 0), fmt=INT_FMT)
put(ws_cls, r2 + 2, 6, ('=IF(E{0}=0,"一致","不一致")'.format(r2 + 2), "一致"))
autowidth(ws_cls, [22, 14, 14, 14, 14, 12, 10])
print("closure sheet done")

# ---- Sheet1 缺货监测结论总览 ----
sm_head = ["指标", "数值", "单位", "口径/说明"]
for ccol, h in enumerate(sm_head, 1):
    put(ws_sum, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_sum.cell(row=1, column=1,
            value=f"{ENTITY} · 常规销售期缺货异常监测结论总览（{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}）").font = TITLE_FONT
ws_sum.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
ATTR_CN_LIST = ["真实缺货", "系统超卖", "库存同步延迟", "渠道库存被锁", "需求异常放大"]
attr_counts = {t: sum(1 for p in ANOM_PAIRS if p["attr"] == t) for t in ATTR_CN_LIST}
prio_counts = {t: sum(1 for p in ANOM_PAIRS if p["prio"] == t) for t in ("P0", "P1", "P2")}
top_pair = max(ANOM_PAIRS, key=lambda p: (p["loss"], p["max_streak"]))
max_streak_all = max(p["max_streak"] for p in PAIRS)
max_loss = max(p["loss"] for p in PAIRS)
sum_rows = [
    ("监测渠道数", (f"=COUNTA({CH}!$A${CH_FIRST}:$A${CH_LAST})", len(CHANNELS)), "个", "附件05渠道主数据全量纳入"),
    ("监测SKU数", (f"=COUNTA({SK}!$A${SK_FIRST}:$A${SK_LAST})", len(SKUS)), "个", "6品类×6SKU=36"),
    ("监测对数", (f"=COUNTA({PS}!$A${PS_FIRST}:$A${PS_LAST})", len(PAIRS)), "对", "渠道×SKU监测对"),
    ("监测天数", (f"=MAX({PS}!$I${PS_FIRST}:$I${PS_LAST})", PERIOD_DAYS), "天", "2026-10-01~10-31含首尾"),
    ("监测记录数", (f"=COUNTA({DD}!$A${DD_FIRST}:$A${DD_LAST})", TOTAL["records"]), "条", "SKU×渠道×日粒度"),
    ("期间总销量", (f"=SUM({PS}!$Q${PS_FIRST}:$Q${PS_LAST})", TOTAL["sales"]), "件", "实际成交口径"),
    ("期间总搜索量", (f"=SUM({PS}!$R${PS_FIRST}:$R${PS_LAST})", TOTAL["search"]), "指数点", "渠道搜索指数合计"),
    ("缺货对数", (f'=COUNTIF({PS}!$U${PS_FIRST}:$U${PS_LAST},"异常")', TOTAL["anomalies"]), "对", "缺货天数>0或负库存>0"),
    ("缺货异常清单条数", (f"=COUNTA({CL}!$A${CL_FIRST}:$A${CL_LAST})", TOTAL["anomalies"]), "条", "与对层异常对数一致"),
    ("缺货天数合计", (f"=SUM({PS}!$K${PS_FIRST}:$K${PS_LAST})", TOTAL["oos"]), "天", "在售且期末可售≤0"),
    ("负库存天数合计", (f"=SUM({PS}!$L${PS_FIRST}:$L${PS_LAST})", TOTAL["neg"]), "天", "期末可售<0，超卖硬证据"),
    ("库存归零天数合计", (f"=SUM({PS}!$M${PS_FIRST}:$M${PS_LAST})", TOTAL["zero"]), "天", "期末可售=0"),
    ("有销量无可售天数合计", (f"=SUM({PS}!$N${PS_FIRST}:$N${PS_LAST})", TOTAL["soldwo"]), "天", "销量>0且期末可售≤0"),
    ("需求突增天数合计", (f"=SUM({PS}!$O${PS_FIRST}:$O${PS_LAST})", TOTAL["spike"]), "天", "销量>基线×2且≥3件"),
    ("缺货销售损失合计", (f"=SUM({PS}!$T${PS_FIRST}:$T${PS_LAST})", fnum(TOTAL["loss"])), "元", "基线×缺货天数×单价"),
    ("P0异常对数", (f'=COUNTIF({PS}!$V${PS_FIRST}:$V${PS_LAST},"P0")', prio_counts["P0"]), "对", "负库存/连续≥7/损失≥8000"),
    ("P1异常对数", (f'=COUNTIF({PS}!$V${PS_FIRST}:$V${PS_LAST},"P1")', prio_counts["P1"]), "对", "连续≥3/损失≥3000"),
    ("P2异常对数", (f'=COUNTIF({PS}!$V${PS_FIRST}:$V${PS_LAST},"P2")', prio_counts["P2"]), "对", "未达P1阈值"),
    ("真实缺货数", (f'=COUNTIF({CL}!$M${CL_FIRST}:$M${CL_LAST},"真实缺货")', attr_counts["真实缺货"]), "对", "归因=真实缺货"),
    ("系统超卖数", (f'=COUNTIF({CL}!$M${CL_FIRST}:$M${CL_LAST},"系统超卖")', attr_counts["系统超卖"]), "对", "负库存归因"),
    ("库存同步延迟数", (f'=COUNTIF({CL}!$M${CL_FIRST}:$M${CL_LAST},"库存同步延迟")', attr_counts["库存同步延迟"]), "对", "ERP有货渠道显示0"),
    ("渠道库存被锁数", (f'=COUNTIF({CL}!$M${CL_FIRST}:$M${CL_LAST},"渠道库存被锁")', attr_counts["渠道库存被锁"]), "对", "锁定致可售归零"),
    ("需求异常放大数", (f'=COUNTIF({CL}!$M${CL_FIRST}:$M${CL_LAST},"需求异常放大")', attr_counts["需求异常放大"]), "对", "突增加速断货"),
    ("最长连续缺货天数", (f"=MAX({PS}!$P${PS_FIRST}:$P${PS_LAST})", max_streak_all), "天", "单对最大连续缺货"),
    ("单对最大缺货损失", (f"=MAX({PS}!$T${PS_FIRST}:$T${PS_LAST})", fnum(max_loss)), "元", "单对最大损失金额"),
    ("最高损失SKU编码", (f"=INDEX({PS}!$C${PS_FIRST}:$C${PS_LAST},MATCH(MAX({PS}!$T${PS_FIRST}:$T${PS_LAST}),{PS}!$T${PS_FIRST}:$T${PS_LAST},0))", top_pair["sku"]), "—", "按缺货损失排序"),
    ("最高损失渠道编码", (f"=INDEX({PS}!$A${PS_FIRST}:$A${PS_LAST},MATCH(MAX({PS}!$T${PS_FIRST}:$T${PS_LAST}),{PS}!$T${PS_FIRST}:$T${PS_LAST},0))", top_pair["ch"]), "—", "同上"),
    ("最大归集闭合差", (f"=MAX({CLS}!$F${CLS_FIRST}:$F${CLS_LAST})", 0), "—", "四层核对最大绝对差"),
    ("全部闭合", (f'=IF(B{4 + 27}=0,"是","否")', "是"), "—", "差=0判定"),
    ("恰压线判例数", (4,), "例", "R7损失=3000.00/R8损失=8000.00/S3连续=3天/R6连续=7天"),
]
for i, (name, val, unit, note) in enumerate(sum_rows):
    r = 4 + i
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
        f, cache = val
        is_money = "损失" in name or "搜索量" in name
        put(ws_sum, r, 1, name)
        put(ws_sum, r, 2, (f, cache), fmt=NUM2_FMT if name in ("缺货销售损失合计", "单对最大缺货损失") else INT_FMT)
    else:
        put(ws_sum, r, 1, name)
        put(ws_sum, r, 2, val[0] if isinstance(val, tuple) else val)
    put(ws_sum, r, 3, unit)
    put(ws_sum, r, 4, note)
autowidth(ws_sum, [22, 14, 8, 60])
print("summary sheet done")

# ---- Sheet9 监测报告与建议 ----
ws_rep.cell(row=1, column=1,
            value=f"{ENTITY} · {PERIOD_START.isoformat()}~{PERIOD_END.isoformat()} 常规销售期缺货异常监测报告").font = TITLE_FONT
ws_rep.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
rep_rows = [
    ["一、监测结论", f"本期对{len(CHANNELS)}渠道×{len(SKUS)}SKU={len(PAIRS)}个监测对按日粒度连续监测{PERIOD_DAYS}天"
     f"（共{TOTAL['records']}条记录）。检出缺货异常{TOTAL['anomalies']}对：P0级{prio_counts['P0']}对、"
     f"P1级{prio_counts['P1']}对、P2级{prio_counts['P2']}对。缺货天数合计{TOTAL['oos']}天"
     f"（其中负库存{TOTAL['neg']}天、库存归零{TOTAL['zero']}天、有销量无可售{TOTAL['soldwo']}天），"
     f"按需求基线×缺货天数×单价口径测算缺货销售损失合计{fnum(TOTAL['loss']):,.2f}元。"],
    ["二、异常类型分布", "真实缺货" + str(attr_counts["真实缺货"]) + "对；系统超卖" + str(attr_counts["系统超卖"]) +
     "对；库存同步延迟" + str(attr_counts["库存同步延迟"]) + "对；渠道库存被锁" + str(attr_counts["渠道库存被锁"]) +
     "对；需求异常放大" + str(attr_counts["需求异常放大"]) + "对。系统类异常（超卖+同步延迟+锁定）占比"
     + f"{round((attr_counts['系统超卖'] + attr_counts['库存同步延迟'] + attr_counts['渠道库存被锁']) / TOTAL['anomalies'] * 100, 1)}%，"
     "提示库存链路治理仍有优化空间。"],
    ["三、P0级重点异常", "；".join(
        f"{p['ch']}×{p['sku']}（{p['attr']}，损失{float(p['loss']):,.2f}元，最长连续{p['max_streak']}天）"
        for p in sorted([p for p in ANOM_PAIRS if p["prio"] == "P0"],
                        key=lambda x: -x["loss"]))],
    ["四、归因说明", "按附件02优先级规则逐对判定：负库存→系统超卖；缺货窗口内同步延迟事件→库存同步延迟；"
     "缺货日锁定库存>0且总库存>0→渠道库存被锁；缺货前3天内需求突增→需求异常放大；其余→真实缺货。"
     "每对只取首个命中项，证据明细见「异常归因判定」与附件04事件台账。"],
    ["五、恰压线判例", "本期含4个阈值边界判例：SKU-WH04×微信小程序缺货损失恰=3,000.00元（P1）；"
     "SKU-MF03×京东缺货损失恰=8,000.00元（P0）；SKU-WH02×抖音同步延迟连续缺货恰=3天（P1）；"
     "SKU-FW01×天猫下架前连续缺货恰=7天（P0）。判定规则对等号按命中处理。"],
    ["六、数据质量", f"归集闭合校验12项指标×4层（每日/监测对/渠道/SKU）全部闭合，最大绝对差=0；"
     f"清单条数{TOTAL['anomalies']}与异常对数一致；优先级P0+P1+P2合计与异常对数一致。"],
    ["七、处置建议", "1）P0级立即处理：冻结超卖口径、触发库存重推、核实锁定事由、确认在途到货；"
     "2）P1级本周内处理：评估调拨/加急补货，压缩连续缺货时长；"
     "3）P2级纳入周度跟踪，复核安全库存补货点；"
     "4）系统类异常回溯库存同步链路与锁定审批流，降低快照失真。"],
    ["八、专项区隔", "本报告为2026-10常规销售期日销监控结果，不含大促活动库存预留、直播间秒杀锁库存与峰值销量预测；"
     "双12预热等专项监测另行出具，口径与阈值独立。"],
]
write_table(ws_rep, 3, ["章节", "内容"], rep_rows, widths=[16, 120],
            title=f"{ENTITY} · 常规销售期缺货异常监测报告（{REPORT_DATE.isoformat()}出具）")
print("report sheet done")

# ============================================================
# 十二、保存交付物 + 公式缓存回读校验
# ============================================================
del_path = os.path.join(DEL, "常规销售期缺货异常监测底稿.xlsx")
expected = save_with_cache(wb, del_path)
errors = verify_formula_cache(del_path, expected)
assert not errors, f"公式缓存回读错误 {len(errors)}: {errors[:10]}"
print(f"deliverable: {del_path} formulas={len(expected)} verify_errors=0")

# ============================================================
# 十三、stats.json + 禁用词扫描
# ============================================================
formula_verify = {"formula_cells": len(expected), "errors": 0}
stats = {
    "tid": TID,
    "scenario": "棉朵BloomBaby 2026-10 常规销售期 5渠道×36SKU 日粒度缺货异常识别",
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "period": {"start": PERIOD_START.isoformat(), "end": PERIOD_END.isoformat(),
               "days": PERIOD_DAYS, "note": "常规销售期，非大促；与T4双12预热专项（日粒度→小时级、3渠道×24SKU、活动锁库存）区隔"},
    "grid": {"channels": len(CHANNELS), "skus": len(SKUS), "pairs": len(PAIRS),
             "days": PERIOD_DAYS, "records": TOTAL["records"]},
    "channels": [c[1] for c in CHANNELS],
    "totals": {k: (fnum(v) if isinstance(v, Decimal) else v) for k, v in TOTAL.items()},
    "anomaly_attr_counts": attr_counts,
    "anomaly_prio_counts": prio_counts,
    "anomaly_pairs": [
        {"ch": p["ch"], "sku": p["sku"], "attr": p["attr"], "prio": p["prio"],
         "oos_days": p["oos_days"], "max_streak": p["max_streak"],
         "neg_days": p["neg_days"], "loss": float(p["loss"]),
         "oos_first": DATES[p["oos_first"]].isoformat(),
         "oos_last": DATES[p["oos_last"]].isoformat()}
        for p in ANOM_SORT],
    "boundary_cases": [
        {"tag": "R7", "desc": "SKU-WH04×微信小程序 两段式短缺货", "loss": "3000.00", "streak_max": _r7["max_streak"], "prio": "P1"},
        {"tag": "R8", "desc": "SKU-MF03×京东 缺货损失恰压P0线", "loss": "8000.00", "streak": 5, "prio": "P0"},
        {"tag": "S3", "desc": "SKU-WH02×抖音 同步延迟连续恰=3天", "streak": 3, "loss": float(_s3["loss"]), "prio": "P1"},
        {"tag": "R6", "desc": "SKU-FW01×天猫 缺货后下架再上架", "streak": 7, "prio": "P0"},
        {"tag": "R2", "desc": "SKU-DP02×京东 期间首日即缺货", "first_oos": "2026-10-01"},
        {"tag": "R3", "desc": "SKU-WH03×抖音 期间末日仍缺货", "last_oos": "2026-10-31"},
    ],
    "events_count": len(EVENTS),
    "deliverable": {"file": "deliverables/常规销售期缺货异常监测底稿.xlsx",
                    "sheets": 9, "formula_cells": len(expected)},
    "formula_verification": formula_verify,
    "assertions": {
        "pairs_180": len(PAIRS) == 180,
        "records_5580": TOTAL["records"] == 5580,
        "anomaly_24": len(ANOM_PAIRS) == 24,
        "normal_clean": all(p["oos_days"] == 0 and p["neg_days"] == 0 and p["spike_days"] == 0
                            for p in NORMAL_PAIRS),
        "attr_match": all(p["attr"] == TYPE_CN[EXPECTED_TYPE[(p["ci"], p["si"])]]
                          for p in ANOM_PAIRS),
        "r7_exact_3000": _r7["loss"] == Decimal("3000.00") and _r7["max_streak"] <= 2,
        "r8_exact_8000": _r8["loss"] == Decimal("8000.00") and _r8["max_streak"] == 5,
        "r6_streak_7": _r6["max_streak"] == 7,
        "s3_streak_3": _s3["max_streak"] == 3 and _s3["loss"] < Decimal("3000.00"),
        "r2_first_day": DATES[_r2["oos_first"]] == PERIOD_START,
        "r3_last_day": DATES[_r3["oos_last"]] == PERIOD_END,
        "over_has_neg": all(p["neg_days"] >= 1 for p in ANOM_PAIRS if p["atype"] == "OVER"),
        "formula_verify_zero": not errors,
    },
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
print("stats.json written")

# ---- 禁用词扫描：全部 xlsx 的 XML 部件 ----
BANNED = ["朵芽", "Dooya", "dooya", "乐购优品"]
xlsx_files = []
for fn in sorted(os.listdir(ATT)):
    if fn.endswith(".xlsx"):
        xlsx_files.append(os.path.join(ATT, fn))
xlsx_files.append(del_path)
scan_hits = []
for path in xlsx_files:
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.endswith((".xml", ".rels")):
                data = z.read(n)
                for b in BANNED:
                    if b.encode("utf-8") in data:
                        scan_hits.append((os.path.basename(path), n, b))
assert not scan_hits, f"禁用词命中: {scan_hits}"
stats["banned_scan"] = {"files": len(xlsx_files), "hits": 0, "tokens": BANNED}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
print(f"banned scan: {len(xlsx_files)} xlsx files, 0 hits")
print("ALL DONE")
