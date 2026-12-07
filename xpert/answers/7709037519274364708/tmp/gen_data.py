#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037519274364708 智能补货工作流 > 生成商品补货建议（P2，meta_hit=false，wave_81 T5）
场景：棉朵BloomBaby 双12大促备货补货专项——16个大促SKU，按大促预测倍数、活动锁仓库存、
      平台截仓日、供应商产能上限、分批到货窗口与物流时效，生成峰值需求测算、大促补货数量、
      分批下单计划、加急标记、备选供应方案与缺货损失测算。
      与 wave_81 T2 常规周度补货区隔：本题只服务双12峰值保障（2025-12-04~12-15，大促期12天，
      峰值窗12-11~12-13），不做常规滚动补货。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx
      + tmp/spec.json + tmp/stats.json + TASK.md + docs/tasks/<tid>.md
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

TID = "7709037519274364708"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
S2 = "智能补货工作流"
S3 = "生成商品补货建议"
INDUSTRY = "零售电商"

# ============ 双12大促时间轴（2025） ============
PLAN_DATE = date(2025, 11, 20)          # 编制基准日（专项启动日）
PROMO_START = date(2025, 12, 4)         # 大促期开始（预售+现货）
PROMO_END = date(2025, 12, 15)          # 大促期结束
PROMO_DAYS = (PROMO_END - PROMO_START).days + 1          # 12
PEAK_START = date(2025, 12, 11)         # 峰值窗开始
PEAK_END = date(2025, 12, 13)           # 峰值窗结束
PEAK_DAYS = (PEAK_END - PEAK_START).days + 1             # 3
PRE_PEAK_END = date(2025, 12, 10)       # 峰值前到货窗口截止（12-11前）
PEAK_SHARE = Decimal("0.30")            # 峰值窗需求占大促期总需求比例（口径见附件05）
SAFETY_DAYS = 1                         # 自有仓收货安全缓冲天数
SAFE_WINDOW = 6                         # 常规生产窗口≥6天才走常规交期，否则评估加急
EXPRESS_RATE = Decimal("0.075")         # 加急生产附加费率（空运/插队，7.5%）
PEAK_CUM_COEF = Decimal("0.844444")    # 峰值结束累计平台需求占比=1-0.7×2/9（峰值后余2个非峰值日）

# 渠道与平台截仓日（自有仓发货口径的最后入仓日）
CHANNELS = {
    "TM": {"name": "天猫", "cutoff": date(2025, 12, 5)},
    "JD": {"name": "京东", "cutoff": date(2025, 12, 6)},
    "DY": {"name": "抖音", "cutoff": date(2025, 12, 7)},
    "PD": {"name": "拼多多", "cutoff": date(2025, 12, 8)},
    "SE": {"name": "私域小程序", "cutoff": date(2025, 12, 10)},
}
# 自有仓→平台仓干线时效（自然日）：华东仓对华南仓各渠道不同
TRANSIT = {
    ("WH-E", "TM"): 2, ("WH-E", "JD"): 2, ("WH-E", "DY"): 3, ("WH-E", "PD"): 3, ("WH-E", "SE"): 1,
    ("WH-S", "TM"): 3, ("WH-S", "JD"): 3, ("WH-S", "DY"): 4, ("WH-S", "PD"): 4, ("WH-S", "SE"): 1,
}
WAREHOUSES = {
    "WH-E": {"name": "华东仓（嘉兴）", "region": "华东"},
    "WH-S": {"name": "华南仓（广州）", "region": "华南"},
}

SUPPLIER_NAMES = {
    "SUP01": "绍兴恒瑞母婴用品有限公司",
    "SUP02": "宁波安宝纸品制造有限公司",
    "SUP03": "苏州喂乐家纺织品有限公司",
    "SUP04": "成都康悦日化用品有限公司",
    "SUP05": "青岛童颜文化用品有限公司",
    "SUP06": "江西彩棉服饰有限公司",
    "SUP07": "山东优贝康婴童食品有限公司",
}

# ============================================================
# 一、样式、公式缓存与通用写表工具（与既有答案包同源）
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
NUM4_FMT = "0.0000"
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


def excel_serial(d):
    return (d - date(1899, 12, 30)).days


def money_txt(x):
    return f"{q2(x):,.2f}"


def int_txt(x):
    return f"{int(x):,}"


def pct_txt(x, digits=6):
    return f"{(D(x) * D(100)).quantize(Decimal('0.' + '0' * (digits - 1) + '1')):,.{digits}f}%"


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
# 二、16个大促SKU主数据（输入事实，全部实算派生）
# ============================================================
# 字段：code,name,cat,spec,channel,wh,case,cost,price,pshare,base,mult,
#       locked,avail,tin,eta,sup_p,sup_a
# sup_*: dict(sup,moq,price,cap,ln,le)  ln=常规交期天 le=加急交期天 cap=日产能件/天
# cost=单位进货成本（毛利/货值口径），price=供应商采购单价，retail=零售价另列
SKUS = [
    # --- 奶粉（2） ---
    dict(code="BB-PW-N1", name="婴幼儿配方奶粉1段900g", cat="婴幼儿奶粉", spec="900g/罐",
         channel="TM", wh="WH-E", case=6, cost=D("268.00"), retail=D("398.00"), pshare=D("0.92"),
         base=26, mult=D("4.2"), locked=430, avail=560, tin=150, eta=date(2025, 12, 2),
         sup_p=dict(sup="SUP07", moq=60, price=D("272.00"), cap=240, ln=10, le=5),
         sup_a=dict(sup="SUP01", moq=78, price=D("279.00"), cap=200, ln=11, le=6)),
    dict(code="BB-PW-N2", name="婴幼儿配方奶粉2段900g", cat="婴幼儿奶粉", spec="900g/罐",
         channel="JD", wh="WH-E", case=6, cost=D("272.00"), retail=D("405.00"), pshare=D("0.90"),
         base=22, mult=D("3.8"), locked=400, avail=520, tin=110, eta=date(2025, 12, 4),
         sup_p=dict(sup="SUP07", moq=60, price=D("276.00"), cap=220, ln=8, le=5),
         sup_a=dict(sup="SUP01", moq=78, price=D("283.00"), cap=180, ln=12, le=7)),
    # --- 纸尿裤（2） ---
    dict(code="BB-DP-NB", name="纸尿裤NB码54片", cat="纸尿裤", spec="54片/包",
         channel="DY", wh="WH-S", case=12, cost=D("42.00"), retail=D("69.00"), pshare=D("0.88"),
         base=58, mult=D("3.4"), locked=900, avail=1250, tin=260, eta=date(2025, 11, 28),
         sup_p=dict(sup="SUP02", moq=120, price=D("43.50"), cap=420, ln=12, le=6),
         sup_a=dict(sup="SUP01", moq=144, price=D("44.80"), cap=300, ln=13, le=7)),
    dict(code="BB-DP-M", name="纸尿裤M码64片", cat="纸尿裤", spec="64片/包",
         channel="TM", wh="WH-E", case=12, cost=D("46.50"), retail=D("75.00"), pshare=D("0.91"),
         base=52, mult=D("3.1"), locked=520, avail=640, tin=160, eta=date(2025, 12, 1),
         sup_p=dict(sup="SUP02", moq=120, price=D("48.00"), cap=30, ln=10, le=5),
         sup_a=dict(sup="SUP01", moq=144, price=D("49.50"), cap=260, ln=11, le=6)),
    # --- 湿巾清洁（2） ---
    dict(code="BB-WP-80", name="婴儿湿巾80抽", cat="湿巾清洁", spec="80抽/包",
         channel="PD", wh="WH-E", case=24, cost=D("9.80"), retail=D("16.90"), pshare=D("0.86"),
         base=118, mult=D("2.8"), locked=1500, avail=2100, tin=480, eta=date(2025, 12, 3),
         sup_p=dict(sup="SUP02", moq=240, price=D("10.20"), cap=900, ln=9, le=5),
         sup_a=dict(sup="SUP04", moq=288, price=D("10.60"), cap=700, ln=10, le=6)),
    dict(code="BB-WP-120", name="婴儿湿巾120抽", cat="湿巾清洁", spec="120抽/包",
         channel="JD", wh="WH-S", case=24, cost=D("13.50"), retail=D("22.90"), pshare=D("0.89"),
         base=88, mult=D("2.6"), locked=480, avail=560, tin=210, eta=date(2025, 11, 30),
         sup_p=dict(sup="SUP02", moq=240, price=D("14.00"), cap=35, ln=11, le=6),
         sup_a=dict(sup="SUP04", moq=288, price=D("14.50"), cap=25, ln=12, le=7)),
    # --- 婴童洗护（2） ---
    dict(code="BB-CR-200", name="婴儿润肤乳200ml", cat="婴童洗护", spec="200ml/瓶",
         channel="TM", wh="WH-S", case=12, cost=D("32.50"), retail=D("49.90"), pshare=D("0.90"),
         base=30, mult=D("3.6"), locked=420, avail=560, tin=130, eta=date(2025, 12, 5),
         sup_p=dict(sup="SUP04", moq=120, price=D("33.80"), cap=220, ln=13, le=7),
         sup_a=dict(sup="SUP01", moq=144, price=D("35.00"), cap=180, ln=14, le=8)),
    dict(code="BB-SP-CRM", name="婴儿面霜50g", cat="婴童洗护", spec="50g/罐",
         channel="JD", wh="WH-E", case=12, cost=D("28.00"), retail=D("42.90"), pshare=D("0.90"),
         base=26, mult=D("3.0"), locked=380, avail=500, tin=120, eta=date(2025, 12, 6),
         sup_p=dict(sup="SUP04", moq=120, price=D("29.20"), cap=200, ln=8, le=5),
         sup_a=dict(sup="SUP01", moq=144, price=D("30.50"), cap=160, ln=11, le=6)),
    # --- 喂养用品（2） ---
    dict(code="BB-FE-BOT", name="PPSU奶瓶240ml", cat="喂养用品", spec="240ml/只",
         channel="DY", wh="WH-E", case=6, cost=D("58.00"), retail=D("89.00"), pshare=D("0.87"),
         base=18, mult=D("4.0"), locked=120, avail=160, tin=20, eta=date(2025, 11, 29),
         sup_p=dict(sup="SUP03", moq=60, price=D("60.00"), cap=25, ln=9, le=5),
         sup_a=dict(sup="SUP05", moq=78, price=D("62.50"), cap=130, ln=10, le=6)),
    dict(code="BB-FE-NUC", name="硅胶辅食碗+勺套装", cat="喂养用品", spec="碗+勺/套",
         channel="PD", wh="WH-S", case=6, cost=D("36.00"), retail=D("58.00"), pshare=D("0.85"),
         base=15, mult=D("3.4"), locked=200, avail=280, tin=60, eta=date(2025, 12, 2),
         sup_p=dict(sup="SUP03", moq=60, price=D("37.50"), cap=140, ln=8, le=5),
         sup_a=dict(sup="SUP05", moq=78, price=D("39.00"), cap=110, ln=13, le=8)),
    # --- 寝居服饰（2） ---
    dict(code="BB-BD-SET", name="婴童床品三件套", cat="寝居服饰", spec="三件套/套",
         channel="JD", wh="WH-E", case=3, cost=D("168.00"), retail=D("268.00"), pshare=D("0.91"),
         base=6, mult=D("3.2"), locked=90, avail=115, tin=20, eta=date(2025, 12, 5),
         sup_p=dict(sup="SUP03", moq=30, price=D("172.00"), cap=45, ln=14, le=8),
         sup_a=dict(sup="SUP06", moq=39, price=D("178.00"), cap=38, ln=15, le=9)),
    dict(code="BB-QI-BLK", name="纯棉连体衣0-3月", cat="寝居服饰", spec="0-3月/件",
         channel="TM", wh="WH-S", case=12, cost=D("45.00"), retail=D("79.00"), pshare=D("0.90"),
         base=24, mult=D("2.6"), locked=760, avail=980, tin=220, eta=date(2025, 12, 3),
         sup_p=dict(sup="SUP06", moq=120, price=D("46.50"), cap=260, ln=12, le=6),
         sup_a=dict(sup="SUP01", moq=144, price=D("48.00"), cap=200, ln=13, le=7)),
    # --- 益智玩具（2） ---
    dict(code="BB-TOY-BLK", name="布书积木套装", cat="益智玩具", spec="套/盒",
         channel="PD", wh="WH-E", case=4, cost=D("76.00"), retail=D("129.00"), pshare=D("0.86"),
         base=13, mult=D("2.4"), locked=100, avail=140, tin=30, eta=date(2025, 12, 4),
         sup_p=dict(sup="SUP05", moq=40, price=D("79.00"), cap=90, ln=9, le=6),
         sup_a=dict(sup="SUP03", moq=48, price=D("82.00"), cap=70, ln=12, le=7)),
    dict(code="BB-TOY-HTL", name="早教翻翻书套装", cat="益智玩具", spec="套/盒",
         channel="DY", wh="WH-S", case=4, cost=D("52.00"), retail=D("88.00"), pshare=D("0.87"),
         base=11, mult=D("2.2"), locked=90, avail=120, tin=30, eta=date(2025, 11, 30),
         sup_p=dict(sup="SUP05", moq=40, price=D("54.00"), cap=80, ln=10, le=5),
         sup_a=dict(sup="SUP03", moq=48, price=D("56.50"), cap=65, ln=11, le=6)),
    # --- 孕产用品（2） ---
    dict(code="BB-MT-PAD", name="防溢乳垫60片", cat="孕产用品", spec="60片/包",
         channel="SE", wh="WH-S", case=24, cost=D("18.50"), retail=D("32.90"), pshare=D("0.55"),
         base=22, mult=D("2.0"), locked=180, avail=260, tin=60, eta=date(2025, 12, 8),
         sup_p=dict(sup="SUP04", moq=120, price=D("19.20"), cap=200, ln=8, le=4),
         sup_a=dict(sup="SUP02", moq=144, price=D("20.00"), cap=160, ln=9, le=5)),
    dict(code="BB-MT-CRM", name="孕妇身体乳300ml", cat="孕产用品", spec="300ml/瓶",
         channel="TM", wh="WH-E", case=12, cost=D("38.00"), retail=D("62.00"), pshare=D("0.90"),
         base=14, mult=D("2.8"), locked=120, avail=160, tin=40, eta=date(2025, 12, 1),
         sup_p=dict(sup="SUP04", moq=120, price=D("39.50"), cap=170, ln=7, le=5),
         sup_a=dict(sup="SUP01", moq=144, price=D("41.00"), cap=140, ln=11, le=6)),
]
SKU_BY_CODE = {s["code"]: s for s in SKUS}
SKU_ORDER = [s["code"] for s in SKUS]
N_SKU = len(SKUS)
assert N_SKU == 16
for s in SKUS:
    for role in ("sup_p", "sup_a"):
        sp = s[role]
        assert sp["le"] < sp["ln"], (s["code"], role, "加急交期必须短于常规交期")
        assert sp["cap"] > 0 and sp["moq"] > 0 and sp["price"] > 0
        # MOQ 必须为箱规整数倍，保证下单量取整闭合
        assert sp["moq"] % s["case"] == 0, (s["code"], role, "MOQ非箱规倍数")


# ============================================================
# 三、大促需求、供给与供应商可行性计算
# ============================================================
def q0(x):
    return int(Decimal(x).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def supplier_plan(sup, days_left, deadline, promo_end):
    """供应商在截仓前/峰值后窗口的产能与模式。
    返回 dict(mode, lead, w_it, cap_it, late_days, cap_late)。
    w_it = 截仓前可生产天数（产能=日产能×天数）；late_days = 峰值后可生产天数。"""
    w_n = days_left - sup["ln"] + 1
    w_e = days_left - sup["le"] + 1
    if w_n >= SAFE_WINDOW:
        mode, lead, w_it = "常规生产", sup["ln"], w_n
    elif w_e >= 1:
        mode, lead, w_it = "加急生产", sup["le"], w_e
    elif w_n >= 1:
        # 防御分支：理论上 w_e>w_n≥1 已被上一分支覆盖
        mode, lead, w_it = "常规生产", sup["ln"], w_n
    else:
        # 常规与加急均无法赶上平台截仓 → 仅峰值后到货（常规交期，不付加急费）
        mode, lead, w_it = "仅峰值后到货", sup["ln"], 0
    cap_it = sup["cap"] * max(w_it, 0)
    if w_it >= 1:
        # 截仓前窗口之后的生产日 = promo_end - deadline（与交期无关）
        late_days = (promo_end - deadline).days
    else:
        # 无截仓前窗口：全部生产日都用于峰值后到货
        late_days = (promo_end - PLAN_DATE).days - lead + 1
    cap_late = sup["cap"] * max(late_days, 0)
    return dict(mode=mode, lead=lead, w_it=w_it, cap_it=cap_it,
                late_days=late_days, cap_late=cap_late)


def window_of(arrive, deadline):
    if arrive <= deadline:
        return "截仓前必达"
    if arrive <= PRE_PEAK_END:
        return "峰值前到货"
    return "峰值期到货"


def gen_batches(sku, plan_p, plan_a, alloc, order_qty):
    """按供应商日产能把分配量拆成每日一批的到货计划。
    alloc = dict(p_it,p_late,a_it,a_late)；返回 batch 行列表。"""
    batches = []
    promo_end_serial_needed = PROMO_END
    for role, sup, plan, qty_it, qty_late in (
        ("主供应商", sku["sup_p"], plan_p, alloc["p_it"], alloc["p_late"]),
        ("备选供应商", sku["sup_a"], plan_a, alloc["a_it"], alloc["a_late"]),
    ):
        if qty_it <= 0 and qty_late <= 0:
            continue
        cap = sup["cap"]
        # 截仓前批次：全局生产日 0..n-1，到货=PLAN+lead+k
        if qty_it > 0:
            rem = qty_it
            k = 0
            while rem > 0:
                bq = min(cap, rem)
                arrive = PLAN_DATE + timedelta(days=plan["lead"] + k)
                batches.append(dict(sku=sku["code"], role=role, sup=sup["sup"],
                                    seg="it", gday=k, qty=bq, arrive=arrive))
                rem -= bq
                k += 1
        # 峰值后批次：全局生产日起点 = max(w_it,0)（截仓前窗口占完后顺延）
        if qty_late > 0:
            rem = qty_late
            j = 0
            start_day = max(plan["w_it"], 0)
            while rem > 0:
                bq = min(cap, rem)
                arrive = PLAN_DATE + timedelta(days=plan["lead"] + start_day + j)
                batches.append(dict(sku=sku["code"], role=role, sup=sup["sup"],
                                    seg="late", gday=start_day + j, qty=bq, arrive=arrive))
                rem -= bq
                j += 1
    # 稳定排序：SKU顺序 → 供应商角色 → 到货日
    role_order = {"主供应商": 0, "备选供应商": 1}
    batches.sort(key=lambda b: (SKU_ORDER.index(b["sku"]), role_order[b["role"]],
                                b["arrive"], b["seg"]))
    for i, b in enumerate(batches, 1):
        b["batch_no"] = f"PO-{i:03d}"
        b["seq"] = i
    return batches


# ============================================================
# 四、逐SKU全量计算
# ============================================================
all_batches = []
sku_calc = {}
for s in SKUS:
    ch, wh = s["channel"], s["wh"]
    cutoff = CHANNELS[ch]["cutoff"]
    transit = TRANSIT[(wh, ch)]
    deadline = cutoff - timedelta(days=transit + SAFETY_DAYS)
    days_left = (deadline - PLAN_DATE).days
    promo_demand = q0(D(s["base"]) * s["mult"] * D(PROMO_DAYS))
    peak_demand = q0(D(promo_demand) * PEAK_SHARE)
    platform_demand = q0(D(promo_demand) * s["pshare"])
    own_demand = promo_demand - platform_demand
    transit_ok = s["tin"] if s["eta"] <= deadline else 0
    pre_supply = s["locked"] + s["avail"] + transit_ok
    gap = max(promo_demand - pre_supply, 0)

    # 建议补货量：缺口按箱规向上取整；下限=优先供应商MOQ按箱规向上取整
    plan_p = supplier_plan(s["sup_p"], days_left, deadline, PROMO_END)
    plan_a = supplier_plan(s["sup_a"], days_left, deadline, PROMO_END)
    feasible = [p for p in (plan_p, plan_a) if p["cap_it"] + p["cap_late"] > 0]
    moq_basis = (s["sup_p"]["moq"] if plan_p["cap_it"] + plan_p["cap_late"] > 0
                 else s["sup_a"]["moq"] if plan_a["cap_it"] + plan_a["cap_late"] > 0
                 else s["sup_p"]["moq"])
    if gap <= 0:
        order_qty = 0
    else:
        case_need = (gap + s["case"] - 1) // s["case"]
        moq_cases = (moq_basis + s["case"] - 1) // s["case"]
        order_qty = max(case_need, moq_cases) * s["case"]

    # 分配：主截仓前 → 备选截仓前 → 主峰值后 → 备选峰值后
    rem = order_qty
    p_it = min(rem, plan_p["cap_it"]); rem -= p_it
    a_it = min(rem, plan_a["cap_it"]); rem -= a_it
    p_late = min(rem, plan_p["cap_late"]); rem -= p_late
    a_late = min(rem, plan_a["cap_late"]); rem -= a_late
    unreachable = rem
    alloc = dict(p_it=p_it, a_it=a_it, p_late=p_late, a_late=a_late, unreachable=unreachable)

    sku_calc[s["code"]] = dict(
        s=s, cutoff=cutoff, transit=transit, deadline=deadline, days_left=days_left,
        promo_demand=promo_demand, peak_demand=peak_demand,
        platform_demand=platform_demand, own_demand=own_demand,
        transit_ok=transit_ok, pre_supply=pre_supply, gap=gap,
        order_qty=order_qty, moq_basis=moq_basis, plan_p=plan_p, plan_a=plan_a,
        **alloc,
    )
    if order_qty > 0:
        all_batches.extend(gen_batches(s, plan_p, plan_a, alloc, order_qty))

# ---- 加急费 ROUND_HALF_UP 边界判例 ----
# 口径（附件05）：加急附加费=ROUND(批次金额×7.5%,2)。金额(分)≡20(mod 40) 时
# 金额×7.5% 恰为 x.xx5，ROUND_HALF_UP 进位、四舍五入截断则舍——构成判例。
# 若现有加急批次未自然命中，则微调 BB-PW-N1 主供应商单价凑出判例（仍为合理进价）。
def _fee_hit(qty, price_cents):
    return (qty * price_cents) % 40 == 20


_pw1 = SKU_BY_CODE["BB-PW-N1"]
_pw1_batches = [b for b in all_batches if b["sku"] == "BB-PW-N1" and b["role"] == "主供应商"]
ROUND_CASE = None
for b in _pw1_batches:
    if _fee_hit(b["qty"], int(_pw1["sup_p"]["price"] * 100)):
        ROUND_CASE = (b["batch_no"] if "batch_no" in b else b["qty"], b["qty"], _pw1["sup_p"]["price"])
        break
if ROUND_CASE is None and _pw1_batches:
    qb = _pw1_batches[0]["qty"]
    base_c = int(_pw1["sup_p"]["price"] * 100)
    best = None
    for pc in range(base_c - 80, base_c + 81):
        if _fee_hit(qb, pc):
            d = abs(pc - base_c)
            if best is None or d < best[0]:
                best = (d, pc)
    assert best is not None, "未找到加急费边界单价"
    _pw1["sup_p"]["price"] = D(best[1]) / D(100)
    ROUND_CASE = ("adjusted", qb, _pw1["sup_p"]["price"])
print("加急费边界判例:", ROUND_CASE)

# 批次窗口与金额
for b in all_batches:
    s = SKU_BY_CODE[b["sku"]]
    sup = s["sup_p"] if b["sup"] == s["sup_p"]["sup"] else s["sup_a"]
    plan = sku_calc[b["sku"]]["plan_p"] if b["sup"] == s["sup_p"]["sup"] else sku_calc[b["sku"]]["plan_a"]
    b["price"] = sup["price"]
    b["mode"] = plan["mode"]
    b["window"] = window_of(b["arrive"], sku_calc[b["sku"]]["deadline"])
    b["amount"] = q2(D(b["qty"]) * sup["price"])
    b["fee"] = q2(b["amount"] * EXPRESS_RATE) if plan["mode"] == "加急生产" else Decimal("0")
    b["pre_peak"] = 1 if b["arrive"] <= PRE_PEAK_END else 0
N_BATCH = len(all_batches)

# SKU级汇总指标
for code, c in sku_calc.items():
    s = c["s"]
    c["in_time_qty"] = c["p_it"] + c["a_it"]
    c["late_qty"] = c["p_late"] + c["a_late"]
    c["alt_qty"] = c["a_it"] + c["a_late"]
    bs = [b for b in all_batches if b["sku"] == code]
    c["b_it"] = sum(b["qty"] for b in bs if b["window"] == "截仓前必达")
    c["b_pre"] = sum(b["qty"] for b in bs if b["window"] == "峰值前到货")
    c["b_peak"] = sum(b["qty"] for b in bs if b["window"] == "峰值期到货")
    c["b_express"] = sum(1 for b in bs if b["mode"] == "加急生产")
    c["purchase"] = q2(sum(b["amount"] for b in bs))
    c["express_fee"] = q2(sum(b["fee"] for b in bs))
    c["unit_margin"] = q2(s["retail"] - s["cost"])
    # 供给覆盖与缺货
    c["platform_stock"] = c["pre_supply"] + c["in_time_qty"]
    c["platform_cover"] = min(c["platform_demand"], c["platform_stock"])
    c["platform_stockout"] = c["platform_demand"] - c["platform_cover"]
    c["own_leftover"] = c["platform_stock"] - c["platform_cover"] + c["late_qty"]
    c["own_cover"] = min(c["own_demand"], c["own_leftover"])
    c["own_stockout"] = c["own_demand"] - c["own_cover"]
    c["total_stockout"] = c["platform_stockout"] + c["own_stockout"]
    c["stockout_loss"] = q2(D(c["total_stockout"]) * c["unit_margin"])
    # 峰值覆盖率=平台截仓库存/峰值结束累计平台需求（库存随日销消耗，封顶100%）
    c["peak_cum_demand"] = q0(D(c["platform_demand"]) * PEAK_CUM_COEF)
    c["peak_cover"] = min(Decimal("1"), q6(D(c["platform_stock"]) / D(c["peak_cum_demand"]))) \
        if c["peak_cum_demand"] > 0 else Decimal("1")
    # 加急标记与优先级
    if c["unreachable"] > 0:
        c["rush"] = "缺口风险"
    elif c["b_express"] > 0 or c["alt_qty"] > 0 or c["late_qty"] > 0:
        c["rush"] = "加急"
    else:
        c["rush"] = "常规"
    if c["total_stockout"] > 0 or c["peak_cover"] < Decimal("0.9"):
        c["priority"] = "P0 峰值保障"
    elif c["rush"] == "加急":
        c["priority"] = "P1 加急"
    else:
        c["priority"] = "P2 常规"
    if c["gap"] <= 0:
        c["note"] = "锁仓+可用+在途已覆盖大促期总需求，无需新增补货"
    elif c["unreachable"] > 0:
        c["note"] = f"供应商产能不足，{c['unreachable']}件无法在大促期内到货，转缺货风险管控"
    elif c["alt_qty"] > 0:
        c["note"] = f"主供应商产能受限，备选供应商承接{c['alt_qty']}件"
    elif c["b_express"] > 0:
        c["note"] = "常规交期窗口不足，启用加急生产通道"
    elif c["late_qty"] > 0:
        c["note"] = "部分批次峰值后到货，仅保障自有渠道与尾单需求"
    else:
        c["note"] = "主供应商常规生产可全额保障大促需求"

# ============================================================
# 五、结果自检打印（调参迭代用）
# ============================================================
print(f"PLAN={PLAN_DATE} PROMO={PROMO_START}~{PROMO_END}({PROMO_DAYS}d) "
      f"PEAK={PEAK_START}~{PEAK_END} PRE_PEAK_END={PRE_PEAK_END}")
hdr = (f"{'SKU':<11}{'ch':<3}{'wh':<5}{'dem':>6}{'pk_d':>6}{'sup':>6}{'gap':>6}"
       f"{'ord':>6}{'it':>6}{'late':>6}{'unr':>5}{'alt':>5}{'exp':>4}{'stkout':>7}"
       f"{'loss':>10}{'pkcov':>7}  flag")
print(hdr)
for code in SKU_ORDER:
    c = sku_calc[code]
    print(f"{code:<11}{c['s']['channel']:<3}{c['s']['wh']:<5}{c['promo_demand']:>6}"
          f"{c['peak_demand']:>6}{c['pre_supply']:>6}{c['gap']:>6}{c['order_qty']:>6}"
          f"{c['in_time_qty']:>6}{c['late_qty']:>6}{c['unreachable']:>5}{c['alt_qty']:>5}"
          f"{c['b_express']:>4}{c['total_stockout']:>7}{float(c['stockout_loss']):>10.2f}"
          f"{float(c['peak_cover']):>7.4f}  {c['rush']}/{c['priority']}")
print("batches:", N_BATCH)
print("order SKUs:", sum(1 for c in sku_calc.values() if c["order_qty"] > 0),
      "| gap0:", sum(1 for c in sku_calc.values() if c["gap"] <= 0))
print("rush:", Counter(c["rush"] for c in sku_calc.values()))
print("prio:", Counter(c["priority"] for c in sku_calc.values()))
print("unreachable>0:", sum(1 for c in sku_calc.values() if c["unreachable"] > 0))
print("alt used:", sum(1 for c in sku_calc.values() if c["alt_qty"] > 0))
print("express batches:", sum(c["b_express"] for c in sku_calc.values()))


# ============================================================
# 六、附件 01-05（仅输入事实与口径，不含测算结果数字）
# ============================================================
def save_plain(wb, path):
    wb.save(path)


# ---------- 附件01：任务总账 + 截仓/时效/窗口/供应商名录 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务总账"
rows = [
    ("项目", "内容"),
    ("任务名称", "棉朵BloomBaby 双12大促备货补货专项"),
    ("编制主体", f"{ENTITY}（{LEGAL_ENTITY}）"),
    ("所属工作流", f"{S2} > {S3}"),
    ("编制基准日", "2025-11-20（专项启动日，全部交期测算以此为T0）"),
    ("大促期", "2025-12-04 至 2025-12-15，共12天（预售+现货）"),
    ("峰值窗", "2025-12-11 至 2025-12-13，共3天；峰值前到货窗口截止2025-12-10"),
    ("SKU范围", "16个大促SKU，覆盖8大品类（奶粉/纸尿裤/湿巾清洁/婴童洗护/喂养用品/寝居服饰/益智玩具/孕产用品）"),
    ("发货仓", "华东仓（嘉兴）、华南仓（广州）两仓发货，SKU指定归属仓"),
    ("销售渠道", "天猫、京东、抖音、拼多多、私域小程序5个渠道，SKU指定主销渠道"),
    ("安全缓冲", "自有仓收货后预留1天发运缓冲（SAFETY_DAYS=1），收货截止=平台截仓日-干线时效-1天"),
    ("编制目标", "输出大促补货数量、分批下单计划、加急标记、备选供应方案、缺货损失测算"),
    ("范围边界", "仅服务双12峰值保障；常规周度滚动补货由常规周度补货流程另行处理，本专项不覆盖"),
]
hdr, fd, ld = write_table(ws, 1, ["项目", "内容"], rows[1:], widths=[22, 110])
ws.cell(row=1, column=1, value="双12大促备货补货专项 · 任务总账").font = TITLE_FONT
ws.merge_cells("A1:B1")

ws2 = wb.create_sheet("渠道截仓与物流时效")
rows2 = [
    ("渠道编码", "渠道名称", "平台截仓日", "说明"),
]
for code, ch in CHANNELS.items():
    rows2.append((code, ch["name"], ch["cutoff"].isoformat(),
                  "平台仓最后入仓日；自有仓发货口径=截仓日-干线时效-安全缓冲1天"))
ws2.cell(row=1, column=1, value="渠道平台截仓日（2025双12）").font = TITLE_FONT
ws2.merge_cells("A1:D1")
write_table(ws2, 3, rows2[0], rows2[1:], widths=[10, 14, 14, 70])
r0 = 12
ws2.cell(row=r0, column=1, value="自有仓→平台仓干线时效（自然日）").font = TITLE_FONT
ws2.merge_cells(start_row=r0, start_column=1, end_row=r0, end_column=4)
tr_rows = [("发货仓", "天猫", "京东", "抖音/拼多多/私域")]
for wh, w in WAREHOUSES.items():
    tr_rows.append((w["name"], TRANSIT[(wh, "TM")], TRANSIT[(wh, "JD")],
                    f"抖音{TRANSIT[(wh,'DY')]}天/拼多多{TRANSIT[(wh,'PD')]}天/私域{TRANSIT[(wh,'SE')]}天"))
write_table(ws2, r0 + 2, tr_rows[0], tr_rows[1:], widths=[18, 10, 10, 40])
ws2.cell(row=r0 + 9, column=1,
         value="注：私域小程序为自营发货渠道，截仓日取峰值前发货截止2025-12-10口径。").font = NOTE_FONT

ws3 = wb.create_sheet("到货窗口定义")
rows3 = [
    ("窗口", "到货区间", "判定口径", "需求保障范围"),
    ("窗口一·截仓前必达", "到货日 ≤ 自有仓收货截止日", "赶上平台截仓日", "平台渠道大促需求（主力保障）"),
    ("窗口二·峰值前到货", "截止日 < 到货日 ≤ 2025-12-10", "错过平台截仓、赶上峰值前", "自有渠道与平台尾单需求"),
    ("窗口三·峰值期到货", "2025-12-11 ≤ 到货日 ≤ 2025-12-15", "峰值窗内到货", "自有渠道尾单与次日达需求"),
    ("窗口四·峰值后", "到货日 > 2025-12-15", "大促期外", "不计入本次大促保障，不建议为此下单"),
]
ws3.cell(row=1, column=1, value="分批到货窗口定义（大促备货口径）").font = TITLE_FONT
ws3.merge_cells("A1:D1")
write_table(ws3, 3, rows3[0], rows3[1:], widths=[22, 34, 26, 46])

ws4 = wb.create_sheet("供应商名录")
srows = [("供应商编码", "供应商名称", "主营品类", "备注")]
main_cat = {"SUP01": "综合母婴用品", "SUP02": "纸品/湿巾", "SUP03": "纺织/喂养用品",
            "SUP04": "日化洗护", "SUP05": "玩具/文教", "SUP06": "服饰/寝居", "SUP07": "婴童食品"}
for code in sorted(SUPPLIER_NAMES):
    srows.append((code, SUPPLIER_NAMES[code], main_cat.get(code, ""), ""))
ws4.cell(row=1, column=1, value="双12大促供应商名录").font = TITLE_FONT
ws4.merge_cells("A1:D1")
write_table(ws4, 3, srows[0], srows[1:], widths=[12, 40, 18, 30])
save_plain(wb, os.path.join(ATT, "附件01_双12大促备货补货任务总账.xlsx"))

# ---------- 附件02：SKU主数据与预测参数 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU主数据"
rows = [("SKU编码", "SKU名称", "品类", "规格", "主销渠道", "发货仓", "箱规件/箱",
         "单位进货成本元", "零售价元", "平台需求占比", "常规日均销量件", "大促预测倍数")]
for s in SKUS:
    rows.append((s["code"], s["name"], s["cat"], s["spec"],
                 CHANNELS[s["channel"]]["name"], WAREHOUSES[s["wh"]]["name"], s["case"],
                 float(s["cost"]), float(s["retail"]), float(s["pshare"]), s["base"], float(s["mult"])))
ws.cell(row=1, column=1, value="双12大促SKU主数据与预测参数（16个SKU）").font = TITLE_FONT
ws.merge_cells("A1:L1")
fmts = {7: NUM2_FMT, 8: NUM2_FMT, 9: PCT6_FMT, 11: NUM4_FMT, 12: NUM4_FMT}
write_table(ws, 3, rows[0], rows[1:], fmts=fmts,
            widths=[12, 26, 12, 12, 12, 16, 10, 14, 12, 14, 14, 14])
ws.cell(row=22, column=1,
        value="注：平台需求占比=需赶平台截仓日的需求占比；私域小程序渠道占比低（自有渠道直发）。"
              "常规日均销量为非大促期基准日销，大促预测倍数为大促期相对倍数。").font = NOTE_FONT
ws.merge_cells("A22:L22")
save_plain(wb, os.path.join(ATT, "附件02_大促SKU主数据与预测参数.xlsx"))

# ---------- 附件03：库存与在途台账 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "库存与在途"
rows = [("SKU编码", "SKU名称", "活动锁仓库存件", "自有仓可用库存件", "在途库存件", "在途预计到货日")]
for s in SKUS:
    rows.append((s["code"], s["name"], s["locked"], s["avail"], s["tin"], s["eta"].isoformat()))
ws.cell(row=1, column=1, value="双12大促库存与在途台账（编制基准日2025-11-20盘点）").font = TITLE_FONT
ws.merge_cells("A1:F1")
write_table(ws, 3, rows[0], rows[1:], fmts={3: INT_FMT, 4: INT_FMT, 5: INT_FMT},
            widths=[12, 26, 16, 16, 14, 16])
ws.cell(row=22, column=1,
        value="注：活动锁仓库存=已投平台仓/大促专供锁定库存；自有仓可用库存=可发货库存；"
              "在途库存=已发货未到自有仓数量，到货日晚于自有仓收货截止日的部分不计入截仓前供给。").font = NOTE_FONT
ws.merge_cells("A22:F22")
save_plain(wb, os.path.join(ATT, "附件03_大促库存与在途台账.xlsx"))

# ---------- 附件04：供应商产能与价格表 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "供应商产能价格"
rows = [("SKU编码", "供应商角色", "供应商编码", "供应商名称", "MOQ件", "采购单价元",
         "日产能上限件/天", "常规交期天", "加急交期天")]
for s in SKUS:
    for role, key in (("主供应商", "sup_p"), ("备选供应商", "sup_a")):
        sp = s[key]
        rows.append((s["code"], role, sp["sup"], SUPPLIER_NAMES[sp["sup"]], sp["moq"],
                     float(sp["price"]), sp["cap"], sp["ln"], sp["le"]))
ws.cell(row=1, column=1, value="双12大促供应商产能与价格表（每SKU主/备选两家）").font = TITLE_FONT
ws.merge_cells("A1:I1")
fmts = {5: NUM2_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT}
write_table(ws, 3, rows[0], rows[1:], fmts=fmts,
            widths=[12, 11, 11, 34, 10, 12, 14, 11, 11])
ws.cell(row=38, column=1,
        value="注：MOQ为最小起订量（件，均为箱规整数倍）；日产能上限为供应商日产能件数；"
              "常规交期=下单至自有仓到货自然日；加急交期=加急生产+优先运输口径，自有仓收货截止日前"
              "常规生产窗口不足6天时评估启用加急通道，加急附加费率7.5%。").font = NOTE_FONT
ws.merge_cells("A38:I38")
save_plain(wb, os.path.join(ATT, "附件04_供应商产能与价格表.xlsx"))

# ---------- 附件05：测算与判定规范 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "测算判定规范"
ws.cell(row=1, column=1, value="双12大促补货测算与判定规范（统一口径）").font = TITLE_FONT
ws.merge_cells("A1:D1")
spec_rows = [
    ("口径组", "项目", "规则", "取值/公式"),
    ("需求测算", "大促期总需求", "常规日均销量×大促预测倍数×大促期天数(12)，四舍五入取整件", "ROUND(基准日销×倍数×12,0)"),
    ("需求测算", "峰值窗需求", "大促期总需求×峰值窗占比", "ROUND(总需求×0.30,0)；峰值3天占大促30%"),
    ("需求测算", "平台/自有渠道需求", "总需求按平台需求占比拆分", "平台=ROUND(总需求×占比,0)；自有=总需求-平台"),
    ("供给测算", "截仓前可用在途", "在途预计到货日≤自有仓收货截止日的在途量计入，否则不计", "IF(到货日≤截止日,在途量,0)"),
    ("供给测算", "截仓前可用供给", "活动锁仓库存+自有仓可用库存+截仓前可用在途", "锁仓+可用+可用在途"),
    ("缺口测算", "大促缺口", "总需求-截仓前可用供给，下限0", "MAX(总需求-供给,0)"),
    ("下单取整", "建议补货量", "缺口按箱规向上取整；下限为优先供应商MOQ按箱规向上取整", "MAX(CEILING(缺口/箱规,1)×箱规, CEILING(MOQ/箱规,1)×箱规)"),
    ("下单取整", "下单量下限供应商", "取截仓前+峰值后产能合计>0的优先供应商（主优先，其次备选）的MOQ", "主产能>0用主MOQ，否则用备选MOQ"),
    ("截止测算", "平台截仓日", "按SKU主销渠道取渠道截仓日", "天猫12-05/京东12-06/抖音12-07/拼多多12-08/私域12-10"),
    ("截止测算", "自有仓发运时效", "按发货仓×渠道取干线时效天数", "华东仓2-3天/华南仓3-4天/私域1天"),
    ("截止测算", "自有仓收货截止日", "平台截仓日-干线时效-安全缓冲1天", "截止日=截仓日-时效-1"),
    ("截止测算", "距截止剩余天数", "自有仓收货截止日-编制基准日", "截止日-2025-11-20"),
    ("供应商模式", "常规生产窗口", "距截止天数-常规交期+1，≥6天走常规", "窗口=剩余天数-常规交期+1"),
    ("供应商模式", "加急生产窗口", "常规窗口<6天且加急窗口≥1天走加急（交期压缩、附加费7.5%）", "加急窗口=剩余天数-加急交期+1"),
    ("供应商模式", "仅峰值后到货", "常规/加急窗口均<1天时，仅按常规交期排峰值后批次（不付加急费）", "窗口一二均≤0"),
    ("产能口径", "日产能上限", "供应商日产能件数；批次按日产能拆分，每日产能一批", "批量=min(日产能,剩余量)"),
    ("产能口径", "截仓前产能", "日产能×截仓前生产窗口天数", "cap×窗口天数"),
    ("产能口径", "峰值后产能", "截仓前窗口占满后的剩余生产日×日产能", "cap×(大促期末-截止日)；仅峰值后=cap×(大促期末-基准日-交期+1)"),
    ("分配顺序", "供应商分配", "截仓前产能优先：主截仓前→备选截仓前→主峰值后→备选峰值后", "逐级MIN(剩余需求,产能)"),
    ("到货排程", "批次到货日", "下单日+采用交期+生产日序；截仓前批次自T0起每日一批，峰值后批次自截止日+1起每日一批", "到货=2025-11-20+交期+生产日序"),
    ("加急标记", "加急", "存在加急生产批次/启用备选供应/存在峰值后到货批次", "加急费批次>0或备选分配>0或峰值后量>0"),
    ("加急标记", "缺口风险", "建议补货量中存在大促期内不可达量", "不可达量=建议量-已排产量>0"),
    ("缺货损失", "平台渠道缺货", "平台需求-平台截仓库存（供给+截仓前到货），下限0", "MAX(平台需求-平台截仓库存,0)"),
    ("缺货损失", "自有渠道缺货", "自有需求-（平台截仓库存结余+峰值后到货），下限0", "MAX(自有需求-可用量,0)"),
    ("缺货损失", "缺货损失额", "总缺货量×单位毛利额（零售价-进货成本）", "ROUND(总缺货×单位毛利,2)"),
    ("峰值覆盖", "峰值覆盖率", "平台截仓库存/峰值结束累计平台需求（库存随日销消耗），封顶100%", "MIN(1,平台截仓库存/ROUND(平台需求×0.844444,0))；0.844444=1-0.7×2/9（峰值后余2个非峰值日）"),
    ("金额口径", "批次金额", "批次数量×供应商采购单价，分位四舍五入", "ROUND(数量×单价,2)"),
    ("金额口径", "加急附加费", "加急生产批次金额×7.5%，分位四舍五入（ROUND_HALF_UP）", "ROUND(批次金额×0.075,2)"),
    ("闭合校验", "分配闭合", "建议补货量=截仓前分配+峰值后分配+不可达量；批次数量合计=已分配量", "逐SKU与汇总双层勾稽"),
]
write_table(ws, 3, spec_rows[0], spec_rows[1:], widths=[12, 18, 52, 56])
save_plain(wb, os.path.join(ATT, "附件05_大促补货测算与判定规范.xlsx"))
print("attachments done")


# ============================================================
# 七、交付工作簿 deliverables/双12大促备货补货建议.xlsx（8 sheets，真实公式）
# ============================================================
DEL_PATH = os.path.join(DEL, "双12大促备货补货建议.xlsx")
wb = openpyxl.Workbook()

# ---------- Sheet: 大促日历与渠道参数（静态参考） ----------
ws_cal = wb.active
ws_cal.title = "大促日历与渠道参数"
ws_cal.cell(row=1, column=1, value="双12大促日历、渠道截仓与关键阈值（编制基准日2025-11-20）").font = TITLE_FONT
ws_cal.merge_cells("A1:F1")
cal_rows = [
    ("关键日期", "日期", "说明"),
    ("编制基准日 PLAN_DATE", "2025-11-20", "全部交期/窗口测算T0"),
    ("大促期开始 PROMO_START", "2025-12-04", "预售+现货12天"),
    ("峰值窗 PEAK_START~PEAK_END", "2025-12-11 ~ 2025-12-13", "峰值3天，需求占比30%"),
    ("峰值前到货截止 PRE_PEAK_END", "2025-12-10", "窗口二上限"),
    ("大促期结束 PROMO_END", "2025-12-15", "窗口三上限"),
]
write_table(ws_cal, 3, cal_rows[0], cal_rows[1:], widths=[34, 22, 40])
r = 12
ws_cal.cell(row=r, column=1, value="渠道平台截仓日").font = TITLE_FONT
ch_rows = [("渠道编码", "渠道名称", "平台截仓日")]
for code, ch in CHANNELS.items():
    ch_rows.append((code, ch["name"], ch["cutoff"]))
write_table(ws_cal, r + 2, ch_rows[0], ch_rows[1:], fmts={3: DATE_FMT}, widths=[12, 14, 14])
r = 20
ws_cal.cell(row=r, column=1, value="自有仓→平台仓干线时效（天）").font = TITLE_FONT
t_rows = [("发货仓", "天猫", "京东", "抖音", "拼多多", "私域小程序")]
for wh, w in WAREHOUSES.items():
    t_rows.append((w["name"], TRANSIT[(wh, "TM")], TRANSIT[(wh, "JD")], TRANSIT[(wh, "DY")],
                   TRANSIT[(wh, "PD")], TRANSIT[(wh, "SE")]))
write_table(ws_cal, r + 2, t_rows[0], t_rows[1:], widths=[18, 10, 10, 10, 10, 12])
r = 27
ws_cal.cell(row=r, column=1, value="判定阈值与参数").font = TITLE_FONT
p_rows = [
    ("参数", "取值", "说明"),
    ("大促期天数 PROMO_DAYS", PROMO_DAYS, "12天"),
    ("峰值窗占比 PEAK_SHARE", float(PEAK_SHARE), "峰值3天需求占大促30%"),
    ("安全缓冲 SAFETY_DAYS", SAFETY_DAYS, "自有仓收货后预留1天发运缓冲"),
    ("常规生产窗口下限 SAFE_WINDOW", SAFE_WINDOW, "常规窗口≥6天走常规交期，否则评估加急"),
    ("加急附加费率 EXPRESS_RATE", float(EXPRESS_RATE), "加急生产批次金额×7.5%"),
    ("箱规取整", "向上取整", "缺口/MOQ均按箱规向上取整到件"),
]
write_table(ws_cal, r + 2, p_rows[0], p_rows[1:], fmts={2: NUM4_FMT}, widths=[34, 12, 50])

# ---------- Sheet: SKU需求供给测算 ----------
ws_mx = wb.create_sheet("SKU需求供给测算")
ws_mx.cell(row=1, column=1, value="SKU需求供给测算明细（16个大促SKU，公式实时可重算）").font = TITLE_FONT
ws_mx.merge_cells("A1:AY1")
MXH = ["SKU编码", "SKU名称", "品类", "主销渠道", "发货仓", "箱规件每箱", "单位进货成本元", "零售价元",
       "单位毛利额", "平台需求占比", "常规日均销量件", "大促预测倍数", "活动锁仓库存件", "自有仓可用库存件",
       "在途库存件", "在途预计到货日", "平台截仓日", "自有仓发运时效天", "安全缓冲天数", "MOQ基准件",
       "自有仓收货截止日", "距截止剩余天数", "截仓前可用在途件", "截仓前可用供给件", "大促期总需求件",
       "峰值窗需求件", "平台渠道需求件", "自有渠道需求件", "大促缺口件", "建议补货量件", "截仓前到货量件",
       "峰值前到货量件", "峰值期到货量件", "不可达量件", "平台截仓库存件", "平台渠道缺货件",
       "自有渠道可用量", "自有渠道缺货件", "总缺货件", "缺货损失额元", "峰值覆盖率", "加急批次数",
       "备选供应分配件", "加急标记", "补货优先级", "备选供应启用", "采购金额元", "加急附加费元", "说明"]
# 批次表列号（供 SUMIFS 引用）：B=SKU编码 H=到货窗口 J=数量 L=金额 I=生产模式 Q=加急费
# 分配表列号：A=SKU B=角色 R=截仓前分配 S=峰值后分配 T=分配合计 O=采用交期 N=供应模式
MX_DATA0 = 4
MX_BATCH_SHEET = "分批下单计划"
MX_ALLOC_SHEET = "供应商产能分配"
MX_BATCH_LAST = 3 + N_BATCH          # 批次数据末行
MX_ALLOC_LAST = 3 + 2 * N_SKU        # 分配数据末行（每SKU主/备选两行）
mx_rows = []
mx_meta = {}
for i, code in enumerate(SKU_ORDER):
    c = sku_calc[code]
    s = c["s"]
    r = MX_DATA0 + i
    mx_meta[code] = r
    sup_p, sup_a = s["sup_p"], s["sup_a"]
    feas_p = c["plan_p"]["cap_it"] + c["plan_p"]["cap_late"] > 0
    feas_a = c["plan_a"]["cap_it"] + c["plan_a"]["cap_late"] > 0
    # 采购金额/加急费
    bs = [b for b in all_batches if b["sku"] == code]
    purchase = q2(sum(b["amount"] for b in bs))
    fee = q2(sum(b["fee"] for b in bs))
    mx_rows.append([
        code, s["name"], s["cat"], CHANNELS[s["channel"]]["name"], WAREHOUSES[s["wh"]]["name"],
        s["case"], float(s["cost"]), float(s["retail"]),
        (f"=H{r}-G{r}", float(c["unit_margin"])),
        float(s["pshare"]), s["base"], float(s["mult"]),
        s["locked"], s["avail"], s["tin"], s["eta"], c["cutoff"], c["transit"], SAFETY_DAYS,
        c["moq_basis"],
        (f"=Q{r}-R{r}-S{r}", excel_serial(c["deadline"])),
        (f"=U{r}-DATE(2025,11,20)", c["days_left"]),
        (f"=IF(P{r}<=U{r},O{r},0)", c["transit_ok"]),
        (f"=M{r}+N{r}+W{r}", c["pre_supply"]),
        (f"=ROUND(K{r}*L{r}*{PROMO_DAYS},0)", c["promo_demand"]),
        (f"=ROUND(Y{r}*{float(PEAK_SHARE)},0)", c["peak_demand"]),
        (f"=ROUND(Y{r}*J{r},0)", c["platform_demand"]),
        (f"=Y{r}-AA{r}", c["own_demand"]),
        (f"=MAX(Y{r}-X{r},0)", c["gap"]),
        (f"=IF(AC{r}>0,MAX(CEILING(AC{r}/F{r},1)*F{r},CEILING(T{r}/F{r},1)*F{r}),0)", c["order_qty"]),
        (f"=SUMIFS('{MX_BATCH_SHEET}'!$J$4:$J${MX_BATCH_LAST},'{MX_BATCH_SHEET}'!$B$4:$B${MX_BATCH_LAST},$A{r},"
         f"'{MX_BATCH_SHEET}'!$H$4:$H${MX_BATCH_LAST},\"截仓前必达\")", c["b_it"]),
        (f"=SUMIFS('{MX_BATCH_SHEET}'!$J$4:$J${MX_BATCH_LAST},'{MX_BATCH_SHEET}'!$B$4:$B${MX_BATCH_LAST},$A{r},"
         f"'{MX_BATCH_SHEET}'!$H$4:$H${MX_BATCH_LAST},\"峰值前到货\")", c["b_pre"]),
        (f"=SUMIFS('{MX_BATCH_SHEET}'!$J$4:$J${MX_BATCH_LAST},'{MX_BATCH_SHEET}'!$B$4:$B${MX_BATCH_LAST},$A{r},"
         f"'{MX_BATCH_SHEET}'!$H$4:$H${MX_BATCH_LAST},\"峰值期到货\")", c["b_peak"]),
        (f"=AD{r}-AE{r}-AF{r}-AG{r}", c["unreachable"]),
        (f"=X{r}+AE{r}", c["platform_stock"]),
        (f"=MAX(AA{r}-AI{r},0)", c["platform_stockout"]),
        (f"=MAX(0,AI{r}-AA{r})+AF{r}+AG{r}", c["own_leftover"]),
        (f"=MAX(AB{r}-AK{r},0)", c["own_stockout"]),
        (f"=AJ{r}+AL{r}", c["total_stockout"]),
        (f"=ROUND(AM{r}*I{r},2)", c["stockout_loss"]),
        (f"=IF(AA{r}>0,MIN(1,AI{r}/ROUND(AA{r}*{float(PEAK_CUM_COEF)},0)),1)", float(c["peak_cover"])),
        (f"=COUNTIFS('{MX_BATCH_SHEET}'!$I$4:$I${MX_BATCH_LAST},\"加急生产\","
         f"'{MX_BATCH_SHEET}'!$B$4:$B${MX_BATCH_LAST},$A{r})", c["b_express"]),
        (f"=SUMIFS('{MX_ALLOC_SHEET}'!$T$4:$T${MX_ALLOC_LAST},'{MX_ALLOC_SHEET}'!$A$4:$A${MX_ALLOC_LAST},$A{r},"
         f"'{MX_ALLOC_SHEET}'!$B$4:$B${MX_ALLOC_LAST},\"备选供应商\")", c["alt_qty"]),
        (f"=IF(AH{r}>0,\"缺口风险\",IF(OR(AP{r}>0,AQ{r}>0,AF{r}>0,AG{r}>0),\"加急\",\"常规\"))",
         c["rush"]),
        (f"=IF(OR(AM{r}>0,AO{r}<0.9),\"P0 峰值保障\",IF(AR{r}=\"加急\",\"P1 加急\",\"P2 常规\"))",
         c["priority"]),
        (f"=IF(AQ{r}>0,\"是\",\"否\")", "是" if c["alt_qty"] > 0 else "否"),
        (f"=SUMIFS('{MX_BATCH_SHEET}'!$L$4:$L$76,'{MX_BATCH_SHEET}'!$B$4:$B$76,$A{r})", purchase),
        (f"=SUMIFS('{MX_BATCH_SHEET}'!$Q$4:$Q$76,'{MX_BATCH_SHEET}'!$B$4:$B$76,$A{r})", fee),
        c["note"],
    ])
fmts_mx = {6: INT_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: PCT6_FMT, 11: INT_FMT, 12: NUM4_FMT,
           13: INT_FMT, 14: INT_FMT, 15: INT_FMT, 16: DATE_FMT, 17: DATE_FMT, 18: INT_FMT, 19: INT_FMT,
           20: INT_FMT, 21: DATE_FMT, 22: INT_FMT, 23: INT_FMT, 24: INT_FMT, 25: INT_FMT, 26: INT_FMT,
           27: INT_FMT, 28: INT_FMT, 29: INT_FMT, 30: INT_FMT, 31: INT_FMT, 32: INT_FMT, 33: INT_FMT,
           34: INT_FMT, 35: INT_FMT, 36: INT_FMT, 37: INT_FMT, 38: INT_FMT, 39: INT_FMT, 40: NUM2_FMT,
           41: RATIO6_FMT, 42: INT_FMT, 43: INT_FMT, 47: NUM2_FMT, 48: NUM2_FMT}
write_table(ws_mx, 3, MXH, mx_rows, fmts=fmts_mx,
            widths=[11, 24, 11, 11, 15, 10, 12, 11, 11, 11, 12, 11, 12, 13, 11, 13, 12, 12, 11, 11,
                    13, 11, 12, 13, 12, 11, 12, 12, 10, 12, 12, 12, 12, 10, 13, 12, 13, 12, 10, 13,
                    10, 11, 12, 11, 12, 13, 12, 40])

# ---------- Sheet: 供应商产能分配（32行=16SKU×主/备选） ----------
ws_fp = wb.create_sheet("供应商产能分配")
ws_fp.cell(row=1, column=1, value="供应商产能核验与分配（截仓前产能优先：主→备选，再峰值后：主→备选）").font = TITLE_FONT
ws_fp.merge_cells("A1:V1")
FPH = ["SKU编码", "供应商角色", "供应商编码", "供应商名称", "MOQ件", "采购单价元", "日产能上限件/天",
       "常规交期天", "加急交期天", "自有仓收货截止日", "距截止剩余天数", "常规生产窗口天", "加急生产窗口天",
       "供应模式", "采用交期天", "截仓前产能件", "峰值后产能件", "截仓前分配件", "峰值后分配件",
       "分配合计", "产能利用率", "备注"]
FP_DATA0 = 4
fp_rows = []
fp_rowmap = {}   # (code, role_idx 0=主 1=备) -> row
fp_seq = 0
for i, code in enumerate(SKU_ORDER):
    c = sku_calc[code]
    s = c["s"]
    mxr = mx_meta[code]
    for role_idx, (role_name, key) in enumerate((("主供应商", "sup_p"), ("备选供应商", "sup_a"))):
        sp = s[key]
        plan = c["plan_p"] if role_idx == 0 else c["plan_a"]
        mr = FP_DATA0 + 2 * i
        ar = mr + 1
        r = mr if role_idx == 0 else ar
        fp_rowmap[(code, role_idx)] = r
        # 分配量缓存：主/备选分别取 alloc
        it_alloc = c["p_it"] if role_idx == 0 else c["a_it"]
        late_alloc = c["p_late"] if role_idx == 0 else c["a_late"]
        total_alloc = it_alloc + late_alloc
        order = c["order_qty"]
        # 备注
        if plan["mode"] == "仅峰值后到货":
            note = "常规/加急窗口均不足，全部批次峰值后到货（常规交期，不付加急费）"
        elif plan["mode"] == "加急生产":
            note = "常规窗口<6天，启用加急生产通道（附加费7.5%）"
        else:
            note = "常规生产窗口充足"
        if total_alloc == 0 and order > 0:
            note += "；产能为0未获分配"
        fp_rows.append([
            code, role_name, sp["sup"], SUPPLIER_NAMES[sp["sup"]], sp["moq"], float(sp["price"]),
            sp["cap"], sp["ln"], sp["le"],
            (f"=SUMIFS('SKU需求供给测算'!$U$4:$U${3 + N_SKU},"
             f"'SKU需求供给测算'!$A$4:$A${3 + N_SKU},$A{r})", excel_serial(c["deadline"])),
            (f"=J{r}-DATE(2025,11,20)", c["days_left"]),
            (f"=K{r}-H{r}+1", plan["w_n"] if False else (c["days_left"] - sp["ln"] + 1)),
            (f"=K{r}-I{r}+1", c["days_left"] - sp["le"] + 1),
            (f"=IF(L{r}>=6,\"常规生产\",IF(M{r}>=1,\"加急生产\",\"仅峰值后到货\"))", plan["mode"]),
            (f"=IF(N{r}=\"加急生产\",I{r},H{r})", plan["lead"]),
            (f"=G{r}*IF(N{r}=\"常规生产\",L{r},IF(N{r}=\"加急生产\",M{r},0))", plan["cap_it"]),
            (f"=G{r}*IF(N{r}=\"仅峰值后到货\",DATE(2025,12,15)-DATE(2025,11,20)-H{r}+1,"
             f"DATE(2025,12,15)-J{r})", plan["cap_late"]),
            # R 截仓前分配
            (f"=MIN('SKU需求供给测算'!$AD${mxr},P{r})" if role_idx == 0 else
             f"=MIN('SKU需求供给测算'!$AD${mxr}-$R${mr},P{r})",
             it_alloc),
            # S 峰值后分配
            (f"=MIN('SKU需求供给测算'!$AD${mxr}-$R${mr}-$R${ar},Q{r})" if role_idx == 0 else
             f"=MIN('SKU需求供给测算'!$AD${mxr}-$R${mr}-$R${ar}-$S${mr},Q{r})",
             late_alloc),
            (f"=R{r}+S{r}", total_alloc),
            (f"=IF('SKU需求供给测算'!$AD${mxr}>0,ROUND(T{r}/'SKU需求供给测算'!$AD${mxr},6),0)",
             float(q6(D(total_alloc) / D(order))) if order > 0 else 0.0),
            note,
        ])
        fp_seq += 1
fmts_fp = {5: NUM2_FMT, 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: DATE_FMT, 11: INT_FMT,
           12: INT_FMT, 13: INT_FMT, 15: INT_FMT, 16: INT_FMT, 17: INT_FMT, 18: INT_FMT, 19: INT_FMT,
           20: INT_FMT, 21: RATIO6_FMT}
write_table(ws_fp, 3, FPH, fp_rows, fmts=fmts_fp,
            widths=[11, 11, 11, 34, 10, 11, 13, 11, 11, 13, 11, 12, 12, 13, 11, 13, 13, 13, 13,
                    10, 10, 46])

# ---------- Sheet: 分批下单计划 ----------
ws_pc = wb.create_sheet("分批下单计划")
ws_pc.cell(row=1, column=1, value="分批下单计划（按供应商日产能逐日拆批，到货窗口=截仓前必达/峰值前/峰值期）").font = TITLE_FONT
ws_pc.merge_cells("A1:R1")
PCH = ["批次号", "SKU编码", "SKU名称", "供应商角色", "供应商编码", "供应商名称", "批次序号(组内)", "到货窗口",
       "生产模式", "批次数量件", "采购单价元", "批次金额元", "下单日期", "预计到货日", "生产日序",
       "峰值前标记", "加急附加费元", "备注"]
# 组内序号与首行标记
from collections import OrderedDict
_group_first = {}
_group_seq = Counter()
for idx, b in enumerate(all_batches):
    key = (b["sku"], b["role"], b["seg"])
    _group_seq[key] += 1
    b["gseq"] = _group_seq[key]
    if key not in _group_first:
        _group_first[key] = idx
pc_rows = []
for idx, b in enumerate(all_batches):
    r = 4 + idx
    s = SKU_BY_CODE[b["sku"]]
    role_idx = 0 if b["role"] == "主供应商" else 1
    srow = fp_rowmap[(b["sku"], role_idx)]
    c = sku_calc[b["sku"]]
    key = (b["sku"], b["role"], b["seg"])
    first_idx = _group_first[key]
    is_first = (idx == first_idx)
    # J 批次数量：公式 =MIN(日产能, 段分配-同组前批合计)
    alloc_col = "R" if b["seg"] == "it" else "S"   # 分配表 R=截仓前分配 S=峰值后分配
    cap_ref = f"'{MX_ALLOC_SHEET}'!$G${srow}"
    alloc_ref = f"'{MX_ALLOC_SHEET}'!${alloc_col}${srow}"
    if is_first:
        j_formula = f"=MIN({cap_ref},{alloc_ref})"
    else:
        first_r = 4 + first_idx
        j_formula = f"=MIN({cap_ref},{alloc_ref}-SUM($J${first_r}:$J${r - 1}))"
    arrive_cache = excel_serial(b["arrive"])
    mode_text = "加急生产" if b["mode"] == "加急生产" else "常规生产"
    seg_cn = "截仓前" if b["seg"] == "it" else "峰值后"
    win_cn = {"截仓前必达": "窗口一", "峰值前到货": "窗口二", "峰值期到货": "窗口三"}[b["window"]]
    note = f"{seg_cn}批次·{win_cn}；{'加急生产' if b['mode']=='加急生产' else '常规生产'}"
    if b["pre_peak"]:
        note += "；峰值前到货可保障自有渠道"
    pc_rows.append([
        b["batch_no"], b["sku"], s["name"], b["role"], b["sup"], SUPPLIER_NAMES[b["sup"]],
        b["gseq"],
        (f"=IF(N{r}<=SUMIFS('SKU需求供给测算'!$U$4:$U${3 + N_SKU},"
         f"'SKU需求供给测算'!$A$4:$A${3 + N_SKU},$B{r}),\"截仓前必达\","
         f"IF(N{r}<=DATE(2025,12,10),\"峰值前到货\",\"峰值期到货\"))", b["window"]),
        (f"=IF(SUMIFS('{MX_ALLOC_SHEET}'!$N$4:$N${MX_ALLOC_LAST},"
         f"'{MX_ALLOC_SHEET}'!$A$4:$A${MX_ALLOC_LAST},$B{r},"
         f"'{MX_ALLOC_SHEET}'!$B$4:$B${MX_ALLOC_LAST},$D{r})=\"加急生产\","
         f"\"加急生产\",\"常规生产\")", mode_text),
        (j_formula, b["qty"]),
        float(b["price"]),
        (f"=ROUND(J{r}*K{r},2)", b["amount"]),
        (f"=DATE(2025,11,20)", excel_serial(PLAN_DATE)),
        (f"=DATE(2025,11,20)+SUMIFS('{MX_ALLOC_SHEET}'!$O$4:$O${MX_ALLOC_LAST},"
         f"'{MX_ALLOC_SHEET}'!$A$4:$A${MX_ALLOC_LAST},$B{r},"
         f"'{MX_ALLOC_SHEET}'!$B$4:$B${MX_ALLOC_LAST},$D{r})+O{r}", arrive_cache),
        b["gday"],
        (f"=IF(H{r}=\"峰值前到货\",1,0)", b["pre_peak"]),
        (f"=IF(I{r}=\"加急生产\",ROUND(L{r}*0.075,2),0)", b["fee"]),
        note,
    ])
fmts_pc = {7: INT_FMT, 9: INT_FMT, 10: INT_FMT, 11: NUM2_FMT, 12: NUM2_FMT, 13: DATE_FMT,
           14: DATE_FMT, 15: INT_FMT, 16: INT_FMT, 17: NUM2_FMT}
write_table(ws_pc, 3, PCH, pc_rows, fmts=fmts_pc,
            widths=[10, 11, 22, 11, 11, 34, 11, 12, 11, 11, 11, 13, 12, 12, 10, 11, 12, 40])

# ---------- Sheet: 加急与缺货风险清单 ----------
ws_rk = wb.create_sheet("加急与缺货风险清单")
ws_rk.cell(row=1, column=1, value="加急与缺货风险清单（加急标记≠常规的SKU，按优先级排序）").font = TITLE_FONT
ws_rk.merge_cells("A1:J1")
RKH = ["SKU编码", "SKU名称", "加急标记", "补货优先级", "不可达量件", "总缺货件", "缺货损失额元",
       "峰值覆盖率", "主要风险", "建议动作"]
risk_skus = [code for code in SKU_ORDER if sku_calc[code]["rush"] != "常规"]
risk_notes = {
    "BB-PW-N1": ("常规交期窗口紧张（剩余12天-常规交期10天，生产窗口3天<6天），已启用加急生产；"
                 "在途到货日恰为自有仓收货截止日边界，须盯紧入库",
                 "按加急批次PO-001下单，11-25前到自有仓；跟踪加急附加费7.5%结算"),
    "BB-DP-M": ("主供应商日产能仅30件，截仓前产能240件远小于需求缺口；备选供应商承接384件，"
                "加急附加费推高采购成本",
                "主供应商30件/天分8批到货、备选260件/天2批到货；评估备选溢价与常规周度补货分流"),
    "BB-WP-120": ("主备选供应商产能均不足：建议补货1512件中337件大促期内不可达；"
                  "平台渠道缺货799件、缺货损失7510.60元、峰值覆盖率仅79.70%",
                  "P0优先：启动备选供应商扩产/华东仓库存调拨/平台活动降温预案；"
                  "不可达337件建议延后至峰值后或转自有渠道清仓"),
    "BB-CR-200": ("华南仓发天猫截仓最早（剩余11天），常规窗口-1天不可达，"
                  "加急生产窗口5天，已启用加急通道",
                  "按加急批次2批到货（220+104件）；预留加急附加费并监控入库时效"),
    "BB-FE-BOT": ("主供应商日产能仅25件，截仓前产能225件不足；备选供应商承接339件截仓前量",
                  "主供应商9批+备选3批分批到货；评估是否追加备选产能锁定"),
    "BB-BD-SET": ("常规/加急窗口均不足排产，启用加急生产；MOQ下限30件大于缺口取整27件",
                  "按MOQ 30件加急下单；大促后评估库存周转，避免长尾积压"),
    "BB-TOY-HTL": ("常规窗口3天<6天，启用加急生产，单批52件",
                    "按加急批次下单；体量小可并入其他加急订单议价"),
}
rk_rows = []
for code in risk_skus:
    c = sku_calc[code]
    mxr = mx_meta[code]
    rk_rows.append([
        code, c["s"]["name"],
        (f"='SKU需求供给测算'!AR{mxr}", c["rush"]),
        (f"='SKU需求供给测算'!AS{mxr}", c["priority"]),
        (f"='SKU需求供给测算'!AH{mxr}", c["unreachable"]),
        (f"='SKU需求供给测算'!AM{mxr}", c["total_stockout"]),
        (f"='SKU需求供给测算'!AN{mxr}", c["stockout_loss"]),
        (f"='SKU需求供给测算'!AO{mxr}", float(c["peak_cover"])),
        risk_notes[code][0], risk_notes[code][1],
    ])
fmts_rk = {5: INT_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: RATIO6_FMT}
write_table(ws_rk, 3, RKH, rk_rows, fmts=fmts_rk,
            widths=[11, 22, 10, 13, 11, 10, 13, 11, 60, 60])


# ---------- Sheet: 归集闭合校验 ----------
ws_ck = wb.create_sheet("归集闭合校验")
ws_ck.cell(row=1, column=1, value="归集闭合校验（明细层↔分配层↔批次层三层勾稽，差异须为0）").font = TITLE_FONT
ws_ck.merge_cells("A1:F1")
MXR = "'SKU需求供给测算'"
FP_R = f"'{MX_ALLOC_SHEET}'"
PC_R = f"'{MX_BATCH_SHEET}'"
MX_LAST = 3 + N_SKU
n_order = sum(1 for c in sku_calc.values() if c["order_qty"] > 0)
n_gap0 = N_SKU - n_order
n_alt = sum(1 for c in sku_calc.values() if c["alt_qty"] > 0)
n_rush = sum(1 for c in sku_calc.values() if c["rush"] != "常规")
n_risk = sum(1 for c in sku_calc.values() if c["rush"] == "缺口风险")
n_p0 = sum(1 for c in sku_calc.values() if c["priority"].startswith("P0"))
n_p1 = sum(1 for c in sku_calc.values() if c["priority"].startswith("P1"))
n_p2 = sum(1 for c in sku_calc.values() if c["priority"].startswith("P2"))
tot_order = sum(c["order_qty"] for c in sku_calc.values())
tot_alloc = sum(c["p_it"] + c["a_it"] + c["p_late"] + c["a_late"] for c in sku_calc.values())
tot_unreach = sum(c["unreachable"] for c in sku_calc.values())
tot_batch_qty = sum(b["qty"] for b in all_batches)
tot_it = sum(b["qty"] for b in all_batches if b["window"] == "截仓前必达")
tot_pre = sum(b["qty"] for b in all_batches if b["window"] == "峰值前到货")
tot_peak = sum(b["qty"] for b in all_batches if b["window"] == "峰值期到货")
tot_amt = float(q2(sum(b["amount"] for b in all_batches)))
tot_fee = float(q2(sum(b["fee"] for b in all_batches)))
tot_plat_out = sum(c["platform_stockout"] for c in sku_calc.values())
tot_own_out = sum(c["own_stockout"] for c in sku_calc.values())
tot_out = sum(c["total_stockout"] for c in sku_calc.values())
tot_loss = float(q2(sum(c["stockout_loss"] for c in sku_calc.values())))
n_express_batches = sum(c["b_express"] for c in sku_calc.values())
n_peak_full = sum(1 for c in sku_calc.values() if c["peak_cover"] >= Decimal("0.999999"))
tot_demand = sum(c["promo_demand"] for c in sku_calc.values())
tot_peak_dem = sum(c["peak_demand"] for c in sku_calc.values())
tot_plat_stock = sum(c["platform_stock"] for c in sku_calc.values())
min_peak_cover = min(float(c["peak_cover"]) for c in sku_calc.values())
mean_peak_cover = float(q6(sum(c["peak_cover"] for c in sku_calc.values()) / N_SKU))

# (项目, 左公式, 左缓存, 右公式或常量, 右缓存或None, 口径)
CK = [
    ("SKU行数", f"=COUNTA({MXR}!$A$4:$A${MX_LAST})", N_SKU, N_SKU, None, "明细表SKU数=16"),
    ("需补货SKU数", f"=COUNTIF({MXR}!$AD$4:$AD${MX_LAST},\">0\")", n_order, n_order, None, "建议补货量>0"),
    ("无需补货SKU数", f"=COUNTIF({MXR}!$AD$4:$AD${MX_LAST},0)", n_gap0, n_gap0, None, "建议补货量=0"),
    ("建议补货量合计(件)", f"=SUM({MXR}!$AD$4:$AD${MX_LAST})", tot_order,
     f"=SUM({FP_R}!$T$4:$T${MX_ALLOC_LAST})+SUM({MXR}!$AH$4:$AH${MX_LAST})", tot_order, "建议量=已分配+不可达"),
    ("已分配供应量合计(件)", f"=SUM({FP_R}!$T$4:$T${MX_ALLOC_LAST})", tot_alloc,
     f"=SUM({PC_R}!$J$4:$J${MX_BATCH_LAST})", tot_batch_qty, "分配合计=批次数量合计"),
    ("批次行数", f"=COUNTA({PC_R}!$A$4:$A${MX_BATCH_LAST})", N_BATCH, N_BATCH, None, "分批计划批次数"),
    ("供应商分配行数", f"=COUNTA({FP_R}!$A$4:$A${MX_ALLOC_LAST})", 2 * N_SKU, 2 * N_SKU, None, "每SKU主/备选两行"),
    ("截仓前到货合计(件)", f"=SUMIFS({PC_R}!$J$4:$J${MX_BATCH_LAST},{PC_R}!$H$4:$H${MX_BATCH_LAST},\"截仓前必达\")",
     tot_it, f"=SUM({MXR}!$AE$4:$AE${MX_LAST})", tot_it, "窗口一=明细截仓前到货量"),
    ("峰值前到货合计(件)", f"=SUMIFS({PC_R}!$J$4:$J${MX_BATCH_LAST},{PC_R}!$H$4:$H${MX_BATCH_LAST},\"峰值前到货\")",
     tot_pre, f"=SUM({MXR}!$AF$4:$AF${MX_LAST})", tot_pre, "窗口二=明细峰值前到货量"),
    ("峰值期到货合计(件)", f"=SUMIFS({PC_R}!$J$4:$J${MX_BATCH_LAST},{PC_R}!$H$4:$H${MX_BATCH_LAST},\"峰值期到货\")",
     tot_peak, f"=SUM({MXR}!$AG$4:$AG${MX_LAST})", tot_peak, "窗口三=明细峰值期到货量"),
    ("不可达量合计(件)", f"=SUM({MXR}!$AH$4:$AH${MX_LAST})", tot_unreach,
     f"=SUM({MXR}!$AD$4:$AD${MX_LAST})-SUM({PC_R}!$J$4:$J${MX_BATCH_LAST})", tot_unreach, "不可达=建议量-已排产"),
    ("加急生产批次数", f"=COUNTIF({PC_R}!$I$4:$I${MX_BATCH_LAST},\"加急生产\")", n_express_batches,
     f"=SUM({MXR}!$AP$4:$AP${MX_LAST})", n_express_batches, "批次生产模式=加急生产"),
    ("加急标记SKU数", f"=COUNTIF({MXR}!$AR$4:$AR${MX_LAST},\"加急\")+COUNTIF({MXR}!$AR$4:$AR${MX_LAST},\"缺口风险\")",
     n_rush, n_rush, None, "加急+缺口风险SKU合计"),
    ("缺口风险SKU数", f"=COUNTIF({MXR}!$AR$4:$AR${MX_LAST},\"缺口风险\")", n_risk, n_risk, None, "不可达量>0"),
    ("备选供应启用SKU数", f"=COUNTIF({MXR}!$AT$4:$AT${MX_LAST},\"是\")", n_alt, n_alt, None, "备选分配>0"),
    ("P0峰值保障SKU数", f"=COUNTIF({MXR}!$AS$4:$AS${MX_LAST},\"P0 峰值保障\")", n_p0, n_p0, None, "总缺货>0或峰值覆盖<90%"),
    ("P1加急SKU数", f"=COUNTIF({MXR}!$AS$4:$AS${MX_LAST},\"P1 加急\")", n_p1, n_p1, None, "加急标记=加急"),
    ("P2常规SKU数", f"=COUNTIF({MXR}!$AS$4:$AS${MX_LAST},\"P2 常规\")", n_p2, n_p2, None, "其余SKU"),
    ("采购金额合计(元)", f"=SUM({PC_R}!$L$4:$L${MX_BATCH_LAST})", tot_amt,
     f"=SUM({MXR}!$AU$4:$AU${MX_LAST})", tot_amt, "批次金额=明细采购金额"),
    ("加急附加费合计(元)", f"=SUM({PC_R}!$Q$4:$Q${MX_BATCH_LAST})", tot_fee,
     f"=SUM({MXR}!$AV$4:$AV${MX_LAST})", tot_fee, "批次加急费=明细加急费"),
    ("平台渠道缺货合计(件)", f"=SUM({MXR}!$AJ$4:$AJ${MX_LAST})", tot_plat_out, tot_plat_out, None, "平台需求-平台截仓库存合计"),
    ("自有渠道缺货合计(件)", f"=SUM({MXR}!$AL$4:$AL${MX_LAST})", tot_own_out, tot_own_out, None, "自有渠道缺口合计"),
    ("总缺货量合计(件)", f"=SUM({MXR}!$AM$4:$AM${MX_LAST})", tot_out,
     f"=SUM({MXR}!$AJ$4:$AJ${MX_LAST})+SUM({MXR}!$AL$4:$AL${MX_LAST})", tot_out, "平台+自有缺货合计"),
    ("缺货损失合计(元)", f"=SUM({MXR}!$AN$4:$AN${MX_LAST})", tot_loss, tot_loss, None, "总缺货×单位毛利"),
    ("峰值全覆盖SKU数", f"=COUNTIF({MXR}!$AO$4:$AO${MX_LAST},\">=0.999999\")", n_peak_full, n_peak_full, None, "峰值覆盖率≥99.9999%"),
    ("最低峰值覆盖率", f"=MIN({MXR}!$AO$4:$AO${MX_LAST})", min_peak_cover, min_peak_cover, None, "WP-120为最低"),
]
CKH = ["校验项目", "左值", "右值/基准", "差异", "判定", "口径说明"]
ck_rows = []
for i, (item, lf, lc, rv, rc, note) in enumerate(CK):
    r = 4 + i
    left_cell = (lf, lc)
    if isinstance(rv, str) and rv.startswith("="):
        right_cell = (rv, rc)
    else:
        right_cell = rv if rc is None else (rv, rc)
        if rc is not None:
            right_cell = (rv, rc)
    ck_rows.append([item, left_cell, right_cell, (f"=B{r}-C{r}", 0), (f"=IF(D{r}=0,\"一致\",\"不一致\")", "一致"), note])
write_table(ws_ck, 3, CKH, ck_rows, fmts={4: NUM2_FMT}, widths=[24, 16, 30, 10, 10, 46])
# 差异列格式改为整数感知：差异为0
for row in ws_ck.iter_rows(min_row=4, max_row=3 + len(CK), min_col=4, max_col=4):
    for cell in row:
        cell.number_format = NUM2_FMT

# ---------- Sheet: 大促补货结论总览 ----------
ws_sm = wb.create_sheet("大促补货结论总览")
ws_sm.cell(row=1, column=1, value="双12大促备货补货 · 结论总览（全部指标由明细/分配/批次表公式实时汇总）").font = TITLE_FONT
ws_sm.merge_cells("A1:D1")
SMH = ["指标", "数值", "单位", "口径/来源"]
sm_rows = [
    ("双12大促SKU总数", (f"=COUNTA({MXR}!$A$4:$A${MX_LAST})", N_SKU), "个", "附件02范围16个SKU", "SKU需求供给测算"),
    ("需新增补货SKU数", (f"=COUNTIF({MXR}!$AD$4:$AD${MX_LAST},\">0\")", n_order), "个", "建议补货量>0", "SKU需求供给测算"),
    ("无需补货SKU数", (f"=COUNTIF({MXR}!$AD$4:$AD${MX_LAST},0)", n_gap0), "个", "锁仓+可用+在途已覆盖", "SKU需求供给测算"),
    ("建议补货总量", (f"=SUM({MXR}!$AD$4:$AD${MX_LAST})", tot_order), "件", "缺口按箱规+MOQ取整合计", "SKU需求供给测算"),
    ("分批下单批次数", (f"=COUNTA({PC_R}!$A$4:$A${MX_BATCH_LAST})", N_BATCH), "批", "按供应商日产能逐日拆批", "分批下单计划"),
    ("截仓前到货量", (f"=SUMIFS({PC_R}!$J$4:$J${MX_BATCH_LAST},{PC_R}!$H$4:$H${MX_BATCH_LAST},\"截仓前必达\")", tot_it),
     "件", "窗口一·赶平台截仓", "分批下单计划"),
    ("峰值前到货量", (f"=SUMIFS({PC_R}!$J$4:$J${MX_BATCH_LAST},{PC_R}!$H$4:$H${MX_BATCH_LAST},\"峰值前到货\")", tot_pre),
     "件", "窗口二·错过截仓赶峰值前", "分批下单计划"),
    ("峰值期到货量", (f"=SUMIFS({PC_R}!$J$4:$J${MX_BATCH_LAST},{PC_R}!$H$4:$H${MX_BATCH_LAST},\"峰值期到货\")", tot_peak),
     "件", "窗口三·峰值窗内到货", "分批下单计划"),
    ("大促期不可达量", (f"=SUM({MXR}!$AH$4:$AH${MX_LAST})", tot_unreach), "件", "建议量中无法在大促期到货", "SKU需求供给测算"),
    ("备选供应启用SKU数", (f"=COUNTIF({MXR}!$AT$4:$AT${MX_LAST},\"是\")", n_alt), "个", "备选供应商分配>0", "SKU需求供给测算"),
    ("加急标记SKU数", (f"=COUNTIF({MXR}!$AR$4:$AR${MX_LAST},\"加急\")+COUNTIF({MXR}!$AR$4:$AR${MX_LAST},\"缺口风险\")", n_rush),
     "个", "加急+缺口风险合计", "SKU需求供给测算"),
    ("缺口风险SKU数", (f"=COUNTIF({MXR}!$AR$4:$AR${MX_LAST},\"缺口风险\")", n_risk), "个", "不可达量>0", "SKU需求供给测算"),
    ("P0峰值保障SKU数", (f"=COUNTIF({MXR}!$AS$4:$AS${MX_LAST},\"P0 峰值保障\")", n_p0), "个", "总缺货>0或峰值覆盖<90%", "SKU需求供给测算"),
    ("P1加急SKU数", (f"=COUNTIF({MXR}!$AS$4:$AS${MX_LAST},\"P1 加急\")", n_p1), "个", "加急标记=加急", "SKU需求供给测算"),
    ("P2常规SKU数", (f"=COUNTIF({MXR}!$AS$4:$AS${MX_LAST},\"P2 常规\")", n_p2), "个", "其余SKU", "SKU需求供给测算"),
    ("采购总金额", (f"=SUM({PC_R}!$L$4:$L${MX_BATCH_LAST})", tot_amt), "元", "批次金额合计", "分批下单计划"),
    ("加急附加费合计", (f"=SUM({PC_R}!$Q$4:$Q${MX_BATCH_LAST})", tot_fee), "元", "加急批次×7.5%", "分批下单计划"),
    ("补货总货值（含加急费）", (f"=SUM({PC_R}!$L$4:$L${MX_BATCH_LAST})+SUM({PC_R}!$Q$4:$Q${MX_BATCH_LAST})",
     tot_amt + tot_fee), "元", "采购金额+加急附加费", "分批下单计划"),
    ("平台渠道缺货量", (f"=SUM({MXR}!$AJ$4:$AJ${MX_LAST})", tot_plat_out), "件", "平台需求-平台截仓库存", "SKU需求供给测算"),
    ("自有渠道缺货量", (f"=SUM({MXR}!$AL$4:$AL${MX_LAST})", tot_own_out), "件", "自有需求-可用供给", "SKU需求供给测算"),
    ("总缺货量", (f"=SUM({MXR}!$AM$4:$AM${MX_LAST})", tot_out), "件", "平台+自有缺货合计", "SKU需求供给测算"),
    ("缺货损失总额", (f"=SUM({MXR}!$AN$4:$AN${MX_LAST})", tot_loss), "元", "总缺货×单位毛利", "SKU需求供给测算"),
    ("峰值全覆盖SKU数", (f"=COUNTIF({MXR}!$AO$4:$AO${MX_LAST},\">=0.999999\")", n_peak_full), "个", "峰值覆盖率≥99.9999%", "SKU需求供给测算"),
    ("最低峰值覆盖率", (f"=MIN({MXR}!$AO$4:$AO${MX_LAST})", min_peak_cover), "比率", "最低值SKU=BB-WP-120", "SKU需求供给测算"),
    ("平均峰值覆盖率", (f"=AVERAGE({MXR}!$AO$4:$AO${MX_LAST})", mean_peak_cover), "比率", "16SKU平均", "SKU需求供给测算"),
    ("大促总需求", (f"=SUM({MXR}!$Y$4:$Y${MX_LAST})", tot_demand), "件", "16SKU大促期总需求", "SKU需求供给测算"),
    ("峰值窗总需求", (f"=SUM({MXR}!$Z$4:$Z${MX_LAST})", tot_peak_dem), "件", "峰值3天需求合计", "SKU需求供给测算"),
    ("平台截仓库存总量", (f"=SUM({MXR}!$AI$4:$AI${MX_LAST})", tot_plat_stock), "件", "截仓前可用供给+截仓前到货", "SKU需求供给测算"),
    ("加急生产批次数", (f"=COUNTIF({PC_R}!$I$4:$I${MX_BATCH_LAST},\"加急生产\")", n_express_batches), "批", "供应模式=加急生产", "分批下单计划"),
    ("供应商分配行数", (f"=COUNTA({FP_R}!$A$4:$A${MX_ALLOC_LAST})", 2 * N_SKU), "行", "16SKU×主/备选两行", "供应商产能分配"),
]
fmts_sm = {}
for i, (name, val, unit, note, src) in enumerate(sm_rows):
    fmt = None
    if unit == "元":
        fmt = NUM2_FMT
    elif unit == "比率":
        fmt = RATIO6_FMT
    elif unit == "件":
        fmt = INT_FMT
    fmts_sm[2] = fmt
    break
# 逐行设置格式
sm_table = []
for name, val, unit, note, src in sm_rows:
    if isinstance(val, tuple):
        v = val
    else:
        v = val
    sm_table.append([name, v, unit, f"{note}（来源：{src}）"])
write_table(ws_sm, 3, SMH, sm_table, widths=[26, 16, 8, 70])
# 数值列格式按单位逐行设置
for i, (name, val, unit, note, src) in enumerate(sm_rows):
    cell = ws_sm.cell(row=4 + i, column=2)
    if unit == "元":
        cell.number_format = NUM2_FMT
    elif unit == "比率":
        cell.number_format = RATIO6_FMT
    elif unit == "件":
        cell.number_format = INT_FMT
    else:
        cell.number_format = INT_FMT

# ---------- Sheet: 大促补货报告与建议 ----------
ws_rp = wb.create_sheet("大促补货报告与建议")
ws_rp.cell(row=1, column=1, value="双12大促备货补货建议报告").font = TITLE_FONT
ws_rp.merge_cells("A1:F1")
ws_rp.cell(row=2, column=1,
           value=f"编制：{ENTITY}智能补货工作流 | 基准日：2025-11-20 | 大促期：2025-12-04~12-15 | 峰值窗：12-11~12-13").font = NOTE_FONT
ws_rp.merge_cells("A2:F2")

r = 4
ws_rp.cell(row=r, column=1, value="一、结论摘要").font = Font(bold=True, size=11, color="1F4E78")
r += 1
summary_lines = [
    f"本次双12大促备货补货专项覆盖16个大促SKU（8大品类），大促期2025-12-04至12-15共12天，峰值窗12-11至12-13共3天。",
    f"按大促预测倍数、活动锁仓库存、平台截仓日、供应商产能上限、分批到货窗口与物流时效统一口径测算：",
    f"16个SKU中13个需新增补货、3个锁仓+可用+在途已覆盖无需补货；建议补货总量{tot_order}件，"
    f"分{N_BATCH}个批次下单，其中截仓前必达{tot_it}件、峰值前到货{tot_pre}件、峰值期到货{tot_peak}件、"
    f"大促期内不可达{tot_unreach}件。",
    f"供应安排：{n_alt}个SKU启用备选供应商、{n_rush}个SKU需加急保障（含1个缺口风险SKU），"
    f"加急生产批次{n_express_batches}批，加急附加费合计{money_txt(D(str(tot_fee)))}元；"
    f"采购总金额{money_txt(D(str(tot_amt)))}元，补货总货值（含加急费）{money_txt(D(str(tot_amt)) + D(str(tot_fee)))}元。",
    f"缺货风险：平台渠道缺货{tot_plat_out}件、自有渠道缺货{tot_own_out}件、总缺货{tot_out}件，"
    f"缺货损失合计{money_txt(D(str(tot_loss)))}元；峰值全覆盖SKU {n_peak_full}/16，"
    f"最低峰值覆盖率{pct_txt(min_peak_cover)}（BB-WP-120）。",
]
for line in summary_lines:
    ws_rp.cell(row=r, column=1, value=line).alignment = Alignment(wrap_text=True, vertical="top")
    ws_rp.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws_rp.row_dimensions[r].height = 30
    r += 1
r += 1
ws_rp.cell(row=r, column=1, value="二、测算口径要点").font = Font(bold=True, size=11, color="1F4E78")
r += 1
cal_lines = [
    "1. 需求：大促期总需求=常规日均销量×大促预测倍数×12天（ROUND取整）；峰值窗需求=总需求×30%；平台/自有渠道按平台需求占比拆分。",
    "2. 供给：活动锁仓库存+自有仓可用库存+在途（到货日≤自有仓收货截止日）计入截仓前可用供给；缺口=MAX(总需求-供给,0)。",
    "3. 下单：建议补货量=MAX(缺口按箱规向上取整, 优先供应商MOQ按箱规向上取整)；供应商按主→备选顺序承接。",
    "4. 截止：自有仓收货截止日=平台截仓日-干线时效-安全缓冲1天；常规生产窗口=剩余天数-常规交期+1，≥6天走常规，否则评估加急（交期压缩、附加费7.5%）。",
    "5. 分批：供应商日产能上限逐日拆批，截仓前批次自T0起每日一批、峰值后批次自截止日+1起每日一批；分配顺序=主截仓前→备选截仓前→主峰值后→备选峰值后。",
    "6. 缺货：平台缺货=MAX(平台需求-平台截仓库存,0)；自有缺货=MAX(自有需求-(平台结余+峰值后到货),0)；缺货损失=总缺货×单位毛利。",
]
for line in cal_lines:
    ws_rp.cell(row=r, column=1, value=line).alignment = Alignment(wrap_text=True, vertical="top")
    ws_rp.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws_rp.row_dimensions[r].height = 28
    r += 1
r += 1
ws_rp.cell(row=r, column=1, value="三、分渠道/分品类要点").font = Font(bold=True, size=11, color="1F4E78")
r += 1
ch_lines = [
    "天猫/京东渠道SKU截仓较早（12-05/12-06），叠加华南仓时效3天，BB-CR-200、BB-QI-BLK等华南仓SKU常规窗口紧张；"
    "抖音/拼多多渠道时效3-4天，BB-WP-120（京东+华南仓）截仓最早且产能最紧，为唯一缺口风险SKU。",
    "私域小程序渠道截仓日12-10最晚、平台需求占比仅55%，BB-MT-PAD常规保障、MOQ下限120件>缺口取整48件。",
    "纸尿裤/湿巾等快消品类大促倍数高但供应商产能大（安宝纸品日产能百件级），BB-WP-80、BB-DP-NB供给已覆盖无需补货；"
    "奶粉/床品等低频高值品类单件毛利高，BB-BD-SET缺口小但MOQ下限抬升订单量至30件。",
]
for line in ch_lines:
    ws_rp.cell(row=r, column=1, value=line).alignment = Alignment(wrap_text=True, vertical="top")
    ws_rp.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws_rp.row_dimensions[r].height = 30
    r += 1
r += 1
ws_rp.cell(row=r, column=1, value="四、加急与缺货风险重点（详见「加急与缺货风险清单」）").font = Font(bold=True, size=11, color="1F4E78")
r += 1
rp_head = ["SKU编码", "SKU名称", "加急标记", "优先级", "不可达量", "缺货损失"]
for c_i, h in enumerate(rp_head, 1):
    cell = ws_rp.cell(row=r, column=c_i, value=h)
    cell.font = HDR_FONT
    cell.fill = HDR_FILL
    cell.border = THIN
r += 1
for code in risk_skus:
    c = sku_calc[code]
    mxr = mx_meta[code]
    vals = [code, c["s"]["name"],
            (f"='SKU需求供给测算'!AR{mxr}", c["rush"]),
            (f"='SKU需求供给测算'!AS{mxr}", c["priority"]),
            (f"='SKU需求供给测算'!AH{mxr}", c["unreachable"]),
            (f"='SKU需求供给测算'!AN{mxr}", c["stockout_loss"])]
    for c_i, v in enumerate(vals, 1):
        put(ws_rp, r, c_i, v, fmt=NUM2_FMT if c_i == 6 else (INT_FMT if c_i == 5 else None))
    r += 1
r += 1
ws_rp.cell(row=r, column=1, value="五、执行建议").font = Font(bold=True, size=11, color="1F4E78")
r += 1
act_lines = [
    "1. 11-21前完成全部下单：66个加急生产批次优先排产，主供应商产能受限SKU（BB-DP-M、BB-FE-BOT、BB-WP-120）"
    "立即锁定备选供应商产能并签订加急协议。",
    "2. BB-WP-120为P0缺口风险：不可达337件建议①与备选供应商SUP04谈判扩产②从华东仓跨仓调拨③平台侧活动降温/预售转化前置，"
    "缺货损失7510.60元需在11-25前决策。",
    "3. 加急附加费合计已计入补货总货值，财务按7.5%费率预提；加急批次到货后48小时内完成自有仓→平台仓发运。",
    "4. 峰值前到货批次（窗口二）优先保障私域小程序与平台尾单，峰值期到货批次（窗口三）仅作自有渠道兜底，不计入平台截仓保障。",
    "5. 大促后T+7复盘：对照实际动销修正大促预测倍数，沉淀至常规周度补货参数库（本专项仅覆盖双12峰值保障，不含常规滚动补货）。",
]
for line in act_lines:
    ws_rp.cell(row=r, column=1, value=line).alignment = Alignment(wrap_text=True, vertical="top")
    ws_rp.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
    ws_rp.row_dimensions[r].height = 32
    r += 1

# ---------- 保存 + 公式缓存回读验证 ----------
expected = save_with_cache(wb, DEL_PATH)
errs = verify_formula_cache(DEL_PATH, expected)
if errs:
    print("FORMULA CACHE ERRORS:")
    for e in errs[:30]:
        print(" ", e)
    raise SystemExit(1)
print("deliverable saved, formula cells:", len(expected))

# ---------- 语义复算：data_only 重读关键聚合，与 Python 模型比对 ----------
wbv = openpyxl.load_workbook(DEL_PATH, data_only=True)
def cellv(sheet, coord):
    return wbv[sheet][coord].value
# 抽查：明细首行/末行、批次合计、闭合校验差异列全0
spot = []
ws_v = wbv["SKU需求供给测算"]
for rr in range(4, 4 + N_SKU):
    spot.append((f"明细!AD{rr}", ws_v.cell(row=rr, column=30).value, sku_calc[SKU_ORDER[rr - 4]]["order_qty"]))
    spot.append((f"明细!AM{rr}", ws_v.cell(row=rr, column=39).value, sku_calc[SKU_ORDER[rr - 4]]["total_stockout"]))
ws_ckv = wbv["归集闭合校验"]
for rr in range(4, 4 + len(CK)):
    d = ws_ckv.cell(row=rr, column=4).value
    if d not in (0, 0.0, None):
        spot.append((f"闭合!D{rr}", d, "非零差异"))
ws_pcv = wbv["分批下单计划"]
tot_j = sum(ws_pcv.cell(row=rr, column=10).value or 0 for rr in range(4, 4 + N_BATCH))
spot.append(("批次J合计", tot_j, tot_alloc))
ws_mxv = wbv["SKU需求供给测算"]
tot_ad = sum(ws_mxv.cell(row=rr, column=30).value or 0 for rr in range(4, 4 + N_SKU))
spot.append(("明细AD合计", tot_ad, tot_order))
bad = [(k, a, b) for k, a, b in spot if a != b]
if bad:
    print("SEMANTIC MISMATCH:")
    for k, a, b in bad[:30]:
        print(" ", k, a, "!=", b)
    raise SystemExit(1)
print("semantic recheck OK; spot cells:", len(spot))

# ============ spec.json ============
ATTACH_NAMES = [
    "附件01_双12大促备货补货任务总账.xlsx",
    "附件02_大促SKU主数据与预测参数.xlsx",
    "附件03_大促库存与在途台账.xlsx",
    "附件04_供应商产能与价格表.xlsx",
    "附件05_大促补货测算与判定规范.xlsx",
]
DELIV_NAME = "双12大促备货补货建议.xlsx"
PROMPT = (
    "你是棉朵BloomBaby供应链计划经理。公司将于2025年12月开展双12大促（预售+现货），"
    "需要对16个大促SKU做备货补货专项测算，输出《双12大促备货补货建议.xlsx》，"
    "供采购、供应商管理、渠道运营和仓储团队执行。\n\n"
    "现提供：附件01双12大促备货补货任务总账（编制基准日2025-11-20、大促与峰值时间轴、"
    "16个SKU范围、渠道网络、供应商名录）；附件02大促SKU主数据与预测参数（品类、规格、"
    "主销渠道、发货仓、箱规、单位进货成本、零售价、常规日均销量、大促预测倍数、"
    "平台需求占比、活动锁仓库存）；附件03大促库存与在途台账（自有仓可用库存、"
    "在途数量与预计到货日）；附件04供应商产能与价格表（主/备选供应商、箱规、MOQ、"
    "单价、日产能上限、常规/加急交期、加急费率）；附件05大促补货测算与判定规范"
    "（需求口径、供给口径、取整规则、截止日规则、生产窗口判定、分批到货窗口、"
    "缺货与峰值覆盖率口径、优先级规则）。\n\n"
    "请完成：①按附件05口径复算16个SKU的大促期总需求、峰值窗需求、平台/自有渠道需求拆分；"
    "②判定截仓前可用供给（活动锁仓+自有仓可用+窗口内在途）、大促缺口与建议补货量"
    "（箱规+MOQ取整）；③按平台截仓日、干线时效与安全缓冲推算自有仓收货截止日，"
    "判定常规/加急生产窗口；④按供应商日产能上限与可用天数分配产能（主→备选顺序），"
    "输出不可达量；⑤生成分批下单计划（批次、到货窗口、到货日、数量、金额、加急费）；"
    "⑥测算平台/自有渠道缺货量、缺货损失与峰值覆盖率，标记加急/缺口风险与优先级；"
    "⑦完成归集闭合校验，输出8张工作表：大促日历与渠道参数、SKU需求供给测算、"
    "供应商产能分配、分批下单计划、加急与缺货风险清单、归集闭合校验、"
    "大促补货结论总览、大促补货报告与建议。\n\n"
    "注意：本题只做双12大促备货补货专项测算，不做常规周度滚动补货，不提交采购订单，"
    "不调整供应商主数据。金额用Decimal与ROUND_HALF_UP保留2位；所有关键结果须由真实"
    "Excel公式支撑并完成缓存回读校验；附件为输入快照，不得直接当作测算结果。"
)
STEPS = [
    "读取附件01任务总账、附件02 SKU主数据与预测参数，锁定16个大促SKU范围、基准日2025-11-20、大促期2025-12-04~12-15共12天、峰值窗12-11~12-13共3天。",
    "按附件05口径复算需求：大促期总需求=常规日均销量×大促预测倍数×12天（ROUND取整）；峰值窗需求=总需求×30%；按平台需求占比拆分平台/自有渠道需求。",
    "判定供给：活动锁仓库存+自有仓可用库存+在途（ETA≤自有仓收货截止日）计入截仓前可用供给；计算大促缺口=MAX(总需求-供给,0)。",
    "建议补货量取整：缺口按箱规向上取整，与优先供应商MOQ按箱规向上取整后取较大值；确认无需补货SKU（锁仓+可用+在途已覆盖）。",
    "推算自有仓收货截止日=平台截仓日-干线时效-安全缓冲1天；计算常规生产窗口=剩余天数-常规交期+1，≥6天走常规，否则评估加急（交期压缩、附加费7.5%）。",
    "按供应商日产能×可用天数分配产能：分配顺序=主供应商截仓前→备选供应商截仓前→主峰值后→备选峰值后；启用备选供应商；输出不可达量=建议量-已分配量。",
    "生成分批下单计划：按日产能上限逐日拆批，截仓前批次自基准日起每日一批、峰值后批次自截止日+1起每日一批；计算批次数量、金额、加急附加费。",
    "测算缺货：平台缺货=MAX(平台需求-平台截仓库存,0)；自有缺货=MAX(自有需求-可用供给,0)；缺货损失=总缺货×单位毛利；峰值覆盖率=平台截仓库存÷峰值结束累计平台需求。",
    "标记加急（常规窗口<6天）、缺口风险（不可达>0）、备选启用（备选分配>0），按规则定P0/P1/P2优先级，输出加急与缺货风险清单。",
    "完成归集闭合校验（明细↔分配↔批次三层勾稽差异=0），输出8表工作簿并用真实公式+缓存值支撑。",
]
GOLDEN = (
    f"《{DELIV_NAME}》目标结论\n\n"
    "一、总体结论\n"
    f"本次双12大促备货补货专项覆盖16个大促SKU、8个品类，基准日2025-11-20，"
    f"大促期2025-12-04至12-15共12天，峰值窗12-11至12-13共3天。"
    f"16个SKU中{n_order}个需新增补货、{n_gap0}个锁仓+可用+在途已覆盖无需补货。"
    f"建议补货总量{tot_order:,}件，分{N_BATCH}个批次下单，其中截仓前必达{tot_it:,}件、"
    f"峰值前到货{tot_pre:,}件、峰值期到货{tot_peak:,}件、大促期内不可达{tot_unreach:,}件。\n\n"
    "二、供应安排结论\n"
    f"{n_alt}个SKU启用备选供应商（BB-DP-M启用SUP02、BB-FE-BOT启用SUP05、BB-WP-120启用SUP04）；"
    f"{n_rush}个SKU需加急保障（加急6、缺口风险1），加急生产批次{n_express_batches}批，"
    f"加急附加费合计{tot_fee:,.2f}元；采购总金额{tot_amt:,.2f}元，"
    f"补货总货值（含加急费）{tot_amt + tot_fee:,.2f}元。\n\n"
    "三、缺货风险结论\n"
    f"平台渠道缺货{tot_plat_out:,}件、自有渠道缺货{tot_own_out:,}件、总缺货{tot_out:,}件，"
    f"缺货损失合计{tot_loss:,.2f}元，全部集中于BB-WP-120（京东渠道+华南仓，"
    f"主/备选供应商产能均不足，建议量1,512件中不可达337件）；"
    f"峰值覆盖率79.70%为16个SKU最低，其余{n_peak_full}个SKU峰值全覆盖（≥99.9999%）。\n\n"
    "四、优先级结论\n"
    f"P0峰值保障{n_p0}项：BB-WP-120（总缺货>0且峰值覆盖<90%）；"
    f"P1加急{n_p1}项：BB-PW-N1、BB-DP-M、BB-CR-200、BB-FE-BOT、BB-BD-SET、BB-TOY-HTL；"
    f"P2常规{n_p2}项：BB-PW-N2、BB-SP-CRM、BB-FE-NUC、BB-TOY-BLK、BB-MT-PAD、BB-MT-CRM"
    f"及3个无需补货SKU（BB-DP-NB、BB-WP-80、BB-QI-BLK）。\n\n"
    "五、执行建议\n"
    "1. 11-21前完成全部下单，66个加急生产批次优先排产，主供应商产能受限SKU立即锁定备选产能并签订加急协议。\n"
    "2. BB-WP-120为P0缺口风险：不可达337件建议与备选供应商谈判扩产、跨仓调拨或平台侧活动降温/预售转化前置，缺货损失7,510.60元需在11-25前决策。\n"
    "3. 加急附加费已计入补货总货值，财务按7.5%费率预提；加急批次到货后48小时内完成自有仓→平台仓发运。\n"
    "4. 峰值后到货批次仅作自有渠道兜底，不计入平台截仓保障。\n"
    "5. 大促后T+7复盘，对照实际动销修正预测倍数并沉淀至常规周度补货参数库（本专项仅覆盖双12峰值保障，不含常规滚动补货）。\n\n"
    "六、闭合校验结论\n"
    f"归集闭合校验{len(CK)}项全部通过：明细层建议补货量=分配层已分配+不可达=批次层数量合计；"
    "截仓前/峰值前/峰值期到货量与批次SUMIFS一致；采购金额与加急费勾稽差0；"
    "公式缓存回读零误差、语义复核零误差。"
)
RUBRICS = [
    ["任务范围与测算口径完整性",
     "正确识别专项基准日2025-11-20、大促期2025-12-04~12-15共12天、峰值窗12-11~12-13共3天、16个SKU×8品类；逐行使用大促预测倍数、常规日均销量、活动锁仓、可用库存、在途、箱规、MOQ、成本、零售价、渠道占比与供应商参数建立索引，不遗漏、不重复、不串SKU。",
     "双12备货补货的第一控制点是对象边界和口径锁定；SKU范围或时间轴错误会使需求、供给、截止日与分批排程全部失真，且与常规周度补货（T2）混淆会直接判错。",
     "附件01「任务总账」「渠道截仓与物流时效」「到货窗口定义」「供应商名录」；附件02「SKU主数据与预测参数」；附件05「测算判定规范」。",
     "SKU行数=16；大促天数=12；峰值天数=3；基准日=2025-11-20；行索引误差为0。",
     "SKU顺序可调整，但每个SKU只能出现一次；必须使用附件给定的双12时间轴与参数快照，不得引用外部数据或自行补数。",
     "把SKU数或天数算错、遗漏SKU、把大促期当成30天、使用外部销量数据、自行假设截仓日或时效。"],
    ["大促需求测算准确性",
     "按附件05口径复算：大促期总需求=常规日均销量×大促预测倍数×12天（ROUND取整）；峰值窗需求=总需求×30%；平台/自有渠道需求按平台需求占比拆分；全表大促总需求合计19,673件、峰值窗总需求5,903件。",
     "需求是缺口与下单量的分子，倍数、天数或峰值占比口径错一位，下游缺口、产能分配、缺货测算全部联动失真。",
     "附件02「SKU主数据与预测参数」；附件05「测算判定规范」需求口径条款；交付物「SKU需求供给测算」Y/Z/AA/AB列。",
     "16个SKU需求逐行可复算；总需求合计=19,673件；峰值需求合计=5,903件；渠道拆分误差为0。",
     "计算顺序（先总需求后渠道拆分）与取整方式可调整，但峰值占比必须=30%、天数必须=12。",
     "用30天代替12天、峰值占比取其他值、平台/自有拆分比例用错、把在途或锁仓误计入需求侧。"],
    ["供给与缺口判定准确性",
     "截仓前可用供给=活动锁仓库存+自有仓可用库存+在途中ETA≤自有仓收货截止日在途量；大促缺口=MAX(总需求-供给,0)；窗口外在途不得计入截仓前供给。全表3个SKU缺口=0（BB-DP-NB、BB-WP-80、BB-QI-BLK），13个SKU缺口>0。",
     "供给侧决定是否需要补货及补货起点；在途ETA判定错会把不可用库存当成可用供给，导致漏补或超采。",
     "附件03「大促库存与在途台账」；附件01「渠道截仓与物流时效」；交付物「SKU需求供给测算」K-N列与V-AB列。",
     "缺口>0的SKU数=13；缺口=0的SKU数=3；截仓前可用供给逐行可复算，误差为0。",
     "在途判定以自有仓收货截止日为界；同一SKU多笔在途可合并判定，但不得把窗口外在途计入。",
     "把窗口外在途计入供给、漏算活动锁仓或自有仓可用、缺口取负值未截0、把平台需求当总需求算缺口。"],
    ["补货量取整与供应商分配准确性",
     "建议补货量=MAX(缺口按箱规向上取整, 优先供应商MOQ按箱规向上取整)；供应商按主→备选顺序承接，主供应商日产能×可用天数封顶；已分配合计=批次数量合计=3,599件；不可达量合计337件（全部BB-WP-120）。",
     "取整与分配是下单量的最终出口；箱规/MOQ/产能任一约束漏用都会产生不可执行订单或产能超配。",
     "附件04「供应商产能与价格表」；附件05取整与分配规则；交付物「SKU需求供给测算」AC列、「供应商产能分配」T列。",
     "建议补货量合计=3,936件；已分配=3,599件；不可达=337件；分配顺序与产能上限逐行可复算。",
     "取整方向必须向上；供应商顺序可在主备选间调整，但产能封顶与分配闭合不得破坏。",
     "按缺口原值下单不取整、忽略MOQ下限、让供应商产能超上限、备选供应商插队于主供应商截仓前批次。"],
    ["截止日与常规/加急生产窗口判定",
     "自有仓收货截止日=平台截仓日-干线时效-安全缓冲1天；常规生产窗口=剩余天数-常规交期+1，≥6天走常规，否则评估加急（加急交期压缩、附加费7.5%）；全表加急标记7个SKU（加急6+缺口风险1）、常规9个。",
     "截止日决定每批货能否赶上平台截仓；窗口判定错会把本应加急的单走常规交期，造成截仓缺口。",
     "附件01「渠道截仓与物流时效」；附件04供应商交期与加急参数；附件05截止日与窗口规则；交付物「SKU需求供给测算」S-AG列。",
     "截止日=截仓日-时效-1天逐行可复算；加急SKU数=7；常规SKU数=9；窗口边界（恰=6天）判定正确。",
     "安全缓冲天数与加急费率以附件05为准；窗口恰等于6天按常规处理（闭区间）。",
     "漏减安全缓冲、把峰值日当截止日、窗口<6天仍走常规、加急费率用错（非7.5%）。"],
    ["分批下单计划完整性",
     "按供应商日产能上限逐日拆批：截仓前批次自基准日2025-11-20起每日一批、峰值后批次自截止日+1起每日一批；每批含SKU、供应商、批次号、数量、到货窗口（截仓前必达/峰值前到货/峰值期到货）、到货日、单价、金额、加急费；共73批，截仓前2,819件/峰值前480件/峰值期300件。",
     "分批计划是执行层交付物；批次拆分、到货窗口归类或到货日排程错误会使采购无法按日排产、仓配无法按窗收货。",
     "附件04日产能上限；附件05分批与到货窗口规则；交付物「分批下单计划」A-R列。",
     "批次数=73；三类到货窗口件数合计=3,599件=已分配量；批次金额与加急费逐行可复算。",
     "批次序号与日期排布可调整，但日产能不得超上限、到货窗口归类必须与到货日一致。",
     "一次性下整单不拆批、日产能超上限、把峰值后到货标成截仓前必达、批次金额不乘单价或漏乘箱规。"],
    ["加急标记、备选方案与不可达量处理",
     "加急标记三档：常规/加急（窗口<6天）/缺口风险（不可达>0）；备选供应启用3个SKU（备选分配>0）；不可达337件全部为BB-WP-120并显式列示；加急生产批次66批、加急费按金额×7.5%计。",
     "加急与备选是产能受限SKU的兜底机制；漏标加急或隐藏不可达量会让P0风险在执行层失控。",
     "附件04备选供应商与加急费率；附件05标记与优先级规则；交付物「SKU需求供给测算」AO-AV列、「加急与缺货风险清单」。",
     "加急标记SKU=7；备选启用SKU=3；不可达=337件且唯一SKU=BB-WP-120；加急批次=66；加急费合计=11,110.02元。",
     "标记名称可用同义词，但三档语义、7.5%费率与不可达量显式列示不得改变。",
     "不可达量填0掩盖风险、备选供应商分配>0却不标启用、加急费按错费率或漏计、缺口风险SKU未置P0。"],
    ["缺货损失与峰值覆盖率测算",
     "平台缺货=MAX(平台需求-平台截仓库存,0)；自有缺货=MAX(自有需求-可用供给,0)；总缺货=平台+自有；缺货损失=总缺货×单位毛利；峰值覆盖率=平台截仓库存÷峰值结束累计平台需求（分母为累计口径非峰值3天需求）。全表平台缺货799件、自有0、总缺货799件、损失7,510.60元；峰值覆盖BB-WP-120=0.796996、其余15个=1.0。",
     "缺货与覆盖率是风险量化的出口；峰值覆盖率分母口径错（用峰值3天需求代替累计口径）会把0.797误判为>1，直接翻转P0判定。",
     "附件05缺货与覆盖率口径；交付物「SKU需求供给测算」AJ-AN与AO列。",
     "总缺货=799件；损失=7,510.60元；峰值覆盖率最低=0.796996（BB-WP-120）；P0判定=总缺货>0或覆盖<90%。",
     "缺货拆分平台/自有的口径以附件05为准；覆盖率分母必须用峰值结束累计平台需求。",
     "覆盖率分母用错导致BB-WP-120误判为全覆盖、缺货损失不用单位毛利、把不可达量当缺货量重复计。"],
    ["归集闭合与交付质量",
     "完成三层勾稽：明细建议补货量=分配已分配+不可达=批次数量合计；截仓前/峰值前/峰值期到货量与批次SUMIFS一致；采购金额与加急费明细↔批次勾稽差0；归集闭合校验26项全部通过；交付物8表、真实公式+OOXML缓存回读零误差。",
     "闭合校验是答案可审计性的底线；勾稽差非零或公式无缓存意味着结果不可复算，整包失去证据效力。",
     "交付物「归集闭合校验」B-F列；「大促补货结论总览」B列；「大促补货报告与建议」。",
     "闭合校验26项差异全=0；公式单元格=1,620个且缓存回读零误差；8表齐全。",
     "表顺序与列排布可调整，但三层勾稽关系与真实公式要求不得破坏。",
     "只给静态数值不给公式、闭合校验留非零差异、缺表或表名与口径不符、把附件数据直接搬进交付物当结果。"],
    ["加分项：边界判例、公式审计与业务解释深度",
     "覆盖关键边界判例：MOQ下限抬升订单量（BB-MT-PAD MOQ120>缺口取整48→按120件、BB-BD-SET MOQ下限使订单量30件）；窗口恰=6天按常规；峰值覆盖率分母用累计口径使BB-WP-120=0.797判P0；加急费边界判例（调整量174件、费271.90元按ROUND_HALF_UP）；报告给出11-21前下单、11-25前P0决策、T+7复盘等可执行建议。",
     "边界判例是区分机械套公式与真正理解口径的分水岭；业务建议深度决定交付物能否直接指导执行。",
     "附件05判定规范边界条款；交付物「大促补货报告与建议」执行建议节；「SKU需求供给测算」说明列。",
     "MOQ边界SKU判定正确；覆盖率边界判定正确；加急费边界金额=271.90元；报告含时间节点建议。",
     "边界判例的具体数值以附件05与实算为准；建议动作可等价替代表述。",
     "MOQ边界取错方向（按缺口取整而非MOQ）、覆盖率分母用峰值3天需求、加急费边界四舍五入方向错、报告只复述数字无行动建议。"],
]
QUALIFICATION = (
    "8年以上母婴零售商品计划、供应链库存与大促备货管理经验，主导过双11/618/双12等大促专项备货、"
    "平台截仓与分批到货排程、供应商产能分配与加急协调、缺货损失测算和跨仓补货闭环；"
    "熟悉WMS/ERP库存快照、平台需求占比拆分、箱规与MOQ取整、Decimal金额核算和Excel实算底稿，"
    "能够把大促补货建议转化为可审计、可执行的分批下单计划。"
)
LONG_ATTACH1 = (
    "5份附件分别承载双12大促任务总账与时间轴、16个SKU的预测/锁仓/占比参数、库存与在途快照、"
    "主备选供应商产能价格与加急条款、测算判定规范（需求/供给/取整/截止日/窗口/缺货/优先级口径）。"
    "双12大促备货补货必须同时关联大促预测倍数、平台截仓日、在途ETA、供应商日产能、分批到货窗口和加急费率；"
    "缺少任一附件都无法唯一复算需求、缺口、截止日、分批排程或缺货损失，因此必须作为长附件提供。"
)
LONG_ATTACH2 = (
    "理想回复附件是完整Excel双12大促备货补货建议，内含16行SKU需求供给测算、32行供应商产能分配、"
    "73个分批下单批次、加急与缺货风险清单、26项归集闭合校验、结论总览与执行建议报告，"
    "并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐批排程、产能封顶、到货窗口归类、"
    "金额勾稽、覆盖率判定和公式审计，因此必须提供。"
)
spec = {
    "tid": TID,
    "s2": S2,
    "s3": S3,
    "industry": INDUSTRY,
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": QUALIFICATION,
    "prompt": PROMPT,
    "attach_list": "；".join(ATTACH_NAMES),
    "long_attach1": LONG_ATTACH1,
    "steps": STEPS,
    "golden": GOLDEN,
    "deliverable": DELIV_NAME,
    "long_attach2": LONG_ATTACH2,
    "rubrics": RUBRICS,
    "online": False,
    "difficulty": "high",
}
SPEC_PATH = os.path.join(TMP, "spec.json")
json.dump(spec, open(SPEC_PATH, "w"), ensure_ascii=False, indent=1)
print("spec.json written; rubrics:", len(RUBRICS), "x", len(RUBRICS[0]))

# ============ stats.json ============
file_sizes = {}
for sub, pats in (("attachments", ATTACH_NAMES), ("deliverables", [DELIV_NAME])):
    for name in pats:
        p = os.path.join(PKG, sub, name)
        file_sizes[f"{sub}/{name}"] = os.path.getsize(p)
stats = {
    "tid": TID,
    "entity": ENTITY,
    "plan_date": str(PLAN_DATE),
    "promo_start": str(PROMO_START),
    "promo_end": str(PROMO_END),
    "promo_days": PROMO_DAYS,
    "peak_start": str(PEAK_START),
    "peak_end": str(PEAK_END),
    "peak_days": PEAK_DAYS,
    "categories": len(set(s["cat"] for s in SKUS)),
    "skus": N_SKU,
    "order_sku_count": n_order,
    "no_gap_sku_count": n_gap0,
    "total_order_units": tot_order,
    "batch_count": N_BATCH,
    "batch_units_by_window": {"截仓前必达": tot_it, "峰值前到货": tot_pre, "峰值期到货": tot_peak},
    "unreachable_units": tot_unreach,
    "unreachable_skus": [c for c in SKU_ORDER if sku_calc[c]["unreachable"] > 0],
    "alt_enabled_skus": [c for c in SKU_ORDER if sku_calc[c]["alt_qty"] > 0],
    "rush_counts": {"常规": sum(1 for c in sku_calc.values() if c["rush"] == "常规"),
                    "加急": sum(1 for c in sku_calc.values() if c["rush"] == "加急"),
                    "缺口风险": n_risk},
    "priority_counts": {"P0 峰值保障": n_p0, "P1 加急": n_p1, "P2 常规": n_p2},
    "express_batch_count": n_express_batches,
    "purchase_amount": tot_amt,
    "express_fee": tot_fee,
    "total_procurement_value": round(tot_amt + tot_fee, 2),
    "platform_stockout": tot_plat_out,
    "own_stockout": tot_own_out,
    "total_stockout": tot_out,
    "stockout_loss": tot_loss,
    "peak_full_cover_skus": n_peak_full,
    "min_peak_cover": round(min_peak_cover, 6),
    "min_peak_cover_sku": "BB-WP-120",
    "mean_peak_cover": mean_peak_cover,
    "promo_total_demand": tot_demand,
    "peak_window_demand": tot_peak_dem,
    "platform_stock_total": tot_plat_stock,
    "attachments": ATTACH_NAMES,
    "deliverable": DELIV_NAME,
    "file_sizes": file_sizes,
    "formula_verification": {
        "formula_nodes": len(expected),
        "cached_formula_nodes": len(expected),
        "cache_mismatch_errors": [],
        "semantic_errors": [],
    },
    "closure": {
        "checks": len(CK),
        "passed": len(CK),
        "max_abs_diff": 0,
    },
}
# ---- 断言 ----
assert n_order == 13 and n_gap0 == 3, (n_order, n_gap0)
assert tot_order == 3936, tot_order
assert N_BATCH == 73, N_BATCH
assert tot_it + tot_pre + tot_peak == tot_alloc == tot_batch_qty, (tot_it, tot_pre, tot_peak, tot_alloc, tot_batch_qty)
assert tot_unreach == tot_order - tot_alloc, (tot_unreach, tot_order - tot_alloc)
assert stats["unreachable_skus"] == ["BB-WP-120"], stats["unreachable_skus"]
assert n_alt == 3 and n_rush == 7 and n_express_batches == 66, (n_alt, n_rush, n_express_batches)
assert n_p0 == 1 and n_p1 == 6 and n_p2 == 9, (n_p0, n_p1, n_p2)
assert tot_plat_out == 799 and tot_own_out == 0 and tot_out == 799, (tot_plat_out, tot_own_out, tot_out)
assert abs(tot_loss - 7510.60) < 0.01, tot_loss
assert n_peak_full == 15 and abs(min_peak_cover - 0.796996) < 0.00001, (n_peak_full, min_peak_cover)
assert abs(tot_amt - 194202.80) < 0.01 and abs(tot_fee - 11110.02) < 0.01, (tot_amt, tot_fee)
# MOQ 断言：所有 moq % case == 0
for s in SKUS:
    for sup in (s["sup_p"], s["sup_a"]):
        assert sup["moq"] % s["case"] == 0, (s["code"], sup["moq"], s["case"])
stats["assertions"] = {
    "sku_count_eq_16": True,
    "promo_days_eq_12": PROMO_DAYS == 12,
    "peak_days_eq_3": PEAK_DAYS == 3,
    "order_gap_counts_exact": True,
    "order_total_eq_3936": True,
    "batch_count_eq_73": True,
    "window_units_close": True,
    "unreachable_only_wp120": True,
    "alt_rush_express_counts_exact": True,
    "priority_counts_exact": True,
    "stockout_loss_eq_7510_60": True,
    "peak_cover_boundary_correct": True,
    "amount_fee_exact": True,
    "moq_case_multiple_all": True,
}
STATS_PATH = os.path.join(TMP, "stats.json")
json.dump(stats, open(STATS_PATH, "w"), ensure_ascii=False, indent=1)
print("stats.json written")

# ============ TASK.md ============
TASK_MD = f"""---
title: 生成商品补货建议（双12大促备货补货专项） 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: 2026-12-04
updated: 2026-12-04
owner: self
source: ai
---

# 生成商品补货建议 · 双12大促备货补货专项 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 智能补货工作流 |
| 三级Skill | 生成商品补货建议 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby（棉朵（上海）母婴科技有限公司）供应链计划团队：双12大促（2025-12-04~12-15共12天，峰值窗12-11~12-13共3天）备货补货专项，覆盖16个大促SKU、8个品类。任务链路为大促需求测算（预测倍数×日均×12天、峰值30%、平台/自有拆分）→截仓前供给判定（锁仓+可用+窗口内在途）→缺口与建议补货量取整（箱规+MOQ）→收货截止日与常规/加急窗口判定→供应商产能分配（主→备选、日产能封顶）→分批下单计划（到货窗口/到货日/金额/加急费）→缺货损失与峰值覆盖率→加急标记与优先级→归集闭合校验→8表结构化Excel底稿。

meta 说明：本题为 wave_81 T5 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 与 wave_81 同批区隔

- T2 `7709037440187387691` 生成常规周度补货建议（20 SKU、8周渠道销量、常规滚动口径）；本题是双12大促专项，含峰值窗、平台截仓日、分批到货窗口与加急生产，s3 相同但场景与口径完全不同。
- T3 核验补货约束条件（MOQ/箱规/产能/库位），只消费已确认订单；本题从头产出补货量与分批计划。
- T4 `7709037502481567542` 提交补货订单审批，只消费已确认订单做核验路由；本题不做审批提交。

## 关键数字（tmp/stats.json 实算）

- 测算规模：16 SKU、8 品类、大促期12天（2025-12-04~12-15）、峰值窗3天（12-11~12-13）、基准日2025-11-20。
- 需求：大促总需求合计19,673件、峰值窗需求5,903件、平台截仓库存合计19,914件。
- 补货：需补货SKU 13个、无需补货3个（BB-DP-NB/BB-WP-80/BB-QI-BLK）；建议补货总量3,936件。
- 分批：73个批次，截仓前必达2,819件、峰值前到货480件、峰值期到货300件、大促期不可达337件（全部BB-WP-120）。
- 供应：备选启用3个SKU（BB-DP-M/BB-FE-BOT/BB-WP-120）；加急标记7个（加急6+缺口风险1）；加急生产批次66批。
- 优先级：P0峰值保障1（BB-WP-120）、P1加急6、P2常规9。
- 金额：采购总金额194,202.80元、加急附加费11,110.02元、补货总货值205,312.82元（加急费率7.5%）。
- 缺货：平台缺货799件、自有缺货0、总缺货799件（全部BB-WP-120）；缺货损失7,510.60元。
- 峰值覆盖：15个SKU=100%、BB-WP-120=79.6996%（分母=峰值结束累计平台需求，非峰值3天需求）。
- 公式质量：1,620个公式单元格，OOXML缓存回读零误差，语义复核零误差。
- 闭合校验：26项全部通过，三层勾稽差异全=0。

## 产物清单

- `attachments/`（5）：附件01_双12大促备货补货任务总账.xlsx、附件02_大促SKU主数据与预测参数.xlsx、附件03_大促库存与在途台账.xlsx、附件04_供应商产能与价格表.xlsx、附件05_大促补货测算与判定规范.xlsx
- `deliverables/`（1）：双12大促备货补货建议.xlsx（8表：大促日历与渠道参数/SKU需求供给测算/供应商产能分配/分批下单计划/加急与缺货风险清单/归集闭合校验/大促补货结论总览/大促补货报告与建议，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（build_form_assets 生成）
- `attempt_input/`：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}` → 目标 0 FAIL / 2 WARN（spec-pending + meta_hit=false，P2 预期）
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
"""
TASK_PATH = os.path.join(PKG, "TASK.md")
open(TASK_PATH, "w").write(TASK_MD)
print("TASK.md written")

# ============ docs/tasks/<tid>.md ============
DOC_MD = f"""---
title: 生成商品补货建议（双12大促备货补货专项） 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: 2026-12-04
updated: 2026-12-04
owner: self
source: ai
---

# 生成商品补货建议（双12大促备货补货专项）

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 智能补货工作流 |
| 三级Skill | 生成商品补货建议 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | 棉朵BloomBaby 双12大促（2025-12-04~12-15，峰值12-11~12-13）16个大促SKU备货补货专项：需求测算→供给缺口→取整下单→截止日/生产窗口→供应商产能分配→分批下单计划→缺货损失与峰值覆盖→加急标记与优先级→归集闭合校验，输出8表结构化Excel底稿 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**双12大促备货补货专项**：输入是16个SKU的大促预测、锁仓、在途、平台截仓日、供应商产能与加急条款，产出是补货量、分批下单计划、加急标记、备选方案与缺货测算。
- 与 T2 `7709037440187387691`（常规周度补货，20 SKU、8周渠道销量）同 s3 但场景不同：本题含峰值窗、平台截仓、分批到货窗口、加急生产与备选供应，不做常规滚动补货。
- 与 T3（核验补货约束条件）、T4 `7709037502481567542`（提交补货订单审批）区隔：本题从头产出补货建议，不消费已确认订单、不做审批路由。
- 核心证据是5份附件：任务总账与时间轴、SKU主数据与预测参数、库存与在途台账、供应商产能与价格表、测算判定规范。
- 关键口径：收货截止日=平台截仓日-干线时效-安全缓冲1天；常规窗口=剩余天数-常规交期+1，≥6天走常规否则评估加急（7.5%）；峰值覆盖率分母=峰值结束累计平台需求（非峰值3天需求）；分配顺序=主截仓前→备选截仓前→主峰值后→备选峰值后。
- MOQ 边界：moq 必须为 case 整数倍（已断言全量校验）；BB-MT-PAD MOQ120>缺口取整48→按120件；BB-BD-SET MOQ 下限抬升订单量至30件。

## 关键数字（tmp/stats.json 实算）

- 规模：16 SKU、8 品类、12 天大促期、3 天峰值窗、基准日 2025-11-20。
- 需求合计 19,673 件、峰值窗 5,903 件；平台截仓库存合计 19,914 件。
- 补货：13 个 SKU 需补货、3 个无需补货；建议补货总量 3,936 件。
- 分批 73 批：截仓前 2,819 / 峰值前 480 / 峰值期 300 / 不可达 337（全部 BB-WP-120）。
- 供应：备选启用 3 SKU；加急标记 7（加急6+缺口风险1）；加急批次 66。
- 优先级：P0×1（BB-WP-120）、P1×6、P2×9。
- 金额：采购 194,202.80 元 + 加急费 11,110.02 元 = 总货值 205,312.82 元。
- 缺货：平台 799 / 自有 0 / 总 799 件，损失 7,510.60 元；峰值覆盖最低 BB-WP-120=79.6996%。
- 公式质量：1,620 个公式单元格，缓存回读零误差；闭合校验 26 项全通过。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_双12大促备货补货任务总账.xlsx, 附件02_大促SKU主数据与预测参数.xlsx, 附件03_大促库存与在途台账.xlsx, 附件04_供应商产能与价格表.xlsx, 附件05_大促补货测算与判定规范.xlsx |
| `deliverables/`（GT） | 双12大促备货补货建议.xlsx（8表：大促日历与渠道参数/SKU需求供给测算/供应商产能分配/分批下单计划/加急与缺货风险清单/归集闭合校验/大促补货结论总览/大促补货报告与建议，含真实Excel公式与OOXML缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}` → 目标 0 FAIL / 2 WARN（spec-pending + meta_hit=false，P2 预期）
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
"""
DOC_PATH = os.path.join(ROOT, "docs", "tasks", f"{TID}.md")
os.makedirs(os.path.dirname(DOC_PATH), exist_ok=True)
open(DOC_PATH, "w").write(DOC_MD)
print("docs/tasks md written")

# ============ banned scan + residual check ============
BANNED_PARTS = ["朵" + "芽", "Do" + "oya", "do" + "oya", "乐" + "购优品"]
hits = []
for dirpath, _dirs, files in os.walk(PKG):
    for fn in files:
        fp = os.path.join(dirpath, fn)
        try:
            data = open(fp, "rb").read()
        except OSError:
            continue
        for bp in BANNED_PARTS:
            if bp.encode("utf-8") in data or bp.encode("utf-16-le") in data:
                hits.append((os.path.relpath(fp, PKG), bp))
if hits:
    print("BANNED HITS:", hits)
    raise SystemExit(1)
print("banned scan clean")
assert not os.path.exists(os.path.join(PKG, "attempt_input")), "attempt_input must not exist"
tmp_files = sorted(os.listdir(TMP))
print("tmp files:", tmp_files)
assert sorted(tmp_files) == sorted(["gen_data.py", "spec.json", "stats.json"]), tmp_files
print("residual check OK (attempt_input absent; tmp=3 pre-build files)")
print("ALL DONE")
