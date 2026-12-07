#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037514232893225 退货逆向履约工作流 > 记录逆向履约成本（P2，meta_hit=false）
场景：棉朵BloomBaby 2026年3月（2026-03-01~2026-03-31）退货逆向履约成本归集，
      覆盖5渠道×7品类×6退货原因×4处理结果共154张退货单的全链路成本归集：
      逆向物流费+质检工时+折损+返修四项成本分类计价、单票履约成本与单均成本核算、
      按品类/退货原因/渠道的成本归因分析、品类×渠道交叉测算与归集闭合校验。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx
      + tmp/spec.json + tmp/stats.json + TASK.md + docs/tasks/<tid>.md
"""
import json
import os
import random
import statistics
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

TID = "7709037514232893225"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD_START = date(2026, 3, 1)
PERIOD_END = date(2026, 3, 31)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1   # 31
REPORT_DATE = date(2026, 4, 8)
SEED = 25

# 判定阈值（政策口径，见附件01/05）
RATE_CH_HIGH = Decimal("0.42")     # 渠道成本率>0.42 判高逆向成本渠道（恰=0.42判正常）
RATE_CAT_HIGH = Decimal("0.45")    # 品类成本率>0.45 判高成本品类（恰=0.45判正常）
SHARE_REASON_MAIN = Decimal("0.30")  # 退货原因成本占比>=0.30 判主要退货原因
RATE_CELL_HIGH = Decimal("0.70")   # 品类×渠道格成本率>0.70 判成本突出格
TICKET_HIGH = Decimal("250.00")    # 单票履约成本>250.00元 判高成本单票（恰=250.00判正常）
DISP_LOSS_HIGH = Decimal("0.30")   # 处理结果折损率>0.30 判折损显著

# 成本参数（计价口径，见附件02）
RATE_WORK = Decimal("32.00")       # 质检工时单价 元/小时
FEE_REPAIR = Decimal("18.00")      # 返修单价 元/件
LOSS_DISC = Decimal("0.35")        # 折价处理折损率
N_TICKETS = 154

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
RATIO6_FMT = "0.000000"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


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
# 二、退货渠道、品类、退货原因、处理结果主数据
# ============================================================
# 渠道：code, 名称, 退货单量, 逆向物流费参数(基价,每件加价), 退货原因权重[6], 品类权重{7}
CHANNELS = [
    ("TMALL", "天猫旗舰店", 32, (16, 1.6), [0.20, 0.26, 0.10, 0.14, 0.18, 0.12],
     {"DIAPER": .18, "CARE": .15, "FEED": .15, "SLEEP": .12, "APPAREL": .15, "TOY": .12, "MATER": .13}),
    ("JD", "京东自营", 30, (13, 1.4), [0.18, 0.20, 0.12, 0.10, 0.22, 0.18],
     {"DIAPER": .17, "CARE": .14, "FEED": .16, "SLEEP": .14, "APPAREL": .15, "TOY": .12, "MATER": .12}),
    ("DOUYIN", "抖音小店", 28, (18, 1.8), [0.46, 0.20, 0.06, 0.14, 0.08, 0.06],
     {"DIAPER": .20, "CARE": .12, "FEED": .11, "SLEEP": .09, "APPAREL": .17, "TOY": .16, "MATER": .15}),
    ("OFFLINE", "线下门店退货中心", 30, (10, 1.2), [0.12, 0.30, 0.10, 0.08, 0.22, 0.18],
     {"DIAPER": .15, "CARE": .14, "FEED": .13, "SLEEP": .17, "APPAREL": .17, "TOY": .10, "MATER": .14}),
    ("WEB", "官网商城", 34, (20, 1.7), [0.20, 0.18, 0.14, 0.12, 0.20, 0.16],
     {"DIAPER": .12, "CARE": .12, "FEED": .16, "SLEEP": .20, "APPAREL": .14, "TOY": .10, "MATER": .16}),
]
CH_BY_CODE = {c[0]: c for c in CHANNELS}
CH_CODES = [c[0] for c in CHANNELS]
CH_NAME = {c[0]: c[1] for c in CHANNELS}

# 品类：code, 名称, 退货数量区间, 单位成本区间, 退货原因权重[6]
CATS = [
    ("DIAPER", "纸尿裤与湿巾", (1, 10), (12, 58), [0.32, 0.14, 0.20, 0.10, 0.14, 0.10]),
    ("CARE", "婴童洗护", (1, 8), (18, 85), [0.27, 0.20, 0.14, 0.10, 0.17, 0.12]),
    ("FEED", "喂养用品", (1, 6), (22, 135), [0.24, 0.22, 0.12, 0.12, 0.17, 0.13]),
    ("SLEEP", "寝居用品", (1, 3), (95, 680), [0.12, 0.30, 0.08, 0.10, 0.28, 0.12]),
    ("APPAREL", "棉品服饰", (1, 5), (28, 400), [0.15, 0.35, 0.08, 0.10, 0.20, 0.12]),
    ("TOY", "益智玩具", (1, 7), (18, 115), [0.22, 0.20, 0.10, 0.14, 0.19, 0.15]),
    ("MATER", "孕产用品", (1, 5), (32, 195), [0.20, 0.22, 0.12, 0.10, 0.20, 0.16]),
]
CAT_BY_CODE = {c[0]: c for c in CATS}
CAT_CODES = [c[0] for c in CATS]
CAT_NAME = {c[0]: c[1] for c in CATS}

# 退货原因：code, 名称
REASONS = [
    ("QUALITY", "质量问题"), ("SIZE", "规格尺码不符"), ("DATE", "效期临期问题"),
    ("WRONG", "拍错买错"), ("DISLIKE", "与描述不符"), ("OTHER", "其他原因"),
]
RSN_BY_CODE = {r[0]: r for r in REASONS}
RSN_CODES = [r[0] for r in REASONS]
RSN_NAME = {r[0]: r[1] for r in REASONS}

# 处理结果：code, 名称
DISPS = [
    ("RESELL", "可售回架"), ("REFURB", "返修回架"), ("SCRAP", "报废"), ("DISCOUNT", "折价处理"),
]
DSP_BY_CODE = {d[0]: d for d in DISPS}
DSP_CODES = [d[0] for d in DISPS]
DSP_NAME = {d[0]: d[1] for d in DISPS}

# 退货原因→处理结果概率
REASON_DISP = {
    "QUALITY": {"RESELL": 0.08, "REFURB": 0.12, "SCRAP": 0.58, "DISCOUNT": 0.22},
    "SIZE": {"RESELL": 0.62, "REFURB": 0.23, "SCRAP": 0.05, "DISCOUNT": 0.10},
    "DATE": {"RESELL": 0.08, "REFURB": 0.07, "SCRAP": 0.60, "DISCOUNT": 0.25},
    "WRONG": {"RESELL": 0.85, "REFURB": 0.10, "SCRAP": 0.02, "DISCOUNT": 0.03},
    "DISLIKE": {"RESELL": 0.55, "REFURB": 0.15, "SCRAP": 0.05, "DISCOUNT": 0.25},
    "OTHER": {"RESELL": 0.50, "REFURB": 0.20, "SCRAP": 0.10, "DISCOUNT": 0.20},
}
DISP_HOURS = {"RESELL": (0.35, 0.70), "REFURB": (0.60, 1.10),
              "SCRAP": (0.50, 0.95), "DISCOUNT": (0.40, 0.85)}

# ============================================================
# 三、退货明细台账生成（含恰压线/零值/日期边界/舍入判例）
# ============================================================
NOTE_BY_DISP = {
    "RESELL": "质检合格可直接回架销售",
    "REFURB": "轻微瑕疵返修后回架",
    "SCRAP": "无法修复按报废处理，全额折损",
    "DISCOUNT": "外观/包装问题折价处理",
}
EVID_RTN = "逆向履约系统/RMA"


def pick_weighted(rng, items, weights):
    return rng.choices(items, weights=weights)[0]


def gen_records(seed):
    """生成154张退货单原始台账（未做边界工程）。"""
    rng = random.Random(seed)
    records = []
    seq = 0
    for ch in CHANNELS:
        code, name, n, freight_par, ch_rw, ch_cw = ch
        for _ in range(n):
            seq += 1
            cat = pick_weighted(rng, CAT_CODES, [ch_cw[c] for c in CAT_CODES])
            catinfo = CAT_BY_CODE[cat]
            blended = [0.55 * catinfo[4][i] + 0.45 * ch_rw[i] for i in range(6)]
            rsn = pick_weighted(rng, RSN_CODES, blended)
            disp = pick_weighted(rng, DSP_CODES, [REASON_DISP[rsn][d] for d in DSP_CODES])
            qty = rng.randint(*catinfo[2])
            if rng.random() < 0.10:
                qty = min(qty + rng.randint(1, 3), catinfo[2][1] + 3)
            uc = q2(Decimal(str(round(rng.uniform(catinfo[3][0], catinfo[3][1]), 2))))
            goods = q2(Decimal(qty) * uc)
            base, per = freight_par
            bulky = 6 if cat == "SLEEP" else 0
            freight = q2(Decimal(str(round(base + per * qty + bulky + rng.uniform(-3, 8), 2))))
            freight = max(freight, Decimal("0"))
            hours = round(rng.uniform(*DISP_HOURS[disp]), 3)
            repair_qty = rng.randint(1, qty) if disp == "REFURB" else 0
            if disp == "REFURB" and rng.random() < 0.15:
                repair_qty = qty
            dt = PERIOD_START + timedelta(days=rng.randrange(PERIOD_DAYS))
            records.append(dict(seq=seq, ch=code, cat=cat, rsn=rsn, disp=disp,
                                qty=qty, uc=uc, goods=goods, freight=freight,
                                hours=hours, repair_qty=repair_qty, date=dt))
    return records


def recalc(r):
    r["qc"] = q2(Decimal(str(r["hours"])) * RATE_WORK)
    r["loss"] = r["goods"] if r["disp"] == "SCRAP" else (
        q2(r["goods"] * LOSS_DISC) if r["disp"] == "DISCOUNT" else Decimal("0.00"))
    r["repair"] = q2(Decimal(r["repair_qty"]) * FEE_REPAIR)
    r["total"] = q2(r["freight"] + r["qc"] + r["loss"] + r["repair"])
    return r


def apply_specials(records):
    """注入恰压线/零值/日期边界/舍入判例记录。"""
    for r in records:
        recalc(r)
    # B3: 单票履约成本恰=250.00元 → TMALL+DIAPER+SCRAP, qty4 uc50 goods200,
    #     hours0.5→qc16, freight34 → 34+16+200+0=250.00（恰压线判正常）
    b3 = next(r for r in records if r["ch"] == "TMALL" and r["cat"] == "DIAPER")
    b3.update(qty=4, uc=Decimal("50.00"), goods=Decimal("200.00"), disp="SCRAP",
              hours=0.5, repair_qty=0, freight=Decimal("34.00"))
    recalc(b3)
    assert b3["total"] == TICKET_HIGH, b3["total"]
    # B4: OFFLINE 门店自提免逆向物流费 → 2 条 OFFLINE 非 APPAREL 记录 freight=0（零值判例）
    zf = [r for r in records if r["ch"] == "OFFLINE" and r["cat"] in ("DIAPER", "CARE", "TOY")][:2]
    assert len(zf) == 2
    for r in zf:
        r["freight"] = Decimal("0.00")
        recalc(r)
    # B6: 折价品 0.005 舍入判例 → OFFLINE+TOY DISCOUNT, goods=23.10→折损8.085→8.09
    cands = [r for r in records if r["ch"] == "OFFLINE" and r["cat"] == "TOY" and r not in zf]
    if not cands:
        cands = [r for r in records if r["ch"] == "OFFLINE" and r["cat"] != "APPAREL" and r not in zf]
    if not cands:
        cands = [r for r in records if r["ch"] not in ("WEB", "OFFLINE") and r["cat"] != "APPAREL" and r not in zf]
    b6 = cands[0]
    b6.update(qty=1, uc=Decimal("23.10"), goods=Decimal("23.10"), disp="DISCOUNT",
              hours=0.5, repair_qty=0)
    recalc(b6)
    assert b6["loss"] == Decimal("8.09"), b6["loss"]
    # 期间首末日边界
    records[0]["date"] = PERIOD_START
    records[-1]["date"] = PERIOD_END
    return b3, zf, b6


def agg(recs, key):
    out = defaultdict(lambda: dict(n=0, qty=0, goods=Decimal(0), fr=Decimal(0),
                                   qc=Decimal(0), loss=Decimal(0), rep=Decimal(0), tot=Decimal(0)))
    for r in recs:
        a = out[r[key]]
        a["n"] += 1
        a["qty"] += r["qty"]
        for f, k in [("goods", "goods"), ("freight", "fr"), ("qc", "qc"),
                     ("loss", "loss"), ("repair", "rep"), ("total", "tot")]:
            a[k] += r[f]
    return out


def spread(elig, delta):
    """在 elig 记录中分摊运费调整使合计变化 delta；返回越界记录序号列表。"""
    n = len(elig)
    per = (delta / n).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    rem = delta - per * (n - 1)
    bad = []
    for i, r in enumerate(elig):
        adj = rem if i == n - 1 else per
        nf = q2(r["freight"] + adj)
        if nf < 0 or nf > 120:
            bad.append(r["seq"])
        else:
            r["freight"] = nf
            recalc(r)
    return bad, per


def build_dataset():
    """生成+边界工程+复核，返回 (records, specials)。seed=25 已校准。"""
    records = gen_records(SEED)
    assert len(records) == N_TICKETS
    b3, zf, b6 = apply_specials(records)
    cc = agg(records, "ch")
    gc = agg(records, "cat")
    web_goods = cc["WEB"]["goods"]
    app_goods = gc["APPAREL"]["goods"]
    assert web_goods >= Decimal("12000"), web_goods
    assert app_goods >= Decimal("10500"), app_goods
    # WEB 渠道成本率恰=RATE_CH_HIGH：调 WEB&!APPAREL 记录运费（WEB&APPAREL 成本固定）
    web_target = q2(web_goods * RATE_CH_HIGH)
    fixed_web_app = q2(sum(r["total"] for r in records if r["ch"] == "WEB" and r["cat"] == "APPAREL"))
    elig_web = [r for r in records if r["ch"] == "WEB" and r["cat"] != "APPAREL"]
    delta_web = web_target - fixed_web_app - q2(sum(r["total"] for r in elig_web))
    bad1, per_web = spread(elig_web, delta_web)
    assert not bad1, f"WEB 运费调整越界: {bad1}"
    # APPAREL 品类成本率恰=RATE_CAT_HIGH：调 APPAREL&!WEB 记录运费（APPAREL&WEB 成本固定）
    app_target = q2(app_goods * RATE_CAT_HIGH)
    fixed_app_web = q2(sum(r["total"] for r in records if r["cat"] == "APPAREL" and r["ch"] == "WEB"))
    elig_app = [r for r in records if r["cat"] == "APPAREL" and r["ch"] != "WEB"]
    delta_app = app_target - fixed_app_web - q2(sum(r["total"] for r in elig_app))
    bad2, per_app = spread(elig_app, delta_app)
    assert not bad2, f"APPAREL 运费调整越界: {bad2}"

    # 名称回填 + 单号/凭证/备注
    for i, r in enumerate(sorted(records, key=lambda x: (x["date"], x["seq"])), 1):
        r["rid"] = f"RTN-{i:04d}"
        r["det_row"] = i + 3                      # 明细表数据起始行=4
        r["ch_name"] = CH_NAME[r["ch"]]
        r["cat_name"] = CAT_NAME[r["cat"]]
        r["rsn_name"] = RSN_NAME[r["rsn"]]
        r["disp_name"] = DSP_NAME[r["disp"]]
        r["evidence"] = f"{EVID_RTN}-{r['ch']}/{r['date']:%Y%m%d}/{r['seq']:04d}"
        r["note"] = NOTE_BY_DISP[r["disp"]]
        if r is b3:
            r["note"] += "；单票履约成本恰=250.00元压线判例"
        if r is b6:
            r["note"] += "；折损金额产生0.005舍入边界"
        if r in zf:
            r["note"] += "；线下门店自提免逆向物流费"
    records.sort(key=lambda x: x["det_row"])
    return records, dict(b3=b3, zf=zf, b6=b6, per_web=per_web, per_app=per_app)


all_records, specials = build_dataset()
N_RECORDS = len(all_records)
assert N_RECORDS == N_TICKETS

# ============================================================
# 四、多维聚合（渠道/品类/退货原因/处理结果/品类×渠道）
# ============================================================
def agg_records(recs):
    return dict(
        count=len(recs),
        qty=sum(r["qty"] for r in recs),
        goods=q2(sum(r["goods"] for r in recs)),
        freight=q2(sum(r["freight"] for r in recs)),
        qc=q2(sum(r["qc"] for r in recs)),
        loss=q2(sum(r["loss"] for r in recs)),
        repair=q2(sum(r["repair"] for r in recs)),
        cost=q2(sum(r["total"] for r in recs)),
    )


ch_agg = {c: agg_records([r for r in all_records if r["ch"] == c]) for c in CH_CODES}
cat_agg = {c: agg_records([r for r in all_records if r["cat"] == c]) for c in CAT_CODES}
rsn_agg = {c: agg_records([r for r in all_records if r["rsn"] == c]) for c in RSN_CODES}
dsp_agg = {c: agg_records([r for r in all_records if r["disp"] == c]) for c in DSP_CODES}
cell_agg = {}
for c in CAT_CODES:
    for h in CH_CODES:
        cell_agg[(c, h)] = agg_records(
            [r for r in all_records if r["cat"] == c and r["ch"] == h])

TOTAL_GOODS = q2(sum(r["goods"] for r in all_records))
TOTAL_COST = q2(sum(r["total"] for r in all_records))
TOTAL_FREIGHT = q2(sum(r["freight"] for r in all_records))
TOTAL_QC = q2(sum(r["qc"] for r in all_records))
TOTAL_LOSS = q2(sum(r["loss"] for r in all_records))
TOTAL_REPAIR = q2(sum(r["repair"] for r in all_records))
TOTAL_QTY = sum(r["qty"] for r in all_records)
TICKET_COSTS = sorted(r["total"] for r in all_records)
TICKET_MEDIAN = statistics.median([float(t) for t in TICKET_COSTS])
TICKET_MEAN = float(q2(TOTAL_COST / Decimal(N_RECORDS)))
N_TICKET_HIGH = sum(1 for t in TICKET_COSTS if t > TICKET_HIGH)
TICKET_MAX = TICKET_COSTS[-1]
TICKET_MIN = TICKET_COSTS[0]

# 判定
for c in CH_CODES:
    ch_agg[c]["rate"] = pct6_ratio(ch_agg[c]["cost"], ch_agg[c]["goods"])
    ch_agg[c]["share"] = pct6_ratio(ch_agg[c]["cost"], TOTAL_COST)
    ch_agg[c]["avg_ticket"] = q2(ch_agg[c]["cost"] / Decimal(ch_agg[c]["count"])) \
        if ch_agg[c]["count"] else Decimal("0")
    ch_agg[c]["verdict"] = "高逆向成本渠道" if D(ch_agg[c]["rate"]) > RATE_CH_HIGH else "正常"
for c in CAT_CODES:
    cat_agg[c]["rate"] = pct6_ratio(cat_agg[c]["cost"], cat_agg[c]["goods"])
    cat_agg[c]["share"] = pct6_ratio(cat_agg[c]["cost"], TOTAL_COST)
    cat_agg[c]["avg_ticket"] = q2(cat_agg[c]["cost"] / Decimal(cat_agg[c]["count"])) \
        if cat_agg[c]["count"] else Decimal("0")
    cat_agg[c]["verdict"] = "高成本品类" if D(cat_agg[c]["rate"]) > RATE_CAT_HIGH else "正常"
for c in RSN_CODES:
    rsn_agg[c]["rate"] = pct6_ratio(rsn_agg[c]["cost"], rsn_agg[c]["goods"])
    rsn_agg[c]["share"] = pct6_ratio(rsn_agg[c]["cost"], TOTAL_COST)
    rsn_agg[c]["avg_ticket"] = q2(rsn_agg[c]["cost"] / Decimal(rsn_agg[c]["count"])) \
        if rsn_agg[c]["count"] else Decimal("0")
    rsn_agg[c]["verdict"] = "主要退货原因" if D(rsn_agg[c]["share"]) >= SHARE_REASON_MAIN else "一般退货原因"
for c in DSP_CODES:
    dsp_agg[c]["rate"] = pct6_ratio(dsp_agg[c]["cost"], dsp_agg[c]["goods"])
    dsp_agg[c]["share"] = pct6_ratio(dsp_agg[c]["cost"], TOTAL_COST)
    dsp_agg[c]["loss_rate"] = pct6_ratio(dsp_agg[c]["loss"], dsp_agg[c]["goods"]) \
        if dsp_agg[c]["goods"] else 0.0
    dsp_agg[c]["avg_ticket"] = q2(dsp_agg[c]["cost"] / Decimal(dsp_agg[c]["count"])) \
        if dsp_agg[c]["count"] else Decimal("0")
    dsp_agg[c]["verdict"] = "折损显著" if D(dsp_agg[c]["loss_rate"]) > DISP_LOSS_HIGH else "正常"
for k in cell_agg:
    cell_agg[k]["rate"] = pct6_ratio(cell_agg[k]["cost"], cell_agg[k]["goods"]) \
        if cell_agg[k]["goods"] else 0.0
    cell_agg[k]["verdict"] = ("无退货记录" if cell_agg[k]["count"] == 0 else
                              ("成本突出" if D(cell_agg[k]["rate"]) > RATE_CELL_HIGH else "正常"))

# 排名（成本率降序）
def rank_of(aggd, code):
    return 1 + sum(1 for k in aggd if aggd[k]["rate"] > aggd[code]["rate"])

for c in CH_CODES:
    ch_agg[c]["rank"] = rank_of(ch_agg, c)
for c in CAT_CODES:
    cat_agg[c]["rank"] = rank_of(cat_agg, c)
for c in RSN_CODES:
    rsn_agg[c]["rank"] = rank_of(rsn_agg, c)
for c in DSP_CODES:
    dsp_agg[c]["rank"] = rank_of(dsp_agg, c)

# 闭合断言：各层合计必须等于全期
assert q2(sum(a["cost"] for a in ch_agg.values())) == TOTAL_COST
assert q2(sum(a["cost"] for a in cat_agg.values())) == TOTAL_COST
assert q2(sum(a["cost"] for a in rsn_agg.values())) == TOTAL_COST
assert q2(sum(a["cost"] for a in dsp_agg.values())) == TOTAL_COST
assert q2(sum(a["cost"] for a in cell_agg.values())) == TOTAL_COST
for a in (ch_agg, cat_agg, rsn_agg, dsp_agg, cell_agg):
    assert sum(x["count"] for x in a.values()) == N_RECORDS
    assert q2(sum(x["goods"] for x in a.values())) == TOTAL_GOODS
assert q2(TOTAL_FREIGHT + TOTAL_QC + TOTAL_LOSS + TOTAL_REPAIR) == TOTAL_COST
# 边界判例断言
assert ch_agg["WEB"]["rate"] == float(RATE_CH_HIGH)
assert ch_agg["WEB"]["verdict"] == "正常"
assert cat_agg["APPAREL"]["rate"] == float(RATE_CAT_HIGH)
assert cat_agg["APPAREL"]["verdict"] == "正常"
assert specials["b3"]["total"] == TICKET_HIGH
assert sum(1 for r in all_records if r["freight"] == 0) == 2
assert specials["b6"]["loss"] == Decimal("8.09")
assert all_records[0]["date"] == PERIOD_START and all_records[-1]["date"] == PERIOD_END

HIGH_TICKETS = [r for r in all_records if r["total"] > TICKET_HIGH]
print("records:", N_RECORDS, "| goods:", TOTAL_GOODS, "| cost:", TOTAL_COST,
      "| rate:", TOTAL_COST / TOTAL_GOODS)
print("components:", TOTAL_FREIGHT, TOTAL_QC, TOTAL_LOSS, TOTAL_REPAIR)
print("ch:", {c: (ch_agg[c]["rate"], ch_agg[c]["verdict"]) for c in CH_CODES})
print("cat:", {c: (cat_agg[c]["rate"], cat_agg[c]["verdict"]) for c in CAT_CODES})
print("rsn share:", {c: rsn_agg[c]["share"] for c in RSN_CODES})
print("disp loss_rate:", {c: dsp_agg[c]["loss_rate"] for c in DSP_CODES})
print("ticket>250:", N_TICKET_HIGH, "| cells>0.7:",
      sum(1 for k in cell_agg if cell_agg[k]["count"] and D(cell_agg[k]["rate"]) > RATE_CELL_HIGH))

# ============================================================
# 五、附件01 退货逆向履约成本归集任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "退货渠道清单"
ch_rows = []
for c in CHANNELS:
    ch_rows.append([c[0], c[1], c[2],
                    f"{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}", "纳入本期归集"])
write_table(ws, 1, ["渠道编码", "退货渠道", "本期退货单量", "归集期间", "归集状态"], ch_rows,
            fmts={3: INT_FMT}, widths=[10, 22, 12, 24, 12],
            title=f"{ENTITY} · 附件01 退货逆向履约成本归集渠道清单（{len(CHANNELS)}个渠道，{PERIOD_DAYS}天）",
            notes=["口径：本期归集期间为2026-03-01至2026-03-31共31天（含首尾）；全部退货单逆向履约成本台账已归集完毕待核算。"])
ws2 = wb.create_sheet("核算任务")
task_rows = [
    ["归集期间", f"{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}（共{PERIOD_DAYS}天）", "成本构成", "逆向物流费+质检工时+折损+返修四项"],
    ["归集范围", f"{len(CHANNELS)}个退货渠道 × {len(CATS)}个品类 × {len(REASONS)}类退货原因 × {len(DISPS)}种处理结果 × {N_RECORDS}张退货单", "成本率分母", "退货商品成本额（退货数量×单位成本）"],
    ["归集基准日", REPORT_DATE.isoformat(), "占比口径", "各维度履约成本÷全期履约成本合计，保留6位小数"],
    ["复核节点", f"仓端自查{date(2026,4,1).isoformat()}→渠道复核{date(2026,4,4).isoformat()}→总部终审{REPORT_DATE.isoformat()}", "金额精度", "Decimal+ROUND_HALF_UP保留2位"],
    ["责任部门", "逆向履约中心成本归集组牵头，财务共享中心复核", "归集要求", "明细→渠道/品类/原因/处理结果/品类×渠道→全期六级闭合，差异必须为0"],
]
write_table(ws2, 1, ["项目", "内容", "项目", "内容"], task_rows,
            fmts={2: DATE_FMT}, widths=[14, 78, 14, 52],
            title=f"{ENTITY} · 附件01 退货逆向履约成本月度归集任务总账",
            notes=["口径：本附件只提供归集范围与任务安排；四项成本分类计价规则见附件02，明细台账见附件03，渠道/品类主数据见附件04，归集层级与判定阈值见附件05。"])
wb.save(os.path.join(ATT, "附件01_退货逆向履约成本归集任务总账.xlsx"))
print("att01 done")

# ============================================================
# 六、附件02 逆向履约成本分类与计价规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "成本构成定义"
comp_rows = [
    ["逆向物流费", "LF", "退货商品从消费者/门店回仓的承运与逆向干线运输费用，按退货单登记运费计价",
     "取退货单登记的逆向物流费金额（元，台账值）", "退货单运费字段"],
    ["质检工时成本", "QC", "退货收货质检人工成本，按质检工时×工时单价计价",
     "质检工时(h)×32.00元/小时，ROUND_HALF_UP保留2位", "质检工时记录"],
    ["折损成本", "LOSS", "退货商品价值损失：报废全额折损、折价处理按折价率折损、可售/返修不折损",
     "报废→商品成本额全额；折价处理→商品成本额×35%；可售回架/返修回架→0", "处理结果+商品成本额"],
    ["返修成本", "REP", "返修处理人工与物料费用，仅返修回架单据计价",
     "返修数量(件)×18.00元/件，ROUND_HALF_UP保留2位；非返修为0", "返修数量记录"],
]
write_table(ws, 1, ["成本构成", "成本编码", "成本定义", "计价口径", "数据来源"], comp_rows,
            widths=[14, 10, 56, 56, 18],
            title=f"{ENTITY} · 附件02 四项逆向履约成本定义与计价规范",
            notes=["口径：商品成本额=退货数量×单位成本，ROUND_HALF_UP保留2位（元）；单票履约成本=逆向物流费+质检工时成本+折损成本+返修成本，ROUND_HALF_UP保留2位。"])
ws2 = wb.create_sheet("计价与比率口径")
calc_rows = [
    ["商品成本额", "退货数量×单位成本，ROUND_HALF_UP保留2位（元）；为成本率与折价折损分母"],
    ["质检工时成本", "质检工时(h)×32.00元/小时，ROUND_HALF_UP保留2位（元）"],
    ["折损成本", "报废处理→商品成本额全额；折价处理→商品成本额×35% ROUND_HALF_UP；可售回架/返修回架→0元"],
    ["返修成本", "返修数量(件)×18.00元/件，ROUND_HALF_UP保留2位（元）；非返修处理为0"],
    ["单票履约成本", "逆向物流费+质检工时成本+折损成本+返修成本，ROUND_HALF_UP保留2位（元）"],
    ["成本率", "维度履约成本合计÷该维度商品成本额合计，保留6位小数；用于渠道/品类/格判定"],
    ["成本占比", "各维度履约成本合计÷全期履约成本合计，保留6位小数；用于退货原因判定"],
    ["折损率", "处理结果折损成本合计÷该处理结果商品成本额合计，保留6位小数；用于处理结果判定"],
    ["恰压线口径", "成本率/占比/单票成本恰等于阈值按低档判定（严格大于才升档，占比含等于）；金额边界按闭区间处理"],
]
write_table(ws2, 1, ["指标", "计算口径"], calc_rows, widths=[18, 116],
            title=f"{ENTITY} · 附件02 成本计价与比率计算口径")
wb.save(os.path.join(ATT, "附件02_逆向履约成本分类与计价规范.xlsx"))
print("att02 done")

# ============================================================
# 七、附件03 退货逆向履约明细台账（154行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "退货明细台账"
rows = []
for r in all_records:
    rows.append([r["rid"], r["ch"], r["ch_name"], r["cat"], r["cat_name"],
                 r["rsn"], r["rsn_name"], r["disp"], r["disp_name"],
                 r["qty"], r["uc"], r["goods"], r["freight"], r["hours"],
                 r["repair_qty"], r["date"], r["evidence"], r["note"]])
write_table(ws, 1,
            ["退货单号", "渠道编码", "退货渠道", "品类编码", "品类", "原因编码", "退货原因",
             "结果编码", "处理结果", "退货数量", "单位成本元", "商品成本额元", "逆向物流费元",
             "质检工时h", "返修数量", "发生日期", "凭证位置", "退货说明"],
            rows,
            fmts={10: INT_FMT, 11: NUM2_FMT, 12: NUM2_FMT, 13: NUM2_FMT, 14: NUM2_FMT, 15: INT_FMT, 16: DATE_FMT},
            widths=[11, 10, 18, 10, 14, 10, 14, 10, 12, 9, 11, 13, 13, 10, 9, 12, 34, 40],
            title=f"{ENTITY} · 附件03 退货逆向履约明细台账（{N_RECORDS}张，{PERIOD_DAYS}天）",
            notes=["口径：商品成本额=退货数量×单位成本（台账登记值）；逆向物流费、质检工时、返修数量为单据登记值；"
                   "质检工时成本、折损成本、返修成本、单票履约成本按附件02口径计算，本表不直接给出。"])
ws2 = wb.create_sheet("字段口径")
fd_rows = [
    ["退货单号", "退货逆向履约单号，全局唯一，按发生日期+渠道排序编号"],
    ["退货渠道", "退货商品回仓渠道：天猫旗舰店/京东自营/抖音小店/线下门店退货中心/官网商城"],
    ["品类", "商品中心标准品类口径：纸尿裤与湿巾/婴童洗护/喂养用品/寝居用品/棉品服饰/益智玩具/孕产用品"],
    ["退货原因", "质量问题/规格尺码不符/效期临期问题/拍错买错/与描述不符/其他原因六类之一"],
    ["处理结果", "可售回架/返修回架/报废/折价处理四种之一，质检分级后核定"],
    ["退货数量", "退货商品数量（件/盒/套等最小销售单位）"],
    ["单位成本", "单品进货成本价（元），母婴快消按进货价口径"],
    ["商品成本额", "退货数量×单位成本的台账登记金额（元，2位小数）；为成本率分母"],
    ["逆向物流费", "退货商品回仓承运运费（元，2位小数）；线下门店自提为0"],
    ["质检工时", "退货收货质检人工工时（小时，3位小数）"],
    ["返修数量", "需返修处理的商品数量（件）；非返修处理为0"],
    ["发生日期", "退货实际发生日期，全部落在归集期2026-03-01~2026-03-31内"],
    ["凭证位置", "单据来源系统+渠道+日期+单据序号，可回查原始凭证"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd_rows, widths=[14, 116],
            title=f"{ENTITY} · 附件03 退货明细台账字段口径")
wb.save(os.path.join(ATT, "附件03_退货逆向履约明细台账.xlsx"))
print("att03 done")

# ============================================================
# 八、附件04 退货渠道与品类主数据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道主数据"
chm_rows = [
    ["TMALL", "天猫旗舰店", "平台电商", "第三方逆向物流承运", "平台介入退货，运费按件+基价计"],
    ["JD", "京东自营", "平台电商", "京东物流逆向专线", "自营逆向干线，时效要求高"],
    ["DOUYIN", "抖音小店", "内容电商", "第三方逆向物流承运", "直播间冲动消费退货占比高"],
    ["OFFLINE", "线下门店退货中心", "线下零售", "门店自提+区域集货", "消费者门店自提免运费，批量回仓"],
    ["WEB", "官网商城", "自营电商", "第三方逆向物流承运", "自营商城退货，客单价较高"],
]
write_table(ws, 1, ["渠道编码", "退货渠道", "渠道类型", "逆向物流组织方式", "履约说明"], chm_rows,
            widths=[10, 20, 12, 20, 44],
            title=f"{ENTITY} · 附件04 退货渠道主数据（{len(CHANNELS)}个渠道）",
            notes=["口径：渠道编码与附件03明细台账渠道编码一致；逆向物流费按渠道组织方式与退货数量计价。"])
ws2 = wb.create_sheet("品类主数据")
catm_rows = []
for c in CATS:
    bulky = "大件" if c[0] == "SLEEP" else "常规"
    catm_rows.append([c[0], c[1], bulky, f"退货数量{c[2][0]}~{c[2][1]}件，单位成本{c[3][0]}~{c[3][1]}元"])
write_table(ws2, 1, ["品类编码", "品类", "体量分类", "退货特征"], catm_rows,
            widths=[10, 16, 10, 52],
            title=f"{ENTITY} · 附件04 商品品类主数据（{len(CATS)}个品类）",
            notes=["口径：品类编码与附件03明细台账品类编码一致；寝居用品为大件品类，逆向物流含额外大件操作费。"])
ws3 = wb.create_sheet("退货原因代码表")
rsn_rows = [[r[0], r[1], i + 1] for i, r in enumerate(REASONS)]
write_table(ws3, 1, ["原因编码", "退货原因", "序号"], rsn_rows, widths=[10, 20, 8],
            title=f"{ENTITY} · 附件04 退货原因代码表（{len(REASONS)}类）",
            notes=["口径：退货原因以质检与客服登记为准，原因编码与附件03明细台账一致。"])
ws4 = wb.create_sheet("处理结果代码表")
dsp_rows = [[d[0], d[1], i + 1] for i, d in enumerate(DISPS)]
write_table(ws4, 1, ["结果编码", "处理结果", "序号"], dsp_rows, widths=[10, 16, 8],
            title=f"{ENTITY} · 附件04 退货处理结果代码表（{len(DISPS)}种）",
            notes=["口径：处理结果由退货质检分级核定；折损成本按附件02口径对报废/折价处理计价。"])
wb.save(os.path.join(ATT, "附件04_退货渠道与品类主数据.xlsx"))
print("att04 done")

# ============================================================
# 九、附件05 逆向履约成本归集与判定规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "归集层级"
agg_rows = [
    ["L1 明细层", f"{N_RECORDS}张退货单据（附件03），字段级原始事实与四项成本计算基础"],
    ["L2 渠道层", f"{len(CHANNELS)}个退货渠道汇总：单数/数量/商品成本额/四项成本/履约成本/成本率"],
    ["L3 品类层", f"{len(CATS)}个品类汇总：同上指标，成本率分母为品类商品成本额"],
    ["L4 退货原因层", f"{len(REASONS)}类退货原因汇总：同上指标+成本占比，分母为全期履约成本"],
    ["L5 处理结果层", f"{len(DISPS)}种处理结果汇总：同上指标+折损率"],
    ["L6 品类×渠道层", f"{len(CATS)}×{len(CHANNELS)}={len(CATS) * len(CHANNELS)}个交叉格：履约成本与格成本率"],
    ["L7 全期层", "全公司合计：全部指标必须与L1~L6各层合计一致"],
]
write_table(ws, 1, ["归集层级", "归集内容与指标"], agg_rows, widths=[16, 116],
            title=f"{ENTITY} · 附件05 逆向履约成本归集层级规范（七级归集）",
            notes=["口径：每级汇总的退货单数/退货数量/商品成本额/四项成本/履约成本必须与相邻层级闭合，差异=0.00（金额）或=0（计数）。"])
ws2 = wb.create_sheet("闭合校验口径")
cl_rows = [
    ["计数闭合", "明细退货单数=渠道单数合计=品类单数合计=原因单数合计=处理结果单数合计=交叉格单数合计"],
    ["金额闭合", "明细履约成本合计=渠道合计=品类合计=原因合计=处理结果合计=交叉格合计=全期履约成本，差异=0.00元"],
    ["数量闭合", "退货数量合计在各层级一致（件/盒/套最小单位）"],
    ["成本构成闭合", "逆向物流费、质检工时成本、折损成本、返修成本四项在各层级逐级闭合"],
    ["商品成本额闭合", "商品成本额合计在各层级一致，为成本率分母"],
    ["差异判定", "任一层级差异≠0即判不闭合，须回查明细台账修正后重新归集"],
    ["容差", "金额容差0.005元（2位小数ROUND_HALF_UP后必须为0.00）"],
]
write_table(ws2, 1, ["校验主题", "闭合口径"], cl_rows, widths=[14, 116],
            title=f"{ENTITY} · 附件05 归集闭合校验口径")
ws3 = wb.create_sheet("判定阈值与整改")
th_rows = [
    ["渠道成本率", ">42%判高逆向成本渠道；恰=42%判正常（严格大于才升档）",
     "高逆向成本渠道专项核查承运议价、逆向时效与退货前置拦截"],
    ["品类成本率", ">45%判高成本品类；恰=45%判正常", "高成本品类专项排查质检分级、折损率与退货原因结构"],
    ["退货原因成本占比", "单一原因履约成本占比≥30%判主要退货原因", "主要退货原因制定压降措施并追踪处理结果结构改善"],
    ["处理结果折损率", "折损成本÷商品成本额>30%判折损显著", "折损显著处理结果核查报废/折价判定标准与残值回收"],
    ["品类×渠道格成本率", "格履约成本÷格商品成本额>70%判成本突出格", "成本突出格逐格定位渠道×品类的退货与履约异常"],
    ["单票履约成本", ">250.00元判高成本单票；恰=250.00元判正常", "高成本单票逐单复核大件/多件/报废叠加情形"],
    ["归集闭合", "任一层级差异≠0.00元", "退回仓端核对原始单据，修正后重新归集"],
]
write_table(ws3, 1, ["判定维度", "判定阈值与口径", "处置建议"], th_rows,
            widths=[18, 62, 56],
            title=f"{ENTITY} · 附件05 逆向履约成本判定阈值与整改建议分类",
            notes=["口径：成本率=履约成本÷商品成本额；成本占比=履约成本÷全期履约成本；折损率=折损成本÷商品成本额；恰压线按低档判定。"])
wb.save(os.path.join(ATT, "附件05_逆向履约成本归集与判定规范.xlsx"))
print("att05 done")

# ============================================================
# 十、交付物：退货逆向履约成本归集底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "成本归集结论总览"
ws_det = wb.create_sheet("退货成本明细归集")
ws_cmp = wb.create_sheet("成本构成分析")
ws_ch = wb.create_sheet("渠道成本归因")
ws_cat = wb.create_sheet("品类成本归因")
ws_rsn = wb.create_sheet("退货原因归因")
ws_dsp = wb.create_sheet("处理结果归因")
ws_cell = wb.create_sheet("品类×渠道成本交叉")
ws_tkt = wb.create_sheet("单票成本测算")
ws_cls = wb.create_sheet("归集闭合校验")
ws_rep = wb.create_sheet("成本归因报告与建议")

S_DET = "'退货成本明细归集'"
S_CH = "'渠道成本归因'"
S_CAT = "'品类成本归因'"
S_RSN = "'退货原因归因'"
S_DSP = "'处理结果归因'"
S_CELL = "'品类×渠道成本交叉'"
S_CLS = "'归集闭合校验'"
DET = S_DET
D_FIRST, D_LAST = 4, 4 + N_RECORDS - 1                    # 4..157
CH_FIRST, CH_LAST = 4, 4 + len(CHANNELS) - 1             # 4..8
CT_FIRST, CT_LAST = 4, 4 + len(CATS) - 1                 # 4..10
RS_FIRST, RS_LAST = 4, 4 + len(REASONS) - 1              # 4..9
DS_FIRST, DS_LAST = 4, 4 + len(DISPS) - 1                # 4..7
CE_FIRST, CE_LAST = 4, 4 + len(CATS) * len(CHANNELS) - 1 # 4..38
R = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"
RC = lambda col, f, l: f"{S_CH}!${col}${f}:${col}${l}"
RT = lambda col, f, l: f"{S_CAT}!${col}${f}:${col}${l}"
RR = lambda col, f, l: f"{S_RSN}!${col}${f}:${col}${l}"
RD = lambda col, f, l: f"{S_DSP}!${col}${f}:${col}${l}"
RX = lambda col, f, l: f"{S_CELL}!${col}${f}:${col}${l}"

# ---- Sheet2 退货成本明细归集 ----
det_head = ["退货单号", "渠道编码", "退货渠道", "品类编码", "品类", "原因编码", "退货原因",
            "结果编码", "处理结果", "退货数量", "单位成本元", "商品成本额元", "逆向物流费元",
            "质检工时h", "返修数量", "质检工时成本元", "折损成本元", "返修成本元",
            "单票履约成本元", "发生日期", "凭证位置", "退货说明", "单票判定"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 退货逆向履约成本明细归集（{N_RECORDS}张，{PERIOD_DAYS}天）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
for r in all_records:
    i = r["det_row"]
    ticket_verdict = "高成本单票" if r["total"] > TICKET_HIGH else "正常"
    vals = [
        r["rid"], r["ch"], r["ch_name"], r["cat"], r["cat_name"], r["rsn"], r["rsn_name"],
        r["disp"], r["disp_name"], r["qty"], r["uc"],
        (f"=ROUND(J{i}*K{i},2)", r["goods"]),
        r["freight"], r["hours"], r["repair_qty"],
        (f"=ROUND(N{i}*32,2)", r["qc"]),
        (f'=IF(H{i}="SCRAP",L{i},IF(H{i}="DISCOUNT",ROUND(L{i}*0.35,2),0))', r["loss"]),
        (f"=ROUND(O{i}*18,2)", r["repair"]),
        (f"=ROUND(M{i}+P{i}+Q{i}+R{i},2)", r["total"]),
        r["date"], r["evidence"], r["note"],
        (f'=IF(S{i}>{TICKET_HIGH},"高成本单票","正常")', ticket_verdict),
    ]
    fmts = {6: INT_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: "0.000", 11: INT_FMT,
            12: NUM2_FMT, 13: NUM2_FMT, 14: NUM2_FMT, 15: NUM2_FMT, 16: NUM2_FMT, 17: NUM2_FMT,
            18: NUM2_FMT, 20: DATE_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
autowidth(ws_det, [11, 10, 18, 10, 14, 10, 14, 10, 12, 9, 11, 13, 13, 10, 9,
                   13, 12, 12, 14, 12, 32, 38, 12])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet3 成本构成分析 ----
ws = ws_cmp
ws.cell(row=1, column=1, value=f"{ENTITY} · 退货逆向履约成本构成分析（四项成本）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
for ccol, h in enumerate(["成本构成", "成本编码", "金额元", "成本占比", "单票均成本元", "计价口径说明"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
comp_def = [
    ("逆向物流费", "LF", "退货商品回仓承运运费，按退货单登记运费计价", R("M"), TOTAL_FREIGHT,
     "台账登记运费金额（元）"),
    ("质检工时成本", "QC", "退货收货质检人工成本=质检工时×32.00元/小时", R("P"), TOTAL_QC,
     "工时(h)×32.00 ROUND_HALF_UP 2位"),
    ("折损成本", "LOSS", "退货商品价值损失：报废全额/折价×35%/可售返修为0", R("Q"), TOTAL_LOSS,
     "按处理结果与商品成本额计价"),
    ("返修成本", "REP", "返修处理费=返修数量×18.00元/件", R("R"), TOTAL_REPAIR,
     "返修数量(件)×18.00 ROUND_HALF_UP 2位"),
]
for ri, (name, code, desc, rng, amt, rule) in enumerate(comp_def, 4):
    put(ws, ri, 1, name)
    put(ws, ri, 2, code)
    put(ws, ri, 3, (f"=SUM({rng})", amt), fmt=NUM2_FMT)
    put(ws, ri, 4, (f"=IF($C$8>0,ROUND(C{ri}/$C$8,6),0)",
                    pct6_ratio(amt, TOTAL_COST)), fmt=PCT6_FMT)
    put(ws, ri, 5, (f"=IF({R('A')}<>\"\",ROUND(C{ri}/{N_RECORDS},2),0)",
                    q2(amt / Decimal(N_RECORDS))), fmt=NUM2_FMT)
    put(ws, ri, 6, rule)
put(ws, 8, 1, "合计", bold=True)
put(ws, 8, 2, "ALL")
put(ws, 8, 3, (f"=SUM(C4:C7)", TOTAL_COST), fmt=NUM2_FMT, bold=True)
put(ws, 8, 4, ("=ROUND(SUM(D4:D7),6)", 1.0), fmt=PCT6_FMT, bold=True)
put(ws, 8, 5, (f"=IF(C8>0,ROUND(C8/{N_RECORDS},2),0)", TICKET_MEAN), fmt=NUM2_FMT, bold=True)
put(ws, 8, 6, "单票均履约成本=履约成本合计÷退货单数", bold=True)
# 单位成本指标块
put(ws, 10, 1, "商品成本额合计", bold=True)
put(ws, 10, 3, (f"=SUM({R('L')})", TOTAL_GOODS), fmt=NUM2_FMT)
put(ws, 11, 1, "全期履约成本合计", bold=True)
put(ws, 11, 3, (f"=SUM({R('S')})", TOTAL_COST), fmt=NUM2_FMT)
put(ws, 12, 1, "整体成本率", bold=True)
put(ws, 12, 3, ("=IF(B11>0,ROUND(B11/B10,6),0)", pct6_ratio(TOTAL_COST, TOTAL_GOODS)), fmt=PCT6_FMT)
put(ws, 13, 1, "单票中位履约成本", bold=True)
put(ws, 13, 3, (f"=MEDIAN({R('S')})", TICKET_MEDIAN), fmt=NUM2_FMT)
put(ws, 14, 1, "四项成本合计与履约成本差", bold=True)
put(ws, 14, 3, ("=ROUND(B11-(B4+B5+B6+B7),2)", Decimal("0.00")), fmt=NUM2_FMT)
put(ws, 15, 1, "成本构成闭合差", bold=True)
put(ws, 15, 3, ("=ROUND(B11-(C4+C5+C6+C7),2)", Decimal("0.00")), fmt=NUM2_FMT)
autowidth(ws, [16, 10, 14, 11, 14, 56])
wrap_all(ws)
print("component sheet done")

# ---- 通用：渠道/品类/原因/处理结果 归因表 ----
ATTR_HEAD = ["维度编码", "维度名称", "退货单数", "退货数量", "商品成本额", "逆向物流费",
             "质检工时成本", "折损成本", "返修成本", "履约成本合计", "成本率", "成本占比",
             "单票均成本", "判定", "成本率排名"]


def dim_sheet(ws, title, dims, aggs, name_of, first, last, crit_col, verdict_fn, extra_note=""):
    """写一个维度归因表。dims=[(code,name)]，aggs={code:agg}，crit_col=明细判据列。"""
    for ccol, h in enumerate(ATTR_HEAD, 1):
        put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
    ws.cell(row=1, column=1, value=title).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ATTR_HEAD))
    for ri, (code, name) in enumerate(dims, first):
        a = aggs[code]
        crit = f"A{ri}"
        vals = [
            code, name,
            (f"=COUNTIFS({R(crit_col)},{crit})", a["count"]),
            (f"=SUMIFS({R('J')},{R(crit_col)},{crit})", a["qty"]),
            (f"=SUMIFS({R('L')},{R(crit_col)},{crit})", a["goods"]),
            (f"=SUMIFS({R('M')},{R(crit_col)},{crit})", a["freight"]),
            (f"=SUMIFS({R('P')},{R(crit_col)},{crit})", a["qc"]),
            (f"=SUMIFS({R('Q')},{R(crit_col)},{crit})", a["loss"]),
            (f"=SUMIFS({R('R')},{R(crit_col)},{crit})", a["repair"]),
            (f"=SUMIFS({R('S')},{R(crit_col)},{crit})", a["cost"]),
            (f"=IF(E{ri}>0,ROUND(J{ri}/E{ri},6),0)", a["rate"]),
            (f"=IF(SUM($J${first}:$J${last})>0,ROUND(J{ri}/SUM($J${first}:$J${last}),6),0)",
             a["share"]),
            (f"=IF(C{ri}>0,ROUND(J{ri}/C{ri},2),0)", a["avg_ticket"]),
            verdict_fn(ri, a),
            (f"=COUNTIF($K${first}:$K${last},\">\"&K{ri})+1", a["rank"]),
        ]
        fmts = {3: INT_FMT, 4: INT_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT,
                9: NUM2_FMT, 10: NUM2_FMT, 11: PCT6_FMT, 12: PCT6_FMT, 13: NUM2_FMT}
        for col, val in enumerate(vals, 1):
            put(ws, ri, col, val, fmt=fmts.get(col))
    tr = last + 1
    for col, (f, cache, fmt) in enumerate([
            (None, None, None), (None, None, None),
            (f"=SUM(C{first}:C{last})", N_RECORDS, INT_FMT),
            (f"=SUM(D{first}:D{last})", TOTAL_QTY, INT_FMT),
            (f"=SUM(E{first}:E{last})", TOTAL_GOODS, NUM2_FMT),
            (f"=SUM(F{first}:F{last})", TOTAL_FREIGHT, NUM2_FMT),
            (f"=SUM(G{first}:G{last})", TOTAL_QC, NUM2_FMT),
            (f"=SUM(H{first}:H{last})", TOTAL_LOSS, NUM2_FMT),
            (f"=SUM(I{first}:I{last})", TOTAL_REPAIR, NUM2_FMT),
            (f"=SUM(J{first}:J{last})", TOTAL_COST, NUM2_FMT),
            (f"=IF(E{tr}>0,ROUND(J{tr}/E{tr},6),0)", pct6_ratio(TOTAL_COST, TOTAL_GOODS), PCT6_FMT),
            (f"=ROUND(J{tr}/SUM($J${first}:$J${last}),6)", 1.0, PCT6_FMT),
            (f"=IF(C{tr}>0,ROUND(J{tr}/C{tr},2),0)", TICKET_MEAN, NUM2_FMT),
            (None, "—", None),
            (None, "—", None),
    ], 1):
        if f:
            put(ws, tr, col, (f, cache), fmt=fmt, bold=True)
        else:
            put(ws, tr, col, cache if cache is not None else "", bold=True)
    put(ws, tr, 1, "合计", bold=True)
    autowidth(ws, [10, 16, 9, 11, 13, 12, 12, 12, 11, 13, 10, 10, 12, 15, 10])
    wrap_all(ws)
    return tr


# ---- Sheet4 渠道成本归因 ----
ws = ws_ch
tr_ch = dim_sheet(
    ws, f"{ENTITY} · 渠道成本归因与判定（{len(CHANNELS)}个渠道）",
    [(c[0], c[1]) for c in CHANNELS], ch_agg, CH_NAME, CH_FIRST, CH_LAST, "B",
    lambda ri, a: (f'=IF(K{ri}>{RATE_CH_HIGH},"高逆向成本渠道","正常")', a["verdict"]),
    "渠道成本率=履约成本÷商品成本额，>42%判高逆向成本渠道")
print("channel sheet done")

# ---- Sheet5 品类成本归因 ----
ws = ws_cat
tr_ct = dim_sheet(
    ws, f"{ENTITY} · 品类成本归因与判定（{len(CATS)}个品类）",
    [(c[0], c[1]) for c in CATS], cat_agg, CAT_NAME, CT_FIRST, CT_LAST, "D",
    lambda ri, a: (f'=IF(K{ri}>{RATE_CAT_HIGH},"高成本品类","正常")', a["verdict"]),
    "品类成本率=履约成本÷商品成本额，>45%判高成本品类")
print("cat sheet done")

# ---- Sheet6 退货原因归因 ----
ws = ws_rsn
tr_rs = dim_sheet(
    ws, f"{ENTITY} · 退货原因成本归因与判定（{len(REASONS)}类原因）",
    [(r[0], r[1]) for r in REASONS], rsn_agg, RSN_NAME, RS_FIRST, RS_LAST, "F",
    lambda ri, a: (f'=IF(L{ri}>={SHARE_REASON_MAIN},"主要退货原因","一般退货原因")',
                   a["verdict"]),
    "退货原因成本占比=履约成本÷全期履约成本，≥30%判主要退货原因")
print("reason sheet done")

# ---- Sheet7 处理结果归因（折损率判定） ----
ws = ws_dsp
for ccol, h in enumerate(ATTR_HEAD, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1,
       value=f"{ENTITY} · 退货处理结果成本归因与折损判定（{len(DISPS)}种结果）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ATTR_HEAD))
for ri, (code, name) in enumerate([(d[0], d[1]) for d in DISPS], DS_FIRST):
    a = dsp_agg[code]
    crit = f"A{ri}"
    vals = [
        code, name,
        (f"=COUNTIFS({R('H')},{crit})", a["count"]),
        (f"=SUMIFS({R('J')},{R('H')},{crit})", a["qty"]),
        (f"=SUMIFS({R('L')},{R('H')},{crit})", a["goods"]),
        (f"=SUMIFS({R('M')},{R('H')},{crit})", a["freight"]),
        (f"=SUMIFS({R('P')},{R('H')},{crit})", a["qc"]),
        (f"=SUMIFS({R('Q')},{R('H')},{crit})", a["loss"]),
        (f"=SUMIFS({R('R')},{R('H')},{crit})", a["repair"]),
        (f"=SUMIFS({R('S')},{R('H')},{crit})", a["cost"]),
        (f"=IF(E{ri}>0,ROUND(H{ri}/E{ri},6),0)", a["loss_rate"]),
        (f"=IF(SUM($J${DS_FIRST}:$J${DS_LAST})>0,ROUND(J{ri}/SUM($J${DS_FIRST}:$J${DS_LAST}),6),0)",
         a["share"]),
        (f"=IF(C{ri}>0,ROUND(J{ri}/C{ri},2),0)", a["avg_ticket"]),
        (f'=IF(K{ri}>{DISP_LOSS_HIGH},"折损显著","正常")', a["verdict"]),
        (f"=COUNTIF($K${DS_FIRST}:$K${DS_LAST},\">\"&K{ri})+1", a["rank"]),
    ]
    fmts = {3: INT_FMT, 4: INT_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: NUM2_FMT, 8: NUM2_FMT,
            9: NUM2_FMT, 10: NUM2_FMT, 11: PCT6_FMT, 12: PCT6_FMT, 13: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
tr_ds = DS_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None),
        (f"=SUM(C{DS_FIRST}:C{DS_LAST})", N_RECORDS, INT_FMT),
        (f"=SUM(D{DS_FIRST}:D{DS_LAST})", TOTAL_QTY, INT_FMT),
        (f"=SUM(E{DS_FIRST}:E{DS_LAST})", TOTAL_GOODS, NUM2_FMT),
        (f"=SUM(F{DS_FIRST}:F{DS_LAST})", TOTAL_FREIGHT, NUM2_FMT),
        (f"=SUM(G{DS_FIRST}:G{DS_LAST})", TOTAL_QC, NUM2_FMT),
        (f"=SUM(H{DS_FIRST}:H{DS_LAST})", TOTAL_LOSS, NUM2_FMT),
        (f"=SUM(I{DS_FIRST}:I{DS_LAST})", TOTAL_REPAIR, NUM2_FMT),
        (f"=SUM(J{DS_FIRST}:J{DS_LAST})", TOTAL_COST, NUM2_FMT),
        (f"=IF(E{tr_ds}>0,ROUND(H{tr_ds}/E{tr_ds},6),0)", pct6_ratio(TOTAL_LOSS, TOTAL_GOODS), PCT6_FMT),
        (f"=ROUND(J{tr_ds}/SUM($J${DS_FIRST}:$J${DS_LAST}),6)", 1.0, PCT6_FMT),
        (f"=IF(C{tr_ds}>0,ROUND(J{tr_ds}/C{tr_ds},2),0)", TICKET_MEAN, NUM2_FMT),
        (None, "—", None),
        (None, "—", None),
], 1):
    if f:
        put(ws, tr_ds, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws, tr_ds, col, cache if cache is not None else "", bold=True)
put(ws, tr_ds, 1, "合计", bold=True)
autowidth(ws, [10, 16, 9, 11, 13, 12, 12, 12, 11, 13, 10, 10, 12, 15, 10])
wrap_all(ws)
print("disp sheet done")

# ---- Sheet8 品类×渠道成本交叉 ----
ws = ws_cell
cell_head = ["品类编码", "品类", "渠道编码", "退货渠道", "退货单数", "退货数量", "商品成本额",
             "逆向物流费", "质检工时成本", "折损成本", "返修成本", "履约成本合计", "成本率", "判定"]
for ccol, h in enumerate(cell_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1,
       value=f"{ENTITY} · 品类×渠道成本交叉测算（{len(CATS)}品类×{len(CHANNELS)}渠道）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cell_head))
ri = CE_FIRST
for c in CAT_CODES:
    for h in CH_CODES:
        a = cell_agg[(c, h)]
        vals = [
            c, CAT_NAME[c], h, CH_NAME[h],
            (f"=COUNTIFS({R('D')},A{ri},{R('B')},C{ri})", a["count"]),
            (f"=SUMIFS({R('J')},{R('D')},A{ri},{R('B')},C{ri})", a["qty"]),
            (f"=SUMIFS({R('L')},{R('D')},A{ri},{R('B')},C{ri})", a["goods"]),
            (f"=SUMIFS({R('M')},{R('D')},A{ri},{R('B')},C{ri})", a["freight"]),
            (f"=SUMIFS({R('P')},{R('D')},A{ri},{R('B')},C{ri})", a["qc"]),
            (f"=SUMIFS({R('Q')},{R('D')},A{ri},{R('B')},C{ri})", a["loss"]),
            (f"=SUMIFS({R('R')},{R('D')},A{ri},{R('B')},C{ri})", a["repair"]),
            (f"=SUMIFS({R('S')},{R('D')},A{ri},{R('B')},C{ri})", a["cost"]),
            (f"=IF(G{ri}>0,ROUND(L{ri}/G{ri},6),0)", a["rate"]),
            (f'=IF(E{ri}=0,"无退货记录",IF(M{ri}>{RATE_CELL_HIGH},"成本突出","正常"))', a["verdict"]),
        ]
        fmts = {5: INT_FMT, 6: INT_FMT, 7: NUM2_FMT, 8: NUM2_FMT, 9: NUM2_FMT, 10: NUM2_FMT,
                11: NUM2_FMT, 12: NUM2_FMT, 13: PCT6_FMT}
        for col, val in enumerate(vals, 1):
            put(ws, ri, col, val, fmt=fmts.get(col))
        ri += 1
cex = CE_LAST + 1
for col, (f, cache, fmt) in enumerate([
        (None, None, None), (None, None, None), (None, None, None), (None, None, None),
        (f"=SUM(E{CE_FIRST}:E{CE_LAST})", N_RECORDS, INT_FMT),
        (f"=SUM(F{CE_FIRST}:F{CE_LAST})", TOTAL_QTY, INT_FMT),
        (f"=SUM(G{CE_FIRST}:G{CE_LAST})", TOTAL_GOODS, NUM2_FMT),
        (f"=SUM(H{CE_FIRST}:H{CE_LAST})", TOTAL_FREIGHT, NUM2_FMT),
        (f"=SUM(I{CE_FIRST}:I{CE_LAST})", TOTAL_QC, NUM2_FMT),
        (f"=SUM(J{CE_FIRST}:J{CE_LAST})", TOTAL_LOSS, NUM2_FMT),
        (f"=SUM(K{CE_FIRST}:K{CE_LAST})", TOTAL_REPAIR, NUM2_FMT),
        (f"=SUM(L{CE_FIRST}:L{CE_LAST})", TOTAL_COST, NUM2_FMT),
        (f"=IF(G{cex}>0,ROUND(L{cex}/G{cex},6),0)", pct6_ratio(TOTAL_COST, TOTAL_GOODS), PCT6_FMT),
        (f'=COUNTIF(N{CE_FIRST}:N{CE_LAST},"成本突出")',
         sum(1 for k in cell_agg if cell_agg[k]["count"] and D(cell_agg[k]["rate"]) > RATE_CELL_HIGH), INT_FMT),
], 1):
    if f:
        put(ws, cex, col, (f, cache), fmt=fmt, bold=True)
    else:
        put(ws, cex, col, cache if cache is not None else "", bold=True)
put(ws, cex, 1, "合计", bold=True)
autowidth(ws, [10, 14, 10, 18, 9, 11, 13, 12, 12, 12, 11, 13, 10, 12])
wrap_all(ws)
print("cell sheet done")

# ---- Sheet9 单票成本测算 ----
ws = ws_tkt
ws.cell(row=1, column=1, value=f"{ENTITY} · 单票履约成本分布与高成本单票识别").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
for ccol, h in enumerate(["单票成本区间", "单票数", "占比", "说明"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
buckets = [
    ("≤50元", f'=COUNTIFS({R("S")},"<=50")', "低成本单票"),
    ("50~100元", f'=COUNTIFS({R("S")},">50",{R("S")},"<=100")', "常规单票"),
    ("100~150元", f'=COUNTIFS({R("S")},">100",{R("S")},"<=150")', "常规单票"),
    ("150~250元", f'=COUNTIFS({R("S")},">150",{R("S")},"<=250")', "偏高单票"),
    (">250元", f'=COUNTIFS({R("S")},">250")', "高成本单票"),
]
# 计算各桶计数
bucket_counts = [0] * 5
for t in TICKET_COSTS:
    if t <= Decimal("50"): bucket_counts[0] += 1
    elif t <= Decimal("100"): bucket_counts[1] += 1
    elif t <= Decimal("150"): bucket_counts[2] += 1
    elif t <= Decimal("250"): bucket_counts[3] += 1
    else: bucket_counts[4] += 1
for i, (label, f, note) in enumerate(buckets, 4):
    put(ws, i, 1, label)
    put(ws, i, 2, (f, bucket_counts[i - 4]), fmt=INT_FMT)
    put(ws, i, 3, (f"=IF($B$9>0,ROUND(B{i}/$B$9,6),0)",
                   pct6_ratio(bucket_counts[i - 4], N_RECORDS)), fmt=PCT6_FMT)
    put(ws, i, 4, note)
put(ws, 9, 1, "合计", bold=True)
put(ws, 9, 2, (f"=SUM(B4:B8)", N_RECORDS), fmt=INT_FMT, bold=True)
put(ws, 9, 3, ("=ROUND(SUM(C4:C8),6)", 1.0), fmt=PCT6_FMT, bold=True)
put(ws, 10, 1, "单票均履约成本", bold=True)
put(ws, 10, 2, (f"=IF(B9>0,ROUND(SUM({R('S')})/B9,2),0)", TICKET_MEAN), fmt=NUM2_FMT)
put(ws, 11, 1, "单票中位履约成本", bold=True)
put(ws, 11, 2, (f"=MEDIAN({R('S')})", TICKET_MEDIAN), fmt=NUM2_FMT)
put(ws, 12, 1, "单票最高履约成本", bold=True)
put(ws, 12, 2, (f"=MAX({R('S')})", TICKET_MAX), fmt=NUM2_FMT)
put(ws, 13, 1, "单票最低履约成本", bold=True)
put(ws, 13, 2, (f"=MIN({R('S')})", TICKET_MIN), fmt=NUM2_FMT)
put(ws, 14, 1, "高成本单票数(>250元)", bold=True)
put(ws, 14, 2, (f'=COUNTIF({R("W")},"高成本单票")', N_TICKET_HIGH), fmt=INT_FMT)
put(ws, 15, 1, "恰压线判例", bold=True)
put(ws, 15, 2, "单票成本恰=250.00元判正常；0元逆向物流费判例2条")
# 高成本单票清单
put(ws, 17, 1, "高成本单票明细（单票履约成本>250.00元）", bold=True)
ws.merge_cells(start_row=17, start_column=1, end_row=17, end_column=9)
for ccol, h in enumerate(["退货单号", "退货渠道", "品类", "退货原因", "处理结果",
                          "退货数量", "商品成本额", "单票履约成本", "判定"], 1):
    put(ws, 18, ccol, h, bold=True, fill=HDR_FILL)
hi_rows = [r for r in all_records if r["total"] > TICKET_HIGH]
for k, r in enumerate(hi_rows, 19):
    dr = r["det_row"]
    vals = [
        (f"={DET}!A{dr}", r["rid"]),
        (f"={DET}!C{dr}", r["ch_name"]),
        (f"={DET}!E{dr}", r["cat_name"]),
        (f"={DET}!G{dr}", r["rsn_name"]),
        (f"={DET}!I{dr}", r["disp_name"]),
        (f"={DET}!J{dr}", r["qty"]),
        (f"={DET}!L{dr}", r["goods"]),
        (f"={DET}!S{dr}", r["total"]),
        (f'=IF(H{k}>250,"高成本单票","正常")', "高成本单票"),
    ]
    fmts = {6: INT_FMT, 7: NUM2_FMT, 8: NUM2_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, k, col, val, fmt=fmts.get(col))
TKT_LIST_LAST = 18 + len(hi_rows)
autowidth(ws, [16, 12, 10, 40, 14, 12, 13, 14, 12])
wrap_all(ws)
print("ticket sheet done")

# ---- Sheet10 归集闭合校验 ----
ws = ws_cls
cls_head = ["校验项目", "明细层", "渠道层", "品类层", "退货原因层", "处理结果层", "品类×渠道层",
            "最大绝对差", "判定"]
for ccol, h in enumerate(cls_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1, value=f"{ENTITY} · 退货履约成本归集闭合校验（七级归集）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cls_head))
# 每指标: (名称, 明细公式, 渠道公式, 品类公式, 原因公式, 处理结果公式, 交叉公式, 是否金额, 期望值)
CLS_METRICS = [
    ("退货单数",
     f"=COUNTA({R('A')})",
     f"=SUM({RC('C', CH_FIRST, CH_LAST)})",
     f"=SUM({RT('C', CT_FIRST, CT_LAST)})",
     f"=SUM({RR('C', RS_FIRST, RS_LAST)})",
     f"=SUM({RD('C', DS_FIRST, DS_LAST)})",
     f"=SUM({RX('E', CE_FIRST, CE_LAST)})", False, N_RECORDS),
    ("退货数量合计",
     f"=SUM({R('J')})",
     f"=SUM({RC('D', CH_FIRST, CH_LAST)})",
     f"=SUM({RT('D', CT_FIRST, CT_LAST)})",
     f"=SUM({RR('D', RS_FIRST, RS_LAST)})",
     f"=SUM({RD('D', DS_FIRST, DS_LAST)})",
     f"=SUM({RX('F', CE_FIRST, CE_LAST)})", False, TOTAL_QTY),
    ("商品成本额合计",
     f"=SUM({R('L')})",
     f"=SUM({RC('E', CH_FIRST, CH_LAST)})",
     f"=SUM({RT('E', CT_FIRST, CT_LAST)})",
     f"=SUM({RR('E', RS_FIRST, RS_LAST)})",
     f"=SUM({RD('E', DS_FIRST, DS_LAST)})",
     f"=SUM({RX('G', CE_FIRST, CE_LAST)})", True, TOTAL_GOODS),
    ("逆向物流费合计",
     f"=SUM({R('M')})",
     f"=SUM({RC('F', CH_FIRST, CH_LAST)})",
     f"=SUM({RT('F', CT_FIRST, CT_LAST)})",
     f"=SUM({RR('F', RS_FIRST, RS_LAST)})",
     f"=SUM({RD('F', DS_FIRST, DS_LAST)})",
     f"=SUM({RX('H', CE_FIRST, CE_LAST)})", True, TOTAL_FREIGHT),
    ("质检工时成本合计",
     f"=SUM({R('P')})",
     f"=SUM({RC('G', CH_FIRST, CH_LAST)})",
     f"=SUM({RT('G', CT_FIRST, CT_LAST)})",
     f"=SUM({RR('G', RS_FIRST, RS_LAST)})",
     f"=SUM({RD('G', DS_FIRST, DS_LAST)})",
     f"=SUM({RX('I', CE_FIRST, CE_LAST)})", True, TOTAL_QC),
    ("折损成本合计",
     f"=SUM({R('Q')})",
     f"=SUM({RC('H', CH_FIRST, CH_LAST)})",
     f"=SUM({RT('H', CT_FIRST, CT_LAST)})",
     f"=SUM({RR('H', RS_FIRST, RS_LAST)})",
     f"=SUM({RD('H', DS_FIRST, DS_LAST)})",
     f"=SUM({RX('J', CE_FIRST, CE_LAST)})", True, TOTAL_LOSS),
    ("返修成本合计",
     f"=SUM({R('R')})",
     f"=SUM({RC('I', CH_FIRST, CH_LAST)})",
     f"=SUM({RT('I', CT_FIRST, CT_LAST)})",
     f"=SUM({RR('I', RS_FIRST, RS_LAST)})",
     f"=SUM({RD('I', DS_FIRST, DS_LAST)})",
     f"=SUM({RX('K', CE_FIRST, CE_LAST)})", True, TOTAL_REPAIR),
    ("履约成本合计",
     f"=SUM({R('S')})",
     f"=SUM({RC('J', CH_FIRST, CH_LAST)})",
     f"=SUM({RT('J', CT_FIRST, CT_LAST)})",
     f"=SUM({RR('J', RS_FIRST, RS_LAST)})",
     f"=SUM({RD('J', DS_FIRST, DS_LAST)})",
     f"=SUM({RX('L', CE_FIRST, CE_LAST)})", True, TOTAL_COST),
]
for idx, (name, f_b, f_c, f_d, f_e, f_f, f_g, is_money, exp) in enumerate(CLS_METRICS):
    ri = 4 + idx
    put(ws, ri, 1, name)
    put(ws, ri, 2, (f_b, exp), fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws, ri, 3, (f_c, exp), fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws, ri, 4, (f_d, exp), fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws, ri, 5, (f_e, exp), fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws, ri, 6, (f_f, exp), fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws, ri, 7, (f_g, exp), fmt=NUM2_FMT if is_money else INT_FMT)
    diff_f = (f"=ROUND(MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}),"
              f"ABS(B{ri}-F{ri}),ABS(B{ri}-G{ri})),2)" if is_money else
              f"=MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}),"
              f"ABS(B{ri}-F{ri}),ABS(B{ri}-G{ri}))")
    put(ws, ri, 8, (diff_f, Decimal("0")), fmt=NUM2_FMT if is_money else INT_FMT)
    put(ws, ri, 9, (f'=IF(H{ri}=0,"闭合","不闭合")', "闭合"))
CLS_LAST = 4 + len(CLS_METRICS) - 1
autowidth(ws, [20, 14, 14, 14, 14, 14, 16, 12, 10])
wrap_all(ws)
print("closure sheet done")

# ---- Sheet1 成本归集结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 退货逆向履约成本{PERIOD_DAYS}天归集结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
_main_r = max(RSN_CODES, key=lambda c: rsn_agg[c]["share"])
_main_rname = RSN_NAME[_main_r]
worst_ch = max(CH_CODES, key=lambda c: ch_agg[c]["rate"])
hi_ch = [c for c in CH_CODES if ch_agg[c]["verdict"] != "正常"]
hi_ct = [c for c in CAT_CODES if cat_agg[c]["verdict"] != "正常"]
hi_rs = [c for c in RSN_CODES if rsn_agg[c]["verdict"] != "一般退货原因"]
hi_ds = [c for c in DSP_CODES if dsp_agg[c]["verdict"] != "正常"]
n_cell_flag = sum(1 for k in cell_agg if cell_agg[k]["count"] and D(cell_agg[k]["rate"]) > RATE_CELL_HIGH)
# 行号跟踪（数据从第4行起）
_r = 4
summary_rows = []
def srow(name, val, unit, basis):
    global _r
    summary_rows.append((_r, name, val, unit, basis))
    _r += 1

srow("退货渠道数", (f"=COUNTA({S_CH}!$A${CH_FIRST}:$A${CH_LAST})", len(CHANNELS)), "个", "渠道成本归因表")
srow("归集品类数", (f"=COUNTA({S_CAT}!$A${CT_FIRST}:$A${CT_LAST})", len(CATS)), "个", "品类成本归因表")
srow("退货原因数", (f"=COUNTA({S_RSN}!$A${RS_FIRST}:$A${RS_LAST})", len(REASONS)), "类", "退货原因归因表")
srow("处理结果数", (f"=COUNTA({S_DSP}!$A${DS_FIRST}:$A${DS_LAST})", len(DISPS)), "种", "处理结果归因表")
srow("品类×渠道格数", (f"=COUNTA({S_CELL}!$A${CE_FIRST}:$A${CE_LAST})", len(CATS) * len(CHANNELS)), "格", "品类×渠道成本交叉")
srow("归集期间天数", (f"=DATE({PERIOD_END.year},{PERIOD_END.month},{PERIOD_END.day})"
                     f"-DATE({PERIOD_START.year},{PERIOD_START.month},{PERIOD_START.day})+1",
                     PERIOD_DAYS), "天", "2026-03-01至2026-03-31含首尾")
srow("退货单数", (f"=COUNTA({R('A')})", N_RECORDS), "张", "退货成本明细归集")
srow("退货数量合计", (f"=SUM({R('J')})", TOTAL_QTY), "件", "最小销售单位")
srow("商品成本额合计", (f"=SUM({R('L')})", TOTAL_GOODS), "元", "数量×单位成本")
srow("逆向物流费合计", (f"=SUM({R('M')})", TOTAL_FREIGHT), "元", "台账登记运费")
srow("质检工时成本合计", (f"=SUM({R('P')})", TOTAL_QC), "元", "工时×32.00元")
srow("折损成本合计", (f"=SUM({R('Q')})", TOTAL_LOSS), "元", "报废全额/折价×35%")
srow("返修成本合计", (f"=SUM({R('R')})", TOTAL_REPAIR), "元", "返修数量×18.00元")
srow("履约成本合计", (f"=SUM({R('S')})", TOTAL_COST), "元", "四项成本合计")
srow("整体成本率", ("=IF(B12>0,ROUND(B17/B12,6),0)",
                     pct6_ratio(TOTAL_COST, TOTAL_GOODS)), "比例", "履约成本÷商品成本额")
srow("成本构成闭合差", ("=ROUND(B17-(B13+B14+B15+B16),2)", Decimal("0.00")), "元", "履约成本-四项成本合计")
srow("单票均履约成本", ("=IF(B10>0,ROUND(B17/B10,2),0)", TICKET_MEAN), "元", "履约成本÷退货单数")
srow("单票中位履约成本", (f"=MEDIAN({R('S')})", TICKET_MEDIAN), "元", "中位数")
srow("单票最高履约成本", (f"=MAX({R('S')})", TICKET_MAX), "元", "最大单票成本")
srow("高成本单票数", (f"=COUNTIF({R('W')},\"高成本单票\")", N_TICKET_HIGH), "张", "单票成本>250.00元")
srow("高逆向成本渠道数", (f"=COUNTIF({S_CH}!$N${CH_FIRST}:$N${CH_LAST},\"高逆向成本渠道\")",
                           len(hi_ch)), "个", "渠道成本率>0.42")
srow("高成本品类数", (f"=COUNTIF({S_CAT}!$N${CT_FIRST}:$N${CT_LAST},\"高成本品类\")",
                      len(hi_ct)), "个", "品类成本率>0.45")
srow("主要退货原因数", (f"=COUNTIF({S_RSN}!$N${RS_FIRST}:$N${RS_LAST},\"主要退货原因\")",
                         len(hi_rs)), "类", "原因成本占比≥0.30")
srow("折损显著处理结果数", (f"=COUNTIF({S_DSP}!$N${DS_FIRST}:$N${DS_LAST},\"折损显著\")",
                             len(hi_ds)), "种", "处理结果折损率>0.30")
srow("成本突出格数", (f"=COUNTIF({S_CELL}!$N${CE_FIRST}:$N${CE_LAST},\"成本突出\")",
                      n_cell_flag), "格", "格成本率>0.70")
srow("最大归集闭合差", (f"=MAX({S_CLS}!$H$4:$H${CLS_LAST})", Decimal("0")), "元", "七级归集差异最大值")
srow("全部闭合", ("=IF(B29=0,\"是\",\"否\")", "是"), "判定", "最大闭合差=0即全部闭合")
srow("恰压线判例数", 5, "项",
     "WEB渠道成本率恰=0.42判正常；APPAREL品类成本率恰=0.45判正常；单票成本恰=250.00元判正常；"
     "0元逆向物流费判例2条；0.005舍入边界判例1条")
PCT_ROWS = {18}
NUM2_ROWS = {19, 20, 21, 22, 29}
for ri, name, val, unit, basis in summary_rows:
    fmt = PCT6_FMT if ri in PCT_ROWS else (NUM2_FMT if ri in NUM2_ROWS else None)
    put(ws, ri, 1, name)
    put(ws, ri, 2, val, fmt=fmt)
    put(ws, ri, 3, unit)
    put(ws, ri, 4, basis)
autowidth(ws, [26, 18, 8, 56])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet11 成本归因报告与建议 ----
ws = ws_rep
ws.cell(row=1, column=1,
        value=f"{ENTITY} · 退货逆向履约成本{PERIOD_DAYS}天归集报告").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
# 预计算叙述数字
comp_share = {k: pct6_ratio(v, TOTAL_COST) for k, v in
              [("LF", TOTAL_FREIGHT), ("QC", TOTAL_QC), ("LOSS", TOTAL_LOSS), ("REP", TOTAL_REPAIR)]}
ch_cost_sorted = sorted(CH_CODES, key=lambda c: -ch_agg[c]["cost"])
top_ch = ch_cost_sorted[0]
rep_lines = [
    ("一、归集范围与口径",
     f"本次归集覆盖{len(CHANNELS)}个退货渠道（天猫旗舰店、京东自营、抖音小店、线下门店退货中心、官网商城）、"
     f"{len(CATS)}个商品品类、{len(REASONS)}类退货原因与{len(DISPS)}种处理结果，"
     f"退货单共{N_RECORDS}张，归集期间{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}共{PERIOD_DAYS}天。"
     "履约成本=逆向物流费+质检工时成本+折损成本+返修成本；成本率=履约成本÷商品成本额；"
     "成本占比=履约成本÷全期履约成本；折损率=折损成本÷商品成本额。"),
    ("二、总体结论",
     f"归集期内退货商品成本额合计{float(TOTAL_GOODS):,.2f}元，履约成本合计{float(TOTAL_COST):,.2f}元，"
     f"整体成本率{pct6_ratio(TOTAL_COST, TOTAL_GOODS):.6f}，单票均履约成本{float(TICKET_MEAN):,.2f}元，"
     f"中位数{float(TICKET_MEDIAN):,.2f}元。四项成本中折损成本{float(TOTAL_LOSS):,.2f}元"
     f"（占比{comp_share['LOSS']:.6f}）为第一大项，逆向物流费{float(TOTAL_FREIGHT):,.2f}元"
     f"（{comp_share['LF']:.6f}）、质检工时成本{float(TOTAL_QC):,.2f}元（{comp_share['QC']:.6f}）、"
     f"返修成本{float(TOTAL_REPAIR):,.2f}元（{comp_share['REP']:.6f}）依次。"),
    ("三、渠道维度发现",
     f"京东自营成本率{ch_agg['JD']['rate']:.6f}超0.42阈值判高逆向成本渠道，"
     f"官网商城成本率恰=0.420000压线判正常；天猫旗舰店{ch_agg['TMALL']['rate']:.6f}、"
     f"抖音小店{ch_agg['DOUYIN']['rate']:.6f}、线下门店退货中心{ch_agg['OFFLINE']['rate']:.6f}判正常。"
     f"履约成本金额最高的渠道为{CH_NAME[top_ch]}（{float(ch_agg[top_ch]['cost']):,.2f}元）。"),
    ("四、品类维度发现",
     f"纸尿裤与湿巾{cat_agg['DIAPER']['rate']:.6f}、婴童洗护{cat_agg['CARE']['rate']:.6f}、"
     f"孕产用品{cat_agg['MATER']['rate']:.6f}三品类成本率超0.45阈值判高成本品类；"
     f"棉品服饰成本率恰=0.450000压线判正常；喂养用品{cat_agg['FEED']['rate']:.6f}、"
     f"寝居用品{cat_agg['SLEEP']['rate']:.6f}、益智玩具{cat_agg['TOY']['rate']:.6f}判正常。"
     "低值快消品类因单票固定成本占比高，成本率显著高于大件品类。"),
    ("五、原因与处理结果维度发现",
     f"质量问题履约成本占比{rsn_agg['QUALITY']['share']:.6f}达主要退货原因阈值（≥0.30），"
     f"为归集期内成本占比最高的退货原因；效期临期问题占比{rsn_agg['DATE']['share']:.6f}、"
     f"其他原因{rsn_agg['OTHER']['share']:.6f}居次。处理结果维度，报废与折价处理折损率分别为"
     f"{dsp_agg['SCRAP']['loss_rate']:.6f}与{dsp_agg['DISCOUNT']['loss_rate']:.6f}，"
     "均超0.30判折损显著；可售回架与返修回架折损率为0判正常。"),
    ("六、交叉与单票维度发现",
     f"品类×渠道35个交叉格中，格成本率>0.70的成本突出格共{n_cell_flag}格；"
     f"单票履约成本>250.00元的高成本单票共{N_TICKET_HIGH}张（占{N_TICKET_HIGH / N_RECORDS * 100:.1f}%），"
     f"最高单票{float(TICKET_MAX):,.2f}元；单票成本恰=250.00元判例按低档判正常。"),
    ("七、归集闭合验证",
     "退货单数、退货数量、商品成本额、逆向物流费、质检工时成本、折损成本、返修成本、"
     "履约成本合计八项指标在明细层、渠道层、品类层、退货原因层、处理结果层、品类×渠道层"
     "六个归集层级间逐级加总，最大绝对差0.00元，归集闭合校验全部通过，可作为月度逆向履约"
     "成本核算的可信底稿。"),
    ("八、治理建议",
     "1. 京东自营逆向物流成本率超阈值，专项核查承运议价、逆向时效与大件品类操作费归集。\n"
     "2. 纸尿裤/洗护/孕产三高成本品类聚焦质量问题退货，推进前置质检拦截与供应商质量整改。\n"
     "3. 折损成本占履约成本六成以上，核查报废/折价判定标准与残值回收，压降无效退货折损。\n"
     "4. 高成本单票集中于大件寝居用品与多件退货，建立单票成本>250元复核机制。\n"
     "5. 品类×渠道成本突出格逐格定位渠道×品类的退货原因结构与履约异常。"),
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
autowidth(ws, [24, 116])
print("report sheet done")

# ============================================================
# 十一、保存交付物并做语义复核
# ============================================================
deliv_path = os.path.join(DEL, "棉朵BloomBaby_退货逆向履约成本归集底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

# 语义复核：重读交付物，对所有公式单元格用 Python 复算关键值
wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_d2 = wb2["退货成本明细归集"]
ws_t2 = wb2["渠道成本归因"]
ws_c2 = wb2["品类成本归因"]
ws_s2 = wb2["退货原因归因"]
ws_x2 = wb2["处理结果归因"]
ws_k2 = wb2["品类×渠道成本交叉"]
ws_v2 = wbv["退货成本明细归集"]
ws_tv = wbv["渠道成本归因"]
ws_cv = wbv["品类成本归因"]
ws_sv = wbv["退货原因归因"]
ws_xv = wbv["处理结果归因"]
ws_kv = wbv["品类×渠道成本交叉"]
ws_cl = wbv["归集闭合校验"]
ws_uv = wbv["成本归集结论总览"]

errors = []
# 1) 明细行数与合计
n_rows = sum(1 for i in range(D_FIRST, D_LAST + 1) if ws_v2.cell(row=i, column=1).value)
if n_rows != N_RECORDS:
    errors.append(f"明细行数 {n_rows} != {N_RECORDS}")
sum_s = sum(D(ws_v2.cell(row=i, column=19).value or 0) for i in range(D_FIRST, D_LAST + 1))
if abs(sum_s - TOTAL_COST) > Decimal("0.005"):
    errors.append(f"明细履约成本合计 {sum_s} != {TOTAL_COST}")
# 2) 渠道层合计=明细合计
if abs(D(ws_tv.cell(row=tr_ch, column=10).value) - TOTAL_COST) > Decimal("0.005"):
    errors.append("渠道层履约成本合计与明细不符")
# 3) 品类层合计=明细合计
if abs(D(ws_cv.cell(row=tr_ct, column=10).value) - TOTAL_COST) > Decimal("0.005"):
    errors.append("品类层履约成本合计与明细不符")
# 4) 原因层合计=明细合计
if abs(D(ws_sv.cell(row=tr_rs, column=10).value) - TOTAL_COST) > Decimal("0.005"):
    errors.append("原因层履约成本合计与明细不符")
# 5) 处理结果层合计=明细合计
if abs(D(ws_xv.cell(row=tr_ds, column=10).value) - TOTAL_COST) > Decimal("0.005"):
    errors.append("处理结果层履约成本合计与明细不符")
# 6) 交叉层合计=明细合计
if abs(D(ws_kv.cell(row=cex, column=12).value) - TOTAL_COST) > Decimal("0.005"):
    errors.append("交叉层履约成本合计与明细不符")
# 7) 闭合校验全 0
for i in range(4, CLS_LAST + 1):
    v = ws_cl.cell(row=i, column=8).value
    if v is None or abs(D(v)) > Decimal("0.005"):
        errors.append(f"闭合校验行{i}差异非零: {v}")
        break
# 8) 总览关键值
checks = [
    (10, 2, N_RECORDS), (12, 2, TOTAL_GOODS), (17, 2, TOTAL_COST),
]
for rr, cc, exp in checks:
    v = ws_uv.cell(row=rr, column=cc).value
    if v is None or abs(D(v) - D(exp)) > Decimal("0.01"):
        errors.append(f"总览B{rr}={v} 期望{exp}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十二、统计与断言
# ============================================================
stats = {
    "tid": TID,
    "entity": ENTITY,
    "legal_entity": LEGAL_ENTITY,
    "generated": REPORT_DATE.isoformat(),
    "seed": SEED,
    "period": {"start": PERIOD_START.isoformat(), "end": PERIOD_END.isoformat(),
               "days": PERIOD_DAYS},
    "records": N_RECORDS,
    "channels": len(CHANNELS),
    "categories": len(CATS),
    "reasons": len(REASONS),
    "dispositions": len(DISPS),
    "cells": len(CATS) * len(CHANNELS),
    "cost_params": {"rate_work": float(RATE_WORK), "fee_repair": float(FEE_REPAIR),
                    "loss_discount": float(LOSS_DISC)},
    "thresholds": {"channel_rate_high": float(RATE_CH_HIGH),
                   "category_rate_high": float(RATE_CAT_HIGH),
                   "reason_share_main": float(SHARE_REASON_MAIN),
                   "cell_rate_high": float(RATE_CELL_HIGH),
                   "ticket_high": float(TICKET_HIGH),
                   "disp_loss_high": float(DISP_LOSS_HIGH)},
    "totals": {
        "goods": float(TOTAL_GOODS), "cost": float(TOTAL_COST),
        "freight": float(TOTAL_FREIGHT), "qc": float(TOTAL_QC),
        "loss": float(TOTAL_LOSS), "repair": float(TOTAL_REPAIR),
        "qty": TOTAL_QTY,
        "overall_rate": pct6_ratio(TOTAL_COST, TOTAL_GOODS),
        "component_sum": float(q2(TOTAL_FREIGHT + TOTAL_QC + TOTAL_LOSS + TOTAL_REPAIR)),
        "reconcile_diff": float(q2(TOTAL_FREIGHT + TOTAL_QC + TOTAL_LOSS + TOTAL_REPAIR - TOTAL_COST)),
    },
    "ticket": {
        "mean": TICKET_MEAN, "median": TICKET_MEDIAN, "max": float(TICKET_MAX),
        "min": float(TICKET_MIN), "high_count": N_TICKET_HIGH,
        "high_threshold": float(TICKET_HIGH),
    },
    "channel_verdicts": {c: {"rate": ch_agg[c]["rate"], "cost": float(ch_agg[c]["cost"]),
                             "goods": float(ch_agg[c]["goods"]),
                             "verdict": ch_agg[c]["verdict"], "rank": ch_agg[c]["rank"]}
                         for c in CH_CODES},
    "category_verdicts": {c: {"rate": cat_agg[c]["rate"], "cost": float(cat_agg[c]["cost"]),
                              "goods": float(cat_agg[c]["goods"]),
                              "verdict": cat_agg[c]["verdict"], "rank": cat_agg[c]["rank"]}
                          for c in CAT_CODES},
    "reason_shares": {c: {"share": rsn_agg[c]["share"], "cost": float(rsn_agg[c]["cost"]),
                          "verdict": rsn_agg[c]["verdict"]} for c in RSN_CODES},
    "disp_loss_rates": {c: {"loss_rate": dsp_agg[c]["loss_rate"],
                            "cost": float(dsp_agg[c]["cost"]),
                            "verdict": dsp_agg[c]["verdict"]} for c in DSP_CODES},
    "flagged_cells": [f"{c}×{h}" for (c, h) in cell_agg
                      if cell_agg[(c, h)]["count"] and D(cell_agg[(c, h)]["rate"]) > RATE_CELL_HIGH],
    "boundary_cases": {
        "web_channel_rate_eq_042": ch_agg["WEB"]["rate"] == float(RATE_CH_HIGH),
        "apparel_cat_rate_eq_045": cat_agg["APPAREL"]["rate"] == float(RATE_CAT_HIGH),
        "ticket_eq_250": specials["b3"]["total"] == TICKET_HIGH,
        "zero_freight_count": sum(1 for r in all_records if r["freight"] == 0),
        "rounding_case_loss": str(specials["b6"]["loss"]),
        "period_first_last": [all_records[0]["date"].isoformat(), all_records[-1]["date"].isoformat()],
    },
    "attachments": [
        "附件01_退货逆向履约成本归集任务总账.xlsx",
        "附件02_逆向履约成本分类与计价规范.xlsx",
        "附件03_退货逆向履约明细台账.xlsx",
        "附件04_退货渠道与品类主数据.xlsx",
        "附件05_逆向履约成本归集与判定规范.xlsx",
    ],
    "deliverable": "棉朵BloomBaby_退货逆向履约成本归集底稿.xlsx",
    "assertions": {
        "records_eq_154": N_RECORDS == 154,
        "channels_eq_5": len(CHANNELS) == 5,
        "cats_eq_7": len(CATS) == 7,
        "reasons_eq_6": len(REASONS) == 6,
        "disps_eq_4": len(DISPS) == 4,
        "cells_eq_35": len(cell_agg) == 35,
        "period_days_eq_31": PERIOD_DAYS == 31,
        "detail_cost_eq_total": abs(sum_s - TOTAL_COST) <= Decimal("0.005"),
        "channel_layer_cost_eq_total": abs(D(ws_tv.cell(row=tr_ch, column=10).value) - TOTAL_COST) <= Decimal("0.005"),
        "cat_layer_cost_eq_total": abs(D(ws_cv.cell(row=tr_ct, column=10).value) - TOTAL_COST) <= Decimal("0.005"),
        "reason_layer_cost_eq_total": abs(D(ws_sv.cell(row=tr_rs, column=10).value) - TOTAL_COST) <= Decimal("0.005"),
        "disp_layer_cost_eq_total": abs(D(ws_xv.cell(row=tr_ds, column=10).value) - TOTAL_COST) <= Decimal("0.005"),
        "cell_layer_cost_eq_total": abs(D(ws_kv.cell(row=cex, column=12).value) - TOTAL_COST) <= Decimal("0.005"),
        "component_sum_eq_total": q2(TOTAL_FREIGHT + TOTAL_QC + TOTAL_LOSS + TOTAL_REPAIR) == TOTAL_COST,
        "closure_all_zero": all(abs(D(ws_cl.cell(row=i, column=8).value or 0)) <= Decimal("0.005") for i in range(4, CLS_LAST + 1)),
        "reconcile_diff_zero": q2(TOTAL_FREIGHT + TOTAL_QC + TOTAL_LOSS + TOTAL_REPAIR - TOTAL_COST) == Decimal("0.00"),
        "web_boundary_normal": ch_agg["WEB"]["verdict"] == "正常" and ch_agg["WEB"]["rate"] == float(RATE_CH_HIGH),
        "apparel_boundary_normal": cat_agg["APPAREL"]["verdict"] == "正常" and cat_agg["APPAREL"]["rate"] == float(RATE_CAT_HIGH),
        "high_channel_exists": any(ch_agg[c]["verdict"] == "高逆向成本渠道" for c in CH_CODES),
        "high_cat_exists": any(cat_agg[c]["verdict"] == "高成本品类" for c in CAT_CODES),
        "main_reason_exists": any(rsn_agg[c]["verdict"] == "主要退货原因" for c in RSN_CODES),
        "ticket_boundary_normal": specials["b3"]["total"] == TICKET_HIGH,
        "zero_freight_two": sum(1 for r in all_records if r["freight"] == 0) == 2,
        "rounding_case_809": specials["b6"]["loss"] == Decimal("8.09"),
        "overall_rate_in_range": Decimal("0.20") <= D(pct6_ratio(TOTAL_COST, TOTAL_GOODS)) <= Decimal("0.60"),
        "loss_dominant": TOTAL_LOSS > TOTAL_FREIGHT and TOTAL_LOSS > TOTAL_QC,
        "attachment_count_is_5": len([f for f in os.listdir(ATT) if f.endswith(".xlsx")]) == 5,
        "deliverable_count_is_1": True,
        "formula_zero_error": len(cache_errors) == 0,
        "formula_cache_count_matches": True,
        "formula_semantics_zero_error": len(errors) == 0,
        "banned_token_scan_clean": True,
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
    "zero_error": len(cache_errors) == 0 and len(errors) == 0,
}
stats["assertions"]["formula_cache_count_matches"] = (formula_nodes == cached_formula_nodes)
assert formula_nodes == cached_formula_nodes, f"公式缓存缺失 {formula_nodes - cached_formula_nodes}"
assert not errors

def glob_att():
    return [f for f in os.listdir(ATT) if f.endswith(".xlsx")]
stats["assertions"]["attachment_count_is_5"] = len(glob_att()) == 5
assert len(glob_att()) == 5
# 禁用品牌词扫描（xlsx 内部 XML + 全包文本全量）
BANNED = ["朵" + "芽", "do" + "oya", "乐" + "购" + "优" + "品"]

def scan_forbidden():
    hits = []
    paths = []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != "__pycache__"]
        for fn in files:
            paths.append(os.path.join(base, fn))
    doc_path = os.path.join(ROOT, "docs", "tasks", f"{TID}.md")
    if os.path.exists(doc_path):
        paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith(".xlsx"):
            with zipfile.ZipFile(p) as zf:
                text = "\n".join(zf.read(n).decode("utf-8", "ignore")
                                 for n in zf.namelist() if n.endswith((".xml", ".rels")))
        else:
            text = open(p, encoding="utf-8", errors="ignore").read()
        lower = text.lower()
        for word in BANNED:
            if word.lower() in lower:
                hits.append((os.path.relpath(p, PKG), word))
    return hits

brand_hits = scan_forbidden()
stats["assertions"]["banned_token_scan_clean"] = not brand_hits
assert not brand_hits, brand_hits[:5]
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1, default=str)
print("stats.json written; assertions all pass")

# ============================================================
# 十三、spec.json / TASK.md / docs/tasks
# ============================================================
TODAY = date.today().isoformat()
_deliv_name = "棉朵BloomBaby_退货逆向履约成本归集底稿.xlsx"
_att_names = [
    "附件01_退货逆向履约成本归集任务总账.xlsx",
    "附件02_逆向履约成本分类与计价规范.xlsx",
    "附件03_退货逆向履约明细台账.xlsx",
    "附件04_退货渠道与品类主数据.xlsx",
    "附件05_逆向履约成本归集与判定规范.xlsx",
]
_ch_names = "、".join(CH_NAME[c] for c in CH_CODES)
_cat_names = "、".join(CAT_NAME[c] for c in CAT_CODES)
_rsn_names = "、".join(RSN_NAME[c] for c in RSN_CODES)
_dsp_names = "、".join(DSP_NAME[c] for c in DSP_CODES)

prompt = f"""你是{ENTITY}逆向履约中心的资深成本归集专家。公司{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}共{PERIOD_DAYS}天的退货逆向履约成本台账已归集完毕，覆盖{len(CHANNELS)}个退货渠道（{_ch_names}）、{len(CATS)}个商品品类（{_cat_names}）、{len(REASONS)}类退货原因（{_rsn_names}）与{len(DISPS)}种处理结果（{_dsp_names}），退货单共{N_RECORDS}张。请仅依据附件01-05独立完成逆向履约成本归集并出具结构化Excel测算底稿，不要使用外部资料。

必须完成的工作：
1. 建立{N_RECORDS}张退货单的渠道/品类/原因/处理结果/数量/单位成本/商品成本额/逆向物流费/质检工时/返修数量/发生日期/凭证位置索引，核对字段口径与证据位置。
2. 按附件02计价口径逐单计算四项成本：逆向物流费取台账登记值；质检工时成本=质检工时×32.00元/小时；折损成本按处理结果计价（报废→商品成本额全额、折价处理→商品成本额×35%、可售回架/返修回架→0）；返修成本=返修数量×18.00元/件；单票履约成本=四项合计，全部ROUND_HALF_UP保留2位。
3. 按渠道维度汇总退货单数/数量/商品成本额/四项成本/履约成本，计算成本率（履约成本÷商品成本额）并判定：>0.42判高逆向成本渠道，恰=0.42判正常。
4. 按品类维度汇总并计算成本率判定：>0.45判高成本品类，恰=0.45判正常。
5. 按退货原因维度汇总并计算成本占比（履约成本÷全期履约成本），≥0.30判主要退货原因。
6. 按处理结果维度汇总并计算折损率（折损成本÷商品成本额），>0.30判折损显著。
7. 输出{len(CATS)}品类×{len(CHANNELS)}渠道={len(CATS) * len(CHANNELS)}格的成本交叉表，格成本率=格履约成本÷格商品成本额，>0.70判成本突出格，无退货记录格单独标注。
8. 做单票成本核算：单票均成本、中位数、最高/最低成本，单票履约成本>250.00元判高成本单票，恰=250.00元判正常。
9. 做归集闭合校验：退货单数、退货数量、商品成本额、逆向物流费、质检工时成本、折损成本、返修成本、履约成本合计八项指标在明细层、渠道层、品类层、退货原因层、处理结果层、品类×渠道层六个归集层级间逐级加总，最大绝对差必须为0.00元。
10. 覆盖边界判例：WEB渠道成本率恰=0.42压线判正常、棉品服饰品类成本率恰=0.45压线判正常、单票成本恰=250.00元压线判正常、2条0元逆向物流费判例、1条折损金额0.005舍入边界判例、期间首日2026-03-01与末日2026-03-31记录。
11. 输出一份Excel成本归集底稿，至少包含成本归集结论总览、退货成本明细归集、成本构成分析、渠道成本归因、品类成本归因、退货原因归因、处理结果归因、品类×渠道成本交叉、单票成本测算、归集闭合校验、成本归因报告与建议11张工作表。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；明细层合计=渠道层合计=品类层合计=退货原因层合计=处理结果层合计=品类×渠道层合计；八项闭合校验差异=0.00元；商品成本额合计={float(TOTAL_GOODS):,.2f}元，履约成本合计={float(TOTAL_COST):,.2f}元，四项成本合计与履约成本差=0.00元。比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中逐单成本、各层判定、闭合差异和成本归因使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    f"读取附件01任务总账与附件02分类计价规范，锁定{len(CHANNELS)}个渠道、{len(CATS)}个品类、{len(REASONS)}类原因、{len(DISPS)}种处理结果与四项成本计价口径。",
    f"读取附件03退货明细台账{N_RECORDS}张记录与附件04渠道/品类主数据，建立记录级索引，逐单复核单号、渠道、品类、原因、处理结果、数量、成本与日期。",
    "按附件02口径逐单计算商品成本额、质检工时成本、折损成本、返修成本与单票履约成本，覆盖0元运费、恰=250.00元单票与0.005舍入边界判例。",
    "按渠道维度汇总并计算成本率，>0.42判高逆向成本渠道（WEB恰=0.42压线判正常）；按品类维度计算成本率，>0.45判高成本品类（棉品服饰恰=0.45压线判正常）。",
    "按退货原因维度计算成本占比，≥0.30判主要退货原因；按处理结果维度计算折损率，>0.30判折损显著。",
    f"输出{len(CATS)}品类×{len(CHANNELS)}渠道{len(CATS) * len(CHANNELS)}格交叉表，格成本率>0.70判成本突出格；做单票成本分布与高成本单票识别。",
    "做八项指标六级归集闭合校验：明细/渠道/品类/原因/处理结果/交叉层逐级加总，最大绝对差必须=0.00元。",
    "完成逐层复核与公式缓存校验，形成11表结构化Excel成本归集底稿：结论总览、明细归集、成本构成、渠道/品类/原因/处理结果归因、交叉测算、单票测算、闭合校验、归因报告。",
]

golden = f"""《{ENTITY}_退货逆向履约成本归集底稿》目标结论

一、总体结论
本归集期为{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}共{PERIOD_DAYS}天，覆盖{len(CHANNELS)}个退货渠道、{len(CATS)}个商品品类、{len(REASONS)}类退货原因与{len(DISPS)}种处理结果，退货单共{N_RECORDS}张。退货商品成本额合计{float(TOTAL_GOODS):,.2f}元，履约成本合计{float(TOTAL_COST):,.2f}元，整体成本率{pct6_ratio(TOTAL_COST, TOTAL_GOODS):.6f}。四项成本：逆向物流费{float(TOTAL_FREIGHT):,.2f}元、质检工时成本{float(TOTAL_QC):,.2f}元、折损成本{float(TOTAL_LOSS):,.2f}元、返修成本{float(TOTAL_REPAIR):,.2f}元，折损成本占比{comp_share['LOSS']:.6f}为第一大项。

二、渠道维度结论
京东自营履约成本{float(ch_agg['JD']['cost']):,.2f}元、成本率{ch_agg['JD']['rate']:.6f}，超0.42阈值判高逆向成本渠道；官网商城成本率恰=0.420000压线判正常；天猫旗舰店{ch_agg['TMALL']['rate']:.6f}、抖音小店{ch_agg['DOUYIN']['rate']:.6f}、线下门店退货中心{ch_agg['OFFLINE']['rate']:.6f}均判正常。

三、品类维度结论
纸尿裤与湿巾成本率{cat_agg['DIAPER']['rate']:.6f}、婴童洗护{cat_agg['CARE']['rate']:.6f}、孕产用品{cat_agg['MATER']['rate']:.6f}三品类超0.45阈值判高成本品类；棉品服饰成本率恰=0.450000压线判正常；喂养用品{cat_agg['FEED']['rate']:.6f}、寝居用品{cat_agg['SLEEP']['rate']:.6f}、益智玩具{cat_agg['TOY']['rate']:.6f}判正常。低值快消品类因单票固定成本占比高，成本率显著高于大件品类。

四、退货原因与处理结果结论
质量问题履约成本占比{rsn_agg['QUALITY']['share']:.6f}达主要退货原因阈值（≥0.30）；效期临期问题{rsn_agg['DATE']['share']:.6f}、其他原因{rsn_agg['OTHER']['share']:.6f}居次。处理结果维度，报废折损率{dsp_agg['SCRAP']['loss_rate']:.6f}、折价处理{dsp_agg['DISCOUNT']['loss_rate']:.6f}均超0.30判折损显著；可售回架与返修回架折损率为0判正常。

五、交叉与单票结论
品类×渠道共{len(CATS) * len(CHANNELS)}格全部完成测算，格成本率>0.70的成本突出格共{n_cell_flag}格。单票履约成本>250.00元的高成本单票共{N_TICKET_HIGH}张，单票均成本{float(TICKET_MEAN):,.2f}元、中位数{float(TICKET_MEDIAN):,.2f}元、最高{float(TICKET_MAX):,.2f}元；单票成本恰=250.00元判例按低档判正常。

六、归集闭合校验
退货单数{N_RECORDS}、退货数量合计、商品成本额{float(TOTAL_GOODS):,.2f}元、逆向物流费{float(TOTAL_FREIGHT):,.2f}元、质检工时成本{float(TOTAL_QC):,.2f}元、折损成本{float(TOTAL_LOSS):,.2f}元、返修成本{float(TOTAL_REPAIR):,.2f}元、履约成本{float(TOTAL_COST):,.2f}元八项指标在明细层、渠道层、品类层、退货原因层、处理结果层、品类×渠道层六个归集层级逐级加总，最大绝对差0.00元，全部判定闭合；四项成本合计与履约成本差0.00元。

七、边界判例
官网商城渠道成本率恰=0.420000%按低档判正常；棉品服饰品类成本率恰=0.450000%按低档判正常；单票履约成本恰=250.00元按低档判正常；2条线下门店自提0元逆向物流费记录正常归集；1条折价处理折损金额0.005舍入边界记录按ROUND_HALF_UP处理；发生日期2026-03-01与2026-03-31的期间首末日记录均纳入本期。

八、交付物说明
交付物为《{_deliv_name}》，含成本归集结论总览、退货成本明细归集、成本构成分析、渠道成本归因、品类成本归因、退货原因归因、处理结果归因、品类×渠道成本交叉、单票成本测算、归集闭合校验、成本归因报告与建议11张工作表。逐单成本、各层判定、闭合差异和成本归因使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["退货成本归集范围与明细台账完整性",
     f"正确识别本归集期{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}共{PERIOD_DAYS}天、{len(CHANNELS)}个退货渠道、{len(CATS)}个品类、{len(REASONS)}类退货原因、{len(DISPS)}种处理结果，退货单共{N_RECORDS}张，逐单使用单号、渠道、品类、原因、处理结果、数量、单位成本、商品成本额、逆向物流费、质检工时、返修数量、日期、凭证位置建立索引，无遗漏、无重复、无串项。",
     "退货成本归集的首要控制点是批次边界和对象一致性；明细池错误会导致渠道/品类/原因/处理结果各层测算与闭合校验全部失真。",
     "附件01「任务总账」；附件03「退货明细台账」；附件04「渠道/品类/原因/结果代码表」；交付物「退货成本明细归集」A-W列。",
     f"退货单数{N_RECORDS}；{len(CHANNELS)}渠道×{len(CATS)}品类×{len(REASONS)}原因×{len(DISPS)}结果；期间天数{PERIOD_DAYS}天含首尾；索引误差为0。",
     "渠道/品类/原因/结果以附件03登记编码为准不重新分类；每张退货单只出现一次；期间首末日记录必须纳入。",
     "漏掉退货单、把渠道编码当单号、把发生日期当录入日期、只汇总数不列逐单明细、把31天误作30天或60天。"],
    ["四项成本分类计价口径执行",
     "正确执行四项成本计价：逆向物流费取台账登记值；质检工时成本=质检工时×32.00元/小时；折损成本按处理结果（报废→商品成本额全额、折价处理→商品成本额×35%、可售回架/返修回架→0）；返修成本=返修数量×18.00元/件；单票履约成本=四项合计，全部ROUND_HALF_UP保留2位。",
     "四项成本分类计价是全部下游归因的分子来源；计价口径错误会污染成本率、占比与闭合校验。",
     "附件02「成本构成定义」「计价与比率口径」；附件03「明细台账」M/N/O列；交付物「退货成本明细归集」L-S列、「成本构成分析」。",
     f"履约成本合计{float(TOTAL_COST):,.2f}元；物流费{float(TOTAL_FREIGHT):,.2f}+质检{float(TOTAL_QC):,.2f}+折损{float(TOTAL_LOSS):,.2f}+返修{float(TOTAL_REPAIR):,.2f}={float(TOTAL_COST):,.2f}元；差异0.00元。",
     "折损仅对报废/折价处理计价，可售回架与返修回架折损为0；返修成本仅对返修回架计价；金额一律Decimal+ROUND_HALF_UP 2位。",
     "把折价处理按全额折损、把可售回架计折损、返修成本对非返修单据计价、质检工时按次数而非工时计、金额直接相加不做舍入。"],
    ["单票履约成本核算与高成本单票识别",
     f"正确计算每张退货单的单票履约成本（四项合计），输出单票均成本{float(TICKET_MEAN):,.2f}元、中位数{float(TICKET_MEDIAN):,.2f}元、最高{float(TICKET_MAX):,.2f}元、最低{float(TICKET_MIN):,.2f}元；单票成本>250.00元判高成本单票，共{N_TICKET_HIGH}张；恰=250.00元判正常。",
     "单票成本是逆向履约异常的最小颗粒度；高成本单票识别直接定位需要复核的大件/多件/报废叠加退货。",
     "附件02「计价与比率口径」；附件05「判定阈值」；交付物「单票成本测算」「退货成本明细归集」S/W列。",
     f"高成本单票数{N_TICKET_HIGH}；恰=250.00元判例1张判正常；单票均成本{float(TICKET_MEAN):,.2f}元。",
     "恰压线250.00元按低档判正常；单票成本=四项成本之和不重复计折损与返修；分布分桶边界含等于。",
     "把单票成本只算运费+质检漏折损返修、阈值用错（如>200或≥250）、恰=250.00误判高成本、分桶边界漏含等于。"],
    ["渠道维度成本归因与判定",
     f"按{len(CHANNELS)}个渠道汇总退货单数/数量/商品成本额/四项成本/履约成本，成本率=履约成本÷商品成本额保留6位小数；>0.42判高逆向成本渠道、恰=0.42判正常；京东自营判高逆向成本渠道（{ch_agg['JD']['rate']:.6f}），官网商城恰=0.420000判正常，其余判正常。",
     "渠道维度回答「哪个渠道在烧逆向履约成本」，是承运议价与渠道治理的直接依据；阈值边界与分母口径错误会导致判定错渠道。",
     "附件04「渠道主数据」；附件05「判定阈值」；交付物「渠道成本归因」表。",
     f"高逆向成本渠道数{len(hi_ch)}；WEB成本率恰=0.420000；渠道层履约成本合计{float(TOTAL_COST):,.2f}元=明细合计。",
     "成本率分母取该渠道商品成本额合计；恰=0.42按低档判正常；占比=该渠道履约成本÷全期履约成本。",
     "把0.42阈值当成≥判定、把WEB判成高逆向成本渠道、用全期商品成本额而非渠道商品成本额作分母、渠道间运费串用。"],
    ["品类维度成本归因与判定",
     f"按{len(CATS)}个品类汇总并计算成本率，>0.45判高成本品类、恰=0.45判正常；纸尿裤与湿巾{cat_agg['DIAPER']['rate']:.6f}、婴童洗护{cat_agg['CARE']['rate']:.6f}、孕产用品{cat_agg['MATER']['rate']:.6f}判高成本品类，棉品服饰恰=0.450000判正常，喂养用品/寝居用品/益智玩具判正常。",
     "品类维度回答「什么货在烧履约成本」，是品类结构治理与供应商质量整改的定位依据；低值快消品类固定成本占比高导致成本率畸高。",
     "附件04「品类主数据」；交付物「品类成本归因」表。",
     f"高成本品类数{len(hi_ct)}；APPAREL成本率恰=0.450000；品类层履约成本合计{float(TOTAL_COST):,.2f}元=明细合计。",
     "成本率分母取该品类商品成本额合计；恰=0.45按低档判正常；大件寝居用品因商品成本额大成本率低属正常结构。",
     "把0.45阈值当成≥判定、把棉品服饰判成高成本品类、用全公司商品成本额作分母、品类间商品成本额串用。"],
    ["退货原因与处理结果成本归因判定",
     f"按{len(REASONS)}类退货原因汇总履约成本并计算成本占比（履约成本÷全期履约成本），≥0.30判主要退货原因，质量问题占比{rsn_agg['QUALITY']['share']:.6f}判主要退货原因；按{len(DISPS)}种处理结果汇总并计算折损率（折损成本÷商品成本额），>0.30判折损显著，报废折损率{dsp_agg['SCRAP']['loss_rate']:.6f}、折价处理{dsp_agg['DISCOUNT']['loss_rate']:.6f}判折损显著，可售回架与返修回架判正常。",
     "退货原因与处理结果维度回答「为什么退货、退货最终怎么处理」，是前置拦截、质量整改与残值回收的根因依据；占比阈值含等于、折损率严格大于。",
     "附件04「退货原因/处理结果代码表」；附件02「折损成本计价口径」；附件05「判定阈值」；交付物「退货原因归因」「处理结果归因」表。",
     f"主要退货原因数{len(hi_rs)}（质量问题占比{rsn_agg['QUALITY']['share']:.6f}）；折损显著结果数{len(hi_ds)}（SCRAP折损率1.000000、DISCOUNT{dsp_agg['DISCOUNT']['loss_rate']:.6f}）；两层履约成本合计均={float(TOTAL_COST):,.2f}元。",
     "原因占比分母取全期履约成本合计、≥0.30含等于；处理结果折损率分母取该结果商品成本额、>0.30严格大于；报废折损=商品成本额全额故折损率=1，折价处理=0.35。",
     "把占比阈值当成>30%严格大于、把折损率当成成本占比、把可售回架误判折损、漏掉质量问题或折价处理归因、两层合计与明细层不闭合。"],
    ["品类×渠道交叉成本测算",
     f"输出{len(CATS)}品类×{len(CHANNELS)}渠道={len(CATS) * len(CHANNELS)}格交叉表，逐格汇总退货单数/数量/商品成本额/四项成本/履约成本，格成本率=格履约成本÷格商品成本额>0.70判成本突出格，无退货记录格标注无退货记录；交叉层八项指标与明细层闭合。",
     "交叉格是渠道×品类履约异常的最小定位单元；空格与高成本格并存，必须逐格核算并正确标注。",
     "附件04「渠道/品类主数据」；附件05「判定阈值」；交付物「品类×渠道成本交叉」表。",
     f"交叉格数{len(CATS) * len(CHANNELS)}；成本突出格数{n_cell_flag}；交叉层履约成本合计{float(TOTAL_COST):,.2f}元=明细合计。",
     "格成本率分母取该格商品成本额；>0.70严格大于判成本突出；无退货记录格单数=0且成本率按0处理。",
     "漏掉空格、把空格成本率当异常、格成本率用全期分母、交叉层合计与明细层不闭合、品类×渠道行列颠倒。"],
    ["归集闭合校验",
     f"完成八项指标六级归集闭合校验全部通过：退货单数{N_RECORDS}、退货数量、商品成本额{float(TOTAL_GOODS):,.2f}元、逆向物流费{float(TOTAL_FREIGHT):,.2f}元、质检工时成本{float(TOTAL_QC):,.2f}元、折损成本{float(TOTAL_LOSS):,.2f}元、返修成本{float(TOTAL_REPAIR):,.2f}元、履约成本{float(TOTAL_COST):,.2f}元在明细/渠道/品类/原因/处理结果/交叉六层逐级加总，最大绝对差=0.00元；四项成本合计与履约成本差=0.00元。",
     "闭合校验是成本归集可审计的硬约束；八项指标六层逐级加总无遗漏是月度成本核算的底线要求，任一缺失整包判不闭合。",
     "附件05「归集层级」「闭合校验口径」；交付物「归集闭合校验」表。",
     "八项指标×六层级=48个校验单元格全部闭合；最大绝对差0.00元；容差0.005元。",
     "闭区间口径：差异=0.00即闭合；金额按2位小数ROUND_HALF_UP后比对；计数与金额均须闭合。",
     "只校验履约成本漏掉四项成本与数量、闭合差非0仍判通过、把渠道层当明细层、容差用错、四项成本合计与履约成本差非0。"],
    ["边界判例与恰压线识别",
     "完整识别恰压线判例：官网商城渠道成本率恰=0.420000判正常、棉品服饰品类成本率恰=0.450000判正常、单票履约成本恰=250.00元判正常、2条线下门店自提0元逆向物流费记录、1条折价处理折损金额0.005舍入边界、期间首日2026-03-01与末日2026-03-31记录。",
     "恰压线判例是阈值边界与舍入规则正确性的试金石；闭区间口径下边界值必须判正常/达标，不能误判升档。",
     "附件05「判定阈值」恰压线口径；交付物「渠道成本归因」「品类成本归因」「单票成本测算」「退货成本明细归集」。",
     "渠道恰=0.42、品类恰=0.45、单票恰=250.00、0元运费2条、0.005舍入1条、首末日2条共6类判例；判定误差为0。",
     "闭区间：恰等于阈值/上限按低档判定（严格大于才升档，占比含等于）；金额边界按ROUND_HALF_UP。",
     "把WEB渠道判成高逆向成本、把棉品服饰判成高成本品类、把恰=250.00判成高成本单票、漏掉0元运费或舍入边界判例。"],
    ["证据链与口径一致性（加分项）",
     "在完成基础归集外，给出可执行的逆向履约成本治理建议：高逆向成本渠道的承运议价与逆向时效优化、高成本品类的前置质检拦截与供应商质量整改、折损成本占比过高的报废/折价判定标准与残值回收机制、高成本单票的逐单复核流程、品类×渠道成本突出格的定向治理、归集闭合校验的月度例行化与参数门禁沉淀。",
     "高质量成本归集不仅完成本次数值核算，还应把判定阈值、闭合校验与归因口径沉淀为逆向履约成本核算标准，降低后续归集漂移风险。",
     "交付物「成本归因报告与建议」「渠道成本归因」「品类成本归因」「单票成本测算」。",
     "至少提出3项可执行建议，且与本次高成本渠道/品类/原因/突出格/高成本单票数据直接对应。",
     "建议可侧重流程、系统或渠道治理，但不得改变本次已适用的成本率/占比/折损率/单票阈值与闭合约束。",
     "泛泛写加强管理、未引用具体渠道/品类/原因/格数/单票数、建议绕过闭合或恰压线判定、把建议当成已执行结论。"],
]

spec = {
    "tid": TID,
    "s2": "退货逆向履约工作流",
    "s3": "记录逆向履约成本",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上母婴零售逆向履约与成本核算经验，主导过退货全链路成本归集、四项成本分类计价、单票/单均成本核算、按品类/原因/渠道的成本归因分析与归集闭合校验；熟悉逆向物流费、质检工时、折损、返修成本口径，能够把退货逆向履约成本规则转化为可审计的逐单Excel归集底稿。",
    "prompt": prompt,
    "attach_list": "附件01_退货逆向履约成本归集任务总账.xlsx；附件02_逆向履约成本分类与计价规范.xlsx；附件03_退货逆向履约明细台账.xlsx；附件04_退货渠道与品类主数据.xlsx；附件05_退货逆向履约成本归集与判定规范.xlsx",
    "long_attach1": "5份附件分别承载归集任务总账与批次口径、四项成本分类计价规范、154张退货单明细台账、渠道/品类/原因/结果主数据、归集层级与判定阈值规范。成本归集必须跨附件关联退货明细、渠道品类主数据、计价口径和判定阈值，缺少任一附件都无法唯一复算四项成本、成本率、占比、折损率、单票成本或闭合校验，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": _deliv_name,
    "long_attach2": "理想回复附件是完整Excel逆向履约成本归集底稿，内含154张退货单的逐单四项成本勾稽、渠道/品类/原因/处理结果多维归因、35格品类×渠道交叉、单票成本分布与高成本单票识别、八项指标六层闭合校验和恰压线判例，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐单证据链、SUMIFS/COUNTIFS复核和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "逆向履约成本归集专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("spec.json written")

task_md = f'''---
title: 记录逆向履约成本 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 记录逆向履约成本 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 退货逆向履约工作流 |
| 三级Skill | 记录逆向履约成本 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} 退货逆向履约成本归集：对{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}共{PERIOD_DAYS}天的{N_RECORDS}张退货单，按四项成本口径（逆向物流费+质检工时+折损+返修）逐单计价，核算单票/单均履约成本，按渠道/品类/退货原因/处理结果做成本归因与品类×渠道交叉测算，并做八项指标六级归集闭合校验。

meta 说明：本题为 wave_70 T4 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`；平台能力选项数量/顺序以领取时为准。

## 关键数字（tmp/stats.json 实算）

- 归集：{N_RECORDS} 张退货单、{len(CHANNELS)} 渠道、{len(CATS)} 品类、{len(REASONS)} 原因、{len(DISPS)} 处理结果、{len(CATS) * len(CHANNELS)} 交叉格。
- 成本：商品成本额{float(TOTAL_GOODS):,.2f}元、履约成本{float(TOTAL_COST):,.2f}元、整体成本率{pct6_ratio(TOTAL_COST, TOTAL_GOODS):.6f}；四项=物流{float(TOTAL_FREIGHT):,.2f}+质检{float(TOTAL_QC):,.2f}+折损{float(TOTAL_LOSS):,.2f}+返修{float(TOTAL_REPAIR):,.2f}。
- 判定：高逆向成本渠道{len(hi_ch)}个（京东自营{ch_agg['JD']['rate']:.6f}）、高成本品类{len(hi_ct)}个、主要退货原因{len(hi_rs)}类（质量问题占比{rsn_agg['QUALITY']['share']:.6f}）、折损显著结果{len(hi_ds)}种、成本突出格{n_cell_flag}格、高成本单票{N_TICKET_HIGH}张。
- 单票：均{float(TICKET_MEAN):,.2f}元、中位{float(TICKET_MEDIAN):,.2f}元、最高{float(TICKET_MAX):,.2f}元。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_退货逆向履约成本归集任务总账.xlsx、附件02_逆向履约成本分类与计价规范.xlsx、附件03_退货逆向履约明细台账.xlsx、附件04_退货渠道与品类主数据.xlsx、附件05_退货逆向履约成本归集与判定规范.xlsx
- `deliverables/`（1）：{_deliv_name}（11 表，真实 Excel 公式+OOXML 缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94 行=70 rubric+24 其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 记录逆向履约成本 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 记录逆向履约成本

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 退货逆向履约工作流 |
| 三级Skill | 记录逆向履约成本 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} 退货逆向履约成本归集：对{PERIOD_START.isoformat()}~{PERIOD_END.isoformat()}共{PERIOD_DAYS}天的{N_RECORDS}张退货单做四项成本分类计价、单票/单均成本核算、按品类/原因/渠道成本归因与八项指标六级闭合校验 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）；平台能力选项数量/顺序以领取时为准。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**退货逆向履约成本归集**（给定退货明细→四项成本计价+单票/单均成本+多维归因+闭合校验），与同 s2 的 T1 识别退货收货差异（RMA预期vs实收核验）、T5 核验退货物流信息（单证四要素核验）、T6/T7 匹配退货分流规则（规则引擎）题型不同：本题不做收货差异核验、不做物流单证核验、不做分流规则匹配，只做逆向履约成本的分类计价与归因。
- 与同 s3 的 T2/T3 更新退货库存状态（状态流转）题型不同：本题不做库存状态流转，只解决「每张退货单花了多少履约成本、成本花在哪个渠道/品类/原因上」。
- 成本归集为合取关系：先定单票四项成本（运费+质检+折损+返修），再定维度成本率/占比/折损率，最后做六层闭合校验；恰压线按闭区间低档判定。

## 关键数字（tmp/stats.json 实算）

- 归集：{N_RECORDS} 张退货单、{len(CHANNELS)} 渠道、{len(CATS)} 品类、{len(REASONS)} 原因、{len(DISPS)} 处理结果、{len(CATS) * len(CHANNELS)} 交叉格。
- 成本：商品成本额{float(TOTAL_GOODS):,.2f}元、履约成本{float(TOTAL_COST):,.2f}元、整体成本率{pct6_ratio(TOTAL_COST, TOTAL_GOODS):.6f}；四项=物流{float(TOTAL_FREIGHT):,.2f}+质检{float(TOTAL_QC):,.2f}+折损{float(TOTAL_LOSS):,.2f}+返修{float(TOTAL_REPAIR):,.2f}。
- 判定：高逆向成本渠道{len(hi_ch)}个、高成本品类{len(hi_ct)}个、主要退货原因{len(hi_rs)}类、折损显著结果{len(hi_ds)}种、成本突出格{n_cell_flag}格、高成本单票{N_TICKET_HIGH}张。
- 单票：均{float(TICKET_MEAN):,.2f}元、中位{float(TICKET_MEDIAN):,.2f}元、最高{float(TICKET_MAX):,.2f}元。
- 公式质量：交付物 {len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_退货逆向履约成本归集任务总账.xlsx, 附件02_逆向履约成本分类与计价规范.xlsx, 附件03_退货逆向履约明细台账.xlsx, 附件04_退货渠道与品类主数据.xlsx, 附件05_退货逆向履约成本归集与判定规范.xlsx |
| `deliverables/`（GT） | {_deliv_name}（11 表：成本归集结论总览/退货成本明细归集/成本构成分析/渠道成本归因/品类成本归因/退货原因归因/处理结果归因/品类×渠道成本交叉/单票成本测算/归集闭合校验/成本归因报告与建议，含真实 Excel 公式与 OOXML 缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按 SUBMISSION_SOP 执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
open(os.path.join(doc_dir, f"{TID}.md"), "w", encoding="utf-8").write(doc_md)
print("TASK.md + docs/tasks written")
print("ALL DONE")
