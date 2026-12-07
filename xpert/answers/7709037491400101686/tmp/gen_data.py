#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037491400101686 需求预测工作流 > 评估需求预测误差（P2，meta_hit=false）
场景：棉朵BloomBaby 2025-07至2025-12 月度 SKU 级预测误差评估，37 个 SKU 分畅销/长尾/新品三层，
      逐月计算 MAPE/Bias 并按分层汇总 WAPE，识别持续高估/低估等系统性偏差，输出误差归因与改进建议。
      本题为月度执行误差评估（滚动 6 个月窗口、月度粒度），与 T7 季度模型版本复盘区隔。
      设计边界判例：零销量月 MAPE 剔除、MAPE 恰压线分层、新品冷启动误差豁免、系统性偏差 2/3 恰压线。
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

TID = "7709037491400101686"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD = "2025-07至2025-12"
MODEL_VERSION = "FCST-v3.2"
EVAL_START = date(2025, 7, 1)
EVAL_END = date(2025, 12, 31)
MONTHS = [date(2025, 7, 1), date(2025, 8, 1), date(2025, 9, 1),
          date(2025, 10, 1), date(2025, 11, 1), date(2025, 12, 1)]
TIERS = ["畅销", "长尾", "新品"]
GRADES = ["优秀", "良好", "待改进", "差", "样本不足", "不适用"]
BIAS_CATS = ["持续高估", "持续低估", "无系统性偏差", "样本不足", "不适用"]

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
MONTH_FMT = "yyyy-mm"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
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
# 二、SKU 主数据与月度预测/实际误差生成
# 口径：
#  - rates 为带符号误差步长 k，实际误差率 = k/20（k∈{-7..7}，实际销量为20的倍数保证整除）。
#  - F = A + A*k//20（A>0 时）；A=0 的月份预测值由 zero_fcst 显式给出。
#  - 可评估月 = 实际销量>0 且非冷启动豁免月；冷启动 = 上市当月+次月（前2个自然月）。
# ============================================================
LAUNCH_LEGACY = date(2024, 3, 1)

# (id, tier, name, cat, launch, first_idx, actual[对齐MONTHS[first_idx:]], rates[k], zero_fcst{idx:F})
SKU_DEFS = [
    # ---------- 畅销层 12（上市2024-03，全窗口6个月可评估） ----------
    ("SKU-A01", "畅销", "纯棉A类婴儿连体衣", "棉品服饰", LAUNCH_LEGACY, 0,
     [600, 620, 640, 660, 720, 780], [2, -2, 2, -2, 2, -2], {}, ""),
    ("SKU-A02", "畅销", "A类薄款纸尿裤", "寝居用品", LAUNCH_LEGACY, 0,
     [640, 660, 680, 700, 760, 820], [4, 4, 4, 4, 4, 4], {}, ""),
    ("SKU-A03", "畅销", "恒温自动泡奶器", "喂养用品", LAUNCH_LEGACY, 0,
     [600, 620, 640, 660, 720, 780], [6, 6, 6, 6, 6, 6], {}, ""),
    ("SKU-A04", "畅销", "婴儿抚触按摩油", "洗护用品", LAUNCH_LEGACY, 0,
     [620, 640, 660, 680, 740, 800], [-6, -6, -6, -6, -6, -6], {}, ""),
    ("SKU-A05", "畅销", "硅胶宝宝辅食碗", "喂养用品", LAUNCH_LEGACY, 0,
     [560, 580, 600, 620, 700, 760], [4, 4, 4, 4, -2, -2], {}, ""),
    ("SKU-A06", "畅销", "婴儿纯棉口水巾", "棉品服饰", LAUNCH_LEGACY, 0,
     [680, 700, 720, 740, 800, 860], [3, 3, 3, -3, -3, -3], {}, ""),
    ("SKU-A07", "畅销", "婴儿防摔学饮杯", "喂养用品", LAUNCH_LEGACY, 0,
     [600, 620, 640, 660, 720, 780], [1, -1, 1, -1, 1, -1], {}, ""),
    ("SKU-A08", "畅销", "婴儿恒温水壶", "喂养用品", LAUNCH_LEGACY, 0,
     [640, 660, 680, 700, 760, 820], [5, 5, -1, -1, -1, -1], {}, ""),
    ("SKU-A09", "畅销", "婴儿安抚巾", "寝居用品", LAUNCH_LEGACY, 0,
     [620, 640, 660, 680, 740, 800], [0, 0, 2, -2, 0, 1], {}, ""),
    ("SKU-A10", "畅销", "婴儿推车凉席", "寝居用品", LAUNCH_LEGACY, 0,
     [600, 620, 640, 660, 720, 780], [7, 7, 7, 7, 7, 7], {}, ""),
    ("SKU-A11", "畅销", "婴儿磨牙棒", "洗护用品", LAUNCH_LEGACY, 0,
     [560, 580, 600, 620, 700, 760], [-4, -4, -4, -4, -4, 2], {}, ""),
    ("SKU-A12", "畅销", "婴儿防摔爬爬垫", "益智玩具", LAUNCH_LEGACY, 0,
     [640, 660, 680, 700, 760, 820], [1, 1, 1, 1, -5, -5], {}, ""),
    # ---------- 长尾层 17（上市2024-03，含零销量月判例） ----------
    ("SKU-B01", "长尾", "婴儿纯棉方巾", "棉品服饰", LAUNCH_LEGACY, 0,
     [80, 100, 120, 100, 140, 160], [3, 3, 3, 3, 3, 3], {}, ""),
    ("SKU-B02", "长尾", "婴儿木质摇铃", "益智玩具", LAUNCH_LEGACY, 0,
     [100, 120, 140, 120, 160, 180], [-3, -3, -3, -3, -3, -3], {}, ""),
    ("SKU-B03", "长尾", "婴儿防滑袜", "棉品服饰", LAUNCH_LEGACY, 0,
     [60, 80, 100, 80, 120, 140], [6, 6, 6, 6, 6, 6], {}, ""),
    ("SKU-B04", "长尾", "婴儿纯棉浴巾", "寝居用品", LAUNCH_LEGACY, 0,
     [100, 120, 140, 120, 160, 180], [2, -2, 2, -2, 2, -2], {}, ""),
    ("SKU-B05", "长尾", "婴儿硅胶围兜", "喂养用品", LAUNCH_LEGACY, 0,
     [80, 100, 120, 100, 140, 160], [4, 4, 4, -4, -4, -4], {}, ""),
    ("SKU-B06", "长尾", "婴儿纯棉纱布巾", "棉品服饰", LAUNCH_LEGACY, 0,
     [0, 0, 100, 120, 140, 160], [0, 0, 4, 4, 4, 4], {0: 50, 1: 60}, ""),
    ("SKU-B07", "长尾", "婴儿防撞护头枕", "寝居用品", LAUNCH_LEGACY, 0,
     [100, 120, 140, 160, 0, 0], [-2, -2, -2, -2, 0, 0], {4: 40, 5: 50}, ""),
    ("SKU-B08", "长尾", "婴儿感温勺", "喂养用品", LAUNCH_LEGACY, 0,
     [80, 0, 120, 100, 140, 160], [1, 0, 1, -1, -1, 1], {1: 45}, ""),
    ("SKU-B09", "长尾", "婴儿编织帽", "棉品服饰", LAUNCH_LEGACY, 0,
     [60, 80, 100, 80, 120, 140], [5, 5, 5, 5, 5, 5], {}, ""),
    ("SKU-B10", "长尾", "婴儿安抚玩偶", "益智玩具", LAUNCH_LEGACY, 0,
     [100, 120, 140, 120, 160, 180], [-5, -5, -5, -5, -5, -5], {}, ""),
    ("SKU-B11", "长尾", "婴儿隔尿围嘴", "洗护用品", LAUNCH_LEGACY, 0,
     [80, 100, 120, 100, 140, 160], [2, 2, 2, 2, 2, -6], {}, ""),
    ("SKU-B12", "长尾", "婴儿磨牙胶", "洗护用品", LAUNCH_LEGACY, 0,
     [100, 120, 140, 120, 160, 180], [3, -3, 3, -3, 3, -3], {}, ""),
    ("SKU-B13", "长尾", "婴儿纯棉小袜", "棉品服饰", LAUNCH_LEGACY, 0,
     [60, 80, 100, 80, 120, 140], [1, 1, 1, 1, 1, 1], {}, ""),
    ("SKU-B14", "长尾", "婴儿水温计", "喂养用品", LAUNCH_LEGACY, 0,
     [100, 120, 140, 120, 160, 180], [-1, -1, -1, -1, -1, -1], {}, ""),
    ("SKU-B15", "长尾", "婴儿纯棉肚兜", "棉品服饰", LAUNCH_LEGACY, 0,
     [80, 100, 120, 100, 140, 160], [6, -6, 6, -6, 6, -6], {}, ""),
    ("SKU-B16", "长尾", "婴儿纯棉罩衣", "棉品服饰", LAUNCH_LEGACY, 0,
     [0, 0, 0, 0, 100, 120], [0, 0, 0, 0, 4, 4], {0: 30, 1: 30, 2: 30, 3: 30}, ""),
    ("SKU-B17", "长尾", "婴儿早教爬行镜", "益智玩具", LAUNCH_LEGACY, 0,
     [0, 0, 0, 0, 0, 0], [0, 0, 0, 0, 0, 0], {0: 40, 1: 60, 2: 80, 3: 60, 4: 40, 5: 60}, ""),
    # ---------- 新品层 8（窗口内上市，冷启动=上市当月+次月） ----------
    ("SKU-C01", "新品", "婴儿便携折叠澡盆", "洗护用品", date(2025, 9, 8), 2,
     [200, 240, 280, 320], [3, -2, 4, 4], {}, ""),
    ("SKU-C02", "新品", "婴儿恒温湿巾加热器", "洗护用品", date(2025, 9, 15), 2,
     [180, 220, 260, 300], [-3, 2, -2, -2], {}, ""),
    ("SKU-C03", "新品", "婴儿分装辅食盒", "喂养用品", date(2025, 10, 6), 3,
     [160, 200, 240], [2, 3, 6], {}, ""),
    ("SKU-C04", "新品", "婴儿防摔学饮杯Pro", "喂养用品", date(2025, 10, 20), 3,
     [140, 180, 220], [-2, 4, -4], {}, ""),
    ("SKU-C05", "新品", "婴儿纯棉纱布襁褓", "棉品服饰", date(2025, 11, 10), 4,
     [120, 160], [3, -3], {}, ""),
    ("SKU-C06", "新品", "婴儿安抚白噪音机", "寝居用品", date(2025, 11, 25), 4,
     [100, 140], [5, 5], {}, ""),
    ("SKU-C07", "新品", "婴儿智能体温计", "洗护用品", date(2025, 8, 12), 1,
     [220, 260, 300, 340, 380], [4, -3, 4, 4, 4], {}, ""),
    ("SKU-C08", "新品", "婴儿爬行护膝", "益智玩具", date(2025, 8, 5), 1,
     [200, 240, 280, 320, 360], [-2, 3, -2, 2, -2], {}, ""),
]
TEAMS = ["需求计划一组", "需求计划二组", "商品企划组", "供应链计划组"]
for i, s in enumerate(SKU_DEFS):
    s = list(s)
    s.append(TEAMS[i % len(TEAMS)])
    SKU_DEFS[i] = tuple(s)


def _next_month_first(d):
    return date(d.year + (1 if d.month == 12 else 0), d.month % 12 + 1, 1)


def month_cold(month, launch):
    """冷启动豁免月=上市当月与次月（按自然月粒度）。
    与交付物公式 =IF(OR(月份=DATE(YEAR(上市),MONTH(上市),1),月份=EDATE(...,1)),"是","否") 同口径；
    存量SKU上市早于窗口，不会命中。"""
    lm = date(launch.year, launch.month, 1)
    mf = date(month.year, month.month, 1)
    return mf in (lm, _next_month_first(lm))


def build_rows():
    """生成全部 SKU-月 明细行与 SKU 汇总指标（Python 实算）。"""
    rows = []
    for (sid, tier, name, cat, launch, first_idx, actual, rates, zero_fcst, note, team) in SKU_DEFS:
        assert len(actual) == len(rates) == 6 - first_idx, (sid, len(actual), first_idx)
        for j, a in enumerate(actual):
            midx = first_idx + j
            month = MONTHS[midx]
            cold = month_cold(month, launch)
            if a == 0:
                fcst = zero_fcst[j]
                assert fcst > 0, (sid, midx)
            else:
                assert a % 20 == 0, (sid, midx, a)
                k = rates[j]
                assert -8 <= k <= 8, (sid, midx, k)
                fcst = a + a * k // 20
                assert fcst >= 0
            evaluable = (a > 0) and not cold
            signed = fcst - a
            direction = "高估" if signed > 0 else ("低估" if signed < 0 else "准确")
            ape = None
            if evaluable:
                assert a > 0
                ape = D(abs(signed)) / D(a)
            rows.append(dict(
                sku=sid, tier=tier, name=name, cat=cat, launch=launch, month=month,
                first_idx=first_idx, cold=cold, actual=a, fcst=fcst, signed=signed,
                direction=direction, evaluable=evaluable, ape=ape, team=team, note=note,
            ))
    return rows


def sku_metrics(rows):
    """按 SKU 聚合：可评估月数、方向计数、MAPE、Bias、评级、系统性偏差。"""
    out = {}
    for (sid, tier, name, cat, launch, first_idx, actual, rates, zero_fcst, note, team) in SKU_DEFS:
        rs = [r for r in rows if r["sku"] == sid]
        ev = [r for r in rs if r["evaluable"]]
        n_ev = len(ev)
        over = sum(1 for r in ev if r["direction"] == "高估")
        under = sum(1 for r in ev if r["direction"] == "低估")
        exact = sum(1 for r in ev if r["direction"] == "准确")
        assert over + under + exact == n_ev
        if n_ev == 0:
            mape = None
            bias = None
        else:
            mape = q6(sum(r["ape"] for r in ev) / D(n_ev))
            sum_fc = sum(r["fcst"] for r in ev)
            sum_ac = sum(r["actual"] for r in ev)
            assert sum_ac > 0
            bias = q6(D(sum_fc - sum_ac) / D(sum_ac))
        if n_ev == 0:
            grade = "不适用"
        elif n_ev == 1:
            grade = "样本不足"
        else:
            assert mape is not None
            if mape <= D("0.1"):
                grade = "优秀"
            elif mape <= D("0.2"):
                grade = "良好"
            elif mape <= D("0.3"):
                grade = "待改进"
            else:
                grade = "差"
        if n_ev == 0:
            bias_cat = "不适用"
        elif n_ev < 3:
            bias_cat = "样本不足"
        elif over * 3 >= n_ev * 2:
            bias_cat = "持续高估"
        elif under * 3 >= n_ev * 2:
            bias_cat = "持续低估"
        else:
            bias_cat = "无系统性偏差"
        out[sid] = dict(
            sku=sid, tier=tier, name=name, cat=cat, launch=launch, team=team,
            window_months=len(rs), evaluable_months=n_ev,
            over_months=over, under_months=under, exact_months=exact,
            mape=mape, bias=bias, grade=grade, bias_cat=bias_cat,
            zero_months=sum(1 for r in rs if r["actual"] == 0 and not r["cold"]),
            cold_months=sum(1 for r in rs if r["cold"]),
        )
    return out


def tier_metrics(rows, sku_map):
    """分层指标：SKU 数、评级样本数、MAPE/Bias 均值、全量口径 WAPE、系统性偏差分布。"""
    out = {}
    for tier in TIERS + ["整体"]:
        sel = [r for r in rows if tier == "整体" or r["tier"] == tier]
        sel_skus = [s for s in sku_map.values() if tier == "整体" or s["tier"] == tier]
        sum_abs = sum(D(abs(r["signed"])) for r in sel)
        sum_act = sum(D(r["actual"]) for r in sel)
        assert sum_act > 0
        wape = q6(sum_abs / sum_act)
        rated = [s for s in sel_skus if s["evaluable_months"] >= 2]
        mape_mean = q6(sum(s["mape"] for s in rated) / D(len(rated))) if rated else None
        bias_mean = q6(sum(s["bias"] for s in rated) / D(len(rated))) if rated else None
        bc = Counter(s["bias_cat"] for s in sel_skus)
        gc = Counter(s["grade"] for s in sel_skus)
        out[tier] = dict(
            sku_count=len(sel_skus), rated_sku_count=len(rated),
            mape_mean=mape_mean, bias_mean=bias_mean, wape=wape,
            sum_abs_err=float(sum_abs), sum_actual=float(sum_act),
            bias_counts={k: bc.get(k, 0) for k in BIAS_CATS},
            grade_counts={k: gc.get(k, 0) for k in GRADES},
        )
    return out


rows = build_rows()
sku_map = sku_metrics(rows)
tiers = tier_metrics(rows, sku_map)

TOTAL_SKUS = len(sku_map)
TOTAL_ROWS = len(rows)
EVAL_MONTHS_TOTAL = sum(1 for r in rows if r["evaluable"])
COLD_MONTHS_TOTAL = sum(1 for r in rows if r["cold"])
ZERO_MONTHS_TOTAL = sum(1 for r in rows if r["actual"] == 0 and not r["cold"])
assert TOTAL_ROWS == EVAL_MONTHS_TOTAL + COLD_MONTHS_TOTAL + ZERO_MONTHS_TOTAL
assert TOTAL_SKUS == 37 and TOTAL_ROWS == 202
assert EVAL_MONTHS_TOTAL == 171 and COLD_MONTHS_TOTAL == 16 and ZERO_MONTHS_TOTAL == 15

grade_counts = Counter(s["grade"] for s in sku_map.values())
bias_counts = Counter(s["bias_cat"] for s in sku_map.values())
assert dict(grade_counts) == {"优秀": 10, "良好": 15, "待改进": 6, "差": 1,
                              "样本不足": 2, "不适用": 3}, dict(grade_counts)
assert dict(bias_counts) == {"持续高估": 12, "持续低估": 8, "无系统性偏差": 9,
                             "样本不足": 5, "不适用": 3}, dict(bias_counts)
assert sum(grade_counts.values()) == TOTAL_SKUS
assert sum(bias_counts.values()) == TOTAL_SKUS

# 边界判例钉值断言
assert sku_map["SKU-A01"]["mape"] == D("0.100000") and sku_map["SKU-A01"]["grade"] == "优秀"
assert sku_map["SKU-A02"]["mape"] == D("0.200000") and sku_map["SKU-A02"]["grade"] == "良好"
assert sku_map["SKU-A03"]["mape"] == D("0.300000") and sku_map["SKU-A03"]["grade"] == "待改进"
assert sku_map["SKU-A10"]["mape"] == D("0.350000") and sku_map["SKU-A10"]["grade"] == "差"
assert sku_map["SKU-A05"]["bias_cat"] == "持续高估" and sku_map["SKU-A05"]["over_months"] == 4
assert sku_map["SKU-B08"]["bias_cat"] == "无系统性偏差" and sku_map["SKU-B08"]["under_months"] == 2
assert sku_map["SKU-B17"]["evaluable_months"] == 0 and sku_map["SKU-B17"]["mape"] is None
assert sku_map["SKU-C05"]["evaluable_months"] == 0 and sku_map["SKU-C05"]["grade"] == "不适用"
assert sku_map["SKU-C03"]["evaluable_months"] == 1 and sku_map["SKU-C03"]["grade"] == "样本不足"
assert sku_map["SKU-B16"]["evaluable_months"] == 2 and sku_map["SKU-B16"]["grade"] == "良好"
assert sku_map["SKU-B16"]["bias_cat"] == "样本不足"
assert sku_map["SKU-C07"]["bias_cat"] == "持续高估" and sku_map["SKU-C07"]["evaluable_months"] == 3
assert sku_map["SKU-A12"]["bias_cat"] == "持续高估" and sku_map["SKU-A12"]["bias"] is not None

# 分层闭合
for tier in TIERS:
    t = tiers[tier]
    assert t["sku_count"] == sum(1 for s in sku_map.values() if s["tier"] == tier)
    assert sum(t["grade_counts"].values()) == t["sku_count"]
    assert sum(t["bias_counts"].values()) == t["sku_count"]
assert tiers["整体"]["sku_count"] == TOTAL_SKUS
assert q2(sum(tiers[t]["sum_abs_err"] for t in TIERS)) == q2(tiers["整体"]["sum_abs_err"])
assert q2(sum(tiers[t]["sum_actual"] for t in TIERS)) == q2(tiers["整体"]["sum_actual"])

# WAPE 分解闭合：可评估月 + 冷启动月 + 零销量月 = 全部绝对误差
eval_abs = sum(D(abs(r["signed"])) for r in rows if r["evaluable"])
cold_abs = sum(D(abs(r["signed"])) for r in rows if r["cold"])
zero_abs = sum(D(abs(r["signed"])) for r in rows if r["actual"] == 0 and not r["cold"])
total_abs = sum(D(abs(r["signed"])) for r in rows)
assert eval_abs + cold_abs + zero_abs == total_abs
wape_overall = q6(total_abs / D(sum(r["actual"] for r in rows)))

rated_all = [s for s in sku_map.values() if s["evaluable_months"] >= 2]
assert len(rated_all) == 32
mape_mean_all = q6(sum(s["mape"] for s in rated_all) / D(len(rated_all)))
bias_mean_all = q6(sum(s["bias"] for s in rated_all) / D(len(rated_all)))


def fmt_pct(x):
    return f"{q6(D(x) * D(100)):.6f}%" if x is not None else "N/A"


def fmt_bias(x):
    return f"{q6(D(x) * D(100)):+.6f}%" if x is not None else "N/A"


print("data built:", TOTAL_SKUS, "skus,", TOTAL_ROWS, "rows,",
      "eval", EVAL_MONTHS_TOTAL, "cold", COLD_MONTHS_TOTAL, "zero", ZERO_MONTHS_TOTAL)
print("grades:", dict(grade_counts), "bias:", dict(bias_counts))
print("tier wape:", {t: str(tiers[t]["wape"]) for t in TIERS + ["整体"]})

# ============================================================
# 三、附件01 评估批次与 SKU 主数据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "批次总览"
ov_rows = [
    ["评估窗口", "2025-07-01 至 2025-12-31", "6个自然月", "月度粒度逐月评估，滚动窗口"],
    ["SKU总数", TOTAL_SKUS, "个", f"畅销{tiers['畅销']['sku_count']} + 长尾{tiers['长尾']['sku_count']} + 新品{tiers['新品']['sku_count']}"],
    ["预测模型", MODEL_VERSION, "版本", "全窗口基线预测，无版本切换"],
    ["评估口径", "可评估月=实际销量>0且非冷启动豁免月", "规则", "零销量月与冷启动月按附件04规则处理"],
    ["数据截止", "2025-12-31", "日期", "实际销量与预测销量台账已冻结"],
]
write_table(ws, 1, ["项目", "数值", "单位", "说明"], ov_rows,
            widths=[16, 40, 10, 60],
            title=f"{ENTITY} · 附件01 {PERIOD} 月度预测误差评估批次总览",
            notes=[f"出具范围：{LEGAL_ENTITY} 需求计划条线。本评估为月度执行误差评估（滚动6个月窗口、月度粒度），与季度模型版本复盘任务区隔：本期预测全程使用 {MODEL_VERSION} 基线，无模型版本切换，不做版本间对比。"])
ws2 = wb.create_sheet("SKU主数据")
master_rows = []
for (sid, tier, name, cat, launch, first_idx, actual, rates, zero_fcst, note, team) in SKU_DEFS:
    master_rows.append([sid, name, tier, cat, launch, team,
                        "窗口内上市" if first_idx > 0 else "存量SKU"])
write_table(ws2, 1,
            ["SKU编号", "商品名称", "分层", "类目", "上市日期", "责任团队", "备注"], master_rows,
            fmts={5: DATE_FMT}, widths=[12, 30, 10, 12, 12, 16, 14],
            title=f"{ENTITY} · 附件01 SKU 主数据与分层台账（{TOTAL_SKUS}个）",
            notes=["口径：分层为商品主数据既有分层（畅销/长尾/新品），新品分层指窗口内上市的SKU；上市日期用于判定冷启动豁免月。"])
ws3 = wb.create_sheet("月度日历")
cal_rows = [
    ["2025-07", "常规销售月", "基线预测正常生成"],
    ["2025-08", "常规销售月", "SKU-C07、SKU-C08 上市（冷启动第1月）"],
    ["2025-09", "常规销售月", "SKU-C01、SKU-C02 上市（冷启动第1月）"],
    ["2025-10", "常规销售月", "SKU-C03、SKU-C04 上市（冷启动第1月）"],
    ["2025-11", "双11大促月", "平台大促，部分SKU流量与转化抬升"],
    ["2025-12", "年货节/年末促销月", "年末备货与年货消费旺季"],
]
write_table(ws3, 1, ["月份", "业务属性", "备注"], cal_rows,
            widths=[12, 18, 70], title=f"{ENTITY} · 附件01 评估窗口月度日历")
wb.save(os.path.join(ATT, "附件01_评估批次与SKU主数据.xlsx"))
print("att01 done")

# ============================================================
# 四、附件02 月度预测与实际销量台账（原始事实，不含派生指标）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "月度销量台账"
fc_rows = []
for r in rows:
    fc_rows.append([r["sku"], r["tier"], r["month"], r["actual"], r["fcst"], "ERP销量+预测系统"])
write_table(ws, 1,
            ["SKU编号", "分层", "评估月份", "实际销量件", "预测销量件", "数据来源"], fc_rows,
            fmts={3: MONTH_FMT, 4: INT_FMT, 5: INT_FMT},
            widths=[12, 10, 12, 14, 14, 22],
            title=f"{ENTITY} · 附件02 月度预测与实际销量台账（{TOTAL_ROWS}行）",
            notes=["口径：实际销量为 ERP 动销口径（不含退货冲正）；预测销量为模型基线预测值，全程未做人工调整。"
                   "本表只提供原始事实，不含误差派生指标；零销量月实际销量为0、预测销量为正。"])
ws2 = wb.create_sheet("数据口径说明")
note_rows = [
    ["实际销量", "ERP 月度动销件数，不含退货冲正；新品上市当月为部分月销量"],
    ["预测销量", "需求预测系统基线预测，评估窗口前约14天生成；全程 {0} 基线无版本切换".format(MODEL_VERSION)],
    ["零销量月", "实际销量=0 的 SKU-月；预测系统仍给出正预测值，误差按规则处理"],
    ["冷启动月", "新品上市当月与次月；误差指标按附件04豁免规则处理"],
    ["汇总约束", "SKU-月行数={0}；分层合计=畅销12+长尾17+新品8={1}".format(TOTAL_ROWS, TOTAL_SKUS)],
]
write_table(ws2, 1, ["项目", "口径说明"], note_rows,
            widths=[16, 110], title=f"{ENTITY} · 附件02 数据口径说明")
wb.save(os.path.join(ATT, "附件02_月度预测与实际销量台账.xlsx"))
print("att02 done")

# ============================================================
# 五、附件03 预测模型与版本说明
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "模型版本"
ver_rows = [
    [MODEL_VERSION, "2025-06-01", "分层指数平滑+促销因子基线", "2025-07-01", "2025-12-31", "评估窗口全程使用，无版本切换"],
    ["FCST-v3.1", "2025-04-15", "上一代基线", "2025-04-01", "2025-06-30", "评估窗口前已下线，不参与本期评估"],
]
write_table(ws, 1,
            ["模型版本", "上线日期", "方法说明", "生效起", "生效止", "备注"], ver_rows,
            fmts={2: DATE_FMT, 4: DATE_FMT, 5: DATE_FMT}, widths=[14, 12, 40, 12, 12, 40],
            title=f"{ENTITY} · 附件03 预测模型版本台账",
            notes=["口径：本期评估窗口内预测全程由单一基线版本生成，不存在版本切换，因此本评估不涉及模型版本间对比（与季度模型版本复盘任务区隔）。"])
ws2 = wb.create_sheet("预测口径")
calib_rows = [
    ["预测生成时点", "每月20日前完成下月预测并冻结", "评估月预测在实际发生前已锁定"],
    ["数据截止", "预测生成时点前一日ERP动销", "不含预测当月实际数据"],
    ["预测粒度", "SKU×自然月", "与评估粒度一致"],
    ["人工调整", "本窗口内基线预测未经人工调整", "F值即模型原始输出"],
    ["覆盖范围", "全部在售SKU", "新品自上市次月起纳入预测"],
]
write_table(ws2, 1, ["项目", "口径", "说明"], calib_rows,
            widths=[18, 44, 50], title=f"{ENTITY} · 附件03 预测口径说明")
wb.save(os.path.join(ATT, "附件03_预测模型与版本说明.xlsx"))
print("att03 done")

# ============================================================
# 六、附件04 误差指标与分层判例规则矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "指标口径"
metric_rows = [
    ["APE", "|预测销量-实际销量|/实际销量", "仅当实际销量>0时有定义；零销量月APE不定义", "比例，6位小数"],
    ["MAPE", "SKU可评估月APE的算术平均", "可评估月=实际销量>0且非冷启动豁免月", "比例，6位小数"],
    ["Bias", "Σ(预测-实际)/Σ实际（可评估月）", "带符号：正值=高估，负值=低估", "比例，6位小数"],
    ["WAPE", "Σ|预测-实际|/Σ实际（分层/整体）", "全量口径：含零销量月与冷启动月全部SKU-月", "比例，6位小数"],
]
write_table(ws, 1, ["指标", "计算口径", "适用范围", "精度"], metric_rows,
            widths=[10, 56, 56, 16],
            title=f"{ENTITY} · 附件04 误差指标计算口径",
            notes=["WAPE 分子分母均为绝对量，零销量月不产生除零问题；冷启动月的预测偏差是真实发生的预测质量损失，计入分层WAPE但不计入SKU评级。"])
ws2 = wb.create_sheet("可评估月与豁免规则")
rule_rows = [
    ["零销量月处理", "实际销量=0的SKU-月：APE不定义，从MAPE均值剔除；Bias与SKU级指标不使用该月；该月|预测-实际|仍计入分层WAPE", "零销量月判例：SKU-B16、SKU-B17"],
    ["冷启动豁免", "新品上市当月与次月（前2个自然月）：不计入MAPE/Bias/误差评级/系统性偏差判定；该月误差仍计入分层WAPE", "冷启动判例：SKU-C01至SKU-C08"],
    ["可评估月定义", "实际销量>0 且 非冷启动豁免月", "SKU-月粒度判定"],
    ["分层WAPE口径", "按分层汇总评估窗口内全部SKU-月（含零销量月与冷启动月）", "与SKU级指标口径不同，属聚合口径"],
    ["分层均值口径", "分层MAPE均值/Bias均值=该层内可评估月数≥2的SKU指标算术平均", "评级样本口径"],
]
write_table(ws2, 1, ["规则", "口径", "判例指向"], rule_rows,
            widths=[20, 100, 30], title=f"{ENTITY} · 附件04 可评估月与豁免规则")
ws3 = wb.create_sheet("误差评级与系统性偏差")
grade_rows = [
    ["优秀", "MAPE ≤ 10.000000%", "10%为恰压线上界，含边界"],
    ["良好", "10.000000% < MAPE ≤ 20.000000%", "20%为恰压线上界，含边界"],
    ["待改进", "20.000000% < MAPE ≤ 30.000000%", "30%为恰压线上界，含边界"],
    ["差", "MAPE > 30.000000%", "超过30%上界"],
    ["样本不足", "可评估月数=1（MAPE可算但不评级）", "月数不足以支撑评级"],
    ["不适用", "可评估月数=0（MAPE=N/A）", "零销量全期或全冷启动豁免"],
]
write_table(ws3, 1, ["误差等级", "判定条件", "说明"], grade_rows,
            widths=[12, 44, 44], title=f"{ENTITY} · 附件04 MAPE 误差评级规则")
bias_rows = [
    ["持续高估", "可评估月数≥3 且 高估月数/可评估月数 ≥ 2/3", "同向占比2/3为恰压线，含边界"],
    ["持续低估", "可评估月数≥3 且 低估月数/可评估月数 ≥ 2/3", "同向占比2/3为恰压线，含边界"],
    ["无系统性偏差", "可评估月数≥3 且同向占比均<2/3", "方向混合或均衡"],
    ["样本不足", "可评估月数为1或2", "不足3个月不做方向判定"],
    ["不适用", "可评估月数=0", "无可评估月"],
]
write_table(ws3, 5, ["系统性偏差", "判定条件", "说明"], bias_rows,
            widths=[14, 52, 44], title=f"{ENTITY} · 附件04 系统性偏差判定规则")
ws4 = wb.create_sheet("判例类型说明")
case_rows = [
    ["MAPE恰压线", "SKU级MAPE恰等于评级边界值（10%/20%/30%），按含边界规则归入较优等级"],
    ["零销量月剔除", "SKU含零销量月时，APE对该月不定义，MAPE仅对可评估月取均值"],
    ["全零销量SKU", "评估窗口内全部SKU-月实际销量=0：MAPE与Bias标记N/A，等级不适用"],
    ["冷启动部分豁免", "新品窗口内部分月份为冷启动：豁免月不计入SKU指标，可评估月正常评级"],
    ["冷启动全豁免", "新品窗口内全部月份为冷启动：MAPE=N/A，等级不适用，但计入分层WAPE"],
    ["单月可评估", "可评估月数=1：MAPE可计算展示，但误差等级与系统性偏差均标记样本不足"],
    ["系统性偏差恰压线", "同向月占比恰为2/3（如4/6、2/3），按含边界规则判定持续高估/低估"],
    ["临界未达", "同向月占比<2/3（如3/5=0.6），判定无系统性偏差"],
]
write_table(ws4, 1, ["判例类型", "说明"], case_rows,
            widths=[20, 110], title=f"{ENTITY} · 附件04 边界判例类型说明")
wb.save(os.path.join(ATT, "附件04_误差指标与分层判例规则矩阵.xlsx"))
print("att04 done")

# ============================================================
# 七、附件05 异常事件与业务备注登记
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "异常事件登记"
ev_rows = [
    ["EV-01", "2025-11-11", "双11大促", "全平台大促", "畅销层多SKU流量与转化抬升", "大促SKU基线预测可能未含大促系数，关注11-12月低估方向"],
    ["EV-02", "2025-08-01", "商品状态异常", "SKU-B17", "连续零销量", "疑似下架或滞销，预测系统未熔断仍给出正预测"],
    ["EV-03", "2025-09-08", "新品上市", "SKU-C01", "上市首月", "冷启动豁免第1月"],
    ["EV-04", "2025-09-15", "新品上市", "SKU-C02", "上市首月", "冷启动豁免第1月"],
    ["EV-05", "2025-10-06", "新品上市", "SKU-C03", "上市首月", "冷启动豁免第1月"],
    ["EV-06", "2025-10-20", "新品上市", "SKU-C04", "上市首月", "冷启动豁免第1月"],
    ["EV-07", "2025-11-10", "新品上市", "SKU-C05", "上市首月", "冷启动豁免第1月"],
    ["EV-08", "2025-11-25", "新品上市", "SKU-C06", "上市首月", "冷启动豁免第1月"],
    ["EV-09", "2025-08-12", "新品上市", "SKU-C07", "上市首月", "冷启动豁免第1月"],
    ["EV-10", "2025-08-05", "新品上市", "SKU-C08", "上市首月", "冷启动豁免第1月"],
    ["EV-11", "2025-12-01", "年货节", "全平台", "年末备货旺季", "长尾层部分SKU走量抬升"],
]
write_table(ws, 1,
            ["事件编号", "日期", "事件类型", "影响范围", "事件描述", "对误差评估的提示"], ev_rows,
            fmts={2: DATE_FMT}, widths=[10, 12, 14, 14, 34, 56],
            title=f"{ENTITY} · 附件05 评估窗口异常事件与业务备注登记",
            notes=["口径：本表登记影响需求与预测误差的业务事件，供误差归因参考；事件本身不改变附件04的指标口径。"])
ws2 = wb.create_sheet("商品状态备注")
prod_rows = [
    ["SKU-B17", "婴儿早教爬行镜", "2025-07起连续6个月零销量", "疑似下架或滞销；预测系统未做零销量熔断，仍给出正预测"],
    ["SKU-B16", "婴儿纯棉罩衣", "2025-07至10连续4个月零销量，11月恢复动销", "季节性断档；恢复月预测偏高"],
    ["SKU-B06", "婴儿纯棉纱布巾", "2025-07、08连续2个月零销量", "上新铺货延迟，9月起动销"],
    ["SKU-B07", "婴儿防撞护头枕", "2025-11、12连续2个月零销量", "年末断货或下架，预测仍给出正值"],
    ["SKU-B08", "婴儿感温勺", "2025-08单月零销量", "单月断货，9月恢复"],
    ["SKU-C01至C08", "新品8个SKU", "窗口内上市", "上市当月+次月为冷启动豁免期"],
]
write_table(ws2, 1, ["SKU编号", "商品名称", "状态描述", "备注"], prod_rows,
            widths=[14, 20, 40, 60], title=f"{ENTITY} · 附件05 商品状态备注")
ws3 = wb.create_sheet("预测调整记录")
adj_rows = [
    ["ADJ-00", "2025-07-01", "无", "本评估窗口内基线预测未经人工调整", "预测值即 {0} 模型原始输出".format(MODEL_VERSION)],
]
write_table(ws3, 1, ["记录编号", "日期", "调整类型", "说明", "备注"], adj_rows,
            fmts={2: DATE_FMT}, widths=[12, 12, 12, 60, 50],
            title=f"{ENTITY} · 附件05 预测调整记录",
            notes=["口径：本期无人工预测调整记录，所有预测值来自模型基线；若存在调整将单独登记并影响误差归因。"])
wb.save(os.path.join(ATT, "附件05_异常事件与业务备注登记.xlsx"))
print("att05 done")

# ============================================================
# 八、交付物：月度SKU预测误差评估报告（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "评估结论总览"
ws_det = wb.create_sheet("SKU月度误差明细")
ws_sku = wb.create_sheet("SKU误差汇总")
ws_tier = wb.create_sheet("分层指标看板")
ws_case = wb.create_sheet("边界与判例库")
ws_attr = wb.create_sheet("误差归因与改进")
ws_rep = wb.create_sheet("评估报告与后续动作")

DET_FIRST = 4
DET_LAST = DET_FIRST + TOTAL_ROWS - 1  # 205
SKU_FIRST = 4
SKU_LAST = SKU_FIRST + TOTAL_SKUS - 1  # 40

DET_A = f"'SKU月度误差明细'!$A${DET_FIRST}:$A${DET_LAST}"
DET_C = f"'SKU月度误差明细'!$C${DET_FIRST}:$C${DET_LAST}"
DET_F = f"'SKU月度误差明细'!$F${DET_FIRST}:$F${DET_LAST}"
DET_G = f"'SKU月度误差明细'!$G${DET_FIRST}:$G${DET_LAST}"
DET_I = f"'SKU月度误差明细'!$I${DET_FIRST}:$I${DET_LAST}"
DET_J = f"'SKU月度误差明细'!$J${DET_FIRST}:$J${DET_LAST}"
DET_K = f"'SKU月度误差明细'!$K${DET_FIRST}:$K${DET_LAST}"
DET_L = f"'SKU月度误差明细'!$L${DET_FIRST}:$L${DET_LAST}"
DET_M = f"'SKU月度误差明细'!$M${DET_FIRST}:$M${DET_LAST}"
SKU_A = f"'SKU误差汇总'!$A${SKU_FIRST}:$A${SKU_LAST}"
SKU_B = f"'SKU误差汇总'!$B${SKU_FIRST}:$B${SKU_LAST}"
SKU_E = f"'SKU误差汇总'!$E${SKU_FIRST}:$E${SKU_LAST}"
SKU_F = f"'SKU误差汇总'!$F${SKU_FIRST}:$F${SKU_LAST}"
SKU_G = f"'SKU误差汇总'!$G${SKU_FIRST}:$G${SKU_LAST}"
SKU_I = f"'SKU误差汇总'!$I${SKU_FIRST}:$I${SKU_LAST}"
SKU_J = f"'SKU误差汇总'!$J${SKU_FIRST}:$J${SKU_LAST}"
SKU_K = f"'SKU误差汇总'!$K${SKU_FIRST}:$K${SKU_LAST}"
SKU_L = f"'SKU误差汇总'!$L${SKU_FIRST}:$L${SKU_LAST}"

# ---- Sheet2 SKU月度误差明细 ----
det_header = ["SKU编号", "商品名称", "分层", "评估月份", "上市日期", "冷启动豁免标记", "实际销量",
              "预测销量", "预测-实际差", "方向", "可评估标记", "绝对百分比误差APE", "绝对误差量"]
for ccol, h in enumerate(det_header, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1, value=f"{ENTITY} · {PERIOD} SKU 月度预测误差明细").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_header))
for i, r in enumerate(rows, DET_FIRST):
    evaluable = r["evaluable"]
    ape_cache = float(r["ape"]) if r["ape"] is not None else None
    vals = [
        r["sku"], r["name"], r["tier"], r["month"], r["launch"],
        (f"=IF(OR(D{i}=DATE(YEAR(E{i}),MONTH(E{i}),1),D{i}=EDATE(DATE(YEAR(E{i}),MONTH(E{i}),1),1)),\"是\",\"否\")",
         "是" if r["cold"] else "否"),
        r["actual"], r["fcst"],
        (f"=H{i}-G{i}", r["signed"]),
        (f"=IF(I{i}>0,\"高估\",IF(I{i}<0,\"低估\",\"准确\"))", r["direction"]),
        (f"=IF(AND(G{i}>0,F{i}=\"否\"),\"是\",\"否\")", "是" if evaluable else "否"),
        (f"=IF(K{i}=\"是\",ROUND(ABS(H{i}-G{i})/G{i},6),\"\")", ape_cache) if evaluable else "",
        (f"=ABS(H{i}-G{i})", abs(r["signed"])),
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {4, 5}:
            fmt = DATE_FMT if col == 5 else MONTH_FMT
        elif col in {7, 8, 9, 13}:
            fmt = INT_FMT
        elif col == 12:
            fmt = PCT6_FMT
        put(ws_det, i, col, val, fmt=fmt)
autowidth(ws_det, [12, 26, 10, 12, 12, 14, 12, 12, 14, 10, 12, 18, 12])
wrap_all(ws_det)

# ---- Sheet3 SKU误差汇总 ----
sku_header = ["SKU编号", "分层", "上市日期", "窗口SKU月数", "可评估月数", "高估月数", "低估月数", "准确月数",
              "MAPE", "Bias", "误差等级", "系统性偏差", "改进建议"]
for ccol, h in enumerate(sku_header, 1):
    put(ws_sku, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_sku.cell(row=1, column=1, value=f"{ENTITY} · {PERIOD} SKU 级预测误差汇总").font = TITLE_FONT
ws_sku.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(sku_header))

def improvement_text(s):
    g, b = s["grade"], s["bias_cat"]
    parts = []
    if b == "持续高估":
        parts.append("预测持续高估")
    elif b == "持续低估":
        parts.append("预测持续低估")
    if g in ("待改进", "差"):
        parts.append(f"误差评级{g}")
    elif g == "样本不足":
        parts.append("可评估月数不足")
    elif g == "不适用":
        parts.append("无可评估月")
    if not parts:
        parts.append("误差在可控区间")
    if s["zero_months"] > 0:
        parts.append(f"含{ s['zero_months'] }个零销量月")
    if s["cold_months"] > 0:
        parts.append(f"含{ s['cold_months'] }个冷启动豁免月")
    return "；".join(parts) + "。复核预测偏差并按附件04口径跟踪改进。"


sku_row_of = {}
for idx, (sid, *_rest) in enumerate(SKU_DEFS):
    sku_row_of[sid] = SKU_FIRST + idx
for i, (sid, tier, name, cat, launch, first_idx, actual, rates, zero_fcst, note, team) in \
        zip(range(SKU_FIRST, SKU_LAST + 1), SKU_DEFS):
    s = sku_map[sid]
    mape_cache = float(s["mape"]) if s["mape"] is not None else "N/A"
    bias_cache = float(s["bias"]) if s["bias"] is not None else "N/A"
    vals = [
        sid, tier, launch,
        (f"=COUNTIF({DET_A},A{i})", s["window_months"]),
        (f"=COUNTIFS({DET_A},A{i},{DET_K},\"是\")", s["evaluable_months"]),
        (f"=COUNTIFS({DET_A},A{i},{DET_K},\"是\",{DET_J},\"高估\")", s["over_months"]),
        (f"=COUNTIFS({DET_A},A{i},{DET_K},\"是\",{DET_J},\"低估\")", s["under_months"]),
        (f"=COUNTIFS({DET_A},A{i},{DET_K},\"是\",{DET_J},\"准确\")", s["exact_months"]),
        (f"=IF(E{i}=0,\"N/A\",ROUND(AVERAGEIFS({DET_L},{DET_A},A{i},{DET_K},\"是\"),6))", mape_cache),
        (f"=IF(E{i}=0,\"N/A\",ROUND(SUMIFS({DET_I},{DET_A},A{i},{DET_K},\"是\")/SUMIFS({DET_G},{DET_A},A{i},{DET_K},\"是\"),6))", bias_cache),
        (f"=IF(E{i}=0,\"不适用\",IF(E{i}=1,\"样本不足\",IF(I{i}<=0.1,\"优秀\",IF(I{i}<=0.2,\"良好\",IF(I{i}<=0.3,\"待改进\",\"差\")))))", s["grade"]),
        (f"=IF(E{i}=0,\"不适用\",IF(E{i}<3,\"样本不足\",IF(F{i}*3>=E{i}*2,\"持续高估\",IF(G{i}*3>=E{i}*2,\"持续低估\",\"无系统性偏差\"))))", s["bias_cat"]),
        improvement_text(s),
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col == 3:
            fmt = DATE_FMT
        elif col in {4, 5, 6, 7, 8}:
            fmt = INT_FMT
        elif col in {9, 10}:
            fmt = PCT6_FMT
        put(ws_sku, i, col, val, fmt=fmt)
autowidth(ws_sku, [12, 10, 12, 12, 12, 10, 10, 10, 12, 12, 10, 12, 80])
wrap_all(ws_sku)

# ---- Sheet4 分层指标看板 ----
tier_header = ["分层", "SKU数", "评级样本SKU数", "MAPE均值", "Bias均值", "WAPE",
               "持续高估SKU数", "持续低估SKU数", "无系统性偏差SKU数", "样本不足SKU数", "不适用SKU数"]
for ccol, h in enumerate(tier_header, 1):
    put(ws_tier, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_tier.cell(row=1, column=1, value=f"{ENTITY} · {PERIOD} 分层误差指标看板").font = TITLE_FONT
ws_tier.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(tier_header))
for ridx, tier in enumerate(TIERS + ["整体"], DET_FIRST):
    t = tiers[tier]
    is_all = tier == "整体"
    tier_cond = f",{DET_C},\"{tier}\"" if not is_all else ""
    tier_cond_sku = f",{SKU_B},\"{tier}\"" if not is_all else ""
    sku_cnt_cache = t["sku_count"]
    rated_cache = t["rated_sku_count"]
    mape_mean_cache = float(t["mape_mean"]) if t["mape_mean"] is not None else "N/A"
    bias_mean_cache = float(t["bias_mean"]) if t["bias_mean"] is not None else "N/A"
    if is_all:
        wape_f = f"=ROUND(SUM({DET_M})/SUM({DET_G}),6)"
        mape_f = f"=ROUND(AVERAGEIFS({SKU_I},{SKU_E},\">=2\"),6)"
        bias_f = f"=ROUND(AVERAGEIFS({SKU_J},{SKU_E},\">=2\"),6)"
        b_formula = f"=COUNTA({SKU_A})"
        c_formula = f"=COUNTIF({SKU_E},\">=2\")"
    else:
        wape_f = (f"=ROUND(SUMIFS({DET_M}{tier_cond})/SUMIFS({DET_G}{tier_cond}),6)")
        mape_f = f"=ROUND(AVERAGEIFS({SKU_I}{tier_cond_sku},{SKU_E},\">=2\"),6)"
        bias_f = f"=ROUND(AVERAGEIFS({SKU_J}{tier_cond_sku},{SKU_E},\">=2\"),6)"
        b_formula = f"=COUNTIF({SKU_B},\"{tier}\")"
        c_formula = f"=COUNTIFS({SKU_B},\"{tier}\",{SKU_E},\">=2\")"
    vals = [
        tier,
        (b_formula, sku_cnt_cache),
        (c_formula, rated_cache),
        (mape_f, mape_mean_cache),
        (bias_f, bias_mean_cache),
        (wape_f, float(t["wape"])),
        (f"=COUNTIF({SKU_L},\"持续高估\")" if is_all else f"=COUNTIFS({SKU_B},\"{tier}\",{SKU_L},\"持续高估\")",
         t["bias_counts"]["持续高估"]),
        (f"=COUNTIF({SKU_L},\"持续低估\")" if is_all else f"=COUNTIFS({SKU_B},\"{tier}\",{SKU_L},\"持续低估\")",
         t["bias_counts"]["持续低估"]),
        (f"=COUNTIF({SKU_L},\"无系统性偏差\")" if is_all else f"=COUNTIFS({SKU_B},\"{tier}\",{SKU_L},\"无系统性偏差\")",
         t["bias_counts"]["无系统性偏差"]),
        (f"=COUNTIF({SKU_L},\"样本不足\")" if is_all else f"=COUNTIFS({SKU_B},\"{tier}\",{SKU_L},\"样本不足\")",
         t["bias_counts"]["样本不足"]),
        (f"=COUNTIF({SKU_L},\"不适用\")" if is_all else f"=COUNTIFS({SKU_B},\"{tier}\",{SKU_L},\"不适用\")",
         t["bias_counts"]["不适用"]),
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {2, 3, 7, 8, 9, 10, 11}:
            fmt = INT_FMT
        elif col in {4, 5, 6}:
            fmt = PCT6_FMT
        put(ws_tier, ridx, col, val, fmt=fmt, bold=(tier == "整体"))
autowidth(ws_tier, [12, 10, 14, 12, 12, 12, 14, 14, 16, 12, 12])
wrap_all(ws_tier)
TIER_FIRST = DET_FIRST
TIER_OVERALL = DET_FIRST + len(TIERS)

# ---- Sheet5 边界与判例库 ----
case_header = ["判例编号", "SKU编号", "判例类型", "分层", "可评估月数", "MAPE", "Bias", "误差等级", "系统性偏差",
               "判例说明", "处置要点"]
for ccol, h in enumerate(case_header, 1):
    put(ws_case, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_case.cell(row=1, column=1, value=f"{ENTITY} · {PERIOD} 边界与判例库").font = TITLE_FONT
ws_case.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(case_header))

case_specs = [
    ("SKU-A01", "MAPE恰压线判例", "MAPE恰=10.000000%，按含边界规则归入优秀；偏差方向3高3低无系统性偏差",
     "恰压线值必须按规则含边界归类，不得上调或下调"),
    ("SKU-A02", "MAPE恰压线判例", "MAPE恰=20.000000%，按含边界规则归入良好；6/6个月持续高估",
     "恰压线值按规则归类；持续高估需跟踪偏差修正"),
    ("SKU-A03", "MAPE恰压线判例", "MAPE恰=30.000000%，按含边界规则归入待改进；持续高估",
     "恰压线值按规则归类；待改进SKU进入偏差修正池"),
    ("SKU-A10", "差级判例", "MAPE=35.000000%超过30%上界，评级差；6/6个月持续高估",
     "差级SKU优先排查预测偏差来源并限期整改"),
    ("SKU-A05", "系统性偏差恰压线判例", "高估月4/6=2/3恰达阈值，判定持续高估",
     "同向占比恰为2/3按含边界规则判定，不得因接近而放宽"),
    ("SKU-B08", "临界未达判例", "低估月2/5=0.4、高估月3/5=0.6，均<2/3，判定无系统性偏差",
     "占比未达2/3不得判定系统性偏差"),
    ("SKU-B06", "零销量月剔除判例", "7-8月零销量剔除，9-12月4个可评估月MAPE=20.000000%评级良好",
     "零销量月不参与MAPE均值；恢复动销后正常评级"),
    ("SKU-B16", "评级与偏差样本分界判例", "可评估月数=2：MAPE=20.000000%评级良好，但系统性偏差样本不足",
     "评级门槛为可评估月≥2，偏差判定门槛为≥3，两个口径不得混用"),
    ("SKU-B17", "全零销量判例", "评估窗口6个月全部零销量：MAPE=N/A、等级不适用；预测仍给出正值计入WAPE",
     "零销量SKU应评估预测熔断机制，不得以N/A豁免WAPE影响"),
    ("SKU-C03", "单月可评估判例", "冷启动豁免2个月后仅12月1个可评估月：MAPE=30.000000%展示但等级样本不足",
     "单月MAPE不得直接评级，须积累至≥2个月"),
    ("SKU-C05", "冷启动全豁免判例", "上市当月+次月均为冷启动：窗口内0个可评估月，MAPE=N/A、等级不适用",
     "全豁免SKU不参与SKU评级，但其预测误差计入新品层WAPE"),
    ("SKU-C08", "新品恰压线低估判例", "3个可评估月中2个月低估=2/3恰达阈值判持续低估；MAPE=10.000000%恰压线评级优秀",
     "恰2/3阈值与恰压线MAPE须同时按含边界规则处理，不得因样本少而放宽"),
]
for seq, (sid, ctype, cdesc, cpoint) in enumerate(case_specs, DET_FIRST):
    s = sku_map[sid]
    sr = sku_row_of[sid]
    vals = [
        f"CASE-{seq - DET_FIRST + 1:02d}", sid, ctype, s["tier"],
        (f"='SKU误差汇总'!E{sr}", s["evaluable_months"]),
        (f"='SKU误差汇总'!I{sr}", float(s["mape"]) if s["mape"] is not None else "N/A"),
        (f"='SKU误差汇总'!J{sr}", float(s["bias"]) if s["bias"] is not None else "N/A"),
        (f"='SKU误差汇总'!K{sr}", s["grade"]),
        (f"='SKU误差汇总'!L{sr}", s["bias_cat"]),
        cdesc, cpoint,
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {5}:
            fmt = INT_FMT
        elif col in {6, 7}:
            fmt = PCT6_FMT
        put(ws_case, seq, col, val, fmt=fmt)
autowidth(ws_case, [12, 12, 18, 10, 12, 12, 12, 10, 12, 80, 56])
wrap_all(ws_case)

# ---- Sheet6 误差归因与改进 ----
ws_attr.cell(row=1, column=1, value=f"{ENTITY} · {PERIOD} 误差归因与改进建议").font = TITLE_FONT
ws_attr.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
attr_row = 3
put(ws_attr, attr_row, 1, "一、分层误差结构", bold=True)
attr_row += 1
for c, h in enumerate(["分层", "SKU数", "WAPE", "绝对误差量合计", "实际销量合计", "误差占比"], 1):
    put(ws_attr, attr_row, c, h, bold=True, fill=HDR_FILL)
attr_row += 1
total_abs_all = sum(D(abs(r["signed"])) for r in rows)
total_act_all = sum(D(r["actual"]) for r in rows)
tier_table_first = attr_row  # 畅销行
tier_table_rows = []
for tier in TIERS + ["整体"]:
    t = tiers[tier]
    is_all = tier == "整体"
    if is_all:
        f_abs = f"=SUM({DET_M})"
        f_act = f"=SUM({DET_G})"
        f_wape = f"=ROUND(SUM({DET_M})/SUM({DET_G}),6)"
        f_sku = f"=COUNTA({SKU_A})"
    else:
        f_abs = f"=SUMIFS({DET_M},{DET_C},\"{tier}\")"
        f_act = f"=SUMIFS({DET_G},{DET_C},\"{tier}\")"
        f_wape = f"=ROUND(SUMIFS({DET_M},{DET_C},\"{tier}\")/SUMIFS({DET_G},{DET_C},\"{tier}\"),6)"
        f_sku = f"=COUNTIF({SKU_B},\"{tier}\")"
    put(ws_attr, attr_row, 1, tier)
    put(ws_attr, attr_row, 2, (f_sku, t["sku_count"]))
    put(ws_attr, attr_row, 3, (f_wape, float(t["wape"])))
    put(ws_attr, attr_row, 4, (f_abs, t["sum_abs_err"]))
    put(ws_attr, attr_row, 5, (f_act, t["sum_actual"]))
    put(ws_attr, attr_row, 6, "")
    tier_table_rows.append(attr_row)
    attr_row += 1
tier_total_row = tier_table_rows[-1]
for rr, tier in zip(tier_table_rows, TIERS):
    share = pct6_ratio(tiers[tier]["sum_abs_err"], total_abs_all)
    ws_attr.cell(row=rr, column=6).value = f"=ROUND(D{rr}/D{tier_total_row},6)"
    FORMULA_CACHE[("误差归因与改进", f"F{rr}")] = share
ws_attr.cell(row=tier_total_row, column=6).value = f"=ROUND(D{tier_total_row}/D{tier_total_row},6)"
FORMULA_CACHE[("误差归因与改进", f"F{tier_total_row}")] = 1.0
for rr in tier_table_rows:
    ws_attr.cell(row=rr, column=6).number_format = PCT6_FMT
    ws_attr.cell(row=rr, column=4).number_format = INT_FMT
    ws_attr.cell(row=rr, column=5).number_format = INT_FMT
    ws_attr.cell(row=rr, column=3).number_format = PCT6_FMT

attr_row += 1
put(ws_attr, attr_row, 1, "二、误差来源分解（绝对误差量）", bold=True)
attr_row += 1
for c, h in enumerate(["误差来源", "SKU月数", "绝对误差量合计", "占全部误差比"], 1):
    put(ws_attr, attr_row, c, h, bold=True, fill=HDR_FILL)
attr_row += 1
decomp_specs = [
    ("可评估月（计入SKU评级）", f"=COUNTIFS({DET_K},\"是\")",
     f"=SUMIFS({DET_M},{DET_K},\"是\")", EVAL_MONTHS_TOTAL, float(eval_abs)),
    ("冷启动豁免月", f"=COUNTIFS({DET_F},\"是\")",
     f"=SUMIFS({DET_M},{DET_F},\"是\")", COLD_MONTHS_TOTAL, float(cold_abs)),
    ("零销量月（非冷启动）", f"=COUNTIFS({DET_F},\"否\",{DET_G},0)",
     f"=SUMIFS({DET_M},{DET_F},\"否\",{DET_G},0)", ZERO_MONTHS_TOTAL, float(zero_abs)),
]
decomp_rows = []
for name, cf, af, cc, ac in decomp_specs:
    put(ws_attr, attr_row, 1, name)
    put(ws_attr, attr_row, 2, (cf, cc))
    put(ws_attr, attr_row, 3, (af, ac))
    put(ws_attr, attr_row, 4, (f"=ROUND(C{attr_row}/SUM({DET_M}),6)", pct6_ratio(ac, total_abs)))
    ws_attr.cell(row=attr_row, column=2).number_format = INT_FMT
    ws_attr.cell(row=attr_row, column=3).number_format = INT_FMT
    ws_attr.cell(row=attr_row, column=4).number_format = PCT6_FMT
    decomp_rows.append(attr_row)
    attr_row += 1
d1, d2, d3 = decomp_rows
put(ws_attr, attr_row, 1, "误差分解勾稽差（月数/误差量）", bold=True)
put(ws_attr, attr_row, 2, (f"=COUNTA({DET_A})-B{d1}-B{d2}-B{d3}", 0))
put(ws_attr, attr_row, 3, (f"=SUM({DET_M})-C{d1}-C{d2}-C{d3}", 0))
put(ws_attr, attr_row, 4, "三类合计与总量之差，应为0")
ws_attr.cell(row=attr_row, column=2).number_format = INT_FMT
ws_attr.cell(row=attr_row, column=3).number_format = INT_FMT
attr_row += 2

put(ws_attr, attr_row, 1, "三、系统性偏差分布（SKU数）", bold=True)
attr_row += 1
for c, h in enumerate(["分层"] + BIAS_CATS, 1):
    put(ws_attr, attr_row, c, h, bold=True, fill=HDR_FILL)
attr_row += 1
for tier in TIERS + ["整体"]:
    t = tiers[tier]
    is_all = tier == "整体"
    put(ws_attr, attr_row, 1, tier)
    for j, cat in enumerate(BIAS_CATS):
        f = f"=COUNTIF({SKU_L},\"{cat}\")" if is_all else f"=COUNTIFS({SKU_B},\"{tier}\",{SKU_L},\"{cat}\")"
        put(ws_attr, attr_row, j + 2, (f, t["bias_counts"][cat]))
    attr_row += 1
attr_row += 1

put(ws_attr, attr_row, 1, "四、归因结论与改进建议", bold=True)
attr_row += 1
suggestions = [
    f"长尾层WAPE={fmt_pct(tiers['长尾']['wape'])}为三层最高：{ZERO_MONTHS_TOTAL}个零销量月贡献绝对误差{float(zero_abs):.0f}件，SKU-B17连续6个月零销量仍获正预测；建议上线零销量预测熔断规则（连续N月零销量自动下调预测）并复核长尾SKU预测基数。",
    f"畅销层WAPE={fmt_pct(tiers['畅销']['wape'])}，SKU-A10（MAPE 35%差）与SKU-A03/A04（MAPE 30%恰压线待改进）为主要拖累；建议对畅销层建立预测偏差修正因子，按月回测修正效果。",
    f"长尾层WAPE={fmt_pct(tiers['长尾']['wape'])}受零销量月影响显著：{ZERO_MONTHS_TOTAL}个零销量月贡献绝对误差{float(zero_abs):.0f}件；SKU-B17连续6个月零销量仍获正预测，建议上线零销量预测熔断规则（连续N月零销量自动下调预测）。",
    f"新品层WAPE={fmt_pct(tiers['新品']['wape'])}包含全部冷启动月误差；冷启动{COLD_MONTHS_TOTAL}个月贡献绝对误差{float(cold_abs):.0f}件。SKU-C05/C06全豁免、新品评级样本普遍不足，建议新品延长观察期至满3个可评估月再评级，并引入同品类类比冷启动预测。",
    f"系统性偏差：持续高估{bias_counts['持续高估']}个SKU、持续低估{bias_counts['持续低估']}个SKU、"
    f"无系统性偏差{bias_counts['无系统性偏差']}个SKU、样本不足{bias_counts['样本不足']}个、"
    f"不适用{bias_counts['不适用']}个。SKU-A12方向占比判持续高估但净Bias为负（大促月低估量级大），建议按月度分层检查大促系数。",
    "双11大促月（2025-11）部分SKU出现低估方向，建议将大促系数纳入基线预测或建立大促月单独预测版本。",
    "改进闭环：本月度评估结论应沉淀为月度例行机制，连续2个月同向偏差的SKU自动进入偏差修正池；零销量SKU与新品冷启动豁免规则写入预测系统配置。",
]
for s in suggestions:
    put(ws_attr, attr_row, 1, s)
    ws_attr.merge_cells(start_row=attr_row, start_column=1, end_row=attr_row, end_column=6)
    ws_attr.cell(row=attr_row, column=1).alignment = Alignment(wrap_text=True, vertical="top")
    ws_attr.row_dimensions[attr_row].height = 30
    attr_row += 1
autowidth(ws_attr, [26, 12, 14, 18, 18, 14])
wrap_all(ws_attr)

# ---- Sheet7 评估报告与后续动作 ----
ws_rep.cell(row=1, column=1, value=f"{ENTITY} · {PERIOD} 月度SKU预测误差评估报告与后续动作").font = TITLE_FONT
ws_rep.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
rep_rows = [
    ["总体结论",
     f"本期评估{TOTAL_SKUS}个SKU、{TOTAL_ROWS}个SKU-月。可评估月{EVAL_MONTHS_TOTAL}个、冷启动豁免月{COLD_MONTHS_TOTAL}个、零销量月{ZERO_MONTHS_TOTAL}个，三者闭合。"
     f"误差等级：优秀{grade_counts['优秀']}、良好{grade_counts['良好']}、待改进{grade_counts['待改进']}、差{grade_counts['差']}、样本不足{grade_counts['样本不足']}、不适用{grade_counts['不适用']}，合计{TOTAL_SKUS}闭合。",
     "评估结论总览/SKU误差汇总"],
    ["分层误差",
     f"畅销层{tiers['畅销']['sku_count']}个SKU、WAPE {fmt_pct(tiers['畅销']['wape'])}；长尾层{tiers['长尾']['sku_count']}个SKU、WAPE {fmt_pct(tiers['长尾']['wape'])}；新品层{tiers['新品']['sku_count']}个SKU、WAPE {fmt_pct(tiers['新品']['wape'])}；整体WAPE {fmt_pct(wape_overall)}。"
     f"分层MAPE均值：畅销{fmt_pct(tiers['畅销']['mape_mean'])}、长尾{fmt_pct(tiers['长尾']['mape_mean'])}、新品{fmt_pct(tiers['新品']['mape_mean'])}。",
     "分层指标看板"],
    ["系统性偏差",
     f"持续高估{bias_counts['持续高估']}个、持续低估{bias_counts['持续低估']}个、无系统性偏差{bias_counts['无系统性偏差']}个、样本不足{bias_counts['样本不足']}个、不适用{bias_counts['不适用']}个，合计{TOTAL_SKUS}闭合。"
     "SKU-A05高估占比4/6=2/3恰达阈值判持续高估；SKU-B08占比3/5=0.6未达阈值判无系统性偏差。",
     "SKU误差汇总/边界与判例库"],
    ["边界判例",
     "MAPE恰压线判例完整：SKU-A01恰10%优秀、SKU-A02恰20%良好、SKU-A03恰30%待改进、SKU-A10达35%差。零销量月剔除判例SKU-B06/B07/B08/B16，"
     "全零销量SKU-B17不适用；冷启动豁免判例SKU-C01至C08覆盖部分豁免、单月可评估、全豁免三类。",
     "边界与判例库"],
    ["误差归因",
     f"绝对误差量合计{float(total_abs):.0f}件：可评估月{float(eval_abs):.0f}件（{pct6_ratio(eval_abs, total_abs)}）、冷启动月{float(cold_abs):.0f}件（{pct6_ratio(cold_abs, total_abs)}）、零销量月{float(zero_abs):.0f}件（{pct6_ratio(zero_abs, total_abs)}）。"
     "长尾层WAPE最高由零销量月与SKU-B17未熔断预测拉动；畅销层由SKU-A10/A03/A04等高估SKU拉动；新品层含全部冷启动误差且评级样本不足。",
     "误差归因与改进"],
    ["改进建议",
     "1)对12个持续高估SKU建立偏差修正因子并按月回测；2)上线零销量预测熔断规则；3)新品延长观察期至满3个可评估月并引入同品类类比冷启动；4)大促月建立单独预测版本或大促系数；5)本评估沉淀为月度例行机制。",
     "误差归因与改进"],
    ["交付物说明",
     "交付物为完整Excel评估报告，含评估结论总览、SKU月度误差明细、SKU误差汇总、分层指标看板、边界与判例库、误差归因与改进、评估报告与后续动作7张工作表；关键汇总、逐月误差、SKU评级、系统性偏差与分层WAPE使用真实Excel公式并保留OOXML缓存值，可回读复核。",
     "全部工作表"],
]
write_table(ws_rep, 1, ["主题", "结论与动作", "依据位置"], rep_rows,
            widths=[16, 120, 30],
            title=f"{ENTITY} · {PERIOD} 月度SKU预测误差评估报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY}需求计划条线；评估窗口{EVAL_START.isoformat()}至{EVAL_END.isoformat()}，预测基线{MODEL_VERSION}。"])

# ---- Sheet1 评估结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {PERIOD} 月度SKU预测误差评估结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)

# 行号规划（数据自第4行起）：
# r4 SKU总数 / r5 明细行数 / r6 可评估月 / r7 冷启动月 / r8 零销量月 / r9 月度口径闭合
# r10 整体WAPE / r11-r13 分层WAPE / r14 评级样本数
# r15-r20 误差等级六档 / r21 分级闭合 / r22-r26 系统性偏差五类 / r27 偏差闭合
# r28-r29 评级样本均值 / r30-r32 三类误差量 / r33 总误差量 / r34 分解合计 / r35 勾稽差 / r36 复核差
summary_rows = []


def add_sum(label, formula_cache, unit, note, fmt=None):
    summary_rows.append((label, formula_cache, unit, note, fmt))


DET_M_RANGE = f"'SKU月度误差明细'!$M${DET_FIRST}:$M${DET_LAST}"
DET_F_RANGE = f"'SKU月度误差明细'!$F${DET_FIRST}:$F${DET_LAST}"
DET_G_RANGE = f"'SKU月度误差明细'!$G${DET_FIRST}:$G${DET_LAST}"

add_sum("SKU总数", (f"=COUNTA({SKU_A})", TOTAL_SKUS), "个", "评估窗口内SKU数", INT_FMT)
add_sum("月度误差明细行数", (f"=COUNTA('SKU月度误差明细'!$A${DET_FIRST}:$A${DET_LAST})", TOTAL_ROWS), "行", "SKU-月粒度明细", INT_FMT)
add_sum("可评估SKU月数", (f"=COUNTIFS({DET_K},\"是\")", EVAL_MONTHS_TOTAL), "个", "实际销量>0且非冷启动", INT_FMT)
add_sum("冷启动豁免月数", (f"=COUNTIFS({DET_F_RANGE},\"是\")", COLD_MONTHS_TOTAL), "个", "新品上市当月+次月", INT_FMT)
add_sum("零销量月数", (f"=COUNTIFS({DET_F_RANGE},\"否\",{DET_G_RANGE},0)", ZERO_MONTHS_TOTAL), "个", "非冷启动且实际销量=0", INT_FMT)
add_sum("月度口径闭合", ("=IF(B5=B6+B7+B8,\"闭合\",\"不闭合\")", "闭合"), "校验", "明细行数=可评估+冷启动+零销量")
add_sum("整体WAPE", (f"=ROUND(SUM({DET_M})/SUM({DET_G}),6)", float(wape_overall)), "比例", "全量SKU-月加权绝对误差", PCT6_FMT)
add_sum("畅销层WAPE", (f"=ROUND(SUMIFS({DET_M},{DET_C},\"畅销\")/SUMIFS({DET_G},{DET_C},\"畅销\"),6)", float(tiers["畅销"]["wape"])), "比例", "畅销层全量SKU-月", PCT6_FMT)
add_sum("长尾层WAPE", (f"=ROUND(SUMIFS({DET_M},{DET_C},\"长尾\")/SUMIFS({DET_G},{DET_C},\"长尾\"),6)", float(tiers["长尾"]["wape"])), "比例", "长尾层全量SKU-月", PCT6_FMT)
add_sum("新品层WAPE", (f"=ROUND(SUMIFS({DET_M},{DET_C},\"新品\")/SUMIFS({DET_G},{DET_C},\"新品\"),6)", float(tiers["新品"]["wape"])), "比例", "新品层全量SKU-月（含冷启动）", PCT6_FMT)
add_sum("评级样本SKU数", (f"=COUNTIF({SKU_E},\">=2\")", len(rated_all)), "个", "可评估月数≥2", INT_FMT)
add_sum("误差等级-优秀", (f"=COUNTIF({SKU_K},\"优秀\")", grade_counts["优秀"]), "个", "MAPE≤10%", INT_FMT)
add_sum("误差等级-良好", (f"=COUNTIF({SKU_K},\"良好\")", grade_counts["良好"]), "个", "10%<MAPE≤20%", INT_FMT)
add_sum("误差等级-待改进", (f"=COUNTIF({SKU_K},\"待改进\")", grade_counts["待改进"]), "个", "20%<MAPE≤30%", INT_FMT)
add_sum("误差等级-差", (f"=COUNTIF({SKU_K},\"差\")", grade_counts["差"]), "个", "MAPE>30%", INT_FMT)
add_sum("误差等级-样本不足", (f"=COUNTIF({SKU_K},\"样本不足\")", grade_counts["样本不足"]), "个", "可评估月数=1", INT_FMT)
add_sum("误差等级-不适用", (f"=COUNTIF({SKU_K},\"不适用\")", grade_counts["不适用"]), "个", "可评估月数=0", INT_FMT)
add_sum("分级计数闭合", ("=IF(B4=B15+B16+B17+B18+B19+B20,\"闭合\",\"不闭合\")", "闭合"), "校验", "SKU总数=六档等级合计")
add_sum("系统性偏差-持续高估", (f"=COUNTIF({SKU_L},\"持续高估\")", bias_counts["持续高估"]), "个", "同向占比≥2/3", INT_FMT)
add_sum("系统性偏差-持续低估", (f"=COUNTIF({SKU_L},\"持续低估\")", bias_counts["持续低估"]), "个", "同向占比≥2/3", INT_FMT)
add_sum("系统性偏差-无系统性偏差", (f"=COUNTIF({SKU_L},\"无系统性偏差\")", bias_counts["无系统性偏差"]), "个", "同向占比<2/3", INT_FMT)
add_sum("系统性偏差-样本不足", (f"=COUNTIF({SKU_L},\"样本不足\")", bias_counts["样本不足"]), "个", "可评估月数1-2", INT_FMT)
add_sum("系统性偏差-不适用", (f"=COUNTIF({SKU_L},\"不适用\")", bias_counts["不适用"]), "个", "可评估月数=0", INT_FMT)
add_sum("偏差判定闭合", ("=IF(B4=B22+B23+B24+B25+B26,\"闭合\",\"不闭合\")", "闭合"), "校验", "SKU总数=五类偏差合计")
add_sum("评级样本MAPE均值", (f"=ROUND(AVERAGEIFS({SKU_I},{SKU_E},\">=2\"),6)", float(mape_mean_all)), "比例", "可评估月≥2的SKU MAPE算术平均", PCT6_FMT)
add_sum("评级样本Bias均值", (f"=ROUND(AVERAGEIFS({SKU_J},{SKU_E},\">=2\"),6)", float(bias_mean_all)), "比例", "可评估月≥2的SKU Bias算术平均", PCT6_FMT)
add_sum("可评估月绝对误差量", (f"=SUMIFS({DET_M},{DET_K},\"是\")", float(eval_abs)), "件", "计入SKU评级部分", INT_FMT)
add_sum("冷启动月绝对误差量", (f"=SUMIFS({DET_M},{DET_F_RANGE},\"是\")", float(cold_abs)), "件", "新品冷启动豁免月", INT_FMT)
add_sum("零销量月绝对误差量", (f"=SUMIFS({DET_M},{DET_F_RANGE},\"否\",{DET_G_RANGE},0)", float(zero_abs)), "件", "非冷启动零销量月", INT_FMT)
add_sum("总绝对误差量", (f"=SUM({DET_M_RANGE})", float(total_abs)), "件", "全部SKU-月绝对误差", INT_FMT)
add_sum("误差分解合计", ("=B30+B31+B32", float(total_abs)), "件", "可评估+冷启动+零销量三类合计", INT_FMT)
add_sum("误差分解勾稽差", ("=B33-B34", 0), "件", "总绝对误差-分项合计，应为0", INT_FMT)
add_sum("COUNTIFS复核差", (f"=B5-B6-B7-B8", 0), "个", "明细行数-三类月数合计，应为0", INT_FMT)

assert len(summary_rows) == 33
for ri, (label, formula_cache, unit, note, fmt) in enumerate(summary_rows, 4):
    put(ws, ri, 1, label)
    put(ws, ri, 2, formula_cache, fmt=fmt)
    put(ws, ri, 3, unit)
    put(ws, ri, 4, note)
autowidth(ws, [26, 16, 8, 60])
wrap_all(ws)

deliverable_name = f"{ENTITY}_{PERIOD}月度SKU预测误差评估报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:8]

# 所有带 <f> 的公式格都必须有缓存值。
ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
cached_formula_nodes = 0
with zipfile.ZipFile(deliverable_path) as zf:
    for fn in zf.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root = ET.fromstring(zf.read(fn))
            for c_el in root.iter(f"{{{ns}}}c"):
                if c_el.find(f"{{{ns}}}f") is not None:
                    assert c_el.find(f"{{{ns}}}v") is not None, (fn, c_el.attrib)
                    cached_formula_nodes += 1
assert cached_formula_nodes == len(expected_cache), (cached_formula_nodes, len(expected_cache))
print(f"deliverable done: formulas={len(expected_cache)} cache_errors={len(formula_errors)}")


def validate_deliverable_semantics(path):
    """独立回读交付物缓存，按规则逐项复算关键判定、汇总和闭合。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    wsd = wbv["SKU月度误差明细"]
    wss = wbv["SKU误差汇总"]
    wst = wbv["分层指标看板"]
    wsc = wbv["评估结论总览"]
    by_id = {s["sku"]: s for s in sku_map.values()}

    # 逐行复算（按行序与 rows 对齐）
    for idx, r in enumerate(rows):
        rr = DET_FIRST + idx
        got = dict(
            sku=wsd.cell(rr, 1).value, tier=wsd.cell(rr, 3).value,
            cold=wsd.cell(rr, 6).value, actual=wsd.cell(rr, 7).value,
            fcst=wsd.cell(rr, 8).value, signed=wsd.cell(rr, 9).value,
            direction=wsd.cell(rr, 10).value, evaluable=wsd.cell(rr, 11).value,
            ape=wsd.cell(rr, 12).value, abs_err=wsd.cell(rr, 13).value,
        )
        if got["sku"] != r["sku"] or got["tier"] != r["tier"]:
            errors.append(f"明细行{rr} SKU/分层错误")
            continue
        if got["cold"] != ("是" if r["cold"] else "否"):
            errors.append(f"{r['sku']}@{r['month']} 冷启动标记缓存错误: {got['cold']}")
        if int(got["actual"]) != r["actual"] or int(got["fcst"]) != r["fcst"]:
            errors.append(f"{r['sku']}@{r['month']} 预测/实际缓存错误")
        if int(got["signed"]) != r["signed"]:
            errors.append(f"{r['sku']}@{r['month']} 预测-实际差缓存错误")
        if got["direction"] != r["direction"]:
            errors.append(f"{r['sku']}@{r['month']} 方向缓存错误")
        if got["evaluable"] != ("是" if r["evaluable"] else "否"):
            errors.append(f"{r['sku']}@{r['month']} 可评估标记缓存错误")
        if r["evaluable"]:
            if abs(float(got["ape"]) - float(r["ape"])) > 1e-7:
                errors.append(f"{r['sku']}@{r['month']} APE缓存错误")
        else:
            if got["ape"] not in (None, ""):
                errors.append(f"{r['sku']}@{r['month']} 非可评估月APE应为空: {got['ape']!r}")
        if int(got["abs_err"]) != abs(r["signed"]):
            errors.append(f"{r['sku']}@{r['month']} 绝对误差缓存错误")

    for idx, (sid, *_rest) in enumerate(SKU_DEFS):
        rr = SKU_FIRST + idx
        s = by_id[sid]
        checks = [
            (4, s["window_months"], int), (5, s["evaluable_months"], int),
            (6, s["over_months"], int), (7, s["under_months"], int),
            (8, s["exact_months"], int),
        ]
        for col, exp, _t in checks:
            if int(wss.cell(rr, col).value) != exp:
                errors.append(f"{sid} 汇总列{col}缓存错误")
        mv = wss.cell(rr, 9).value
        bv = wss.cell(rr, 10).value
        if s["mape"] is None:
            if mv != "N/A":
                errors.append(f"{sid} MAPE应为N/A: {mv!r}")
        elif abs(float(mv) - float(s["mape"])) > 1e-7:
            errors.append(f"{sid} MAPE缓存错误: {mv!r} != {s['mape']}")
        if s["bias"] is None:
            if bv != "N/A":
                errors.append(f"{sid} Bias应为N/A: {bv!r}")
        elif abs(float(bv) - float(s["bias"])) > 1e-7:
            errors.append(f"{sid} Bias缓存错误: {bv!r} != {s['bias']}")
        if wss.cell(rr, 11).value != s["grade"]:
            errors.append(f"{sid} 误差等级缓存错误: {wss.cell(rr, 11).value!r}")
        if wss.cell(rr, 12).value != s["bias_cat"]:
            errors.append(f"{sid} 系统性偏差缓存错误: {wss.cell(rr, 12).value!r}")

    for k, tier in enumerate(TIERS + ["整体"]):
        rr = TIER_FIRST + k
        t = tiers[tier]
        if wst.cell(rr, 2).value != t["sku_count"]:
            errors.append(f"{tier} SKU数缓存错误")
        if wst.cell(rr, 3).value != t["rated_sku_count"]:
            errors.append(f"{tier} 评级样本数缓存错误")
        if abs(float(wst.cell(rr, 6).value) - float(t["wape"])) > 1e-7:
            errors.append(f"{tier} WAPE缓存错误")
        bc = [wst.cell(rr, c).value for c in range(7, 12)]
        exp_bc = [t["bias_counts"][c] for c in BIAS_CATS]
        if bc != exp_bc:
            errors.append(f"{tier} 偏差计数缓存错误: {bc} != {exp_bc}")

    # 总览关键行复核（行号与 summary_rows 一致：r4起33行）
    expect_sum = {
        4: TOTAL_SKUS, 5: TOTAL_ROWS, 6: EVAL_MONTHS_TOTAL, 7: COLD_MONTHS_TOTAL,
        8: ZERO_MONTHS_TOTAL, 14: len(rated_all),
        15: grade_counts["优秀"], 16: grade_counts["良好"], 17: grade_counts["待改进"],
        18: grade_counts["差"], 19: grade_counts["样本不足"], 20: grade_counts["不适用"],
        22: bias_counts["持续高估"], 23: bias_counts["持续低估"], 24: bias_counts["无系统性偏差"],
        25: bias_counts["样本不足"], 26: bias_counts["不适用"],
    }
    for rr, exp in expect_sum.items():
        if int(wsc.cell(rr, 2).value) != exp:
            errors.append(f"总览B{rr}缓存错误: {wsc.cell(rr, 2).value!r} != {exp}")
    for rr, exp in [(10, float(wape_overall)),
                    (11, float(tiers["畅销"]["wape"])),
                    (12, float(tiers["长尾"]["wape"])), (13, float(tiers["新品"]["wape"])),
                    (28, float(mape_mean_all)), (29, float(bias_mean_all)),
                    (30, float(eval_abs)), (31, float(cold_abs)), (32, float(zero_abs)),
                    (33, float(total_abs)), (34, float(total_abs))]:
        got = wsc.cell(rr, 2).value
        if abs(float(got) - exp) > max(1e-7, abs(exp) * 1e-9):
            errors.append(f"总览B{rr}缓存错误: {got!r} != {exp}")
    for rr in (9, 21, 27):
        if wsc.cell(rr, 2).value != "闭合":
            errors.append(f"总览B{rr}应为闭合: {wsc.cell(rr, 2).value!r}")
    if int(wsc.cell(35, 2).value) != 0 or int(wsc.cell(36, 2).value) != 0:
        errors.append("总览勾稽差/复核差非零")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 九、附件公式误存扫描、核心统计、spec/TASK/docs
# ============================================================
attachment_paths = sorted(os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx"))
assert len(attachment_paths) == 5
for p in attachment_paths:
    wb_check = openpyxl.load_workbook(p, data_only=False, read_only=True)
    accidental = []
    for wsx in wb_check.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    accidental.append(f"{wsx.title}!{cell.coordinate}")
    assert not accidental, f"{p} 存在意外公式单元格: {accidental[:5]}"

tier_sku_counts = {t: sum(1 for s in sku_map.values() if s["tier"] == t) for t in TIERS}
assert sum(tier_sku_counts.values()) == TOTAL_SKUS

TODAY = date.today().isoformat()

prompt = f"""你是{ENTITY}（{LEGAL_ENTITY}）需求计划条线的资深预测误差评估专家。公司需要对{PERIOD}月度SKU级预测误差做执行误差评估：{TOTAL_SKUS}个SKU分畅销/长尾/新品三层，逐月核对预测销量与实际销量，计算MAPE/Bias/WAPE并分SKU分层，识别系统性偏差（持续高估/低估），输出误差归因与改进建议。请仅依据附件01-05独立完成评估，不要使用外部资料。本期预测全程使用{MODEL_VERSION}基线、无版本切换，本评估为月度执行误差评估，不做模型版本间对比。

必须完成的工作：
1. 建立{TOTAL_SKUS}个SKU、{TOTAL_ROWS}个SKU-月的评估明细：核对SKU编号、分层、评估月份、上市日期、实际销量、预测销量，并按附件04规则判定冷启动豁免标记、方向、可评估标记、APE与绝对误差量。
2. 逐SKU计算可评估月数、高估/低估/准确月数、MAPE（可评估月APE均值）、Bias（Σ预测-实际/Σ实际，带符号）、误差等级与系统性偏差。
3. 严格按附件04规则处理边界：零销量月APE不定义并从MAPE剔除；新品上市当月+次月为冷启动豁免月；MAPE恰压线10%/20%/30%按含边界归级；系统性偏差同向占比≥2/3判定。
4. 分层（畅销/长尾/新品）与整体汇总WAPE（全量SKU-月口径）与SKU级MAPE/Bias均值（评级样本口径），输出分层指标看板。
5. 输出边界与判例库：MAPE恰压线、零销量月剔除、全零销量SKU、冷启动部分/全豁免、单月可评估、系统性偏差恰压线与临界未达等判例。
6. 做误差归因：按分层、系统性偏差方向、零销量月与冷启动月拆解绝对误差量，识别主要误差来源；给出至少3条与本期数据直接对应的改进建议。
7. 输出一份Excel评估报告，至少包含评估结论总览、SKU月度误差明细、SKU误差汇总、分层指标看板、边界与判例库、误差归因与改进、评估报告与后续动作。

硬性要求：所有总数、分项数、比例必须可由附件复算；{TOTAL_ROWS}行明细=可评估月{EVAL_MONTHS_TOTAL}+冷启动月{COLD_MONTHS_TOTAL}+零销量月{ZERO_MONTHS_TOTAL}；SKU总数={TOTAL_SKUS}=畅销{tier_sku_counts['畅销']}+长尾{tier_sku_counts['长尾']}+新品{tier_sku_counts['新品']}；误差等级六档合计={TOTAL_SKUS}闭合；系统性偏差五类合计={TOTAL_SKUS}闭合；误差分解勾稽差=0。比例保留6位小数，金额/误差量用Decimal与ROUND_HALF_UP。交付物中关键汇总、逐月误差、SKU评级、系统性偏差、分层WAPE与闭合校验使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01批次总览与SKU主数据，建立37个SKU的分层、上市日期与责任团队索引，确认评估窗口2025-07至2025-12共6个自然月。",
    "读取附件02月度预测与实际销量台账，按SKU×月份展开202行SKU-月明细，核对实际销量、预测销量与数据来源。",
    "读取附件03预测模型与版本说明，确认全程FCST-v3.2基线无版本切换，读取附件05异常事件与商品状态备注作为归因背景。",
    "按附件04口径计算每个SKU-月的冷启动豁免标记、方向、可评估标记、APE与绝对误差量；零销量月APE不定义、冷启动月不计入SKU指标。",
    "逐SKU汇总可评估月数、方向计数、MAPE、Bias，按评级规则与系统性偏差规则判定误差等级与偏差类别，处理恰压线与样本不足边界。",
    "分层与整体汇总WAPE（全量口径）及SKU级MAPE/Bias均值（评级样本口径），做误差来源分解与闭合校验。",
    "完成COUNTIFS/AVERAGEIFS/SUMIFS逐项复核、计数闭合与勾稽校验，形成可审计Excel评估报告与改进建议。",
]

golden = f"""《{ENTITY}_{PERIOD}月度SKU预测误差评估报告》目标结论

一、总体结论
本期评估{TOTAL_SKUS}个SKU、{TOTAL_ROWS}个SKU-月明细。可评估月{EVAL_MONTHS_TOTAL}个、冷启动豁免月{COLD_MONTHS_TOTAL}个、零销量月{ZERO_MONTHS_TOTAL}个，三者闭合。误差等级分布：优秀{grade_counts['优秀']}、良好{grade_counts['良好']}、待改进{grade_counts['待改进']}、差{grade_counts['差']}、样本不足{grade_counts['样本不足']}、不适用{grade_counts['不适用']}，合计{TOTAL_SKUS}闭合。

二、分层误差
长尾层{tier_sku_counts['长尾']}个SKU：WAPE {fmt_pct(tiers['长尾']['wape'])}为三层最高，受{ZERO_MONTHS_TOTAL}个零销量月与SKU-B17未熔断预测影响。畅销层{tier_sku_counts['畅销']}个SKU：WAPE {fmt_pct(tiers['畅销']['wape'])}，MAPE均值{fmt_pct(tiers['畅销']['mape_mean'])}，SKU-A10/A03/A04高估SKU为主要拖累。新品层{tier_sku_counts['新品']}个SKU：WAPE {fmt_pct(tiers['新品']['wape'])}，含全部冷启动月误差且评级样本不足。整体WAPE {fmt_pct(wape_overall)}。

三、系统性偏差
持续高估{bias_counts['持续高估']}个、持续低估{bias_counts['持续低估']}个、无系统性偏差{bias_counts['无系统性偏差']}个、样本不足{bias_counts['样本不足']}个、不适用{bias_counts['不适用']}个。SKU-A05高估占比4/6=2/3恰达阈值判持续高估；SKU-B08占比3/5=0.6未达阈值判无系统性偏差。

四、边界判例
MAPE恰压线判例完整：SKU-A01恰10.000000%优秀、SKU-A02恰20.000000%良好、SKU-A03恰30.000000%待改进、SKU-A10达35.000000%差。零销量月剔除判例SKU-B06/B07/B08/B16，SKU-B17全期零销量MAPE=N/A不适用；冷启动豁免覆盖SKU-C01至C08的部分豁免、单月可评估与全豁免三类。

五、误差归因
绝对误差量合计{float(total_abs):.0f}件：可评估月{float(eval_abs):.0f}件（{pct6_ratio(eval_abs, total_abs)}）、冷启动月{float(cold_abs):.0f}件（{pct6_ratio(cold_abs, total_abs)}）、零销量月{float(zero_abs):.0f}件（{pct6_ratio(zero_abs, total_abs)}）。长尾层WAPE最高由零销量月与SKU-B17未熔断预测拉动；畅销层由SKU-A10/A03/A04等高估SKU拉动；新品层含冷启动误差且评级样本不足。

六、改进建议
对12个持续高估SKU建立偏差修正因子并按月回测；上线零销量预测熔断规则；新品延长观察期至满3个可评估月并引入同品类类比冷启动；双11大促月建立单独预测版本或大促系数；本评估沉淀为月度例行机制。

七、交付物说明
交付物为《{deliverable_name}》，含评估结论总览、SKU月度误差明细、SKU误差汇总、分层指标看板、边界与判例库、误差归因与改进、评估报告与后续动作7张工作表。关键汇总、逐月误差、SKU评级、系统性偏差、分层WAPE与闭合校验使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["评估范围与SKU月度明细完整性",
     f"正确建立{TOTAL_SKUS}个SKU、{TOTAL_ROWS}个SKU-月的评估明细，逐行核对SKU编号、分层、评估月份、上市日期、实际销量、预测销量，无遗漏、无重复、无串项；分层合计为畅销{tier_sku_counts['畅销']}+长尾{tier_sku_counts['长尾']}+新品{tier_sku_counts['新品']}={TOTAL_SKUS}。",
     "月度执行误差评估的首要控制点是评估范围和对象一致性；SKU池或月份粒度错误会导致MAPE/Bias/WAPE与归因全部失真。",
     "附件01「SKU主数据」「月度日历」、附件02「月度销量台账」；交付物「SKU月度误差明细」A-M列。",
     f"SKU总数{TOTAL_SKUS}；明细行数{TOTAL_ROWS}；分层{tier_sku_counts['畅销']}/{tier_sku_counts['长尾']}/{tier_sku_counts['新品']}；索引误差为0。",
     "新品仅从上市当月起纳入明细；存量SKU覆盖全部6个月；评估窗口为2025-07至2025-12共6个自然月。",
     "漏掉SKU或月份、把预测月份当实际月份、把分层当结果重算、只汇总不列逐月明细。"],
    ["可评估月判定与零销量月MAPE处理",
     f"正确判定可评估月={EVAL_MONTHS_TOTAL}个：实际销量>0且非冷启动豁免月；零销量月{ZERO_MONTHS_TOTAL}个从MAPE剔除；SKU-B17全期零销量MAPE=N/A、SKU-B16四个零销量月剔除后按剩余可评估月评级。",
     "零销量月APE不定义是预测误差评估的经典边界；处理不当会产生除零错误或虚增/虚减MAPE。",
     "附件04「可评估月与豁免规则」「判例类型说明」、附件02「月度销量台账」；交付物「SKU月度误差明细」F-K列、「SKU误差汇总」。",
     f"可评估月{EVAL_MONTHS_TOTAL}、冷启动月{COLD_MONTHS_TOTAL}、零销量月{ZERO_MONTHS_TOTAL}，合计{TOTAL_ROWS}闭合；SKU-B17可评估月数=0。",
     "零销量月的预测-实际差仍计入WAPE绝对误差量；零销量不等于无预测误差。",
     "零销量月计入MAPE均值、对零销量月强行计算APE、把冷启动月当零销量月处理、全零销量SKU误判为优秀。"],
    ["MAPE计算与恰压线误差评级",
     f"逐SKU按可评估月APE算术平均计算MAPE并评级：优秀{grade_counts['优秀']}、良好{grade_counts['良好']}、待改进{grade_counts['待改进']}、差{grade_counts['差']}、样本不足{grade_counts['样本不足']}、不适用{grade_counts['不适用']}；SKU-A01恰10%、SKU-A02恰20%、SKU-A03恰30%按含边界归级，SKU-A10达35%为差。",
     "MAPE评级直接决定预测质量分层管理优先级；恰压线判例检验边界规则是否严格执行。",
     "附件04「指标口径」「误差评级与系统性偏差」、附件02「月度销量台账」；交付物「SKU误差汇总」I/K列、「边界与判例库」。",
     f"评级样本SKU数{len(rated_all)}；六档等级计数{grade_counts['优秀']}/{grade_counts['良好']}/{grade_counts['待改进']}/{grade_counts['差']}/{grade_counts['样本不足']}/{grade_counts['不适用']}合计{TOTAL_SKUS}；MAPE均值口径=可评估月≥2。",
     "可评估月数=1时MAPE可展示但等级标记样本不足；可评估月数=0时MAPE=N/A、等级不适用。",
     "恰压线值归入错误档位、用全部月份而非可评估月算MAPE、样本不足SKU强行评级、六档合计不等于37。"],
    ["Bias口径、符号与系统性偏差识别",
     f"Bias=Σ(预测-实际)/Σ实际（可评估月），正值为高估；系统性偏差按可评估月≥3且同向占比≥2/3判定：持续高估{bias_counts['持续高估']}、持续低估{bias_counts['持续低估']}、无系统性偏差{bias_counts['无系统性偏差']}、样本不足{bias_counts['样本不足']}、不适用{bias_counts['不适用']}。SKU-A05高估4/6恰达阈值、SKU-B08占比0.6未达阈值。",
     "Bias揭示预测方向性偏差，是修正因子设计的依据；方向占比与净Bias可能背离（如SKU-A12大促月低估量级大）。",
     "附件04「指标口径」「误差评级与系统性偏差」、附件05「异常事件登记」；交付物「SKU误差汇总」J/L列、「分层指标看板」。",
     f"五类偏差计数{bias_counts['持续高估']}/{bias_counts['持续低估']}/{bias_counts['无系统性偏差']}/{bias_counts['样本不足']}/{bias_counts['不适用']}合计{TOTAL_SKUS}；SKU-A12方向占比判持续高估但净Bias为负。",
     "方向判定按月计数不按金额加权；净Bias按可评估月销量加权，两者口径不同须分别说明。",
     "Bias符号写反、用全部月份含零销量月算Bias、占比未达2/3误判系统性偏差、忽略SKU-A12方向与净值背离。"],
    ["分层WAPE与全量聚合口径",
     f"按畅销/长尾/新品分层及整体汇总WAPE=Σ|预测-实际|/Σ实际，全量口径含零销量月与冷启动月全部SKU-月：畅销{fmt_pct(tiers['畅销']['wape'])}、长尾{fmt_pct(tiers['长尾']['wape'])}、新品{fmt_pct(tiers['新品']['wape'])}、整体{fmt_pct(wape_overall)}；分层MAPE/Bias均值按可评估月≥2的评级样本口径。",
     "WAPE是加权绝对误差，天然容忍零分母；全量口径保留冷启动与零销量月的真实预测损失，与SKU级豁免口径形成互补视角。",
     "附件04「指标口径」「分层聚合口径」、附件02「月度销量台账」；交付物「分层指标看板」「评估结论总览」。",
     f"四层WAPE合计口径闭合；整体WAPE={fmt_pct(wape_overall)}；绝对误差量合计{float(total_abs):.0f}件；分层误差占比合计=100%。",
     "WAPE可用等效Excel写法（SUMPRODUCT/数组）但结果与口径不得偏离；分层均值仅统计评级样本SKU。",
     "WAPE误用可评估月口径导致新品层误差被低估、分母误用SKU数、分层占比合计不等于1。"],
    ["新品冷启动误差豁免规则执行",
     f"正确执行冷启动豁免：新品上市当月+次月不计入MAPE/Bias/评级/系统性偏差，但计入分层WAPE；SKU-C01/C02各2个可评估月评级正常但偏差样本不足，SKU-C03/C04各1个月等级样本不足，SKU-C05/C06全豁免不适用，SKU-C07/C08各3个月正常评级。",
     "冷启动期预测天然不稳定，豁免避免新品被早期误差误判；但豁免不等于免除WAPE责任，聚合误差必须全量反映。",
     "附件04「可评估月与豁免规则」「判例类型说明」、附件01「SKU主数据」、附件05「商品状态备注」；交付物「SKU月度误差明细」F列、「边界与判例库」。",
     f"冷启动豁免月{COLD_MONTHS_TOTAL}个；新品层SKU数{tier_sku_counts['新品']}；SKU-C05/C06可评估月数=0、MAPE=N/A。",
     "豁免期按上市当月+次月两个自然月计；上市日期取自然月粒度，与具体日无关。",
     "把冷启动月计入MAPE、全豁免SKU误判为差、豁免月误差从WAPE剔除、新品评级样本口径与存量混用。"],
    ["误差归因与改进建议质量",
     f"完成误差归因：按分层拆解WAPE与绝对误差占比，按系统性偏差方向统计SKU分布，分解可评估月{pct6_ratio(eval_abs, total_abs)}/冷启动月{pct6_ratio(cold_abs, total_abs)}/零销量月{pct6_ratio(zero_abs, total_abs)}三类误差来源；给出至少3条与本期数据直接对应的改进建议（偏差修正因子、零销量熔断、新品观察期、大促系数、月度例行机制）。",
     "误差评估的价值在于归因到可执行的改进动作；归因必须落到具体SKU、月份与误差量级，不得泛泛而谈。",
     "附件05「异常事件登记」「商品状态备注」、附件04「判例类型说明」；交付物「误差归因与改进」「评估报告与后续动作」。",
     f"绝对误差量合计{float(total_abs):.0f}件；持续高估{bias_counts['持续高估']}个SKU、持续低估{bias_counts['持续低估']}个SKU；零销量月{ZERO_MONTHS_TOTAL}个、冷启动月{COLD_MONTHS_TOTAL}个。",
     "归因可侧重流程、模型或商品运营，但须引用本期具体数字；SKU-A12方向占比与净Bias背离应单独解释。",
     "只罗列误差不做归因、建议不引用具体SKU/月份/数字、把相关性当因果、建议绕过评级规则。"],
    ["公式、缓存与计数勾稽闭合",
     f"交付物使用真实Excel公式：逐月冷启动标记、预测-实际差、方向、可评估标记、APE、绝对误差量；SKU级COUNTIFS/AVERAGEIFS/SUMIFS汇总、误差等级与系统性偏差IF判定、分层WAPE与均值、总览闭合校验；OOXML缓存回读零误差；{TOTAL_ROWS}行=可评估{EVAL_MONTHS_TOTAL}+冷启动{COLD_MONTHS_TOTAL}+零销量{ZERO_MONTHS_TOTAL}；等级六档与偏差五类均闭合；误差分解勾稽差=0、COUNTIFS复核差=0。",
     "公式与缓存保证评估底稿可读、可算、可审计；闭合校验是误差评估可信度的底线。",
     "附件04「指标口径」、附件02「月度销量台账」；交付物全部7张工作表。",
     f"公式单元格数以交付物实际为准且全部有缓存；闭合校验全部为\"闭合\"；勾稽差与复核差均为0；比例6位小数。",
     "公式可采用等效Excel写法，但结果、口径与缓存值不得偏离；闭合校验必须真实计算而非写死。",
     "硬编码结果冒充公式、缺缓存值、闭合校验写死\"闭合\"、分项合计不等于总额、用元/件混用口径。"],
    ["SKU级误差汇总与分层看板完整性",
     f"「SKU误差汇总」逐SKU列示{TOTAL_SKUS}个SKU的可评估月数、冷启动月数、零销量月数、MAPE、Bias、误差等级、系统性偏差与判定依据；「分层指标看板」按畅销{tier_sku_counts['畅销']}/长尾{tier_sku_counts['长尾']}/新品{tier_sku_counts['新品']}/整体4层汇总MAPE均值、Bias均值、WAPE与绝对误差量；「评估结论总览」列示六档评级{grade_counts['优秀']}/{grade_counts['良好']}/{grade_counts['待改进']}/{grade_counts['差']}/{grade_counts['样本不足']}/{grade_counts['不适用']}与五类偏差{bias_counts['持续高估']}/{bias_counts['持续低估']}/{bias_counts['无系统性偏差']}/{bias_counts['样本不足']}/{bias_counts['不适用']}，各层合计闭合。",
     "SKU级汇总是明细到结论的关键跳板，分层看板与结论总览直接支撑复盘决策；漏项或口径混用会让管理层误读本期预测质量。",
     "附件04「指标口径」「误差评级与系统性偏差」；交付物「SKU误差汇总」「分层指标看板」「评估结论总览」。",
     f"SKU汇总行数={TOTAL_SKUS}；评级六档合计{TOTAL_SKUS}；偏差五类合计{TOTAL_SKUS}；看板4层口径闭合，整体WAPE={fmt_pct(wape_overall)}。",
     "汇总口径须与明细一致：可评估月{EVAL_MONTHS_TOTAL}、冷启动月{COLD_MONTHS_TOTAL}、零销量月{ZERO_MONTHS_TOTAL}的SKU级分布与明细逐行一致；N/A与样本不足标记必须保留而非剔除。",
     "只给明细不给SKU级汇总、看板缺层或全量/可评估口径混用、结论总览计数与评级规则不符、汇总数与明细复算不一致。"],
    ["月度误差评估机制与预测治理改进（加分项）",
     "在完成基础评估外，提出可执行的机制改进：月度误差评估例行化并自动预警；对连续2个月同向偏差SKU自动进入偏差修正池；零销量SKU预测熔断规则；新品观察期延长与同品类类比冷启动；双11等大促月单独预测版本或大促系数。",
     "高质量误差评估不仅处理本期，还应把边界规则沉淀为预测系统配置，降低下一周期误差复发风险。",
     "交付物「误差归因与改进」「评估报告与后续动作」「边界与判例库」。",
     "至少提出3项可执行改进，且与本期SKU-A10/A03/A04高估、SKU-B17零销量、SKU-C01-C08冷启动、大促月低估等具体发现对应。",
     "改进建议可侧重流程、模型或系统治理，但不得改变本期已适用的评级规则、豁免规则与2/3阈值。",
     "泛泛写加强沟通、未引用具体规则或数字、建议取消冷启动豁免或放宽2/3阈值、把人工调整混入基线预测。"],
]

spec = {
    "tid": TID,
    "s2": "需求预测工作流",
    "s3": "评估需求预测误差",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上母婴零售需求预测、S&OP与预测精度管理经验，主导过月度/季度预测误差评估、SKU分层误差归因、MAPE/Bias/WAPE指标体系建设与预测偏差修正机制落地；熟悉零销量月处理、冷启动豁免、恰压线分级与系统性偏差判定，能够把预测误差转化为可审计的Excel评估底稿。",
    "prompt": prompt,
    "attach_list": "附件01_评估批次与SKU主数据.xlsx；附件02_月度预测与实际销量台账.xlsx；附件03_预测模型与版本说明.xlsx；附件04_误差指标与分层判例规则矩阵.xlsx；附件05_异常事件与业务备注登记.xlsx",
    "long_attach1": "5份附件分别承载37个SKU主数据与分层台账、202行月度预测与实际销量原始事实、预测模型版本与口径说明、误差指标/豁免/评级/系统性偏差规则矩阵、异常事件与商品状态备注。误差评估必须跨附件关联SKU分层、逐月原始数据、模型基线口径、判例规则与业务事件背景，缺少任一附件都无法唯一复算可评估月、MAPE/Bias/WAPE、恰压线判例与归因结论，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel月度SKU预测误差评估报告，内含202行SKU-月误差明细、37个SKU的MAPE/Bias/评级/系统性偏差、分层WAPE看板、边界判例库、误差归因与改进建议，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐月证据链、COUNTIFS/AVERAGEIFS复核与闭合校验，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "需求预测误差评估专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 评估需求预测误差 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 评估需求预测误差 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 需求预测工作流 |
| 三级Skill | 评估需求预测误差 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY}（{LEGAL_ENTITY}）需求计划条线：对 {PERIOD} 月度 SKU 级预测误差做执行误差评估。{TOTAL_SKUS} 个 SKU 分畅销/长尾/新品三层，逐月核对预测与实际销量，计算 MAPE/Bias 并分层汇总 WAPE，识别持续高估/低估等系统性偏差，输出误差归因与改进建议。任务链路为批次索引→原始销量台账→模型基线确认→可评估月判定→SKU级MAPE/Bias/评级/系统性偏差→分层WAPE→边界判例→误差归因→闭合校验。

meta 说明：本题为 wave_63 T6 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 评估规模：{TOTAL_SKUS} 个 SKU、{TOTAL_ROWS} 个 SKU-月；可评估月 {EVAL_MONTHS_TOTAL}、冷启动豁免月 {COLD_MONTHS_TOTAL}、零销量月 {ZERO_MONTHS_TOTAL}，三者闭合。
- 误差等级：优秀 {grade_counts['优秀']}、良好 {grade_counts['良好']}、待改进 {grade_counts['待改进']}、差 {grade_counts['差']}、样本不足 {grade_counts['样本不足']}、不适用 {grade_counts['不适用']}；合计 {TOTAL_SKUS} 闭合。
- 系统性偏差：持续高估 {bias_counts['持续高估']}、持续低估 {bias_counts['持续低估']}、无系统性偏差 {bias_counts['无系统性偏差']}、样本不足 {bias_counts['样本不足']}、不适用 {bias_counts['不适用']}；合计 {TOTAL_SKUS} 闭合。
- 分层 WAPE：畅销 {fmt_pct(tiers['畅销']['wape'])}、长尾 {fmt_pct(tiers['长尾']['wape'])}、新品 {fmt_pct(tiers['新品']['wape'])}、整体 {fmt_pct(wape_overall)}。
- 误差分解：可评估月 {float(eval_abs):.0f} 件、冷启动月 {float(cold_abs):.0f} 件、零销量月 {float(zero_abs):.0f} 件；勾稽差 0。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_评估批次与SKU主数据.xlsx、附件02_月度预测与实际销量台账.xlsx、附件03_预测模型与版本说明.xlsx、附件04_误差指标与分层判例规则矩阵.xlsx、附件05_异常事件与业务备注登记.xlsx
- `deliverables/`（1）：{deliverable_name}（7表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 评估需求预测误差 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 评估需求预测误差

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 需求预测工作流 |
| 三级Skill | 评估需求预测误差 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} {PERIOD}月度SKU预测误差评估：{TOTAL_SKUS}个SKU分畅销/长尾/新品三层，逐月计算MAPE/Bias、分层汇总WAPE，识别持续高估/低估系统性偏差，输出误差归因与改进建议 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**月度执行误差评估**：滚动6个月窗口（2025-07至2025-12）、月度粒度，评估模型基线预测的执行误差；全程{MODEL_VERSION}单一基线、无版本切换。
- 与 T7（季度模型版本复盘）区隔：T7比较不同模型版本的预测表现并做版本决策；本题不做版本对比，只评估当前基线的月度执行误差并输出归因与改进建议。
- 核心证据是SKU主数据分层、逐月预测/实际销量台账、模型口径说明、误差指标与豁免规则矩阵、异常事件登记。
- 可评估月=实际销量>0且非冷启动豁免月；零销量月APE不定义从MAPE剔除但计入WAPE；冷启动月（上市当月+次月）不计SKU指标但计入WAPE。
- MAPE恰压线10%/20%/30%按含边界归级；系统性偏差同向占比≥2/3（含2/3恰压线）且可评估月≥3。

## 关键数字（tmp/stats.json 实算）

- 规模：{TOTAL_SKUS}个SKU、{TOTAL_ROWS}个SKU-月；分层畅销{tier_sku_counts['畅销']}/长尾{tier_sku_counts['长尾']}/新品{tier_sku_counts['新品']}。
- 月度口径：可评估月{EVAL_MONTHS_TOTAL}、冷启动月{COLD_MONTHS_TOTAL}、零销量月{ZERO_MONTHS_TOTAL}；三者闭合。
- 误差等级：优秀{grade_counts['优秀']}、良好{grade_counts['良好']}、待改进{grade_counts['待改进']}、差{grade_counts['差']}、样本不足{grade_counts['样本不足']}、不适用{grade_counts['不适用']}。
- 系统性偏差：持续高估{bias_counts['持续高估']}、持续低估{bias_counts['持续低估']}、无系统性偏差{bias_counts['无系统性偏差']}、样本不足{bias_counts['样本不足']}、不适用{bias_counts['不适用']}。
- 分层WAPE：畅销{fmt_pct(tiers['畅销']['wape'])}、长尾{fmt_pct(tiers['长尾']['wape'])}、新品{fmt_pct(tiers['新品']['wape'])}、整体{fmt_pct(wape_overall)}。
- 误差分解：可评估月{float(eval_abs):.0f}件、冷启动月{float(cold_abs):.0f}件、零销量月{float(zero_abs):.0f}件；勾稽差0。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_评估批次与SKU主数据.xlsx, 附件02_月度预测与实际销量台账.xlsx, 附件03_预测模型与版本说明.xlsx, 附件04_误差指标与分层判例规则矩阵.xlsx, 附件05_异常事件与业务备注登记.xlsx |
| `deliverables/`（GT） | {deliverable_name}（7表：评估结论总览/SKU月度误差明细/SKU误差汇总/分层指标看板/边界与判例库/误差归因与改进/评估报告与后续动作，含真实Excel公式与OOXML缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)

# ============================================================
# 十、禁用词扫描与 stats.json
# ============================================================
BANNED = ["朵" + "芽", "do" + "oya", "乐" + "购" + "优" + "品"]


def scan_forbidden():
    hits = []
    paths = []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != "__pycache__"]
        for fn in files:
            paths.append(os.path.join(base, fn))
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
            if word in lower:
                hits.append((os.path.relpath(p, PKG), word))
    return hits


brand_hits = scan_forbidden()
assert not brand_hits, brand_hits[:5]

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    period=PERIOD,
    eval_window=dict(start=EVAL_START.isoformat(), end=EVAL_END.isoformat(), months=6),
    model_version=MODEL_VERSION,
    scenario="月度SKU级预测误差执行评估：MAPE/Bias分SKU分层（畅销/长尾/新品）、WAPE分层汇总、系统性偏差识别、误差归因与改进建议",
    differentiation="月度执行误差评估（滚动6个月窗口、月度粒度、单一基线FCST-v3.2无版本切换）；与T7季度模型版本复盘区隔：不做版本间对比",
    rules=dict(
        evaluable_month="实际销量>0且非冷启动豁免月",
        cold_start_months="上市当月+次月（前2个自然月）",
        zero_actual_rule="APE不定义，从MAPE剔除；仍计入WAPE绝对误差",
        mape_bands=dict(优秀="<=0.10", 良好="(0.10,0.20]", 待改进="(0.20,0.30]", 差=">0.30",
                        样本不足="可评估月数=1", 不适用="可评估月数=0"),
        bias_rule="可评估月≥3且同向占比≥2/3判持续高估/低估；<3样本不足；=0不适用",
        wape_scope="分层/整体全量SKU-月（含零销量月与冷启动月）",
        tier_mean_scope="可评估月≥2的SKU算术平均",
        ratio_precision=6,
    ),
    batch_scope=dict(
        total_skus=TOTAL_SKUS,
        total_sku_month_rows=TOTAL_ROWS,
        evaluable_months=EVAL_MONTHS_TOTAL,
        cold_start_months=COLD_MONTHS_TOTAL,
        zero_actual_months=ZERO_MONTHS_TOTAL,
        tiers=tier_sku_counts,
        closure_rows=TOTAL_ROWS == EVAL_MONTHS_TOTAL + COLD_MONTHS_TOTAL + ZERO_MONTHS_TOTAL,
    ),
    grade_distribution=dict(
        counts=dict(grade_counts),
        closure=sum(grade_counts.values()) == TOTAL_SKUS,
        rated_sku_count=len(rated_all),
        mape_mean=float(mape_mean_all),
        bias_mean=float(bias_mean_all),
        by_tier={t: tiers[t]["grade_counts"] for t in TIERS},
    ),
    bias_distribution=dict(
        counts=dict(bias_counts),
        closure=sum(bias_counts.values()) == TOTAL_SKUS,
        by_tier={t: tiers[t]["bias_counts"] for t in TIERS},
    ),
    tier_metrics={
        t: dict(
            sku_count=tiers[t]["sku_count"], rated_sku_count=tiers[t]["rated_sku_count"],
            wape=float(tiers[t]["wape"]), mape_mean=float(tiers[t]["mape_mean"]) if tiers[t]["mape_mean"] is not None else None,
            bias_mean=float(tiers[t]["bias_mean"]) if tiers[t]["bias_mean"] is not None else None,
            sum_abs_err=tiers[t]["sum_abs_err"], sum_actual=tiers[t]["sum_actual"],
            abs_err_share=pct6_ratio(tiers[t]["sum_abs_err"], total_abs),
        ) for t in TIERS + ["整体"]
    },
    error_decomposition=dict(
        evaluable_abs_err=float(eval_abs), cold_abs_err=float(cold_abs), zero_abs_err=float(zero_abs),
        total_abs_err=float(total_abs),
        shares=dict(
            evaluable=pct6_ratio(eval_abs, total_abs),
            cold=pct6_ratio(cold_abs, total_abs),
            zero=pct6_ratio(zero_abs, total_abs),
        ),
        closure_difference=0.0,
    ),
    boundary_cases=dict(
        mape_exact_10="SKU-A01 MAPE=0.100000 优秀",
        mape_exact_20="SKU-A02 MAPE=0.200000 良好",
        mape_exact_30="SKU-A03 MAPE=0.300000 待改进",
        mape_over_30="SKU-A10 MAPE=0.350000 差",
        bias_exact_2_3="SKU-A05 高估4/6=2/3 持续高估",
        bias_below_2_3="SKU-B08 占比3/5=0.6 无系统性偏差",
        zero_month_exclusion="SKU-B06/B07/B08/B16 零销量月剔除",
        all_zero_sku="SKU-B17 全期零销量 MAPE=N/A 不适用",
        cold_partial="SKU-C01/C02/C07/C08 部分豁免",
        cold_single_month="SKU-C03/C04 单月可评估 评级样本不足",
        cold_full="SKU-C05/C06 全豁免 不适用",
        grade_bias_threshold_split="SKU-B16 可评估月=2 评级良好但偏差样本不足",
    ),
    formula_verification=dict(
        formula_cells=len(expected_cache),
        cached_formula_nodes=cached_formula_nodes,
        cache_errors=len(formula_errors),
        semantic_errors=len(semantic_errors),
        zero_error=len(formula_errors) == 0,
        semantic_zero_error=len(semantic_errors) == 0,
    ),
    files=dict(
        attachments=[os.path.basename(p) for p in attachment_paths],
        deliverable=deliverable_name,
        attachment_count=len(attachment_paths),
        deliverable_count=1,
    ),
    skus=[dict(
        sku=s["sku"], tier=s["tier"], evaluable_months=s["evaluable_months"],
        over_months=s["over_months"], under_months=s["under_months"], exact_months=s["exact_months"],
        zero_months=s["zero_months"], cold_months=s["cold_months"],
        mape=float(s["mape"]) if s["mape"] is not None else None,
        bias=float(s["bias"]) if s["bias"] is not None else None,
        grade=s["grade"], bias_cat=s["bias_cat"],
    ) for s in sku_map.values()],
    assertions=dict(
        total_skus_is_37=TOTAL_SKUS == 37,
        total_rows_is_202=TOTAL_ROWS == 202,
        monthly_closure=TOTAL_ROWS == EVAL_MONTHS_TOTAL + COLD_MONTHS_TOTAL + ZERO_MONTHS_TOTAL,
        tier_counts_match={"畅销": 12, "长尾": 17, "新品": 8} == tier_sku_counts,
        grade_closure=sum(grade_counts.values()) == TOTAL_SKUS,
        bias_closure=sum(bias_counts.values()) == TOTAL_SKUS,
        grade_counts_match_plan=dict(grade_counts) == {"优秀": 10, "良好": 15, "待改进": 6, "差": 1, "样本不足": 2, "不适用": 3},
        bias_counts_match_plan=dict(bias_counts) == {"持续高估": 12, "持续低估": 8, "无系统性偏差": 9, "样本不足": 5, "不适用": 3},
        boundary_a01_exact=mape if False else sku_map["SKU-A01"]["mape"] == D("0.100000"),
        boundary_a02_exact=sku_map["SKU-A02"]["mape"] == D("0.200000"),
        boundary_a03_exact=sku_map["SKU-A03"]["mape"] == D("0.300000"),
        boundary_a10_over=sku_map["SKU-A10"]["mape"] == D("0.350000"),
        bias_boundary_a05=sku_map["SKU-A05"]["bias_cat"] == "持续高估",
        bias_below_b08=sku_map["SKU-B08"]["bias_cat"] == "无系统性偏差",
        all_zero_b17=sku_map["SKU-B17"]["evaluable_months"] == 0,
        cold_full_c05=sku_map["SKU-C05"]["evaluable_months"] == 0,
        single_month_c03=sku_map["SKU-C03"]["evaluable_months"] == 1 and sku_map["SKU-C03"]["grade"] == "样本不足",
        split_threshold_b16=sku_map["SKU-B16"]["evaluable_months"] == 2 and sku_map["SKU-B16"]["grade"] == "良好" and sku_map["SKU-B16"]["bias_cat"] == "样本不足",
        error_decomp_closure=eval_abs + cold_abs + zero_abs == total_abs,
        tier_abs_closure=q2(sum(tiers[t]["sum_abs_err"] for t in TIERS)) == q2(tiers["整体"]["sum_abs_err"]),
        tier_act_closure=q2(sum(tiers[t]["sum_actual"] for t in TIERS)) == q2(tiers["整体"]["sum_actual"]),
        attachment_count_is_5=len(attachment_paths) == 5,
        deliverable_count_is_1=True,
        formula_zero_error=len(formula_errors) == 0,
        formula_cache_count_matches=cached_formula_nodes == len(expected_cache),
        formula_semantics_zero_error=len(semantic_errors) == 0,
        banned_token_scan_clean=not brand_hits,
    ),
)
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("stats.json written")
print("core:", json.dumps({
    "skus": TOTAL_SKUS, "rows": TOTAL_ROWS,
    "eval/cold/zero": [EVAL_MONTHS_TOTAL, COLD_MONTHS_TOTAL, ZERO_MONTHS_TOTAL],
    "grades": dict(grade_counts), "bias": dict(bias_counts),
    "wape": {t: float(tiers[t]["wape"]) for t in TIERS + ["整体"]},
    "abs_err": float(total_abs),
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
