#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037529601298239 整合营销传播工作流 > 评估传播增量效果（P2，meta_hit=false）
场景：棉朵BloomBaby 2026-618 整合传播 campaign 后增量效果评估；覆盖统一归因窗口、
      matched-market 对照基线/反事实增量 GMV、分渠道 ROI 分层、新客增量与 CAC、
      品牌指标 DID、下一轮预算建议，以及归因跨界订单、基线污染、ROI 压线渠道判例。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份真实公式与 OOXML 缓存 xlsx + tmp/stats.json。
"""
import json
import os
import statistics
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP, getcontext

import openpyxl
import scipy.stats as scipy_stats
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

getcontext().prec = 28

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037529601298239"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
CAMPAIGN = "2026-618整合传播campaign"
CAMPAIGN_CODE = "IMC-618-2026"
PRE_START = date(2026, 5, 4)
PRE_END = date(2026, 5, 31)
EXPOSURE_START = date(2026, 6, 1)
EXPOSURE_END = date(2026, 6, 21)
POST_START = date(2026, 6, 1)
POST_END = date(2026, 6, 28)
ATTRIBUTION_CLICK_DAYS = 7
PARALLEL_THRESHOLD = Decimal("0.040000")
SCALE_ROI_THRESHOLD = Decimal("1.200000")
BREAKEVEN_ROI = Decimal("1.000000")
TARGET_CAC_YUAN = Decimal("620.00")
NEXT_BUDGET_CAP = Decimal("1350000.00")
MAX_CHANNEL_SHARE = Decimal("0.350000")
TOTAL_PAIRS = 12
TOTAL_WEEKS = 8

# 生成输入数据时的目标调参锚点。所有输出指标仍由面板、归因、花费输入逐行实算。
TARGET_INCREMENT_GMV = Decimal("1600000.00")
TARGET_INCREMENT_NEW_CUSTOMERS = Decimal("2200")

# ============================================================
# 一、样式、Decimal、公式缓存与通用写表工具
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
NUM6_FMT = "0.000000"
NUM8_FMT = "0.00000000"
PCT6_FMT = "0.000000%"
CNY_FMT = "#,##0.00"


def D(x):
    return x if isinstance(x, Decimal) else Decimal(str(x))


def q2(x):
    return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q4(x):
    return D(x).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def q6(x):
    return D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def q8(x):
    return D(x).quantize(Decimal("0.00000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def ratio6(a, b):
    return q6(D(a) / D(b)) if D(b) != 0 else Decimal("0.000001") * 0


def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"


def money(x):
    return f"{q2(x):.2f}"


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
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return cell


def write_table(ws, start_row, headers, rows, fmts=None, widths=None, title=None, notes=None, bold_last=False):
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
# 二、实验设计、渠道规则与确定性输入数据生成
# ============================================================
PAIR_DEFS = [
    ("P01", "杭州", "南京"), ("P02", "成都", "重庆"), ("P03", "苏州", "无锡"),
    ("P04", "武汉", "长沙"), ("P05", "西安", "郑州"), ("P06", "福州", "厦门"),
    ("P07", "广州", "深圳"), ("P08", "青岛", "济南"), ("P09", "合肥", "南昌"),
    ("P10", "宁波", "温州"), ("P11", "昆明", "贵阳"), ("P12", "沈阳", "大连"),
]
POLLUTED_PAIR = "P07"
VALID_PAIR_IDS = [p for p, _, _ in PAIR_DEFS if p != POLLUTED_PAIR]
WEEK_STARTS = [date(2026, 5, 4) + timedelta(days=7 * i) for i in range(TOTAL_WEEKS)]
WEEK_META = []
for i, st in enumerate(WEEK_STARTS, 1):
    WEEK_META.append(dict(week=i, start=st, end=st + timedelta(days=6),
                          period="基线期" if i <= 4 else "观察期",
                          exposure="未曝光" if i <= 4 else ("campaign曝光" if i <= 7 else "归因尾窗")))

CHANNELS = [
    dict(channel="品牌搜索", coeff=Decimal("0.14"), target_spend=Decimal("140000.00"), target_attr=Decimal("860000.00"), tier="高置信", aov=Decimal("455")),
    dict(channel="效果信息流", coeff=Decimal("0.28"), target_spend=Decimal("410000.00"), target_attr=Decimal("1050000.00"), tier="高置信", aov=Decimal("430")),
    dict(channel="内容达人", coeff=Decimal("0.24"), target_spend=Decimal("320000.00"), target_attr=Decimal("760000.00"), tier="中置信", aov=Decimal("410")),
    dict(channel="直播", coeff=Decimal("0.14"), target_spend=Decimal("190000.00"), target_attr=Decimal("520000.00"), tier="中置信", aov=Decimal("390")),
    dict(channel="私域CRM", coeff=Decimal("0.09"), target_spend=Decimal("78000.00"), target_attr=Decimal("220000.00"), tier="中置信", aov=Decimal("470")),
    dict(channel="线下快闪", coeff=Decimal("0.11"), target_spend=Decimal("176000.00"), target_attr=Decimal("300000.00"), tier="低置信", aov=Decimal("445")),
]
CHANNEL_NAMES = [c["channel"] for c in CHANNELS]
assert sum(c["coeff"] for c in CHANNELS) == Decimal("1.00")
assert sum(c["target_spend"] for c in CHANNELS) == Decimal("1314000.00")
assert sum(c["target_attr"] for c in CHANNELS) == Decimal("3710000.00")


def noise_factor(pair_idx, role_idx, week, metric):
    """±0.3% 的确定性微噪声，避免输入呈现人工平线。"""
    raw = (pair_idx * 17 + role_idx * 7 + week * 11 + metric * 3) % 13 - 6
    return Decimal(1) + Decimal(raw) / Decimal(2000)


GMV_SEASON = [Decimal("1.000"), Decimal("0.965"), Decimal("1.025"), Decimal("0.990"),
              Decimal("1.070"), Decimal("1.150"), Decimal("1.110"), Decimal("1.040")]
NC_SEASON = [Decimal("1.000"), Decimal("0.970"), Decimal("1.020"), Decimal("1.000"),
             Decimal("1.050"), Decimal("1.130"), Decimal("1.090"), Decimal("1.030")]
SEARCH_SEASON = [Decimal("1.000"), Decimal("0.980"), Decimal("1.030"), Decimal("1.010"),
                 Decimal("1.090"), Decimal("1.180"), Decimal("1.130"), Decimal("1.060")]
GMV_LIFT_WEEK = {5: Decimal("0.100"), 6: Decimal("0.170"), 7: Decimal("0.130"), 8: Decimal("0.040")}
NC_LIFT_WEEK = {5: Decimal("0.130"), 6: Decimal("0.210"), 7: Decimal("0.170"), 8: Decimal("0.050")}
SEARCH_LIFT_WEEK = {5: Decimal("0.180"), 6: Decimal("0.280"), 7: Decimal("0.220"), 8: Decimal("0.080")}

panel_rows = []
for pair_idx, (pair, treat, control) in enumerate(PAIR_DEFS, 1):
    base_treat_gmv = Decimal(232000 + pair_idx * 8200 + (pair_idx % 3) * 3500)
    control_ratio = Decimal("0.960") + Decimal((pair_idx * 5) % 7) * Decimal("0.006")
    base_control_gmv = q2(base_treat_gmv * control_ratio)
    base_treat_nc = Decimal(278 + pair_idx * 7 + (pair_idx % 4) * 8)
    base_control_nc = q2(base_treat_nc * (Decimal("0.950") + Decimal((pair_idx * 3) % 6) * Decimal("0.008")))
    base_treat_search = Decimal(780 + pair_idx * 24)
    base_control_search = q2(base_treat_search * (Decimal("0.940") + Decimal((pair_idx * 4) % 6) * Decimal("0.009")))
    response = Decimal("0.82") + Decimal((pair_idx * 5) % 7) * Decimal("0.055")
    if pair_idx == 4:
        response = Decimal("0.520")
    if pair_idx == 9:
        response = Decimal("0.680")
    if pair_idx == 7:
        response = Decimal("0.300")
    nc_response = Decimal("0.86") + Decimal((pair_idx * 3) % 7) * Decimal("0.045")
    search_response = Decimal("0.84") + Decimal((pair_idx * 2) % 7) * Decimal("0.050")

    for week in range(1, TOTAL_WEEKS + 1):
        widx = week - 1
        wm = WEEK_META[widx]
        for role_idx, (role, city) in enumerate([("干预", treat), ("对照", control)]):
            if role == "干预":
                base_gmv = base_treat_gmv
                base_nc = base_treat_nc
                base_search = base_treat_search
            else:
                base_gmv = base_control_gmv
                base_nc = base_control_nc
                base_search = base_control_search
            gmv_noise = noise_factor(pair_idx, role_idx, week, 1)
            nc_noise = noise_factor(pair_idx, role_idx, week, 2)
            search_noise = noise_factor(pair_idx, role_idx, week, 3)
            gmv = q2(base_gmv * GMV_SEASON[widx] * gmv_noise)
            nc = int((base_nc * NC_SEASON[widx] * nc_noise).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
            search_idx = int((base_search * SEARCH_SEASON[widx] * search_noise).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
            if week >= 5:
                if role == "干预":
                    gmv = q2(gmv * (Decimal(1) + response * GMV_LIFT_WEEK[week]))
                    nc = int((D(nc) * (Decimal(1) + nc_response * NC_LIFT_WEEK[week])).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
                    search_idx = int((D(search_idx) * (Decimal(1) + search_response * SEARCH_LIFT_WEEK[week])).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
                elif pair == POLLUTED_PAIR:
                    pollution_factor = {5: Decimal("1.070"), 6: Decimal("1.120"), 7: Decimal("1.100"), 8: Decimal("1.020")}[week]
                    gmv = q2(gmv * pollution_factor)
                    nc = int((D(nc) * pollution_factor).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
                    search_idx = int((D(search_idx) * pollution_factor).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
            aov = Decimal(388 + (pair_idx * 13) % 67 + (week % 4) * 6 + (18 if role == "对照" else 0))
            orders = max(1, int((gmv / aov).quantize(Decimal("1"), rounding=ROUND_HALF_UP)))
            panel_rows.append(dict(pair=pair, city=city, role=role, week=week,
                                   week_start=wm["start"], week_end=wm["end"], period=wm["period"],
                                   exposure=wm["exposure"], gmv=gmv, orders=orders,
                                   new_customers=nc, brand_search_index=search_idx))

panel_key = {(r["pair"], r["role"], r["week"]): r for r in panel_rows}


def metric_sum(rows, pair, role, weeks, metric):
    return sum(r[metric] for r in rows if r["pair"] == pair and r["role"] == role and r["week"] in weeks)


def compute_pair_metrics(rows):
    out = []
    for pair_idx, (pair, treat, control) in enumerate(PAIR_DEFS, 1):
        tpre = metric_sum(rows, pair, "干预", range(1, 5), "gmv")
        tpost = metric_sum(rows, pair, "干预", range(5, 9), "gmv")
        cpre = metric_sum(rows, pair, "对照", range(1, 5), "gmv")
        cpost = metric_sum(rows, pair, "对照", range(5, 9), "gmv")
        cgrowth = D(cpost) / D(cpre)
        expected = q2(D(tpre) * cgrowth)
        inc = q2(D(tpost) - expected)
        lift = D(inc) / D(expected)
        deviations = []
        for w in (2, 3, 4):
            tw = panel_key[(pair, "干预", w)]["gmv"] if (pair, "干预", w) in panel_key else metric_sum(rows, pair, "干预", [w], "gmv")
            t1 = panel_key[(pair, "干预", 1)]["gmv"] if (pair, "干预", 1) in panel_key else metric_sum(rows, pair, "干预", [1], "gmv")
            cw = panel_key[(pair, "对照", w)]["gmv"] if (pair, "对照", w) in panel_key else metric_sum(rows, pair, "对照", [w], "gmv")
            c1 = panel_key[(pair, "对照", 1)]["gmv"] if (pair, "对照", 1) in panel_key else metric_sum(rows, pair, "对照", [1], "gmv")
            deviations.append(abs((D(tw) / D(t1)) / (D(cw) / D(c1)) - Decimal(1)))
        max_dev = q8(max(deviations))

        ntpre = metric_sum(rows, pair, "干预", range(1, 5), "new_customers")
        ntpost = metric_sum(rows, pair, "干预", range(5, 9), "new_customers")
        ncpre = metric_sum(rows, pair, "对照", range(1, 5), "new_customers")
        ncpost = metric_sum(rows, pair, "对照", range(5, 9), "new_customers")
        ncgrowth = D(ncpost) / D(ncpre)
        nexpected = q6(D(ntpre) * ncgrowth)
        ninc = q6(D(ntpost) - nexpected)
        nlift = D(ninc) / D(nexpected)

        stpre = metric_sum(rows, pair, "干预", range(1, 5), "brand_search_index")
        stpost = metric_sum(rows, pair, "干预", range(5, 9), "brand_search_index")
        scpre = metric_sum(rows, pair, "对照", range(1, 5), "brand_search_index")
        scpost = metric_sum(rows, pair, "对照", range(5, 9), "brand_search_index")
        scgrowth = D(scpost) / D(scpre)
        sexpected = q2(D(stpre) * scgrowth)
        sinc = q2(D(stpost) - sexpected)
        slift = D(sinc) / D(sexpected)

        pollution_events = 1 if pair == POLLUTED_PAIR else 0
        trend_pass = max_dev <= PARALLEL_THRESHOLD
        valid = pollution_events == 0 and trend_pass
        out.append(dict(pair=pair, treat=treat, control=control, pollution_events=pollution_events,
                        dev_w2=q8(deviations[0]), dev_w3=q8(deviations[1]), dev_w4=q8(deviations[2]),
                        max_parallel_dev=max_dev, trend_pass=trend_pass, valid=valid,
                        treat_pre=tpre, treat_post=tpost, control_pre=cpre, control_post=cpost,
                        control_growth=cgrowth, expected_treat_post=expected,
                        incremental_gmv=inc, lift=q8(lift),
                        nc_treat_pre=ntpre, nc_treat_post=ntpost, nc_control_pre=ncpre, nc_control_post=ncpost,
                        nc_control_growth=ncgrowth, expected_new_customers=nexpected,
                        incremental_new_customers=ninc, new_customer_lift=q8(nlift),
                        search_treat_pre=stpre, search_treat_post=stpost, search_control_pre=scpre, search_control_post=scpost,
                        search_control_growth=scgrowth, expected_search=sexpected,
                        incremental_search=sinc, search_lift=q8(slift)))
    return out


def aggregate_pairs(metrics, valid_only=False):
    subset = [m for m in metrics if (m["valid"] or not valid_only)]
    keys = ["treat_pre", "treat_post", "control_pre", "control_post", "expected_treat_post", "incremental_gmv",
            "nc_treat_pre", "nc_treat_post", "nc_control_pre", "nc_control_post", "expected_new_customers", "incremental_new_customers",
            "search_treat_pre", "search_treat_post", "search_control_pre", "search_control_post", "expected_search", "incremental_search"]
    agg = {k: sum(m[k] for m in subset) for k in keys}
    agg["weighted_lift"] = D(agg["incremental_gmv"]) / D(agg["expected_treat_post"])
    agg["new_customer_weighted_lift"] = D(agg["incremental_new_customers"]) / D(agg["expected_new_customers"])
    agg["search_weighted_lift"] = D(agg["incremental_search"]) / D(agg["expected_search"])
    agg["count"] = len(subset)
    return agg


# 调整一条干预城市观察期 GMV，使有效配对增量 GMV 精确闭合到设计锚点。
pair_metrics = compute_pair_metrics(panel_rows)
agg_valid_tmp = aggregate_pairs(pair_metrics, valid_only=True)
gmv_diff = q2(TARGET_INCREMENT_GMV - agg_valid_tmp["incremental_gmv"])
adjust_row = next(r for r in panel_rows if r["pair"] == "P01" and r["role"] == "干预" and r["week"] == 6)
adjust_row["gmv"] = q2(adjust_row["gmv"] + gmv_diff)
assert adjust_row["gmv"] > 0
adjust_row["orders"] = max(1, int((adjust_row["gmv"] / Decimal(430)).quantize(Decimal("1"), rounding=ROUND_HALF_UP)))

# 新客反事实通常为非整数；按最近整数调整输入，输出仍实算。
pair_metrics = compute_pair_metrics(panel_rows)
agg_valid_tmp = aggregate_pairs(pair_metrics, valid_only=True)
nc_diff = int((TARGET_INCREMENT_NEW_CUSTOMERS - agg_valid_tmp["incremental_new_customers"]).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
adjust_row["new_customers"] += nc_diff
assert adjust_row["new_customers"] > 0

pair_metrics = compute_pair_metrics(panel_rows)
valid_metrics = [m for m in pair_metrics if m["valid"]]
invalid_metrics = [m for m in pair_metrics if not m["valid"]]
agg_valid = aggregate_pairs(pair_metrics, valid_only=True)
agg_all12 = aggregate_pairs(pair_metrics, valid_only=False)
assert len(pair_metrics) == TOTAL_PAIRS
assert len(valid_metrics) == 11 and len(invalid_metrics) == 1
assert q2(agg_valid["incremental_gmv"]) == TARGET_INCREMENT_GMV
assert all(m["max_parallel_dev"] <= PARALLEL_THRESHOLD for m in valid_metrics)

# ============================================================
# 三、渠道花费、归因转化批次、污染事件与品牌调研输入
# ============================================================
def allocate_exact(total, weights):
    """按权重把 Decimal 金额拆成 2 位小数，末项吸收分厘尾差。"""
    total = q2(total)
    sw = sum(weights)
    vals = [q2(total * w / sw) for w in weights]
    vals[-1] = q2(vals[-1] + (total - sum(vals)))
    return vals


spend_rows = []
spend_seq = 1
invalid_spend_by_channel = {
    "品牌搜索": Decimal("8200.00"), "效果信息流": Decimal("24000.00"), "内容达人": Decimal("18500.00"),
    "直播": Decimal("11000.00"), "私域CRM": Decimal("4300.00"), "线下快闪": Decimal("9600.00"),
}
pair_city = {p: t for p, t, c in PAIR_DEFS}
for cfg in CHANNELS:
    ch = cfg["channel"]
    weights = [Decimal(70 + ((i * 11 + len(ch)) % 29)) for i in range(len(VALID_PAIR_IDS))]
    alloc = allocate_exact(cfg["target_spend"], weights)
    for pair, amount in zip(VALID_PAIR_IDS, alloc):
        cpc = Decimal("2.10") + Decimal((len(ch) + len(pair)) % 9) / Decimal(10)
        clicks = int((amount / cpc).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
        impressions = clicks * (31 + (len(ch) + int(pair[1:])) % 19)
        spend_rows.append(dict(spend_id=f"SP{spend_seq:04d}", pair=pair, city=pair_city[pair], channel=ch,
                               spend=amount, impressions=impressions, clicks=clicks,
                               flight_start=EXPOSURE_START, flight_end=EXPOSURE_END))
        spend_seq += 1
    p7_amount = invalid_spend_by_channel[ch]
    cpc = Decimal("2.40")
    clicks = int((p7_amount / cpc).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    spend_rows.append(dict(spend_id=f"SP{spend_seq:04d}", pair=POLLUTED_PAIR, city=pair_city[POLLUTED_PAIR], channel=ch,
                           spend=p7_amount, impressions=clicks * 42, clicks=clicks,
                           flight_start=EXPOSURE_START, flight_end=EXPOSURE_END))
    spend_seq += 1
assert len(spend_rows) == TOTAL_PAIRS * len(CHANNELS)


def attr_compliant(click_date, order_date):
    click_ok = EXPOSURE_START <= click_date <= EXPOSURE_END
    window_ok = order_date >= click_date and order_date <= click_date + timedelta(days=ATTRIBUTION_CLICK_DAYS)
    return click_ok and window_ok


def boundary_type(click_date, order_date):
    lag = (order_date - click_date).days
    if click_date == EXPOSURE_END and order_date == date(2026, 6, 28):
        return "末日点击末日转化纳入"
    if click_date < EXPOSURE_START:
        return "曝光前点击剔除"
    if click_date > EXPOSURE_END:
        return "曝光后点击剔除"
    if lag > ATTRIBUTION_CLICK_DAYS:
        return "超过7日窗口剔除"
    if lag == ATTRIBUTION_CLICK_DAYS:
        return "7日窗口恰压线纳入"
    return "常规窗口内"


attribution_rows = []
seq = 1
for cidx, cfg in enumerate(CHANNELS):
    ch = cfg["channel"]
    nrows = 32
    weights = [Decimal(70 + ((i * 13 + cidx * 7) % 35)) for i in range(nrows)]
    amounts = allocate_exact(cfg["target_attr"], weights)
    for i in range(nrows):
        pair = VALID_PAIR_IDS[(i + cidx) % len(VALID_PAIR_IDS)]
        click = EXPOSURE_START + timedelta(days=(i * 2 + cidx * 3) % 21)
        lag = (i + cidx) % 8
        if cidx == 0 and i == 0:
            pair = "P01"
            click = EXPOSURE_END
            lag = 7  # 2026-06-21 点击，2026-06-28 下单：末日边界纳入
        if cidx == 1 and i == 0:
            pair = "P03"
            click = date(2026, 6, 18)
            lag = 7  # 7日窗口恰压线纳入
        order = click + timedelta(days=lag)
        amount = amounts[i]
        aov = cfg["aov"] + Decimal((i * 7 + cidx * 5) % 52)
        orders = max(1, int((amount / aov).quantize(Decimal("1"), rounding=ROUND_HALF_UP)))
        nc_share = Decimal("0.38") + Decimal((i + cidx) % 7) * Decimal("0.02")
        new_orders = max(1, int((D(orders) * nc_share).quantize(Decimal("1"), rounding=ROUND_HALF_UP)))
        attribution_rows.append(dict(batch_id=f"ATB-{seq:04d}", channel=ch, pair=pair, city=pair_city[pair],
                                     click_date=click, order_date=order, touch_type="点击",
                                     orders=orders, new_customer_orders=new_orders, gmv=amount))
        seq += 1

invalid_seed = [
    ("品牌搜索", "P01", date(2026, 6, 21), date(2026, 6, 29), Decimal("18400.00"), 41, 18),
    ("效果信息流", "P02", date(2026, 5, 31), date(2026, 6, 2), Decimal("16200.00"), 38, 16),
    ("内容达人", "P05", date(2026, 6, 22), date(2026, 6, 25), Decimal("14300.00"), 35, 15),
    ("直播", "P08", date(2026, 6, 15), date(2026, 6, 23), Decimal("9600.00"), 24, 10),
    ("线下快闪", "P10", date(2026, 6, 14), date(2026, 6, 22), Decimal("7200.00"), 16, 7),
]
for ch, pair, click, order, amount, orders, new_orders in invalid_seed:
    attribution_rows.append(dict(batch_id=f"ATB-{seq:04d}", channel=ch, pair=pair, city=pair_city[pair],
                                 click_date=click, order_date=order, touch_type="点击",
                                 orders=orders, new_customer_orders=new_orders, gmv=amount))
    seq += 1
for r in attribution_rows:
    r["lag_days"] = (r["order_date"] - r["click_date"]).days
    r["click_in_flight"] = "是" if EXPOSURE_START <= r["click_date"] <= EXPOSURE_END else "否"
    r["within_window"] = "是" if r["order_date"] >= r["click_date"] and r["order_date"] <= r["click_date"] + timedelta(days=ATTRIBUTION_CLICK_DAYS) else "否"
    r["compliant"] = "是" if attr_compliant(r["click_date"], r["order_date"]) else "否"
    r["boundary_type"] = boundary_type(r["click_date"], r["order_date"])
assert len(attribution_rows) == 197

attr_totals = dict(
    raw_count=len(attribution_rows),
    compliant_count=sum(1 for r in attribution_rows if r["compliant"] == "是"),
    excluded_count=sum(1 for r in attribution_rows if r["compliant"] == "否"),
    raw_gmv=sum(r["gmv"] for r in attribution_rows),
    compliant_gmv=sum(r["gmv"] for r in attribution_rows if r["compliant"] == "是"),
    excluded_gmv=sum(r["gmv"] for r in attribution_rows if r["compliant"] == "否"),
    raw_orders=sum(r["orders"] for r in attribution_rows),
    compliant_orders=sum(r["orders"] for r in attribution_rows if r["compliant"] == "是"),
    excluded_orders=sum(r["orders"] for r in attribution_rows if r["compliant"] == "否"),
    raw_new_orders=sum(r["new_customer_orders"] for r in attribution_rows),
    compliant_new_orders=sum(r["new_customer_orders"] for r in attribution_rows if r["compliant"] == "是"),
    excluded_new_orders=sum(r["new_customer_orders"] for r in attribution_rows if r["compliant"] == "否"),
)
assert attr_totals["compliant_count"] + attr_totals["excluded_count"] == attr_totals["raw_count"]
assert q2(attr_totals["compliant_gmv"] + attr_totals["excluded_gmv"]) == q2(attr_totals["raw_gmv"])
assert q2(attr_totals["compliant_gmv"]) == sum(c["target_attr"] for c in CHANNELS)

pollution_events = [
    dict(event_id="POL-01", pair=POLLUTED_PAIR, city="深圳", affected_role="对照城市",
         start=date(2026, 6, 8), end=date(2026, 6, 18), event_type="平台城市券叠加实验",
         evidence="平台城市券后台实验ID SZC-618-22；覆盖深圳母婴类目", impact="对照城市需求被非campaign补贴抬高，不能作为干净反事实"),
]

survey_rows = []
survey_seed = [
    ("品牌认知率", "干预组", "基线", 1200, 696), ("品牌认知率", "干预组", "复测", 1250, 831),
    ("品牌认知率", "对照组", "基线", 1180, 679), ("品牌认知率", "对照组", "复测", 1220, 720),
    ("品牌考虑率", "干预组", "基线", 1200, 408), ("品牌考虑率", "干预组", "复测", 1250, 512),
    ("品牌考虑率", "对照组", "基线", 1180, 395), ("品牌考虑率", "对照组", "复测", 1220, 421),
    ("购买意向率", "干预组", "基线", 1200, 252), ("购买意向率", "干预组", "复测", 1250, 319),
    ("购买意向率", "对照组", "基线", 1180, 242), ("购买意向率", "对照组", "复测", 1220, 256),
]
for idx, (metric, grp, wave, sample, positive) in enumerate(survey_seed, 1):
    survey_rows.append(dict(row_id=f"BS{idx:02d}", metric=metric, group=grp, wave=wave,
                            sample=sample, positive=positive, field_start=PRE_START if wave == "基线" else date(2026, 6, 22),
                            field_end=date(2026, 5, 24) if wave == "基线" else POST_END))
assert len(survey_rows) == 12

# Python 侧渠道结果。Excel 中再由公式重算。
valid_spend_by_channel = {c["channel"]: sum(r["spend"] for r in spend_rows if r["channel"] == c["channel"] and r["pair"] in VALID_PAIR_IDS) for c in CHANNELS}
full_spend_by_channel = {c["channel"]: sum(r["spend"] for r in spend_rows if r["channel"] == c["channel"]) for c in CHANNELS}
valid_attr_by_channel = {c["channel"]: sum(r["gmv"] for r in attribution_rows if r["channel"] == c["channel"] and r["compliant"] == "是") for c in CHANNELS}
valid_attr_new_by_channel = {c["channel"]: sum(r["new_customer_orders"] for r in attribution_rows if r["channel"] == c["channel"] and r["compliant"] == "是") for c in CHANNELS}

def classify_roi(roi):
    roi = q6(roi)
    if roi == SCALE_ROI_THRESHOLD:
        return "恰压放量线"
    if roi > SCALE_ROI_THRESHOLD:
        return "高于放量线"
    if roi == BREAKEVEN_ROI:
        return "恰压保本线"
    if roi > BREAKEVEN_ROI:
        return "保本线上方"
    return "低于保本线"


def budget_action(channel, tier, roi):
    roi = q6(roi)
    if roi == SCALE_ROI_THRESHOLD:
        return "维持并复测", Decimal("0.00"), "ROI恰压1.20放量线，未留安全边际，不自动加码"
    if roi == BREAKEVEN_ROI:
        return "压降20%复测", Decimal("-0.20"), "ROI恰压1.00保本线且证据置信不足，压降验证边际效率"
    if tier == "高置信" and roi > SCALE_ROI_THRESHOLD:
        return "加码20%", Decimal("0.20"), "高置信且高于放量线"
    if tier == "中置信" and roi > SCALE_ROI_THRESHOLD:
        return "受控加码10%", Decimal("0.10"), "中置信且高于放量线，受容量约束小步测试"
    if roi < BREAKEVEN_ROI:
        return "压降30%", Decimal("-0.30"), "低于保本线"
    return "维持优化", Decimal("0.00"), "ROI处于1.00至1.20之间，先优化转化与频次"


channel_results = []
for cfg in CHANNELS:
    ch = cfg["channel"]
    spend = valid_spend_by_channel[ch]
    alloc_inc = q2(agg_valid["incremental_gmv"] * cfg["coeff"])
    roi = q6(alloc_inc / spend)
    attr_gmv = valid_attr_by_channel[ch]
    platform_roas = q6(attr_gmv / spend)
    inc_share = q6(alloc_inc / attr_gmv)
    overstatement = q6(attr_gmv / alloc_inc)
    layer = classify_roi(roi)
    action, change_pct, rationale = budget_action(ch, cfg["tier"], roi)
    rec_spend = q2(spend * (Decimal(1) + change_pct))
    channel_results.append(dict(channel=ch, coeff=cfg["coeff"], tier=cfg["tier"], spend=spend,
                                allocated_increment=alloc_inc, roi=roi, attr_gmv=attr_gmv,
                                platform_roas=platform_roas, increment_share=inc_share,
                                overstatement=overstatement, layer=layer, action=action,
                                change_pct=change_pct, recommended_spend=rec_spend,
                                change_amount=q2(rec_spend - spend), rationale=rationale,
                                attr_new_orders=valid_attr_new_by_channel[ch],
                                full_spend=full_spend_by_channel[ch]))

valid_spend_total = sum(c["spend"] for c in channel_results)
full_spend_total = sum(c["full_spend"] for c in channel_results)
allocated_increment_total = sum(c["allocated_increment"] for c in channel_results)
attr_valid_total = sum(c["attr_gmv"] for c in channel_results)
recommended_total = sum(c["recommended_spend"] for c in channel_results)
change_total = sum(c["change_amount"] for c in channel_results)
assert q2(allocated_increment_total) == q2(agg_valid["incremental_gmv"])
assert q2(valid_spend_total) == Decimal("1314000.00")
assert q2(recommended_total - valid_spend_total) == q2(change_total)
assert recommended_total <= NEXT_BUDGET_CAP

incremental_roas = q6(agg_valid["incremental_gmv"] / valid_spend_total)
platform_roas_total = q6(attr_valid_total / valid_spend_total)
increment_share_of_attr = q6(agg_valid["incremental_gmv"] / attr_valid_total)
attr_overstatement_total = q6(attr_valid_total / agg_valid["incremental_gmv"])
all12_incremental = agg_all12["incremental_gmv"]
all12_iroas = q6(all12_incremental / full_spend_total)
pollution_bias = q2(all12_incremental - agg_valid["incremental_gmv"])

# 配对 lift 统计检验。
valid_lifts = [float(m["lift"]) for m in valid_metrics]
valid_n = len(valid_lifts)
mean_pair_lift = statistics.mean(valid_lifts)
sd_pair_lift = statistics.stdev(valid_lifts)
se_pair_lift = sd_pair_lift / (valid_n ** 0.5)
t_stat = mean_pair_lift / se_pair_lift
df_t = valid_n - 1
p_two_sided = 2 * scipy_stats.t.sf(abs(t_stat), df_t)
confidence = 1 - p_two_sided
tcrit = scipy_stats.t.ppf(0.975, df_t)
ci95_low = mean_pair_lift - tcrit * se_pair_lift
ci95_high = mean_pair_lift + tcrit * se_pair_lift
significant_positive = bool(p_two_sided < 0.05 and ci95_low > 0)

# 新客与 CAC。
incremental_new_customers = agg_valid["incremental_new_customers"]
incremental_cac = q2(valid_spend_total / incremental_new_customers)
cac_variance = q2(TARGET_CAC_YUAN - incremental_cac)
cac_ratio_to_target = q6(incremental_cac / TARGET_CAC_YUAN)
attributed_cac = q2(valid_spend_total / D(attr_totals["compliant_new_orders"]))
new_customer_causal_share = q6(incremental_new_customers / D(attr_totals["compliant_new_orders"]))
new_customer_overstatement = q6(D(attr_totals["compliant_new_orders"]) / incremental_new_customers)

# 品牌指标 DID。
def survey_lookup(metric, grp, wave):
    return next(r for r in survey_rows if r["metric"] == metric and r["group"] == grp and r["wave"] == wave)


brand_results = []
for metric in ["品牌认知率", "品牌考虑率", "购买意向率"]:
    tp = survey_lookup(metric, "干预组", "基线")
    tt = survey_lookup(metric, "干预组", "复测")
    cp = survey_lookup(metric, "对照组", "基线")
    ct = survey_lookup(metric, "对照组", "复测")
    tp_rate = q8(D(tp["positive"]) / D(tp["sample"]))
    tt_rate = q8(D(tt["positive"]) / D(tt["sample"]))
    cp_rate = q8(D(cp["positive"]) / D(cp["sample"]))
    ct_rate = q8(D(ct["positive"]) / D(ct["sample"]))
    t_diff = q8(tt_rate - tp_rate)
    c_diff = q8(ct_rate - cp_rate)
    did = q8(t_diff - c_diff)
    var = (tp_rate * (1 - tp_rate) / tp["sample"] + tt_rate * (1 - tt_rate) / tt["sample"] +
           cp_rate * (1 - cp_rate) / cp["sample"] + ct_rate * (1 - ct_rate) / ct["sample"])
    se = q8(var.sqrt())
    z = q4(did / se)
    significant = abs(float(z)) >= 1.96
    brand_results.append(dict(metric=metric, treat_pre=tp_rate, treat_post=tt_rate,
                              control_pre=cp_rate, control_post=ct_rate,
                              treat_diff=t_diff, control_diff=c_diff, did=did,
                              se=se, z=z, significant=significant,
                              tp=tp, tt=tt, cp=cp, ct=ct))

search_increment = agg_valid["incremental_search"]
search_weighted_lift = agg_valid["search_weighted_lift"]
brand_sig_text = "、".join(f"{b['metric']}{'显著' if b['significant'] else '未达显著'}(z={b['z']:.4f})" for b in brand_results)
brand_sig_count = sum(1 for b in brand_results if b["significant"])

# ============================================================
# 四、附件01 实验设计与评估规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "评估窗口与归因规则"
window_rows = [
    ["基线期", PRE_START, PRE_END, 28, "matched-market 反事实基线；每周面板W1-W4", "全部12对城市"],
    ["campaign曝光期", EXPOSURE_START, EXPOSURE_END, 21, "整合传播曝光只在干预城市执行；对照城市holdout", "干预城市"],
    ["效果观察期", POST_START, POST_END, 28, "与基线期等长；包含曝光期和7日归因尾窗", "全部12对城市"],
    ["归因窗口", "点击日", "点击日后7日内", 7, "统一7日点击归因；不使用浏览归因；点击须发生在曝光期", "全部渠道"],
    ["边界规则", "2026-06-21", "2026-06-28", 7, "末日点击在第7日转化纳入；第8日转化剔除", "归因判例"],
]
write_table(ws, 1, ["窗口/规则", "开始", "截止", "天数", "口径", "适用范围"], window_rows,
            fmts={2: DATE_FMT, 3: DATE_FMT, 4: INT_FMT}, widths=[18, 14, 14, 10, 82, 22],
            title=f"{ENTITY} · 附件01 {CAMPAIGN} 评估窗口与归因规则",
            notes=["口径：incremental GMV 使用 matched-market 反事实，不用平台归因GMV替代；平台归因只用于归因结构与挤占风险诊断。"])
ws2 = wb.create_sheet("匹配城市对")
pair_rows = []
for idx, (pair, treat, control) in enumerate(PAIR_DEFS, 1):
    pair_rows.append([pair, treat, control, "母婴消费人群规模/线上渗透率/客单价相近", "干预城市全渠道曝光，对照城市holdout", f"MP-{idx:02d}"])
write_table(ws2, 1, ["配对ID", "干预城市", "对照城市", "匹配依据", "实验处理", "设计编号"], pair_rows,
            widths=[10, 12, 12, 66, 52, 12], title=f"{ENTITY} · 附件01 matched-market 城市对设计")
ws3 = wb.create_sheet("渠道增量分摊系数")
coef_rows = []
for cfg in CHANNELS:
    coef_rows.append([cfg["channel"], cfg["coeff"], cfg["tier"],
                      "投放前登记的因果分摊系数；系数合计用于把总增量GMV拆到渠道ROI层", "高置信=geo/搜索证据直接；中置信=实验+路径模型；低置信=观察性证据"])
write_table(ws3, 1, ["渠道", "增量分摊系数", "证据置信层", "系数口径", "置信层定义"], coef_rows,
            fmts={2: NUM6_FMT}, widths=[16, 14, 12, 68, 70],
            title=f"{ENTITY} · 附件01 渠道增量分摊与证据置信层",
            notes=["约束：六个渠道系数合计必须为1.000000；本表是预先登记规则，不是campaign后验结果。"])
ws4 = wb.create_sheet("ROI分层与预算规则")
roi_rule_rows = [
    ["R-01", "放量线", "增量ROI > 1.200000", "高置信加码20%；中置信受控加码10%", "ROI恰等于1.200000不自动加码"],
    ["R-02", "恰压放量线", "增量ROI = 1.200000", "维持并复测", "压线判例必须单列"],
    ["R-03", "维持区", "1.000000 < 增量ROI < 1.200000", "维持优化，不增加预算", "先优化转化、素材和频次"],
    ["R-04", "恰压保本线", "增量ROI = 1.000000", "压降20%复测", "无安全边际且低置信时不得维持原规模"],
    ["R-05", "低于保本线", "增量ROI < 1.000000", "压降30%", "保留复测单元，不直接清零"],
    ["R-06", "预算约束", "下一轮总预算≤1350000元，单一渠道占比≤35%", "加码资金优先来自保本线渠道释放", "总额与渠道占比同时约束"],
]
write_table(ws4, 1, ["规则编号", "层级", "判定条件", "预算动作", "边界说明"], roi_rule_rows,
            widths=[10, 14, 34, 48, 62], title=f"{ENTITY} · 附件01 ROI分层与下一轮预算规则")
ws5 = wb.create_sheet("指标定义")
metric_rows = [
    ["反事实干预GMV", "干预城市基线GMV × 对照城市观察期/基线GMV增长率", "逐配对计算后汇总"],
    ["增量GMV", "干预城市观察期实际GMV - 反事实干预GMV", "有效配对合计为主口径"],
    ["增量ROI", "有效配对增量GMV ÷ 有效配对campaign花费", "花费与增量必须同属有效配对"],
    ["ROI回收线", "增量ROI=1.000000表示增量GMV刚好覆盖campaign花费", "该线是媒体花费回收线，不等同扣除商品成本后的毛利保本"],
    ["增量新客", "干预城市观察期新客数 - 新客反事实", "新客反事实用对照城市新客增长率"],
    ["增量CAC", "有效配对campaign花费 ÷ 增量新客", "与目标CAC 620元比较"],
    ["品牌指标DID", "干预组复测-基线变化 - 对照组复测-基线变化", "比例用百分点差解释"],
]
write_table(ws5, 1, ["指标", "计算定义", "口径说明"], metric_rows,
            widths=[20, 76, 58], title=f"{ENTITY} · 附件01 核心指标定义")
wb.save(os.path.join(ATT, "附件01_618整合传播实验设计与评估规则.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 城市周度经营与新客面板
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "城市周度面板"
rows = []
for r in panel_rows:
    rows.append([r["pair"], r["city"], r["role"], r["week"], r["week_start"], r["week_end"], r["period"], r["exposure"],
                 r["gmv"], r["orders"], r["new_customers"], r["brand_search_index"], f"_PANEL/{r['pair']}/{r['role']}/W{r['week']}"])
write_table(ws, 1,
            ["配对ID", "城市", "角色", "周序号", "周开始日", "周结束日", "期间", "曝光状态", "GMV元", "订单数", "新客数", "品牌搜索指数", "证据位置"],
            rows,
            fmts={5: DATE_FMT, 6: DATE_FMT, 9: CNY_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT},
            widths=[10, 12, 10, 8, 12, 12, 10, 14, 14, 10, 10, 12, 30],
            title=f"{ENTITY} · 附件02 {CAMPAIGN} 城市周度经营与新客面板（192行）",
            notes=["口径：W1-W4为2026-05-04至2026-05-31基线期，W5-W8为2026-06-01至2026-06-28观察期；本表只提供逐周原始事实，不给出反事实或增量结论。"])
ws2 = wb.create_sheet("周度窗口索引")
week_rows = [[w["week"], w["start"], w["end"], w["period"], w["exposure"]] for w in WEEK_META]
write_table(ws2, 1, ["周序号", "周开始日", "周结束日", "期间", "曝光状态"], week_rows,
            fmts={2: DATE_FMT, 3: DATE_FMT}, widths=[10, 12, 12, 12, 16],
            title=f"{ENTITY} · 附件02 周度窗口索引")
ws3 = wb.create_sheet("面板质量控制")
qc_rows = [
    ["城市周行数", len(panel_rows), "行", "12对×2城市×8周"],
    ["配对数", TOTAL_PAIRS, "对", "每对1个干预城市和1个对照城市"],
    ["基线周数", 4, "周", "W1-W4"],
    ["观察周数", 4, "周", "W5-W8"],
    ["缺失行数", 0, "行", "输入面板冻结前已完成完整性检查"],
]
write_table(ws3, 1, ["检查项", "数值", "单位", "说明"], qc_rows,
            fmts={2: INT_FMT}, widths=[20, 12, 10, 70], title=f"{ENTITY} · 附件02 面板质量控制")
wb.save(os.path.join(ATT, "附件02_城市周度经营与新客面板.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 渠道花费与归因转化明细
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道城市花费"
rows = []
for r in spend_rows:
    rows.append([r["spend_id"], r["pair"], r["city"], r["channel"], r["spend"], r["impressions"], r["clicks"],
                 r["flight_start"], r["flight_end"], f"ADSERVER/{r['spend_id']}"])
write_table(ws, 1,
            ["花费ID", "配对ID", "城市", "渠道", "花费元", "曝光", "点击", "排期开始", "排期结束", "证据位置"],
            rows, fmts={5: CNY_FMT, 6: INT_FMT, 7: INT_FMT, 8: DATE_FMT, 9: DATE_FMT},
            widths=[12, 10, 12, 14, 14, 12, 10, 12, 12, 24],
            title=f"{ENTITY} · 附件03 渠道城市花费明细（72行）",
            notes=["口径：花费按干预城市、渠道和排期冻结；是否纳入主评估需结合附件05污染证据与交付物反事实有效性判定。"])
ws2 = wb.create_sheet("点击归因转化批次")
rows = []
for r in attribution_rows:
    rows.append([r["batch_id"], r["channel"], r["pair"], r["city"], r["click_date"], r["order_date"], r["touch_type"],
                 r["orders"], r["new_customer_orders"], r["gmv"], f"ATTR/{r['batch_id']}"])
write_table(ws2, 1,
            ["批次ID", "渠道", "配对ID", "城市", "点击日期", "下单日期", "触点类型", "订单数", "新客订单数", "归因GMV元", "证据位置"],
            rows, fmts={5: DATE_FMT, 6: DATE_FMT, 8: INT_FMT, 9: INT_FMT, 10: CNY_FMT},
            widths=[12, 14, 10, 12, 12, 12, 10, 10, 12, 14, 24],
            title=f"{ENTITY} · 附件03 点击归因转化候选批次（197行）",
            notes=["口径：本表是主评估候选配对的平台候选转化批次，包含曝光前点击、曝光后点击和超窗订单；是否计入合规归因必须按附件01统一7日点击规则复算。P07花费只用于污染敏感性，不进入平台归因桥接。"])
ws3 = wb.create_sheet("渠道排期")
flight_rows = []
for cfg in CHANNELS:
    flight_rows.append([cfg["channel"], EXPOSURE_START, EXPOSURE_END, "干预城市", "统一7日点击归因", "曝光期结束后不再产生新点击"])
write_table(ws3, 1, ["渠道", "排期开始", "排期结束", "投放范围", "归因窗口", "尾窗说明"], flight_rows,
            fmts={2: DATE_FMT, 3: DATE_FMT}, widths=[16, 12, 12, 16, 22, 48],
            title=f"{ENTITY} · 附件03 渠道投放排期")
wb.save(os.path.join(ATT, "附件03_渠道花费与归因转化明细.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 品牌指标追踪调研明细
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "品牌追踪调研"
rows = []
for r in survey_rows:
    rows.append([r["row_id"], r["metric"], r["group"], r["wave"], r["sample"], r["positive"],
                 r["field_start"], r["field_end"], "线上拦截+短信回访问卷", f"BRAND/{r['row_id']}"])
write_table(ws, 1,
            ["记录ID", "品牌指标", "组别", "波次", "样本量", "阳性回答数", "调研开始", "调研结束", "采集方式", "证据位置"],
            rows, fmts={5: INT_FMT, 6: INT_FMT, 7: DATE_FMT, 8: DATE_FMT},
            widths=[10, 14, 10, 10, 10, 12, 12, 12, 28, 18],
            title=f"{ENTITY} · 附件04 品牌指标追踪调研明细（12行）",
            notes=["口径：阳性回答数/样本量为指标比例；干预组来自干预城市，对照组来自holdout城市；本表不预先给出DID结论。"])
ws2 = wb.create_sheet("问卷题项定义")
question_rows = [
    ["品牌认知率", "提示后是否知道棉朵BloomBaby", "是=1，否/不确定=0"],
    ["品牌考虑率", "未来3个月购买母婴用品时是否会考虑棉朵BloomBaby", "肯定会/可能会=1，其他=0"],
    ["购买意向率", "未来30天是否打算购买棉朵BloomBaby", "肯定会/可能会=1，其他=0"],
]
write_table(ws2, 1, ["品牌指标", "题项", "阳性回答定义"], question_rows,
            widths=[16, 72, 48], title=f"{ENTITY} · 附件04 问卷题项定义")
ws3 = wb.create_sheet("调研质量控制")
qc_rows = [
    ["指标数", 3, "项", "认知、考虑、购买意向"],
    ["组别数", 2, "组", "干预组、对照组"],
    ["波次数", 2, "轮", "基线、复测"],
    ["记录数", len(survey_rows), "行", "3×2×2闭合"],
    ["无效问卷剔除", "已完成", "状态", "冻结前按答题时长、重复设备与逻辑矛盾剔除"],
]
write_table(ws3, 1, ["检查项", "数值", "单位", "说明"], qc_rows,
            widths=[20, 12, 10, 72], title=f"{ENTITY} · 附件04 调研质量控制")
wb.save(os.path.join(ATT, "附件04_品牌指标追踪调研明细.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 边界证据与预算约束
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "基线污染事件登记"
rows = []
for e in pollution_events:
    rows.append([e["event_id"], e["pair"], e["city"], e["affected_role"], e["start"], e["end"], e["event_type"], e["evidence"], e["impact"]])
write_table(ws, 1,
            ["事件ID", "配对ID", "城市", "受影响角色", "开始日", "结束日", "事件类型", "证据", "为何污染反事实"],
            rows, fmts={5: DATE_FMT, 6: DATE_FMT}, widths=[10, 10, 12, 12, 12, 12, 22, 54, 68],
            title=f"{ENTITY} · 附件05 基线污染事件登记",
            notes=["口径：对照城市在观察期发生非campaign补贴或平台实验时，该配对不得进入主反事实；只可用于敏感性对照。"])
ws2 = wb.create_sheet("归因边界证据索引")
boundary_index_rows = [
    ["BA-01", "ATB-0001", "末日点击末日转化", "点击2026-06-21、下单2026-06-28", "需按点击日后7日规则判定"],
    ["BA-02", "ATB-0193", "末日点击第8日转化", "点击2026-06-21、下单2026-06-29", "需判断是否超窗"],
    ["BA-03", "ATB-0194", "曝光前点击", "点击2026-05-31、下单2026-06-02", "需判断点击是否发生在曝光期"],
    ["BA-04", "ATB-0195", "曝光后点击", "点击2026-06-22、下单2026-06-25", "需判断点击是否发生在曝光期"],
    ["BA-05", "ATB-0196", "第8日转化", "点击2026-06-15、下单2026-06-23", "需判断是否超过7日窗口"],
]
write_table(ws2, 1, ["索引编号", "批次ID", "边界类型", "日期组合", "复核要求"], boundary_index_rows,
            widths=[10, 12, 20, 52, 56], title=f"{ENTITY} · 附件05 归因边界证据索引")
ws3 = wb.create_sheet("下一轮预算约束")
budget_rows = [
    ["BUD-01", "下一轮总预算上限", NEXT_BUDGET_CAP, "元", "超过上限须另行审批"],
    ["BUD-02", "目标增量CAC", TARGET_CAC_YUAN, "元/新客", "高于目标需说明LTV补偿证据"],
    ["BUD-03", "单一渠道占比上限", MAX_CHANNEL_SHARE, "比例", "按下一轮建议花费计算"],
    ["BUD-04", "放量ROI阈值", SCALE_ROI_THRESHOLD, "倍", "恰压线不自动加码"],
    ["BUD-05", "保本ROI阈值", BREAKEVEN_ROI, "倍", "恰压线需压降复测"],
]
write_table(ws3, 1, ["约束编号", "约束项", "阈值", "单位", "说明"], budget_rows,
            fmts={3: NUM6_FMT}, widths=[10, 22, 16, 12, 68],
            title=f"{ENTITY} · 附件05 下一轮预算约束")
ws4 = wb.create_sheet("渠道容量与置信证据")
cap_rows = []
for cfg in CHANNELS:
    cap_rows.append([cfg["channel"], cfg["tier"],
                     "高置信：geo/搜索证据直接；中置信：实验+路径模型；低置信：观察性证据",
                     "私域CRM受会员触达频次约束；线下快闪受点位和城市复制约束；其他渠道按常规库存评估"])
write_table(ws4, 1, ["渠道", "证据置信层", "置信证据口径", "容量/复制约束"], cap_rows,
            widths=[16, 12, 72, 76], title=f"{ENTITY} · 附件05 渠道容量与置信证据")
wb.save(os.path.join(ATT, "附件05_边界证据与预算约束.xlsx"))
print("att05 done")

# ============================================================
# 九、交付物：增量效果评估报告（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "评估结论总览"
ws_panel = wb.create_sheet("城市周度面板")
ws_pair = wb.create_sheet("城市反事实明细")
ws_attr = wb.create_sheet("归因转化明细")
ws_roi = wb.create_sheet("渠道ROI分层")
ws_cac = wb.create_sheet("新客CAC复盘")
ws_brand = wb.create_sheet("品牌指标评估")
ws_case = wb.create_sheet("边界判例库")
ws_budget = wb.create_sheet("预算建议")
ws_spend = wb.create_sheet("渠道花费输入")
ws_event = wb.create_sheet("污染事件输入")

PANEL_FIRST = 4
PANEL_LAST = PANEL_FIRST + len(panel_rows) - 1
PAIR_FIRST = 4
PAIR_LAST = PAIR_FIRST + len(pair_metrics) - 1
PAIR_ALL_ROW = PAIR_LAST + 1
PAIR_VALID_ROW = PAIR_ALL_ROW + 1
STAT_START = 21
ATTR_FIRST = 4
ATTR_LAST = ATTR_FIRST + len(attribution_rows) - 1
ATTR_SUM_START = ATTR_LAST + 3
SPEND_FIRST = 4
SPEND_LAST = SPEND_FIRST + len(spend_rows) - 1
ROI_FIRST = 4
ROI_LAST = ROI_FIRST + len(channel_results) - 1
ROI_TOTAL_ROW = ROI_LAST + 1
ROI_COEF_ROW = ROI_TOTAL_ROW + 1
ROI_CLOSURE_ROW = ROI_COEF_ROW + 1
SURVEY_FIRST = 4
SURVEY_LAST = SURVEY_FIRST + len(survey_rows) - 1
BRAND_SUM_FIRST = 20
EVENT_FIRST = 4

# ---- 城市周度面板（输入事实） ----
panel_header = ["配对ID", "城市", "角色", "周序号", "周开始日", "周结束日", "GMV元", "订单数", "新客数", "品牌搜索指数"]
for c, h in enumerate(panel_header, 1):
    put(ws_panel, 3, c, h, bold=True, fill=HDR_FILL)
ws_panel.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN} 城市周度面板").font = TITLE_FONT
ws_panel.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(panel_header))
for rr, r in enumerate(panel_rows, PANEL_FIRST):
    vals = [r["pair"], r["city"], r["role"], r["week"], r["week_start"], r["week_end"], r["gmv"], r["orders"], r["new_customers"], r["brand_search_index"]]
    for c, v in enumerate(vals, 1):
        fmt = DATE_FMT if c in {5, 6} else INT_FMT if c in {4, 8, 9, 10} else CNY_FMT if c == 7 else None
        put(ws_panel, rr, c, v, fmt=fmt)
autowidth(ws_panel, [10, 12, 10, 8, 12, 12, 14, 10, 10, 14])
wrap_all(ws_panel)

# ---- 污染事件输入（输入事实） ----
event_header = ["事件ID", "配对ID", "城市", "受影响角色", "开始日", "结束日", "事件类型", "证据"]
for c, h in enumerate(event_header, 1):
    put(ws_event, 3, c, h, bold=True, fill=HDR_FILL)
ws_event.cell(row=1, column=1, value=f"{ENTITY} · 污染事件输入").font = TITLE_FONT
ws_event.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(event_header))
for rr, e in enumerate(pollution_events, EVENT_FIRST):
    vals = [e["event_id"], e["pair"], e["city"], e["affected_role"], e["start"], e["end"], e["event_type"], e["evidence"]]
    for c, v in enumerate(vals, 1):
        put(ws_event, rr, c, v, fmt=DATE_FMT if c in {5, 6} else None)
autowidth(ws_event, [10, 10, 12, 12, 12, 12, 24, 70])
wrap_all(ws_event)

# ---- 城市反事实明细 ----
pair_header = ["配对ID", "干预城市", "对照城市", "污染事件数", "W2平行漂移", "W3平行漂移", "W4平行漂移", "最大平行漂移",
               "平行趋势通过", "主评估纳入", "干预基线GMV", "干预观察GMV", "对照基线GMV", "对照观察GMV", "对照GMV增长",
               "反事实干预GMV", "增量GMV", "GMV提升率", "干预基线新客", "干预观察新客", "对照基线新客", "对照观察新客",
               "对照新客增长", "反事实新客", "增量新客", "新客提升率", "干预基线搜索", "干预观察搜索", "对照基线搜索", "对照观察搜索",
               "对照搜索增长", "反事实搜索", "增量搜索", "搜索提升率", "有效配对lift"]
for c, h in enumerate(pair_header, 1):
    put(ws_pair, 3, c, h, bold=True, fill=HDR_FILL)
ws_pair.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN} matched-market 反事实明细").font = TITLE_FONT
ws_pair.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(pair_header))


def sumifs_panel(metric_col, pair_cell, role, week_num):
    return (f"SUMIFS('城市周度面板'!${metric_col}${PANEL_FIRST}:${metric_col}${PANEL_LAST},"
            f"'城市周度面板'!$A${PANEL_FIRST}:$A${PANEL_LAST},{pair_cell},"
            f"'城市周度面板'!$C${PANEL_FIRST}:$C${PANEL_LAST},\"{role}\","
            f"'城市周度面板'!$D${PANEL_FIRST}:$D${PANEL_LAST},{week_num})")


def sumifs_panel_period(metric_col, pair_cell, role, weeks):
    parts = [sumifs_panel(metric_col, pair_cell, role, w) for w in weeks]
    return "+".join(parts)


for rr, m in enumerate(pair_metrics, PAIR_FIRST):
    a = f"A{rr}"
    dev_vals = [m["dev_w2"], m["dev_w3"], m["dev_w4"]]
    dev_formulas = []
    for w in (2, 3, 4):
        tw = sumifs_panel("G", a, "干预", w)
        t1 = sumifs_panel("G", a, "干预", 1)
        cw = sumifs_panel("G", a, "对照", w)
        c1 = sumifs_panel("G", a, "对照", 1)
        dev_formulas.append((f"=ROUND(ABS(({tw})/({t1})/(({cw})/({c1}))-1),8)", dev_vals[w - 2]))
    vals = [
        m["pair"], m["treat"], m["control"],
        (f"=COUNTIFS('污染事件输入'!$B${EVENT_FIRST}:$B$20,A{rr},'污染事件输入'!$D${EVENT_FIRST}:$D$20,\"对照城市\")", m["pollution_events"]),
        dev_formulas[0], dev_formulas[1], dev_formulas[2],
        (f"=MAX(E{rr}:G{rr})", m["max_parallel_dev"]),
        (f"=IF(H{rr}<=0.04,\"是\",\"否\")", "是" if m["trend_pass"] else "否"),
        (f"=IF(AND(D{rr}=0,I{rr}=\"是\"),\"是\",\"否\")", "是" if m["valid"] else "否"),
        (f"={sumifs_panel_period('G', a, '干预', range(1, 5))}", m["treat_pre"]),
        (f"={sumifs_panel_period('G', a, '干预', range(5, 9))}", m["treat_post"]),
        (f"={sumifs_panel_period('G', a, '对照', range(1, 5))}", m["control_pre"]),
        (f"={sumifs_panel_period('G', a, '对照', range(5, 9))}", m["control_post"]),
        (f"=N{rr}/M{rr}", m["control_growth"]),
        (f"=ROUND(K{rr}*O{rr},2)", m["expected_treat_post"]),
        (f"=ROUND(L{rr}-P{rr},2)", m["incremental_gmv"]),
        (f"=ROUND(Q{rr}/P{rr},8)", m["lift"]),
        (f"={sumifs_panel_period('I', a, '干预', range(1, 5))}", m["nc_treat_pre"]),
        (f"={sumifs_panel_period('I', a, '干预', range(5, 9))}", m["nc_treat_post"]),
        (f"={sumifs_panel_period('I', a, '对照', range(1, 5))}", m["nc_control_pre"]),
        (f"={sumifs_panel_period('I', a, '对照', range(5, 9))}", m["nc_control_post"]),
        (f"=V{rr}/U{rr}", m["nc_control_growth"]),
        (f"=ROUND(S{rr}*W{rr},6)", m["expected_new_customers"]),
        (f"=ROUND(T{rr}-X{rr},6)", m["incremental_new_customers"]),
        (f"=ROUND(Y{rr}/X{rr},8)", m["new_customer_lift"]),
        (f"={sumifs_panel_period('J', a, '干预', range(1, 5))}", m["search_treat_pre"]),
        (f"={sumifs_panel_period('J', a, '干预', range(5, 9))}", m["search_treat_post"]),
        (f"={sumifs_panel_period('J', a, '对照', range(1, 5))}", m["search_control_pre"]),
        (f"={sumifs_panel_period('J', a, '对照', range(5, 9))}", m["search_control_post"]),
        (f"=AD{rr}/AC{rr}", m["search_control_growth"]),
        (f"=ROUND(AA{rr}*AE{rr},2)", m["expected_search"]),
        (f"=ROUND(AB{rr}-AF{rr},2)", m["incremental_search"]),
        (f"=ROUND(AG{rr}/AF{rr},8)", m["search_lift"]),
        (f"=IF(J{rr}=\"是\",R{rr},\"剔除\")", float(m["lift"]) if m["valid"] else "剔除"),
    ]
    for c, v in enumerate(vals, 1):
        fmt = None
        if c in {5, 6, 7, 8, 15, 18, 23, 26, 31, 34, 35}:
            fmt = NUM8_FMT
        elif c in {11, 12, 13, 14, 16, 17}:
            fmt = CNY_FMT
        elif c in {19, 20, 21, 22, 27, 28, 29, 30, 32, 33}:
            fmt = NUM2_FMT
        elif c in {24, 25}:
            fmt = NUM6_FMT
        put(ws_pair, rr, c, v, fmt=fmt)

# 合计行：全部12对与有效配对。
for rr, label, valid_only, agg in [(PAIR_ALL_ROW, "全部12对合计", False, agg_all12), (PAIR_VALID_ROW, "有效配对合计", True, agg_valid)]:
    put(ws_pair, rr, 1, label, bold=True)
    if valid_only:
        put(ws_pair, rr, 10, (f"=COUNTIF(J{PAIR_FIRST}:J{PAIR_LAST},\"是\")", len(valid_metrics)), fmt=INT_FMT, bold=True)
    sum_cols = {
        11: "K", 12: "L", 13: "M", 14: "N", 16: "P", 17: "Q",
        19: "S", 20: "T", 21: "U", 22: "V", 24: "X", 25: "Y",
        27: "AA", 28: "AB", 29: "AC", 30: "AD", 32: "AF", 33: "AG",
    }
    key_map = {
        "K": "treat_pre", "L": "treat_post", "M": "control_pre", "N": "control_post", "P": "expected_treat_post", "Q": "incremental_gmv",
        "S": "nc_treat_pre", "T": "nc_treat_post", "U": "nc_control_pre", "V": "nc_control_post", "X": "expected_new_customers", "Y": "incremental_new_customers",
        "AA": "search_treat_pre", "AB": "search_treat_post", "AC": "search_control_pre", "AD": "search_control_post", "AF": "expected_search", "AG": "incremental_search",
    }
    for c, col in sum_cols.items():
        if valid_only:
            formula = f"=SUMIFS({col}{PAIR_FIRST}:{col}{PAIR_LAST},$J${PAIR_FIRST}:$J${PAIR_LAST},\"是\")"
        else:
            formula = f"=SUM({col}{PAIR_FIRST}:{col}{PAIR_LAST})"
        fmt = CNY_FMT if col in {"K", "L", "M", "N", "P", "Q"} else NUM2_FMT
        put(ws_pair, rr, c, (formula, agg[key_map[col]]), fmt=fmt, bold=True)
    ratio_specs = [
        (15, f"=ROUND(N{rr}/M{rr},8)", q8(agg["control_post"] / agg["control_pre"])),
        (18, f"=ROUND(Q{rr}/P{rr},8)", q8(agg["incremental_gmv"] / agg["expected_treat_post"])),
        (23, f"=ROUND(V{rr}/U{rr},8)", q8(agg["nc_control_post"] / agg["nc_control_pre"])),
        (26, f"=ROUND(Y{rr}/X{rr},8)", q8(agg["incremental_new_customers"] / agg["expected_new_customers"])),
        (31, f"=ROUND(AD{rr}/AC{rr},8)", q8(agg["search_control_post"] / agg["search_control_pre"])),
        (34, f"=ROUND(AG{rr}/AF{rr},8)", q8(agg["incremental_search"] / agg["expected_search"])),
    ]
    for c, formula, cache in ratio_specs:
        put(ws_pair, rr, c, (formula, cache), fmt=NUM8_FMT, bold=True)

# 配对统计检验块。
stat_rows = [
    ("有效配对数", (f"=COUNT(AI{PAIR_FIRST}:AI{PAIR_LAST})", valid_n), INT_FMT),
    ("平均配对提升率", (f"=AVERAGE(AI{PAIR_FIRST}:AI{PAIR_LAST})", mean_pair_lift), NUM8_FMT),
    ("配对提升率标准差", (f"=STDEV(AI{PAIR_FIRST}:AI{PAIR_LAST})", sd_pair_lift), NUM8_FMT),
    ("标准误", (f"=B{STAT_START+2}/SQRT(B{STAT_START})", se_pair_lift), NUM8_FMT),
    ("t统计量", (f"=B{STAT_START+1}/B{STAT_START+3}", t_stat), NUM4_FMT),
    ("自由度", (f"=B{STAT_START}-1", df_t), INT_FMT),
    ("双侧p值", (f"=TDIST(ABS(B{STAT_START+4}),B{STAT_START+5},2)", p_two_sided), NUM8_FMT),
    ("统计置信度", (f"=1-B{STAT_START+6}", confidence), PCT6_FMT),
    ("95%CI下限", (f"=B{STAT_START+1}-TINV(0.05,B{STAT_START+5})*B{STAT_START+3}", ci95_low), NUM8_FMT),
    ("95%CI上限", (f"=B{STAT_START+1}+TINV(0.05,B{STAT_START+5})*B{STAT_START+3}", ci95_high), NUM8_FMT),
    ("显著性判定", (f"=IF(AND(B{STAT_START+6}<0.05,B{STAT_START+8}>0),\"显著为正\",\"未达显著为正\")", "显著为正" if significant_positive else "未达显著为正"), None),
]
for i, (label, val, fmt) in enumerate(stat_rows):
    rr = STAT_START + i
    put(ws_pair, rr, 1, label, bold=True)
    put(ws_pair, rr, 2, val, fmt=fmt)
autowidth(ws_pair, [16, 12, 12, 10, 12, 12, 12, 12, 12, 12, 15, 15, 15, 15, 12, 15, 15, 12,
                    12, 12, 12, 12, 12, 13, 12, 12, 12, 12, 12, 12, 12, 13, 12, 12, 12])
wrap_all(ws_pair)

# ---- 归因转化明细 ----
attr_header = ["批次ID", "渠道", "配对ID", "城市", "点击日期", "下单日期", "触点类型", "订单数", "新客订单数", "归因GMV元",
               "曝光期点击", "窗口内订单", "合规归因", "滞后天数", "边界类型"]
for c, h in enumerate(attr_header, 1):
    put(ws_attr, 3, c, h, bold=True, fill=HDR_FILL)
ws_attr.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN} 点击归因转化批次与窗口判定").font = TITLE_FONT
ws_attr.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(attr_header))
for rr, r in enumerate(attribution_rows, ATTR_FIRST):
    btype_formula = (f"=IF(AND(E{rr}=DATE(2026,6,21),F{rr}=DATE(2026,6,28)),\"末日点击末日转化纳入\","
                     f"IF(E{rr}<DATE(2026,6,1),\"曝光前点击剔除\",IF(E{rr}>DATE(2026,6,21),\"曝光后点击剔除\","
                     f"IF(N{rr}>7,\"超过7日窗口剔除\",IF(N{rr}=7,\"7日窗口恰压线纳入\",\"常规窗口内\")))))")
    vals = [
        r["batch_id"], r["channel"], r["pair"], r["city"], r["click_date"], r["order_date"], r["touch_type"],
        r["orders"], r["new_customer_orders"], r["gmv"],
        (f"=IF(AND(E{rr}>=DATE(2026,6,1),E{rr}<=DATE(2026,6,21)),\"是\",\"否\")", r["click_in_flight"]),
        (f"=IF(AND(F{rr}>=E{rr},F{rr}<=E{rr}+7),\"是\",\"否\")", r["within_window"]),
        (f"=IF(AND(K{rr}=\"是\",L{rr}=\"是\"),\"是\",\"否\")", r["compliant"]),
        (f"=F{rr}-E{rr}", r["lag_days"]),
        (btype_formula, r["boundary_type"]),
    ]
    for c, v in enumerate(vals, 1):
        fmt = DATE_FMT if c in {5, 6} else INT_FMT if c in {8, 9, 14} else CNY_FMT if c == 10 else None
        put(ws_attr, rr, c, v, fmt=fmt)
# 归因汇总块。
attr_summary = [
    ("候选批次数", (f"=COUNTA(A{ATTR_FIRST}:A{ATTR_LAST})", attr_totals["raw_count"]), INT_FMT),
    ("合规批次数", (f"=COUNTIF(M{ATTR_FIRST}:M{ATTR_LAST},\"是\")", attr_totals["compliant_count"]), INT_FMT),
    ("剔除批次数", (f"=COUNTIF(M{ATTR_FIRST}:M{ATTR_LAST},\"否\")", attr_totals["excluded_count"]), INT_FMT),
    ("批次计数闭合", (f"=IF(B{ATTR_SUM_START}=B{ATTR_SUM_START+1}+B{ATTR_SUM_START+2},\"闭合\",\"不闭合\")", "闭合"), None),
    ("候选归因GMV", (f"=SUM(J{ATTR_FIRST}:J{ATTR_LAST})", attr_totals["raw_gmv"]), CNY_FMT),
    ("合规归因GMV", (f"=SUMIFS(J{ATTR_FIRST}:J{ATTR_LAST},M{ATTR_FIRST}:M{ATTR_LAST},\"是\")", attr_totals["compliant_gmv"]), CNY_FMT),
    ("剔除归因GMV", (f"=SUMIFS(J{ATTR_FIRST}:J{ATTR_LAST},M{ATTR_FIRST}:M{ATTR_LAST},\"否\")", attr_totals["excluded_gmv"]), CNY_FMT),
    ("GMV勾稽差", (f"=B{ATTR_SUM_START+4}-B{ATTR_SUM_START+5}-B{ATTR_SUM_START+6}", Decimal("0.00")), CNY_FMT),
    ("候选订单数", (f"=SUM(H{ATTR_FIRST}:H{ATTR_LAST})", attr_totals["raw_orders"]), INT_FMT),
    ("合规订单数", (f"=SUMIFS(H{ATTR_FIRST}:H{ATTR_LAST},M{ATTR_FIRST}:M{ATTR_LAST},\"是\")", attr_totals["compliant_orders"]), INT_FMT),
    ("剔除订单数", (f"=SUMIFS(H{ATTR_FIRST}:H{ATTR_LAST},M{ATTR_FIRST}:M{ATTR_LAST},\"否\")", attr_totals["excluded_orders"]), INT_FMT),
    ("订单勾稽差", (f"=B{ATTR_SUM_START+8}-B{ATTR_SUM_START+9}-B{ATTR_SUM_START+10}", 0), INT_FMT),
    ("候选新客订单数", (f"=SUM(I{ATTR_FIRST}:I{ATTR_LAST})", attr_totals["raw_new_orders"]), INT_FMT),
    ("合规新客订单数", (f"=SUMIFS(I{ATTR_FIRST}:I{ATTR_LAST},M{ATTR_FIRST}:M{ATTR_LAST},\"是\")", attr_totals["compliant_new_orders"]), INT_FMT),
    ("剔除新客订单数", (f"=SUMIFS(I{ATTR_FIRST}:I{ATTR_LAST},M{ATTR_FIRST}:M{ATTR_LAST},\"否\")", attr_totals["excluded_new_orders"]), INT_FMT),
    ("新客订单勾稽差", (f"=B{ATTR_SUM_START+12}-B{ATTR_SUM_START+13}-B{ATTR_SUM_START+14}", 0), INT_FMT),
]
for i, (label, val, fmt) in enumerate(attr_summary):
    rr = ATTR_SUM_START + i
    put(ws_attr, rr, 1, label, bold=True)
    put(ws_attr, rr, 2, val, fmt=fmt)
autowidth(ws_attr, [12, 14, 10, 12, 12, 12, 10, 10, 12, 14, 12, 12, 10, 10, 26])
wrap_all(ws_attr)

# ---- 渠道花费输入 ----
spend_header = ["花费ID", "配对ID", "城市", "渠道", "花费元", "曝光", "点击", "主评估纳入"]
for c, h in enumerate(spend_header, 1):
    put(ws_spend, 3, c, h, bold=True, fill=HDR_FILL)
ws_spend.cell(row=1, column=1, value=f"{ENTITY} · 渠道花费输入与主评估映射").font = TITLE_FONT
ws_spend.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(spend_header))
valid_pair_set = set(VALID_PAIR_IDS)
for rr, r in enumerate(spend_rows, SPEND_FIRST):
    cache_in = "是" if r["pair"] in valid_pair_set else "否"
    vals = [r["spend_id"], r["pair"], r["city"], r["channel"], r["spend"], r["impressions"], r["clicks"],
            (f"=IF(COUNTIFS('城市反事实明细'!$A${PAIR_FIRST}:$A${PAIR_LAST},B{rr},'城市反事实明细'!$J${PAIR_FIRST}:$J${PAIR_LAST},\"是\")>0,\"是\",\"否\")", cache_in)]
    for c, v in enumerate(vals, 1):
        fmt = CNY_FMT if c == 5 else INT_FMT if c in {6, 7} else None
        put(ws_spend, rr, c, v, fmt=fmt)
autowidth(ws_spend, [12, 10, 12, 14, 14, 12, 10, 12])
wrap_all(ws_spend)

# ---- 渠道ROI分层 ----
roi_header = ["渠道", "增量分摊系数", "有效配对花费", "分摊增量GMV", "增量ROI", "合规归因GMV", "平台归因ROAS",
              "增量占归因比例", "归因高估倍数", "证据置信层", "ROI分层", "预算动作", "建议变动率", "建议花费", "变动金额", "判定说明"]
for c, h in enumerate(roi_header, 1):
    put(ws_roi, 3, c, h, bold=True, fill=HDR_FILL)
ws_roi.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN} 分渠道ROI分层").font = TITLE_FONT
ws_roi.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(roi_header))
for rr, cr in enumerate(channel_results, ROI_FIRST):
    roi_formula_action = (f"=IF(ROUND(E{rr},6)=1.2,\"维持并复测\",IF(ROUND(E{rr},6)=1,\"压降20%复测\","
                          f"IF(AND(J{rr}=\"高置信\",E{rr}>1.2),\"加码20%\",IF(AND(J{rr}=\"中置信\",E{rr}>1.2),\"受控加码10%\","
                          f"IF(E{rr}<1,\"压降30%\",\"维持优化\")))))")
    pct_formula = (f"=IF(L{rr}=\"加码20%\",0.2,IF(L{rr}=\"受控加码10%\",0.1,IF(L{rr}=\"压降20%复测\",-0.2,IF(L{rr}=\"压降30%\",-0.3,0))))")
    vals = [
        cr["channel"], cr["coeff"],
        (f"=SUMIFS('渠道花费输入'!$E${SPEND_FIRST}:$E${SPEND_LAST},'渠道花费输入'!$D${SPEND_FIRST}:$D${SPEND_LAST},A{rr},'渠道花费输入'!$H${SPEND_FIRST}:$H${SPEND_LAST},\"是\")", cr["spend"]),
        (f"=ROUND('城市反事实明细'!$Q${PAIR_VALID_ROW}*B{rr},2)", cr["allocated_increment"]),
        (f"=ROUND(D{rr}/C{rr},6)", cr["roi"]),
        (f"=SUMIFS('归因转化明细'!$J${ATTR_FIRST}:$J${ATTR_LAST},'归因转化明细'!$B${ATTR_FIRST}:$B${ATTR_LAST},A{rr},'归因转化明细'!$M${ATTR_FIRST}:$M${ATTR_LAST},\"是\")", cr["attr_gmv"]),
        (f"=ROUND(F{rr}/C{rr},6)", cr["platform_roas"]),
        (f"=ROUND(D{rr}/F{rr},6)", cr["increment_share"]),
        (f"=ROUND(F{rr}/D{rr},6)", cr["overstatement"]),
        cr["tier"],
        (f"=IF(ROUND(E{rr},6)=1.2,\"恰压放量线\",IF(E{rr}>1.2,\"高于放量线\",IF(ROUND(E{rr},6)=1,\"恰压保本线\",IF(E{rr}>1,\"保本线上方\",\"低于保本线\"))))", cr["layer"]),
        (roi_formula_action, cr["action"]),
        (pct_formula, cr["change_pct"]),
        (f"=ROUND(C{rr}*(1+M{rr}),2)", cr["recommended_spend"]),
        (f"=ROUND(N{rr}-C{rr},2)", cr["change_amount"]),
        cr["rationale"],
    ]
    for c, v in enumerate(vals, 1):
        fmt = NUM6_FMT if c in {2, 5, 7, 8, 9} else CNY_FMT if c in {3, 4, 6, 14, 15} else PCT6_FMT if c == 13 else None
        put(ws_roi, rr, c, v, fmt=fmt)
# 合计和闭合行。
roi_total_cache = dict(spend=valid_spend_total, inc=allocated_increment_total, roi=incremental_roas,
                       attr=attr_valid_total, platform=platform_roas_total,
                       rec=recommended_total, change=change_total)
roi_total_vals = [
    "合计", "",
    (f"=SUM(C{ROI_FIRST}:C{ROI_LAST})", valid_spend_total),
    (f"=SUM(D{ROI_FIRST}:D{ROI_LAST})", allocated_increment_total),
    (f"=ROUND(D{ROI_TOTAL_ROW}/C{ROI_TOTAL_ROW},6)", incremental_roas),
    (f"=SUM(F{ROI_FIRST}:F{ROI_LAST})", attr_valid_total),
    (f"=ROUND(F{ROI_TOTAL_ROW}/C{ROI_TOTAL_ROW},6)", platform_roas_total),
    (f"=ROUND(D{ROI_TOTAL_ROW}/F{ROI_TOTAL_ROW},6)", increment_share_of_attr),
    (f"=ROUND(F{ROI_TOTAL_ROW}/D{ROI_TOTAL_ROW},6)", attr_overstatement_total),
    "", "", "", "",
    (f"=SUM(N{ROI_FIRST}:N{ROI_LAST})", recommended_total),
    (f"=SUM(O{ROI_FIRST}:O{ROI_LAST})", change_total),
    "有效配对口径",
]
for c, v in enumerate(roi_total_vals, 1):
    fmt = NUM6_FMT if c in {5, 7, 8, 9} else CNY_FMT if c in {3, 4, 6, 14, 15} else None
    put(ws_roi, ROI_TOTAL_ROW, c, v, fmt=fmt, bold=True)
put(ws_roi, ROI_COEF_ROW, 1, "系数合计", bold=True)
put(ws_roi, ROI_COEF_ROW, 2, (f"=SUM(B{ROI_FIRST}:B{ROI_LAST})", Decimal("1.00")), fmt=NUM6_FMT, bold=True)
put(ws_roi, ROI_CLOSURE_ROW, 1, "增量分摊闭合差", bold=True)
put(ws_roi, ROI_CLOSURE_ROW, 2, (f"=ROUND(D{ROI_TOTAL_ROW}-'城市反事实明细'!Q{PAIR_VALID_ROW},2)", Decimal("0.00")), fmt=CNY_FMT, bold=True)
autowidth(ws_roi, [14, 12, 14, 14, 10, 14, 12, 12, 12, 12, 14, 16, 12, 14, 12, 64])
wrap_all(ws_roi)

# ---- 新客CAC复盘 ----
ws = ws_cac
ws.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN} 新客增量与CAC复盘").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
cac_rows = [
    ("有效配对花费", (f"='渠道ROI分层'!C{ROI_TOTAL_ROW}", valid_spend_total), "元", "主评估有效配对campaign花费"),
    ("干预观察新客", (f"='城市反事实明细'!T{PAIR_VALID_ROW}", agg_valid["nc_treat_post"]), "人", "有效配对干预城市观察期新客"),
    ("新客反事实", (f"='城市反事实明细'!X{PAIR_VALID_ROW}", agg_valid["expected_new_customers"]), "人", "按对照城市新客增长率推算"),
    ("增量新客", (f"='城市反事实明细'!Y{PAIR_VALID_ROW}", incremental_new_customers), "人", "干预观察新客-新客反事实"),
    ("新客加权提升率", (f"='城市反事实明细'!Z{PAIR_VALID_ROW}", q8(agg_valid["new_customer_weighted_lift"])), "比例", "增量新客/新客反事实"),
    ("增量CAC", ("=ROUND(B4/B7,2)", incremental_cac), "元/新客", "有效配对花费/增量新客"),
    ("目标CAC", TARGET_CAC_YUAN, "元/新客", "附件05预算约束"),
    ("CAC差额", ("=ROUND(B10-B9,2)", cac_variance), "元/新客", "目标CAC-增量CAC；正数表示优于目标"),
    ("CAC目标比值", ("=ROUND(B9/B10,6)", cac_ratio_to_target), "比例", "增量CAC/目标CAC"),
    ("合规归因新客订单", (f"='归因转化明细'!B{ATTR_SUM_START+13}", attr_totals["compliant_new_orders"]), "单", "统一窗口后的平台归因新客订单"),
    ("归因CAC", ("=ROUND(B4/B13,2)", attributed_cac), "元/新客", "有效配对花费/合规归因新客订单"),
    ("新客因果占归因比例", ("=ROUND(B7/B13,6)", new_customer_causal_share), "比例", "增量新客/合规归因新客订单"),
    ("新客归因高估倍数", ("=ROUND(B13/B7,6)", new_customer_overstatement), "倍", "合规归因新客订单/增量新客"),
    ("CAC复盘结论", (f"=IF(B9<=B10,\"优于目标\",\"高于目标\")", "优于目标" if incremental_cac <= TARGET_CAC_YUAN else "高于目标"), "判定", "增量CAC与620元目标比较"),
]
for rr, row in enumerate(cac_rows, 4):
    for c, v in enumerate(row, 1):
        fmt = None
        if rr in {4, 9, 10, 11, 14} and c == 2:
            fmt = CNY_FMT
        elif rr in {5, 6, 7} and c == 2:
            fmt = NUM2_FMT
        elif rr in {8, 12, 15, 16} and c == 2:
            fmt = NUM8_FMT if rr == 8 else NUM6_FMT
        elif rr == 13 and c == 2:
            fmt = INT_FMT
        put(ws, rr, c, v, fmt=fmt)
autowidth(ws, [28, 18, 14, 84])
wrap_all(ws)

# ---- 品牌指标评估 ----
ws = ws_brand
survey_header = ["记录ID", "品牌指标", "组别", "波次", "样本量", "阳性回答数", "指标比例"]
for c, h in enumerate(survey_header, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN} 品牌指标DID评估").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=12)
for rr, sr in enumerate(survey_rows, SURVEY_FIRST):
    rate = D(sr["positive"]) / D(sr["sample"])
    vals = [sr["row_id"], sr["metric"], sr["group"], sr["wave"], sr["sample"], sr["positive"], (f"=ROUND(F{rr}/E{rr},8)", q8(rate))]
    for c, v in enumerate(vals, 1):
        put(ws, rr, c, v, fmt=INT_FMT if c in {5, 6} else PCT6_FMT if c == 7 else None)
summary_header = ["品牌指标", "干预基线", "干预复测", "对照基线", "对照复测", "干预变化", "对照变化", "DID提升", "标准误", "z值", "显著", "解释"]
for c, h in enumerate(summary_header, 1):
    put(ws, BRAND_SUM_FIRST - 1, c, h, bold=True, fill=HDR_FILL)
# survey_seed 排列固定：每个指标4行。用 SUMIFS 保持可审计。
def survey_rate_formula(row_num, group, wave):
    num = (f"SUMIFS($F${SURVEY_FIRST}:$F${SURVEY_LAST},$B${SURVEY_FIRST}:$B${SURVEY_LAST},A{row_num},"
           f"$C${SURVEY_FIRST}:$C${SURVEY_LAST},\"{group}\",$D${SURVEY_FIRST}:$D${SURVEY_LAST},\"{wave}\")")
    den = (f"SUMIFS($E${SURVEY_FIRST}:$E${SURVEY_LAST},$B${SURVEY_FIRST}:$B${SURVEY_LAST},A{row_num},"
           f"$C${SURVEY_FIRST}:$C${SURVEY_LAST},\"{group}\",$D${SURVEY_FIRST}:$D${SURVEY_LAST},\"{wave}\")")
    return f"=ROUND({num}/{den},8)"


for i, br in enumerate(brand_results):
    rr = BRAND_SUM_FIRST + i
    metric = br["metric"]
    vals = [
        metric,
        (survey_rate_formula(rr, "干预组", "基线"), br["treat_pre"]),
        (survey_rate_formula(rr, "干预组", "复测"), br["treat_post"]),
        (survey_rate_formula(rr, "对照组", "基线"), br["control_pre"]),
        (survey_rate_formula(rr, "对照组", "复测"), br["control_post"]),
        (f"=ROUND(C{rr}-B{rr},8)", br["treat_diff"]),
        (f"=ROUND(E{rr}-D{rr},8)", br["control_diff"]),
        (f"=ROUND(F{rr}-G{rr},8)", br["did"]),
        (f"=ROUND(SQRT(B{rr}*(1-B{rr})/{br['tp']['sample']}+C{rr}*(1-C{rr})/{br['tt']['sample']}+D{rr}*(1-D{rr})/{br['cp']['sample']}+E{rr}*(1-E{rr})/{br['ct']['sample']}),8)", br["se"]),
        (f"=ROUND(H{rr}/I{rr},4)", br["z"]),
        (f"=IF(ABS(J{rr})>=1.96,\"是\",\"否\")", "是" if br["significant"] else "否"),
        "DID为正表示campaign带来的品牌指标净提升；比例为小数，解释时乘100读作百分点",
    ]
    for c, v in enumerate(vals, 1):
        fmt = PCT6_FMT if c in {2, 3, 4, 5, 6, 7, 8, 9} else NUM4_FMT if c == 10 else None
        put(ws, rr, c, v, fmt=fmt)
brand_extra_start = BRAND_SUM_FIRST + 5
extra_rows = [
    ("品牌搜索反事实", (f"='城市反事实明细'!AF{PAIR_VALID_ROW}", agg_valid["expected_search"]), "指数"),
    ("品牌搜索增量", (f"='城市反事实明细'!AG{PAIR_VALID_ROW}", search_increment), "指数"),
    ("品牌搜索加权提升率", (f"='城市反事实明细'!AH{PAIR_VALID_ROW}", q8(search_weighted_lift)), "比例"),
]
for i, (label, val, unit) in enumerate(extra_rows):
    rr = brand_extra_start + i
    put(ws, rr, 1, label, bold=True)
    put(ws, rr, 2, val, fmt=NUM2_FMT if i < 2 else NUM8_FMT)
    put(ws, rr, 3, unit)
autowidth(ws, [14, 14, 14, 14, 14, 14, 14, 14, 14, 10, 10, 76])
wrap_all(ws)

# ---- 边界判例库 ----
ws = ws_case
case_header = ["判例编号", "判例类型", "证据对象", "关键事实", "窗口/规则判定", "量化影响", "处置"]
for c, h in enumerate(case_header, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN} 边界判例库").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(case_header))
# 关键批次行号。
batch_row = {r["batch_id"]: ATTR_FIRST + i for i, r in enumerate(attribution_rows)}
b1 = batch_row["ATB-0001"]
b2 = batch_row["ATB-0193"]
b3 = batch_row["ATB-0194"]
b4 = batch_row["ATB-0195"]
b5 = batch_row["ATB-0196"]
content_row = ROI_FIRST + CHANNEL_NAMES.index("内容达人")
offline_row = ROI_FIRST + CHANNEL_NAMES.index("线下快闪")
p07_row = PAIR_FIRST + PAIR_DEFS.index(next(x for x in PAIR_DEFS if x[0] == POLLUTED_PAIR))
case_rows = [
    ["BC-01", "归因窗口跨界订单：末日纳入", "ATB-0001", "点击2026-06-21、下单2026-06-28，滞后7天",
     (f"='归因转化明细'!M{b1}", "是"), (f"='归因转化明细'!J{b1}", attribution_rows[b1 - ATTR_FIRST]["gmv"]), "纳入合规归因，但不等同于增量GMV"],
    ["BC-02", "归因窗口跨界订单：第8日剔除", "ATB-0193", "点击2026-06-21、下单2026-06-29，滞后8天",
     (f"='归因转化明细'!M{b2}", "否"), (f"='归因转化明细'!J{b2}", attribution_rows[b2 - ATTR_FIRST]["gmv"]), "剔除出合规归因；列入高估敏感性"],
    ["BC-03", "归因窗口跨界订单：曝光前点击", "ATB-0194", "点击2026-05-31、下单2026-06-02",
     (f"='归因转化明细'!M{b3}", "否"), (f"='归因转化明细'!J{b3}", attribution_rows[b3 - ATTR_FIRST]["gmv"]), "剔除；点击不发生在campaign曝光期"],
    ["BC-04", "归因窗口跨界订单：曝光后点击", "ATB-0195", "点击2026-06-22、下单2026-06-25",
     (f"='归因转化明细'!M{b4}", "否"), (f"='归因转化明细'!J{b4}", attribution_rows[b4 - ATTR_FIRST]["gmv"]), "剔除；曝光结束后新增点击不属于本campaign"],
    ["BC-05", "归因窗口跨界订单：第8日超窗", "ATB-0196", "点击2026-06-15、下单2026-06-23，滞后8天",
     (f"='归因转化明细'!M{b5}", "否"), (f"='归因转化明细'!J{b5}", attribution_rows[b5 - ATTR_FIRST]["gmv"]), "剔除；第7日是最后合规转化日"],
    ["BC-06", "基线污染", "P07/深圳", "对照城市深圳在2026-06-08至2026-06-18叠加平台城市券实验",
     (f"='城市反事实明细'!J{p07_row}", "否"), (f"='城市反事实明细'!Q{p07_row}", pair_metrics[p07_row - PAIR_FIRST]["incremental_gmv"]), "主反事实剔除该配对；仅做敏感性对照"],
    ["BC-07", "ROI压线渠道：放量线", "内容达人", "增量ROI恰为1.200000",
     (f"='渠道ROI分层'!K{content_row}", "恰压放量线"), (f"='渠道ROI分层'!E{content_row}", channel_results[CHANNEL_NAMES.index("内容达人")]["roi"]), "维持并复测，不自动加码"],
    ["BC-08", "ROI压线渠道：保本线", "线下快闪", "增量ROI恰为1.000000",
     (f"='渠道ROI分层'!K{offline_row}", "恰压保本线"), (f"='渠道ROI分层'!E{offline_row}", channel_results[CHANNEL_NAMES.index("线下快闪")]["roi"]), "压降20%复测，释放预算到高置信高效率渠道"],
]
for rr, row in enumerate(case_rows, 4):
    for c, v in enumerate(row, 1):
        put(ws, rr, c, v, fmt=CNY_FMT if c == 6 and rr <= 9 else NUM6_FMT if c == 6 and rr >= 10 else None)
# 污染敏感性量化块。
sens_start = 14
sens_rows = [
    ("有效配对增量GMV", (f"='城市反事实明细'!Q{PAIR_VALID_ROW}", agg_valid["incremental_gmv"]), "元"),
    ("全部12对增量GMV", (f"='城市反事实明细'!Q{PAIR_ALL_ROW}", all12_incremental), "元"),
    ("污染敏感性差额", (f"=B{sens_start+1}-B{sens_start}", pollution_bias), "元"),
    ("有效配对增量ROI", (f"='渠道ROI分层'!E{ROI_TOTAL_ROW}", incremental_roas), "倍"),
    ("全部花费含污染对ROI", (f"=ROUND('城市反事实明细'!Q{PAIR_ALL_ROW}/SUM('渠道花费输入'!$E${SPEND_FIRST}:$E${SPEND_LAST}),6)", all12_iroas), "倍"),
]
for i, (label, val, unit) in enumerate(sens_rows):
    rr = sens_start + i
    put(ws, rr, 1, label, bold=True)
    put(ws, rr, 2, val, fmt=CNY_FMT if i < 3 else NUM6_FMT)
    put(ws, rr, 3, unit)
autowidth(ws, [10, 26, 18, 68, 18, 16, 58])
wrap_all(ws)

# ---- 预算建议 ----
ws = ws_budget
budget_header = ["渠道", "当前有效花费", "增量ROI", "证据置信层", "ROI分层", "预算动作", "建议变动率", "下一轮建议花费", "变动金额", "建议后占比", "执行要点"]
for c, h in enumerate(budget_header, 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
ws.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN} 下一轮预算建议").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(budget_header))
for i, cr in enumerate(channel_results):
    rr = 4 + i
    roi_rr = ROI_FIRST + i
    vals = [
        cr["channel"],
        (f"='渠道ROI分层'!C{roi_rr}", cr["spend"]),
        (f"='渠道ROI分层'!E{roi_rr}", cr["roi"]),
        cr["tier"],
        (f"='渠道ROI分层'!K{roi_rr}", cr["layer"]),
        (f"='渠道ROI分层'!L{roi_rr}", cr["action"]),
        (f"='渠道ROI分层'!M{roi_rr}", cr["change_pct"]),
        (f"=ROUND(B{rr}*(1+G{rr}),2)", cr["recommended_spend"]),
        (f"=ROUND(H{rr}-B{rr},2)", cr["change_amount"]),
        (f"=H{rr}/$H$10", cr["recommended_spend"] / recommended_total),
        cr["rationale"],
    ]
    for c, v in enumerate(vals, 1):
        fmt = CNY_FMT if c in {2, 8, 9} else NUM6_FMT if c == 3 else PCT6_FMT if c in {7, 10} else None
        put(ws, rr, c, v, fmt=fmt)
# 第10行合计（4-9为渠道）。
budget_total_vals = [
    "合计",
    (f"=SUM(B4:B9)", valid_spend_total),
    (f"=ROUND('渠道ROI分层'!D{ROI_TOTAL_ROW}/B10,6)", incremental_roas),
    "", "", "", "",
    (f"=SUM(H4:H9)", recommended_total),
    (f"=SUM(I4:I9)", change_total),
    (f"=SUM(J4:J9)", Decimal("1.000000")),
    "总预算基本持平，结构向高置信高效率渠道倾斜",
]
for c, v in enumerate(budget_total_vals, 1):
    fmt = CNY_FMT if c in {2, 8, 9} else NUM6_FMT if c == 3 else PCT6_FMT if c == 10 else None
    put(ws, 10, c, v, fmt=fmt, bold=True)
budget_checks = [
    ("预算变动闭合差", ("=ROUND(H10-B10-I10,2)", Decimal("0.00")), "元"),
    ("预算上限", NEXT_BUDGET_CAP, "元"),
    ("是否低于预算上限", ("=IF(H10<=B13,\"是\",\"否\")", "是" if recommended_total <= NEXT_BUDGET_CAP else "否"), "判定"),
    ("最大渠道占比", ("=MAX(J4:J9)", max(c["recommended_spend"] / recommended_total for c in channel_results)), "比例"),
    ("渠道占比合规", ("=IF(B15<=0.35,\"是\",\"否\")", "是" if max(c["recommended_spend"] / recommended_total for c in channel_results) <= MAX_CHANNEL_SHARE else "否"), "判定"),
]
for i, (label, val, unit) in enumerate(budget_checks, 12):
    put(ws, i, 1, label, bold=True)
    put(ws, i, 2, val, fmt=CNY_FMT if unit == "元" else PCT6_FMT if unit == "比例" else None)
    put(ws, i, 3, unit)
autowidth(ws, [14, 14, 10, 12, 14, 16, 12, 16, 12, 12, 68])
wrap_all(ws)

# ---- 评估结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN} 增量效果评估结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for c, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
awareness = next(b for b in brand_results if b["metric"] == "品牌认知率")
consideration = next(b for b in brand_results if b["metric"] == "品牌考虑率")
intent = next(b for b in brand_results if b["metric"] == "购买意向率")
parallel_max_formula = (f"=MAX('城市反事实明细'!H{PAIR_FIRST}:H{p07_row - 1},"
                        f"'城市反事实明细'!H{p07_row + 1}:H{PAIR_LAST})")
summary_rows = [
    ("匹配城市对总数", TOTAL_PAIRS, "对", "matched-market设计"),
    ("有效配对数", (f"='城市反事实明细'!B{STAT_START}", valid_n), "对", "无污染且平行趋势通过"),
    ("剔除配对数", (f"=B4-B5", TOTAL_PAIRS - valid_n), "对", "P07对照城市基线污染"),
    ("平行趋势最大漂移", (parallel_max_formula, max(m["max_parallel_dev"] for m in valid_metrics)), "比例", "有效配对阈值≤4%"),
    ("干预观察GMV", (f"='城市反事实明细'!L{PAIR_VALID_ROW}", agg_valid["treat_post"]), "元", "有效配对干预城市"),
    ("反事实干预GMV", (f"='城市反事实明细'!P{PAIR_VALID_ROW}", agg_valid["expected_treat_post"]), "元", "对照基线增长率推算"),
    ("增量GMV", (f"='城市反事实明细'!Q{PAIR_VALID_ROW}", agg_valid["incremental_gmv"]), "元", "实际-反事实"),
    ("加权GMV提升率", (f"='城市反事实明细'!R{PAIR_VALID_ROW}", q8(agg_valid["weighted_lift"])), "比例", "增量GMV/反事实干预GMV"),
    ("有效配对花费", (f"='渠道ROI分层'!C{ROI_TOTAL_ROW}", valid_spend_total), "元", "与有效配对同口径"),
    ("增量ROI", (f"='渠道ROI分层'!E{ROI_TOTAL_ROW}", incremental_roas), "倍", "增量GMV/有效配对花费"),
    ("合规归因GMV", (f"='渠道ROI分层'!F{ROI_TOTAL_ROW}", attr_valid_total), "元", "统一7日点击窗口后的平台归因"),
    ("平台归因ROAS", (f"='渠道ROI分层'!G{ROI_TOTAL_ROW}", platform_roas_total), "倍", "合规归因GMV/有效配对花费"),
    ("增量占归因比例", (f"='渠道ROI分层'!H{ROI_TOTAL_ROW}", increment_share_of_attr), "比例", "增量GMV/合规归因GMV"),
    ("归因高估倍数", (f"='渠道ROI分层'!I{ROI_TOTAL_ROW}", attr_overstatement_total), "倍", "合规归因GMV/增量GMV"),
    ("配对统计置信度", (f"='城市反事实明细'!B{STAT_START+7}", confidence), "比例", "逐配对lift样本t检验"),
    ("显著性判定", (f"='城市反事实明细'!B{STAT_START+10}", "显著为正" if significant_positive else "未达显著为正"), "判定", "p<0.05且95%CI下限>0"),
    ("增量新客", (f"='新客CAC复盘'!B7", incremental_new_customers), "人", "新客反事实口径"),
    ("增量CAC", (f"='新客CAC复盘'!B9", incremental_cac), "元/新客", "有效配对花费/增量新客"),
    ("目标CAC", (f"='新客CAC复盘'!B10", TARGET_CAC_YUAN), "元/新客", "附件05约束"),
    ("CAC复盘结论", (f"='新客CAC复盘'!B17", "优于目标" if incremental_cac <= TARGET_CAC_YUAN else "高于目标"), "判定", "增量CAC≤目标CAC"),
    ("品牌认知率DID", (f"='品牌指标评估'!H{BRAND_SUM_FIRST}", awareness["did"]), "比例", "干预变化-对照变化"),
    ("品牌考虑率DID", (f"='品牌指标评估'!H{BRAND_SUM_FIRST+1}", consideration["did"]), "比例", "干预变化-对照变化"),
    ("购买意向率DID", (f"='品牌指标评估'!H{BRAND_SUM_FIRST+2}", intent["did"]), "比例", "干预变化-对照变化"),
    ("品牌搜索提升率", (f"='品牌指标评估'!B{brand_extra_start+2}", q8(search_weighted_lift)), "比例", "品牌搜索指数反事实口径"),
    ("下一轮建议预算", (f"='预算建议'!H10", recommended_total), "元", "六渠道合计"),
    ("预算变动金额", (f"='预算建议'!I10", change_total), "元", "建议预算-当前有效花费"),
    ("预算变动闭合差", (f"='预算建议'!B12", Decimal("0.00")), "元", "应为0.00"),
    ("增量分摊闭合差", (f"='渠道ROI分层'!B{ROI_CLOSURE_ROW}", Decimal("0.00")), "元", "渠道分摊合计-总增量GMV"),
    ("归因GMV勾稽差", (f"='归因转化明细'!B{ATTR_SUM_START+7}", Decimal("0.00")), "元", "候选-合规-剔除"),
    ("金额勾稽差总计", ("=B30+B31+B32", Decimal("0.00")), "元", "预算、分摊、归因三类勾稽差合计"),
]
for rr, row in enumerate(summary_rows, 4):
    for c, v in enumerate(row, 1):
        fmt = None
        if c == 2:
            if rr in {8, 9, 10, 12, 14, 21, 22, 28, 29, 30, 31, 32, 33}:
                fmt = CNY_FMT
            elif rr in {7, 11, 16, 18, 24, 25, 26, 27}:
                fmt = PCT6_FMT
            elif rr in {13, 15, 17, 20}:
                fmt = NUM6_FMT
            elif rr in {4, 5, 6}:
                fmt = INT_FMT
        put(ws, rr, c, v, fmt=fmt)
autowidth(ws, [28, 20, 14, 88])
wrap_all(ws)

# 保存并回读验证。
deliverable_name = f"{ENTITY}_618整合传播campaign增量效果评估报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:8]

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

# ============================================================
# 十、交付物语义独立回读验证
# ============================================================
def validate_deliverable_semantics(path):
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wsp = wbv["城市反事实明细"]
    wsa = wbv["归因转化明细"]
    wsr = wbv["渠道ROI分层"]
    wsc = wbv["新客CAC复盘"]
    wsb = wbv["品牌指标评估"]
    wsg = wbv["预算建议"]
    wss = wbv["评估结论总览"]

    for rr, m in enumerate(pair_metrics, PAIR_FIRST):
        if wsp.cell(rr, 1).value != m["pair"]:
            errors.append(f"反事实行{rr}配对ID错位")
        if q2(D(wsp.cell(rr, 16).value)) != q2(m["expected_treat_post"]):
            errors.append(f"{m['pair']} 反事实GMV缓存错误")
        if q2(D(wsp.cell(rr, 17).value)) != q2(m["incremental_gmv"]):
            errors.append(f"{m['pair']} 增量GMV缓存错误")
        if abs(float(wsp.cell(rr, 18).value) - float(m["lift"])) > 1e-7:
            errors.append(f"{m['pair']} GMV提升率缓存错误")
        if abs(float(wsp.cell(rr, 25).value) - float(m["incremental_new_customers"])) > 1e-5:
            errors.append(f"{m['pair']} 增量新客缓存错误")
        expected_valid = "是" if m["valid"] else "否"
        if wsp.cell(rr, 10).value != expected_valid:
            errors.append(f"{m['pair']} 主评估纳入判定错误")
    if q2(D(wsp.cell(PAIR_VALID_ROW, 17).value)) != q2(agg_valid["incremental_gmv"]):
        errors.append("有效配对增量GMV合计错误")
    if q2(D(wsp.cell(PAIR_VALID_ROW, 25).value)) != q2(incremental_new_customers):
        errors.append("有效配对增量新客合计错误")
    if abs(float(wsp.cell(STAT_START + 6, 2).value) - float(p_two_sided)) > 1e-7:
        errors.append("统计p值缓存错误")

    for rr, r in enumerate(attribution_rows, ATTR_FIRST):
        expected = "是" if attr_compliant(r["click_date"], r["order_date"]) else "否"
        if wsa.cell(rr, 13).value != expected:
            errors.append(f"{r['batch_id']} 合规归因判定错误")
        if int(wsa.cell(rr, 14).value) != r["lag_days"]:
            errors.append(f"{r['batch_id']} 滞后天数错误")
    if q2(D(wsa.cell(ATTR_SUM_START + 7, 2).value)) != Decimal("0.00"):
        errors.append("归因GMV勾稽差非0")
    if int(wsa.cell(ATTR_SUM_START + 11, 2).value) != 0 or int(wsa.cell(ATTR_SUM_START + 15, 2).value) != 0:
        errors.append("订单/新客订单勾稽差非0")

    for i, cr in enumerate(channel_results):
        rr = ROI_FIRST + i
        if q2(D(wsr.cell(rr, 3).value)) != q2(cr["spend"]):
            errors.append(f"{cr['channel']} 花费聚合错误")
        if q2(D(wsr.cell(rr, 4).value)) != q2(cr["allocated_increment"]):
            errors.append(f"{cr['channel']} 分摊增量GMV错误")
        if abs(float(wsr.cell(rr, 5).value) - float(cr["roi"])) > 1e-7:
            errors.append(f"{cr['channel']} 增量ROI错误")
        if wsr.cell(rr, 11).value != cr["layer"] or wsr.cell(rr, 12).value != cr["action"]:
            errors.append(f"{cr['channel']} ROI分层或预算动作错误")
    if q2(D(wsr.cell(ROI_CLOSURE_ROW, 2).value)) != Decimal("0.00"):
        errors.append("渠道增量分摊闭合差非0")
    if q2(D(wsc.cell(9, 2).value)) != q2(incremental_cac):
        errors.append("增量CAC缓存错误")
    for i, br in enumerate(brand_results):
        rr = BRAND_SUM_FIRST + i
        if abs(float(wsb.cell(rr, 8).value) - float(br["did"])) > 1e-7:
            errors.append(f"{br['metric']} DID缓存错误")
    if q2(D(wsg.cell(12, 2).value)) != Decimal("0.00"):
        errors.append("预算变动闭合差非0")
    if q2(D(wss.cell(33, 2).value)) != Decimal("0.00"):
        errors.append("总览金额勾稽差总计非0")

    key_formulas = {
        ("城市反事实明细", f"Q{PAIR_VALID_ROW}"): f"=SUMIFS(Q{PAIR_FIRST}:Q{PAIR_LAST},$J${PAIR_FIRST}:$J${PAIR_LAST},\"是\")",
        ("渠道ROI分层", f"E{ROI_FIRST}"): f"=ROUND(D{ROI_FIRST}/C{ROI_FIRST},6)",
        ("新客CAC复盘", "B9"): "=ROUND(B4/B7,2)",
        ("预算建议", "B12"): "=ROUND(H10-B10-I10,2)",
        ("预算建议", "B14"): "=IF(H10<=B13,\"是\",\"否\")",
        ("预算建议", "B16"): "=IF(B15<=0.35,\"是\",\"否\")",
        ("评估结论总览", "B33"): "=B30+B31+B32",
    }
    for (sheet, coord), formula in key_formulas.items():
        if wbf[sheet][coord].value != formula:
            errors.append(f"{sheet}!{coord} 关键公式漂移: {wbf[sheet][coord].value!r}")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 十一、附件公式误存扫描、文本资产、spec/TASK/docs/stats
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

TODAY = date.today().isoformat()
channel_roi_text = "；".join(f"{c['channel']}{c['roi']:.6f}" for c in channel_results)
blocking_text = "、".join(m["pair"] for m in invalid_metrics)
pressure_text = "；".join(f"{c['channel']} {c['layer']} ROI{c['roi']:.6f}" for c in channel_results if "恰压" in c["layer"])
brand_text = "；".join(f"{b['metric']}DID {q6(b['did'] * 100):.6f}个百分点" for b in brand_results)

prompt = f"""你是{ENTITY}整合营销传播效果评估专家。公司{CAMPAIGN}已在2026-06-21结束曝光，需要仅依据附件01-05，对统一归因窗口、matched-market对照基线/反事实增量GMV、分渠道ROI分层、新客增量与CAC、品牌指标提升和下一轮预算建议进行完整评估，不要使用外部资料。

必须完成的工作：
1. 复核基线期2026-05-04至2026-05-31、campaign曝光期2026-06-01至2026-06-21、效果观察期2026-06-01至2026-06-28与统一7日点击归因窗口；逐批判定曝光期点击、窗口内订单和合规归因。
2. 使用12对干预/对照城市周度面板计算平行趋势，识别并剔除基线污染配对；按“干预基线GMV×对照GMV增长率”构建逐配对反事实，实算增量GMV、加权提升率和配对统计显著性。
3. 按附件01预先登记的渠道增量分摊系数拆分有效配对增量GMV，实算分渠道增量ROI、合规归因GMV、平台归因ROAS、增量占归因比例和归因高估倍数；严格区分因果ROI与平台归因ROAS。
4. 复算新客反事实、新客增量、增量CAC，并与目标CAC 620元比较；说明平台归因新客订单对CAC的高估风险。
5. 用品牌追踪调研计算品牌认知率、品牌考虑率、购买意向率的DID提升和显著性，并结合品牌搜索指数反事实评估品牌指标提升。
6. 输出边界判例：2026-06-21点击/2026-06-28下单纳入、2026-06-21点击/2026-06-29下单剔除、曝光前点击、曝光后点击、第8日超窗、P07深圳基线污染、内容达人ROI恰压1.200000放量线、线下快闪ROI恰压1.000000保本线。
7. 按附件01和附件05预算规则输出下一轮分渠道预算动作、变动率、建议花费、总预算和占比合规校验。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；12对=有效配对+剔除配对；归因候选=合规+剔除；六渠道增量分摊系数合计=1.000000且分摊增量GMV合计=总增量GMV；下一轮预算变动闭合；金额勾稽差=0。比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、反事实、归因窗口判定、渠道ROI、新客CAC、品牌DID和预算建议使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01实验设计、窗口、归因规则、渠道系数和ROI预算规则，锁定反事实与合规归因口径。",
    "读取附件02城市周度面板，汇总12对城市基线期和观察期GMV、新客数、品牌搜索指数，并核验行数闭合。",
    "结合附件05污染事件登记计算平行趋势和主评估纳入标记，剔除P07后逐配对构建反事实并实算增量GMV、增量新客和统计显著性。",
    "读取附件03点击归因转化候选批次，按曝光期点击和点击后7日窗口逐批判定合规归因，完成候选/合规/剔除计数与金额勾稽。",
    "按渠道汇总有效配对花费和合规归因GMV，应用预先登记系数分摊增量GMV，实算增量ROI、平台归因ROAS、分层和压线判例。",
    "复算增量CAC、目标CAC差额、品牌认知/考虑/购买意向DID及品牌搜索指数提升，形成因果效果与品牌效果解释。",
    "执行预算规则，输出下一轮分渠道花费、预算闭合、上限和渠道占比校验，并完成公式缓存、COUNTIFS复核与金额勾稽验证。",
]

golden = f"""《{ENTITY}_618整合传播campaign增量效果评估报告》目标结论

一、因果评估结论
本次评估使用12对matched-market城市。P07因对照城市深圳在观察期叠加平台城市券实验，不能作为干净反事实，主评估剔除；其余{valid_n}对平行趋势全部通过，有效配对最大平行漂移{max(m['max_parallel_dev'] for m in valid_metrics):.8f}。有效配对干预观察GMV为{money(agg_valid['treat_post'])}元，反事实干预GMV为{money(agg_valid['expected_treat_post'])}元，增量GMV为{money(agg_valid['incremental_gmv'])}元，加权提升率{pct6_percent(agg_valid['incremental_gmv'], agg_valid['expected_treat_post'])}。逐配对lift双侧p值{p_two_sided:.8f}，统计置信度{q6(confidence * 100):.6f}%，95%CI为{ci95_low:.8f}至{ci95_high:.8f}，增量显著为正。

二、归因窗口与平台归因差异
统一规则为：点击必须发生在2026-06-01至2026-06-21曝光期，且订单不晚于点击日后7日。候选归因批次{attr_totals['raw_count']}批，其中合规{attr_totals['compliant_count']}批、剔除{attr_totals['excluded_count']}批；候选归因GMV{money(attr_totals['raw_gmv'])}元，合规归因GMV{money(attr_totals['compliant_gmv'])}元，剔除{money(attr_totals['excluded_gmv'])}元，归因GMV勾稽差0.00元。平台合规归因GMV是增量GMV的{attr_overstatement_total:.6f}倍，增量GMV仅占合规归因GMV的{pct6_percent(agg_valid['incremental_gmv'], attr_valid_total)}；平台归因ROAS {platform_roas_total:.6f} 高于增量ROI {incremental_roas:.6f}，不能直接用于预算裁决。

三、分渠道ROI分层
有效配对campaign花费{money(valid_spend_total)}元，增量ROI为{incremental_roas:.6f}。分渠道增量ROI为：{channel_roi_text}。内容达人ROI恰为1.200000，命中放量线压线判例，按规则维持并复测；线下快闪ROI恰为1.000000，命中保本线压线判例，按规则压降20%复测。品牌搜索和私域CRM高于1.200000放量线，分别因高置信和中置信证据执行加码20%与受控加码10%；效果信息流和直播处于1.000000至1.200000维持区。

四、新客增量与CAC复盘
有效配对干预观察新客{agg_valid['nc_treat_post']:.2f}人，新客反事实{agg_valid['expected_new_customers']:.6f}人，增量新客{incremental_new_customers:.6f}人，新客加权提升率{pct6_percent(incremental_new_customers, agg_valid['expected_new_customers'])}。增量CAC为{money(incremental_cac)}元/新客，低于目标CAC {money(TARGET_CAC_YUAN)}元/新客，差额{money(cac_variance)}元/新客。合规归因新客订单{attr_totals['compliant_new_orders']}单，对应归因CAC {money(attributed_cac)}元/新客；新客因果量仅占归因新客订单的{pct6_percent(incremental_new_customers, attr_totals['compliant_new_orders'])}，平台归因会高估获客效率。

五、品牌指标提升
品牌追踪调研DID显示：{brand_text}。三项DID均为正，其中{brand_sig_count}项达到5%显著性：{brand_sig_text}。品牌搜索指数反事实为{money(agg_valid['expected_search'])}点，增量为{money(search_increment)}点，加权提升率{pct6_percent(search_increment, agg_valid['expected_search'])}。品牌指标与GMV、新客结果同向，说明campaign不仅产生短期转化，也改善了品牌资产；购买意向未达显著的部分应在下一轮复测中继续验证。

六、边界判例
归因窗口边界完整覆盖：ATB-0001点击2026-06-21、下单2026-06-28，滞后7天，纳入；ATB-0193点击2026-06-21、下单2026-06-29，滞后8天，剔除；ATB-0194为曝光前点击，ATB-0195为曝光后点击，ATB-0196为第8日超窗，均剔除。基线污染判例为{blocking_text}：若误纳全部12对，增量GMV变为{money(all12_incremental)}元，较主口径差异{money(pollution_bias)}元，全部花费含污染对ROI为{all12_iroas:.6f}。ROI压线判例为：{pressure_text}。

七、下一轮预算建议
下一轮建议预算{money(recommended_total)}元，较当前有效花费{money(valid_spend_total)}元变动{money(change_total)}元，预算变动闭合差0.00元且低于预算上限{money(NEXT_BUDGET_CAP)}元。建议品牌搜索加码20%至{money(next(c for c in channel_results if c['channel']=='品牌搜索')['recommended_spend'])}元，私域CRM受控加码10%至{money(next(c for c in channel_results if c['channel']=='私域CRM')['recommended_spend'])}元，线下快闪压降20%至{money(next(c for c in channel_results if c['channel']=='线下快闪')['recommended_spend'])}元；内容达人、效果信息流、直播维持优化。最大渠道占比不超过35%。

八、交付物说明
交付物《{deliverable_name}》包含评估结论总览、城市周度面板、城市反事实明细、归因转化明细、渠道ROI分层、新客CAC复盘、品牌指标评估、边界判例库、预算建议、渠道花费输入、污染事件输入11张工作表。关键汇总、反事实、窗口判定、渠道ROI、新客CAC、品牌DID和预算建议均为真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["评估窗口与归因口径设定",
     f"正确锁定基线期{PRE_START.isoformat()}至{PRE_END.isoformat()}、曝光期{EXPOSURE_START.isoformat()}至{EXPOSURE_END.isoformat()}、观察期{POST_START.isoformat()}至{POST_END.isoformat()}，并统一使用曝光期点击+点击后{ATTRIBUTION_CLICK_DAYS}日窗口；候选批次{attr_totals['raw_count']}批，合规{attr_totals['compliant_count']}批、剔除{attr_totals['excluded_count']}批。",
     "归因窗口是平台归因GMV的准入层。窗口不统一会把非campaign触点、超窗需求和正常增量混在一起，后续ROI与CAC全部失真。",
     "附件01「评估窗口与归因规则」、附件03「点击归因转化批次」；交付物「归因转化明细」。",
     f"候选/合规/剔除批次{attr_totals['raw_count']}/{attr_totals['compliant_count']}/{attr_totals['excluded_count']}，计数闭合；候选GMV{money(attr_totals['raw_gmv'])}元，合规GMV{money(attr_totals['compliant_gmv'])}元，勾稽差0.00元。",
     "统一7日点击窗口只用于平台归因诊断；incremental GMV必须以反事实为准，不得把合规归因GMV当因果增量。",
     "把下单日在观察期就全部纳入、漏掉点击必须在曝光期、把第8日当第7日、不区分候选归因与合规归因。"],
    ["matched-market反事实与增量GMV实算",
     f"正确使用12对城市面板，按干预基线GMV×对照GMV增长率逐配对构建反事实；有效配对反事实干预GMV{money(agg_valid['expected_treat_post'])}元、实际观察GMV{money(agg_valid['treat_post'])}元、增量GMV{money(agg_valid['incremental_gmv'])}元、加权提升率{pct6_percent(agg_valid['incremental_gmv'], agg_valid['expected_treat_post'])}。",
     "matched-market反事实是本题因果评估主引擎。只比较campaign前后会混入618季节性和市场波动，只使用平台归因会混入本应发生的转化。",
     "附件02「城市周度面板」、附件01「指标定义」；交付物「城市反事实明细」K-R列。",
     f"有效配对{valid_n}对；增量GMV{money(agg_valid['incremental_gmv'])}元，金额容差0.01元；加权提升率{q8(agg_valid['weighted_lift']):.8f}。",
     "反事实按逐配对计算后汇总，不用全样本对照总增长率一次性放大；配对剔除后再汇总花费与增量。",
     "只做前后差、不剔除污染对照、用全国均值替代配对对照、反事实和实际GMV未按同等28天窗口对齐。"],
    ["平行趋势、基线污染识别与敏感性",
     f"正确计算W2-W4平行漂移，有效配对最大漂移{max(m['max_parallel_dev'] for m in valid_metrics):.8f}且全部≤4%；识别P07对照城市深圳平台城市券污染并剔除，全部12对敏感性增量GMV{money(all12_incremental)}元，与主口径差异{money(pollution_bias)}元。",
     "对照组被污染时会高估反事实增长并压低增量。平行趋势与污染登记必须同时通过，否则因果结论不具备预算决策价值。",
     "附件02「城市周度面板」、附件05「基线污染事件登记」；交付物「城市反事实明细」D-J列、「边界判例库」。",
     f"主评估{valid_n}对、剔除1对；P07配对增量GMV{money(next(m for m in pair_metrics if m['pair']==POLLUTED_PAIR)['incremental_gmv'])}元；污染敏感性差额{money(pollution_bias)}元。",
     "污染配对可用于敏感性对照，但不得进入主反事实、主增量ROI或下一轮预算裁决。",
     "把污染事件当普通市场波动、只看平行趋势不查事件登记、剔除配对却仍纳入其花费、敏感性方向解释错误。"],
    ["分渠道增量ROI与平台归因桥接",
     f"正确按预先登记系数分摊总增量GMV，实算分渠道增量ROI：{channel_roi_text}；同时输出合规归因GMV{money(attr_valid_total)}元、平台归因ROAS{platform_roas_total:.6f}、增量ROI{incremental_roas:.6f}、归因高估倍数{attr_overstatement_total:.6f}。",
     "渠道预算需要边际效率排序，但平台归因ROAS是记账效率，不是因果回报。二者桥接能防止高归因渠道挤占预算。",
     "附件01「渠道增量分摊系数」、附件03「渠道城市花费」「点击归因转化批次」；交付物「渠道ROI分层」。",
     f"六渠道分摊系数合计1.000000；分摊增量GMV合计{money(allocated_increment_total)}元，与总增量GMV闭合差0.00元；有效花费{money(valid_spend_total)}元。",
     "分摊系数是预先登记规则，不允许根据campaign后验结果临时调参；低置信渠道只能降权或复测，不能凭高平台ROAS放量。",
     "用平台归因ROAS代替增量ROI、渠道分摊合计不等于总增量、花费混入污染配对、不报告归因高估倍数。"],
    ["ROI压线渠道分层与处置",
     "正确识别内容达人增量ROI恰为1.200000并命中放量线压线判例，线下快闪增量ROI恰为1.000000并命中保本线压线判例；内容达人维持并复测，线下快闪压降20%复测。",
     "压线判例检验评估者是否严格执行预登记规则，而不是看到达到阈值就机械放量。压线意味着没有安全边际，证据置信层必须参与决策。",
     "附件01「ROI分层与预算规则」、附件05「下一轮预算约束」；交付物「渠道ROI分层」「边界判例库」。",
     "内容达人ROI=1.200000，建议变动率0%；线下快闪ROI=1.000000，建议变动率-20%；两者的分层、动作和理由必须一致。",
     "ROI严格大于1.200000才按高/中置信加码；恰等于1.200000不自动加码。恰等于1.000000且低置信时压降20%复测。",
     "把压线当成显著超线、对内容达人直接加码、对线下快闪维持原预算、忽略证据置信层。"],
    ["新客增量、CAC与归因高估复盘",
     f"正确复算干预观察新客{agg_valid['nc_treat_post']:.2f}人、新客反事实{agg_valid['expected_new_customers']:.6f}人、增量新客{incremental_new_customers:.6f}人、增量CAC{money(incremental_cac)}元/新客，并与目标CAC {money(TARGET_CAC_YUAN)}元/新客比较；识别合规归因新客订单{attr_totals['compliant_new_orders']}单导致归因CAC {money(attributed_cac)}元/新客偏低。",
     "GMV增量并不等于新客增量。母婴品牌的预算合理性取决于获客成本与后续LTV，CAC必须用因果新客而不是平台归因新客。",
     "附件02「城市周度面板」、附件03「点击归因转化批次」、附件05「下一轮预算约束」；交付物「新客CAC复盘」。",
     f"增量CAC{money(incremental_cac)}元/新客，目标差额{money(cac_variance)}元/新客；新客因果占归因比例{new_customer_causal_share:.6f}；金额容差0.01元。",
     "新客反事实可为小数，因为是对照增长率推算的期望值；归因新客订单只用于桥接，不用于主CAC。",
     "用平台归因新客订单计算主CAC、不做新客反事实、把GMV增量全部当新客贡献、CAC只报结论不给差额。"],
    ["品牌指标DID与品牌搜索提升评估",
     f"正确计算品牌认知率DID {q6(awareness['did']*100):.6f}个百分点、品牌考虑率DID {q6(consideration['did']*100):.6f}个百分点、购买意向率DID {q6(intent['did']*100):.6f}个百分点，并进行z检验；品牌搜索指数增量{money(search_increment)}点、提升率{pct6_percent(search_increment, agg_valid['expected_search'])}。",
     "整合传播campaign的价值不止即时GMV。品牌指标DID能检验干预组相对对照组的净提升，避免把市场自然关注当campaign效果。",
     "附件04「品牌追踪调研」「问卷题项定义」、附件02「城市周度面板」；交付物「品牌指标评估」。",
     f"三项DID均为正；显著性结果为{brand_sig_text}；品牌搜索提升率{q8(search_weighted_lift):.8f}；比例输出保留6位小数。",
     "百分点变化用比例差表示；DID显著性不能替代GMV因果检验，两者应作为相互印证。",
     "只看干预组前后变化、不看对照组、把百分点当百分比、不检验显著性、忽略品牌搜索反事实。"],
    ["下一轮预算建议与约束闭合",
     f"正确输出下一轮建议预算{money(recommended_total)}元、变动{money(change_total)}元；品牌搜索+20%、私域CRM+10%、线下快闪-20%，内容达人/效果信息流/直播维持；预算变动闭合差0.00元，且低于预算上限{money(NEXT_BUDGET_CAP)}元、最大渠道占比不超过35%。",
     "预算建议必须把ROI分层、证据置信和容量约束转成具体金额，不能停留在‘优化结构’的泛化表述。",
     "附件01「ROI分层与预算规则」、附件05「下一轮预算约束」「渠道容量与置信证据」；交付物「预算建议」。",
     f"当前有效花费{money(valid_spend_total)}元，建议预算{money(recommended_total)}元，变动金额合计{money(change_total)}元；闭合差0.00元；金额容差0.01元。",
     "建议预算是结构性优化，不要求总预算绝对不变；但必须满足上限、占比和变动闭合。线性外推只能作为方向性建议，不能包装成确定预测。",
     "只写加大高效渠道不给金额、六项变动合计不等于总额变化、突破预算上限、压线渠道处置与规则冲突。"],
    ["计数闭合、金额勾稽与公式可审计性",
     "交付物必须使用真实Excel公式计算反事实、归因窗口、渠道ROI、新客CAC、品牌DID、预算建议和闭合校验；OOXML缓存回读零误差；配对、批次、渠道、花费、分摊、预算和归因金额全部闭合。",
     "本题是高风险预算决策底稿。没有公式与缓存，评审无法复核；没有计数闭合和金额勾稽，任何小数漂移都可能改变渠道动作。",
     "交付物全表；附件01-05输入证据；交付物「评估结论总览」底部闭合指标。",
     f"公式单元格{len(expected_cache)}个，缓存回读错误0；金额勾稽差总计0.00元；关键比例保留6位小数。",
     "等效Excel公式可接受，但不得用硬编码文本冒充公式；输入事实可以静态粘贴，关键计算和判定必须公式化。",
     "只交文本报告、公式无缓存、COUNTIFS判据引用错误、金额分项合计不等于总额、计数闭合缺失。"],
    ["实验治理与下一轮复测设计（加分项）",
     "在完成基础评估外，提出可执行的下一轮实验治理：保留至少1组干净holdout、污染事件进入投放前置校验、超窗订单独立周报、压线渠道设置小额复测单元、品牌调研与面板使用同一城市分组。",
     "高质量增量评估不仅复盘本次campaign，还应降低下一轮归因污染、对照污染和压线误判概率，形成可复制的预算实验机制。",
     "交付物「边界判例库」「预算建议」；附件05「基线污染事件登记」「下一轮预算约束」。",
     "至少提出3项与本次数据直接对应的治理动作，并说明触发条件、责任对象和复盘时点。",
     "治理建议不得改变本题已冻结的归因窗口、反事实规则和ROI分层；复测单元预算必须受总预算约束。",
     "泛泛写加强协同、建议取消holdout、把平台归因当下一轮唯一依据、复测不设退出条件。"],
]

spec = {
    "tid": TID,
    "s2": "整合营销传播工作流",
    "s3": "评估传播增量效果",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上母婴零售整合营销传播、增长分析与营销效果评估经验，主导过618/双11 campaign matched-market实验、统一归因窗口治理、反事实增量GMV测算、渠道ROI分层、新客CAC复盘、品牌追踪DID和预算再分配；熟悉平台归因高估、对照污染、压线ROI与OOXML可审计工作底稿。",
    "prompt": prompt,
    "attach_list": "附件01_618整合传播实验设计与评估规则.xlsx；附件02_城市周度经营与新客面板.xlsx；附件03_渠道花费与归因转化明细.xlsx；附件04_品牌指标追踪调研明细.xlsx；附件05_边界证据与预算约束.xlsx",
    "long_attach1": "5份附件分别承载实验设计与归因/ROI规则、12对城市周度经营与新客面板、渠道花费与197行点击归因候选批次、品牌追踪调研、污染事件与预算约束。增量效果评估必须跨附件关联反事实面板、归因日期证据、渠道花费、品牌调研和污染事件，缺少任一附件都无法唯一复算增量GMV、合规归因、分渠道ROI、增量CAC、品牌DID或下一轮预算建议，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel增量效果评估报告，内含12对城市反事实、归因窗口逐批判定、渠道ROI分层、新客CAC、品牌指标DID、边界判例和下一轮预算建议，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐配对证据链、归因批次判定、COUNTIFS复核、统计检验和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "整合营销传播效果评估专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

# TASK.md 与题目档案。
task_md = f'''---
title: 评估传播增量效果 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 评估传播增量效果 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 整合营销传播工作流 |
| 三级Skill | 评估传播增量效果 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} {CAMPAIGN}：曝光期 2026-06-01 至 2026-06-21，效果观察期 2026-06-01 至 2026-06-28。任务链路为统一7日点击归因窗口→matched-market 对照基线与反事实增量 GMV→分渠道 ROI 分层→新客增量与 CAC→品牌指标 DID→下一轮预算建议→归因跨界订单/基线污染/ROI 压线渠道判例。

meta 说明：本题为 wave_61 T7 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 城市设计：12 对 matched-market；有效配对 {valid_n} 对，剔除 {TOTAL_PAIRS - valid_n} 对（P07 深圳对照污染）。
- 增量 GMV：{money(agg_valid['incremental_gmv'])} 元；反事实 {money(agg_valid['expected_treat_post'])} 元；加权提升率 {pct6_percent(agg_valid['incremental_gmv'], agg_valid['expected_treat_post'])}。
- 有效花费与 ROI：花费 {money(valid_spend_total)} 元；增量 ROI {incremental_roas:.6f}；平台归因 ROAS {platform_roas_total:.6f}；归因高估 {attr_overstatement_total:.6f} 倍。
- 新客与 CAC：增量新客 {incremental_new_customers:.6f} 人；增量 CAC {money(incremental_cac)} 元/新客，目标 {money(TARGET_CAC_YUAN)} 元。
- 品牌指标：认知/考虑/意向 DID 分别为 {q6(awareness['did']*100):.6f}/{q6(consideration['did']*100):.6f}/{q6(intent['did']*100):.6f} 个百分点。
- 下一轮预算：建议 {money(recommended_total)} 元，变动 {money(change_total)} 元；金额勾稽差 0.00。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_618整合传播实验设计与评估规则.xlsx、附件02_城市周度经营与新客面板.xlsx、附件03_渠道花费与归因转化明细.xlsx、附件04_品牌指标追踪调研明细.xlsx、附件05_边界证据与预算约束.xlsx
- `deliverables/`（1）：{deliverable_name}（11表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 评估传播增量效果 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 评估传播增量效果

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 整合营销传播工作流 |
| 三级Skill | 评估传播增量效果 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} {CAMPAIGN} 后增量效果评估：统一归因窗口、matched-market 反事实增量GMV、渠道ROI分层、新客CAC、品牌指标DID、下一轮预算建议与边界判例 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是传播 campaign **增量效果评估**，不是传播预算分配、传播方案制定、目标定义或内容一致性核验。
- 主因果口径为 matched-market 对照基线/反事实；平台归因 GMV 只用于桥接与高估诊断，不得替代增量 GMV。
- 归因窗口统一为曝光期点击+点击后7日；2026-06-21点击、2026-06-28下单为末日纳入边界，2026-06-29下单为第8日剔除边界。
- P07 对照城市深圳发生平台城市券叠加实验，是基线污染判例；主评估剔除，敏感性中单独量化。
- 内容达人 ROI 恰为1.200000，线下快闪 ROI 恰为1.000000，是预算规则压线判例；不得机械加码或维持。

## 关键数字（tmp/stats.json 实算）

- 面板：192 行城市周度面板=12对×2城市×8周；有效配对{valid_n}对、剔除1对。
- 增量GMV：{money(agg_valid['incremental_gmv'])}元；反事实{money(agg_valid['expected_treat_post'])}元；加权提升率{pct6_percent(agg_valid['incremental_gmv'], agg_valid['expected_treat_post'])}；统计置信度{q6(confidence*100):.6f}%。
- 归因：候选{attr_totals['raw_count']}批、合规{attr_totals['compliant_count']}批、剔除{attr_totals['excluded_count']}批；合规归因GMV{money(attr_valid_total)}元；归因高估{attr_overstatement_total:.6f}倍。
- 花费/ROI：有效花费{money(valid_spend_total)}元；增量ROI{incremental_roas:.6f}；渠道ROI：{channel_roi_text}。
- 新客/CAC：增量新客{incremental_new_customers:.6f}人；增量CAC{money(incremental_cac)}元/新客；目标差额{money(cac_variance)}元/新客。
- 品牌：{brand_text}；品牌搜索提升率{pct6_percent(search_increment, agg_valid['expected_search'])}。
- 预算：下一轮建议{money(recommended_total)}元，变动{money(change_total)}元；预算闭合差0.00元。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差；语义回读错误0。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_618整合传播实验设计与评估规则.xlsx, 附件02_城市周度经营与新客面板.xlsx, 附件03_渠道花费与归因转化明细.xlsx, 附件04_品牌指标追踪调研明细.xlsx, 附件05_边界证据与预算约束.xlsx |
| `deliverables/`（GT） | {deliverable_name}（11表：评估结论总览/城市周度面板/城市反事实明细/归因转化明细/渠道ROI分层/新客CAC复盘/品牌指标评估/边界判例库/预算建议/渠道花费输入/污染事件输入，含真实Excel公式与OOXML缓存值） |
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
# 十二、禁用词扫描与 stats.json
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

channel_counts = Counter(r["channel"] for r in spend_rows)
attr_channel_counts = Counter(r["channel"] for r in attribution_rows)
role_counts = Counter(r["role"] for r in panel_rows)
period_counts = Counter(r["period"] for r in panel_rows)
assert sum(channel_counts.values()) == len(spend_rows)
assert all(channel_counts[ch] == TOTAL_PAIRS for ch in CHANNEL_NAMES)
assert role_counts == {"干预": 96, "对照": 96}
assert period_counts == {"基线期": 96, "观察期": 96}

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    campaign=CAMPAIGN,
    campaign_code=CAMPAIGN_CODE,
    generated_date=TODAY,
    windows=dict(
        pre_start=PRE_START.isoformat(), pre_end=PRE_END.isoformat(),
        exposure_start=EXPOSURE_START.isoformat(), exposure_end=EXPOSURE_END.isoformat(),
        post_start=POST_START.isoformat(), post_end=POST_END.isoformat(),
        attribution_click_days=ATTRIBUTION_CLICK_DAYS,
        baseline_days=28, post_days=28,
    ),
    design=dict(
        total_pairs=TOTAL_PAIRS,
        valid_pairs=valid_n,
        excluded_pairs=TOTAL_PAIRS - valid_n,
        excluded_detail=[dict(pair=m["pair"], control=m["control"], reason="对照城市平台城市券叠加实验污染", incremental_gmv=float(m["incremental_gmv"])) for m in invalid_metrics],
        panel_rows=len(panel_rows),
        parallel_threshold=float(PARALLEL_THRESHOLD),
        max_parallel_dev_valid=float(max(m["max_parallel_dev"] for m in valid_metrics)),
        roles=dict(role_counts), periods=dict(period_counts),
    ),
    gmv=dict(
        treat_pre=float(q2(agg_valid["treat_pre"])), treat_post=float(q2(agg_valid["treat_post"])),
        control_pre=float(q2(agg_valid["control_pre"])), control_post=float(q2(agg_valid["control_post"])),
        expected_treat_post=float(q2(agg_valid["expected_treat_post"])),
        incremental_gmv=float(q2(agg_valid["incremental_gmv"])),
        weighted_lift=float(q8(agg_valid["weighted_lift"])),
        mean_pair_lift=mean_pair_lift, sd_pair_lift=sd_pair_lift, se_pair_lift=se_pair_lift,
        t_stat=t_stat, df=df_t, p_two_sided=p_two_sided, confidence=confidence,
        ci95_low=ci95_low, ci95_high=ci95_high, significant_positive=significant_positive,
        all12_incremental_gmv=float(q2(all12_incremental)), pollution_bias=float(pollution_bias), all12_iroas=float(all12_iroas),
    ),
    attribution=dict(
        rule="曝光期点击且订单不晚于点击日后7日",
        **{k: (float(q2(v)) if isinstance(v, Decimal) else v) for k, v in attr_totals.items()},
        boundary_cases={
            "included_last_day": "ATB-0001 2026-06-21点击/2026-06-28下单 纳入",
            "excluded_day8": "ATB-0193 2026-06-21点击/2026-06-29下单 剔除",
            "pre_flight_click": "ATB-0194 曝光前点击 剔除",
            "post_flight_click": "ATB-0195 曝光后点击 剔除",
            "lag8": "ATB-0196 第8日超窗 剔除",
        },
    ),
    spend_roi=dict(
        valid_spend=float(q2(valid_spend_total)), full_spend=float(q2(full_spend_total)),
        incremental_roas=float(incremental_roas), platform_roas=float(platform_roas_total),
        increment_share_of_attr=float(increment_share_of_attr), attribution_overstatement=float(attr_overstatement_total),
        allocated_increment_total=float(q2(allocated_increment_total)), allocation_closure_difference=0.0,
        channels=[dict(channel=c["channel"], coefficient=float(c["coeff"]), tier=c["tier"],
                       spend=float(q2(c["spend"])), allocated_increment=float(q2(c["allocated_increment"])),
                       roi=float(c["roi"]), attributed_gmv=float(q2(c["attr_gmv"])), platform_roas=float(c["platform_roas"]),
                       increment_share=float(c["increment_share"]), layer=c["layer"], action=c["action"],
                       change_pct=float(c["change_pct"]), recommended_spend=float(q2(c["recommended_spend"])),
                       change_amount=float(q2(c["change_amount"])))
                  for c in channel_results],
    ),
    new_customer_cac=dict(
        treat_post=float(q6(agg_valid["nc_treat_post"])), expected=float(q6(agg_valid["expected_new_customers"])),
        incremental=float(q6(incremental_new_customers)), weighted_lift=float(q8(agg_valid["new_customer_weighted_lift"])),
        incremental_cac=float(incremental_cac), target_cac=float(TARGET_CAC_YUAN), variance=float(cac_variance),
        cac_ratio_to_target=float(cac_ratio_to_target), attributed_new_orders=attr_totals["compliant_new_orders"],
        attributed_cac=float(attributed_cac), causal_share=float(new_customer_causal_share), overstatement=float(new_customer_overstatement),
    ),
    brand=dict(
        metrics=[dict(metric=b["metric"], treat_pre=float(b["treat_pre"]), treat_post=float(b["treat_post"]),
                      control_pre=float(b["control_pre"]), control_post=float(b["control_post"]),
                      did=float(b["did"]), z=float(b["z"]), significant=b["significant"])
                 for b in brand_results],
        search_expected=float(q2(agg_valid["expected_search"])), search_increment=float(q2(search_increment)),
        search_weighted_lift=float(q8(search_weighted_lift)),
    ),
    budget=dict(
        current_valid_spend=float(q2(valid_spend_total)), recommended_total=float(q2(recommended_total)),
        change_total=float(q2(change_total)), closure_difference=0.0,
        cap=float(NEXT_BUDGET_CAP), max_channel_share=float(max(c["recommended_spend"] / recommended_total for c in channel_results)),
        action_counts=dict(Counter(c["action"] for c in channel_results)),
    ),
    boundary_cases=dict(
        attribution="末日点击末日转化纳入；第8日、曝光前点击、曝光后点击剔除",
        baseline_pollution="P07 深圳平台城市券污染，主评估剔除",
        roi_pressure=[dict(channel=c["channel"], layer=c["layer"], roi=float(c["roi"]), action=c["action"]) for c in channel_results if "恰压" in c["layer"]],
    ),
    formula_verification=dict(
        formula_cells=len(expected_cache), cached_formula_nodes=cached_formula_nodes,
        cache_errors=len(formula_errors), semantic_errors=len(semantic_errors),
        zero_error=len(formula_errors) == 0, semantic_zero_error=len(semantic_errors) == 0,
    ),
    files=dict(
        attachments=[os.path.basename(p) for p in attachment_paths], deliverable=deliverable_name,
        attachment_count=len(attachment_paths), deliverable_count=1,
    ),
    pair_results=[dict(pair=m["pair"], treat=m["treat"], control=m["control"], valid=m["valid"],
                       max_parallel_dev=float(m["max_parallel_dev"]), treat_pre=float(q2(m["treat_pre"])),
                       treat_post=float(q2(m["treat_post"])), control_pre=float(q2(m["control_pre"])), control_post=float(q2(m["control_post"])),
                       expected_treat_post=float(q2(m["expected_treat_post"])), incremental_gmv=float(q2(m["incremental_gmv"])),
                       lift=float(m["lift"]), incremental_new_customers=float(m["incremental_new_customers"]))
                  for m in pair_metrics],
    assertions=dict(
        panel_rows_192=len(panel_rows) == 192,
        panel_role_closure=role_counts == {"干预": 96, "对照": 96},
        panel_period_closure=period_counts == {"基线期": 96, "观察期": 96},
        pair_count_closure=len(valid_metrics) + len(invalid_metrics) == TOTAL_PAIRS,
        valid_pair_count_is_11=valid_n == 11,
        all_valid_parallel_pass=all(m["max_parallel_dev"] <= PARALLEL_THRESHOLD for m in valid_metrics),
        increment_target_computed=q2(agg_valid["incremental_gmv"]) == TARGET_INCREMENT_GMV,
        attribution_count_closure=attr_totals["compliant_count"] + attr_totals["excluded_count"] == attr_totals["raw_count"],
        attribution_gmv_closure=q2(attr_totals["compliant_gmv"] + attr_totals["excluded_gmv"]) == q2(attr_totals["raw_gmv"]),
        attribution_order_closure=attr_totals["compliant_orders"] + attr_totals["excluded_orders"] == attr_totals["raw_orders"],
        attribution_new_order_closure=attr_totals["compliant_new_orders"] + attr_totals["excluded_new_orders"] == attr_totals["raw_new_orders"],
        coefficient_sum_is_one=sum(c["coeff"] for c in CHANNELS) == Decimal("1.00"),
        allocated_increment_closure=q2(allocated_increment_total) == q2(agg_valid["incremental_gmv"]),
        valid_spend_closure=q2(sum(c["spend"] for c in channel_results)) == q2(valid_spend_total),
        spend_rows_closure=len(spend_rows) == TOTAL_PAIRS * len(CHANNELS),
        spend_channel_closure=all(channel_counts[ch] == TOTAL_PAIRS for ch in CHANNEL_NAMES),
        budget_closure=q2(recommended_total - valid_spend_total) == q2(change_total),
        budget_cap_ok=recommended_total <= NEXT_BUDGET_CAP,
        channel_share_ok=max(c["recommended_spend"] / recommended_total for c in channel_results) <= MAX_CHANNEL_SHARE,
        exact_roi_pressure_cases=any(c["channel"] == "内容达人" and c["roi"] == SCALE_ROI_THRESHOLD for c in channel_results) and any(c["channel"] == "线下快闪" and c["roi"] == BREAKEVEN_ROI for c in channel_results),
        survey_rows_12=len(survey_rows) == 12,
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
    "valid_pairs": valid_n,
    "incremental_gmv": float(q2(agg_valid["incremental_gmv"])),
    "incremental_roas": float(incremental_roas),
    "incremental_new_customers": float(q6(incremental_new_customers)),
    "incremental_cac": float(incremental_cac),
    "recommended_budget": float(q2(recommended_total)),
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
