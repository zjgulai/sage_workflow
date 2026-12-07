#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037434089131818 业务实验与因果评估工作流 > 监控实验运行质量（P2，meta_hit=false）
场景：棉朵BloomBaby 双11大促期间运行中实验 EXP-2025-D11-COUPON-021 的小时级质量监控；
      覆盖48小时分流稳定性、滚动6小时SRM漂移预警、护栏指标熔断、异常时段标注与恢复复核。
产出：attachments/ 5份xlsx + deliverables/ 1份真实公式+OOXML缓存xlsx + tmp/stats.json + tmp/spec.json。
"""
import json
import math
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, OrderedDict, defaultdict
from datetime import datetime, timedelta, date
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037434089131818"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BRAND = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
EXP_ID = "EXP-2025-D11-COUPON-021"
EXP_NAME = "双11结算页优惠券自动申领实验"
MONITOR_START = datetime(2025, 11, 10, 0, 0)
MONITOR_HOURS = 48
ROLLING_N = 6
ROLLING_WINDOWS = MONITOR_HOURS - ROLLING_N + 1
REPORT_TIME = datetime(2025, 11, 12, 9, 0)
PLANNED_SHARE = 0.5
SRM_ATTENTION_CHI2 = 2.71
SRM_WARNING_CHI2 = 6.63
SRM_CRITICAL_CHI2 = 10.83
PAY_WARN_SINGLE = 4.0
PAY_WARN_REL = 2.0
PAY_BREAK_SINGLE = 8.0
PAY_BREAK_REL = 5.0
ERR_WARN_DIFF_PP = 0.30
ERR_BREAK_B_PCT = 1.50
ERR_BREAK_DIFF_PP = 0.80
LAT_WARN_MS = 1200
LAT_WARN_DIFF_MS = 250
COMP_WARN_RATE = 4.0
COMP_WARN_RATIO = 2.0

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

DT_FMT = "yyyy-mm-dd hh:mm"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
NUM3_FMT = "0.000"
NUM4_FMT = "0.0000"
NUM6_FMT = "0.000000"
RATIO6_FMT = "0.000000"
PCT6_FMT = "0.000000%"
PCT2_FMT = "0.00%"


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


def ratio6(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


def pct6(a, b):
    return float(q6(D(a) * D(100) / D(b))) if b else 0.0


def excel_serial_date(d):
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


def save_plain(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print("written:", name)
    return path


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
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors


# ============================================================
# 二、统计函数与输入数据构造
# ============================================================
def norm_cdf(x):
    return 0.5 * (1 + math.erf(x / math.sqrt(2)))


def chi2_sf_df1(chi2):
    """df=1 卡方右尾概率，等价于 2*(1-Phi(sqrt(chi2)))。"""
    return 2 * (1 - norm_cdf(math.sqrt(chi2)))


def chi2_sf_df1_check(chi2):
    """独立复算：df=1 时右尾概率也等于 erfc(sqrt(chi2/2))。"""
    return math.erfc(math.sqrt(chi2 / 2))


def srm_calc(na, nb):
    total = na + nb
    expected = total * PLANNED_SHARE
    chi2 = (na - expected) ** 2 / expected + (nb - expected) ** 2 / expected
    p = chi2_sf_df1(chi2)
    return {
        "total": total,
        "expected_a": expected,
        "expected_b": expected,
        "chi2": chi2,
        "p": p,
        "share_a": na / total,
        "share_b": nb / total,
        "dev_pp": (na / total - PLANNED_SHARE) * 100,
    }


def srm_level(chi2):
    if chi2 >= SRM_CRITICAL_CHI2:
        return "严重预警"
    if chi2 >= SRM_WARNING_CHI2:
        return "预警"
    if chi2 >= SRM_ATTENTION_CHI2:
        return "关注"
    return "稳定"


def srm_action(level):
    return {
        "严重预警": "30分钟内定位并禁止追加放量",
        "预警": "1小时内复核bucket映射",
        "关注": "下一窗口持续观察",
        "稳定": "常规监控",
    }[level]


def dt_key(dt):
    return dt.strftime("%Y-%m-%d %H:%M")


# ---- 48小时流量输入：双11预热、零点开场、晚间返场三类峰值 ----
base_uv = []
for day in range(2):
    for hour in range(24):
        if 0 <= hour <= 5:
            v = 2600 if day == 0 else 5200
        elif 6 <= hour <= 9:
            v = 4300
        elif 10 <= hour <= 17:
            v = 5600
        elif 18 <= hour <= 19:
            v = 7200
        else:
            v = 10500 if day == 0 else 11800
        base_uv.append(v)
# 11-11 零点开场与晚间返场峰值覆盖默认曲线。
for idx, v in {24: 15000, 25: 13200, 26: 9800, 44: 14200, 45: 15600, 46: 13800, 47: 11200}.items():
    base_uv[idx] = v
uv_jitter = [-173, 96, 41, -88, 132, -54, 77, -115, 63, 148, -31, 89,
             -123, 54, 118, -76, 34, -92, 141, -67, 105, -39, 86, -128]
total_uv_by_idx = [v + uv_jitter[i % 24] for i, v in enumerate(base_uv)]

# 分流输入：18-23点为bucket映射缓存缺陷导致的系统性漂移；15-17点为小幅抖动，不构成严重预警。
share_noise = [0.501, 0.498, 0.502, 0.497, 0.503, 0.499,
               0.501, 0.498, 0.500, 0.502, 0.498, 0.501]
traffic_rows = []
for i, total in enumerate(total_uv_by_idx):
    hour = MONITOR_START + timedelta(hours=i)
    if 18 <= i <= 23:
        share_a = 0.492
        bucket_version = "BM-241-cache-old"
        split_note = "缓存节点仍读旧bucket映射"
    elif 39 <= i <= 41:
        share_a = 0.507
        bucket_version = "BM-242"
        split_note = "午后样本自然波动"
    else:
        share_a = share_noise[i % len(share_noise)]
        bucket_version = "BM-241" if i < 18 else "BM-242"
        split_note = "常规分流"
    na = round(total * share_a)
    nb = total - na
    if i in (20, 21, 22, 23):
        phase = "预热峰值"
    elif i in (24, 25, 26):
        phase = "零点开场峰值"
    elif i in (44, 45, 46, 47):
        phase = "晚间返场峰值"
    else:
        phase = "常规大促流量"
    traffic_rows.append(OrderedDict([
        ("idx", i), ("hour", hour), ("a_uv", na), ("b_uv", nb), ("total_uv", total),
        ("phase", phase), ("bucket_version", bucket_version), ("split_note", split_note),
        ("quality", "完整"), ("batch_delay_min", 3 + (i % 3)), ("missing_minutes", 0),
    ]))

# 输入闭合断言。
assert len(traffic_rows) == MONITOR_HOURS
assert all(r["a_uv"] > 0 and r["b_uv"] > 0 for r in traffic_rows)
assert all(r["a_uv"] + r["b_uv"] == r["total_uv"] for r in traffic_rows)
assert all(r["missing_minutes"] == 0 for r in traffic_rows)

# ---- SRM滚动6小时窗口实算 ----
srm_rows = []
for end_idx in range(ROLLING_N - 1, MONITOR_HOURS):
    subset = traffic_rows[end_idx - ROLLING_N + 1:end_idx + 1]
    na = sum(r["a_uv"] for r in subset)
    nb = sum(r["b_uv"] for r in subset)
    calc = srm_calc(na, nb)
    level = srm_level(calc["chi2"])
    p_check = chi2_sf_df1_check(calc["chi2"])
    assert abs(calc["p"] - p_check) < 1e-12
    srm_rows.append(OrderedDict([
        ("start_idx", end_idx - ROLLING_N + 1), ("end_idx", end_idx),
        ("start_hour", subset[0]["hour"]), ("end_hour", subset[-1]["hour"]),
        ("a_uv", na), ("b_uv", nb), ("total_uv", calc["total"]),
        ("expected_a", calc["expected_a"]), ("expected_b", calc["expected_b"]),
        ("chi2_a", (na - calc["expected_a"]) ** 2 / calc["expected_a"]),
        ("chi2_b", (nb - calc["expected_b"]) ** 2 / calc["expected_b"]),
        ("chi2", calc["chi2"]), ("p", calc["p"]),
        ("share_a", calc["share_a"]), ("dev_pp", calc["dev_pp"]),
        ("level", level), ("action", srm_action(level)),
    ]))
assert len(srm_rows) == ROLLING_WINDOWS
srm_counts = Counter(r["level"] for r in srm_rows)
assert sum(srm_counts.values()) == ROLLING_WINDOWS
overall_srm = srm_calc(sum(r["a_uv"] for r in traffic_rows), sum(r["b_uv"] for r in traffic_rows))
max_srm = max(srm_rows, key=lambda r: r["chi2"])

# ---- 护栏指标输入：整数计数均由目标率生成，判定统计全部由原始计数重算 ----
pay_noise = [0.0020, -0.0010, 0.0000, -0.0020, 0.0010, 0.0030, -0.0010, 0.0020]
default_rel_noise = [0.0010, -0.0005, 0.0008, -0.0012, 0.0004, 0.0015, -0.0008, 0.0002]
pay_rel_override = {
    20: 0.024, 21: 0.026,
    24: 0.062, 25: 0.084,
    26: 0.012, 27: 0.004, 28: 0.002,
    44: 0.022, 45: 0.024,
}
err_noise_pp = [0.03, -0.02, 0.01, -0.04, 0.02, 0.05, -0.01, 0.03]
err_diff_noise_pp = [-0.03, 0.02, 0.01, -0.01, 0.03, -0.02, 0.00, 0.01]
err_diff_override_pp = {20: 0.22, 21: 0.31, 24: 0.62, 25: 0.91, 44: 0.25, 45: 0.31}
lat_noise = [18, -24, 35, -12, 8, 42, -30, 15]
lat_diff_noise = [18, -24, 35, -12, 8, 42, -30, 15]
lat_diff_override = {20: 160, 21: 190, 24: 360, 25: 430, 26: 120, 44: 260, 45: 240}
comp_noise = [-0.15, 0.10, 0.00, 0.20, -0.05, 0.15, -0.10, 0.05]
comp_extra_override = {20: 3.5, 21: 4.5, 24: 8.5, 25: 13.0, 44: 3.8, 45: 5.2}

for r in traffic_rows:
    i = r["idx"]
    hour_of_day = r["hour"].hour
    if i in (24, 25, 44, 45, 46, 47):
        base_rate = 0.928
    elif 18 <= i <= 23:
        base_rate = 0.942
    elif 0 <= hour_of_day <= 5:
        base_rate = 0.951
    else:
        base_rate = 0.956
    a_rate_target = base_rate + pay_noise[i % len(pay_noise)]
    rel_target = pay_rel_override.get(i, default_rel_noise[(i + 3) % len(default_rel_noise)])
    b_rate_target = a_rate_target * (1 - rel_target)
    for prefix, uv, rate_target in (("a", r["a_uv"], a_rate_target), ("b", r["b_uv"], b_rate_target)):
        attempt_rate = 0.225 + (0.020 if i in (24, 25, 44, 45, 46, 47) else 0.0)
        attempts = round(uv * attempt_rate)
        success = round(attempts * rate_target)
        assert 0 < success <= attempts < uv
        r[f"{prefix}_pay_attempts"] = attempts
        r[f"{prefix}_pay_success"] = success
        r[f"{prefix}_pay_rate"] = success / attempts

    a_err_pct = 0.42 + (0.28 if 18 <= i <= 23 else 0.0) + (0.34 if i in (24, 25, 44, 45, 46, 47) else 0.0)
    a_err_pct += err_noise_pp[(i + 1) % len(err_noise_pp)]
    diff_pp = err_diff_override_pp.get(i, err_diff_noise_pp[(i + 5) % len(err_diff_noise_pp)])
    b_err_pct = a_err_pct + diff_pp
    r["a_errors"] = round(r["a_uv"] * a_err_pct / 100)
    r["b_errors"] = round(r["b_uv"] * b_err_pct / 100)
    r["a_err_pct"] = r["a_errors"] / r["a_uv"] * 100
    r["b_err_pct"] = r["b_errors"] / r["b_uv"] * 100
    assert 0 <= r["a_errors"] < r["a_uv"] and 0 <= r["b_errors"] < r["b_uv"]

    a_latency = 680 + (170 if 18 <= i <= 23 else 0) + (260 if i in (24, 25, 44, 45, 46, 47) else 0) + (i * 37 % 80)
    b_latency = a_latency + lat_diff_override.get(i, lat_diff_noise[(i + 2) % len(lat_diff_noise)])
    r["a_p95_ms"] = a_latency
    r["b_p95_ms"] = b_latency

    peak_complaint_addon = 0.4 if i in (24, 25, 44, 45, 46, 47) else 0.0
    a_comp_rate = 1.1 + peak_complaint_addon + comp_noise[i % len(comp_noise)]
    b_comp_rate = a_comp_rate + comp_extra_override.get(i, comp_noise[(i + 4) % len(comp_noise)])
    r["a_complaints"] = max(0, round(r["a_uv"] * a_comp_rate / 10000))
    r["b_complaints"] = max(0, round(r["b_uv"] * b_comp_rate / 10000))
    r["a_comp_per10k"] = r["a_complaints"] / r["a_uv"] * 10000 if r["a_uv"] else 0.0
    r["b_comp_per10k"] = r["b_complaints"] / r["b_uv"] * 10000 if r["b_uv"] else 0.0

    r["pay_reldeg_pct"] = (r["a_pay_rate"] - r["b_pay_rate"]) / r["a_pay_rate"] * 100
    r["err_diff_pp_actual"] = r["b_err_pct"] - r["a_err_pct"]
    r["lat_diff_ms"] = r["b_p95_ms"] - r["a_p95_ms"]
    r["comp_ratio"] = (r["b_comp_per10k"] / r["a_comp_per10k"]) if r["a_comp_per10k"] else 0.0

# ---- 护栏预警与熔断信号实算 ----
for i, r in enumerate(traffic_rows):
    prev = traffic_rows[i - 1] if i else None
    pay_two_hour = bool(prev and r["pay_reldeg_pct"] >= PAY_WARN_REL and prev["pay_reldeg_pct"] >= PAY_WARN_REL)
    err_two_hour = bool(prev and r["err_diff_pp_actual"] >= ERR_WARN_DIFF_PP and prev["err_diff_pp_actual"] >= ERR_WARN_DIFF_PP)
    lat_level_two = bool(prev and r["b_p95_ms"] >= LAT_WARN_MS and prev["b_p95_ms"] >= LAT_WARN_MS)
    lat_diff_two = bool(prev and r["lat_diff_ms"] >= LAT_WARN_DIFF_MS and prev["lat_diff_ms"] >= LAT_WARN_DIFF_MS)
    comp_two = bool(prev and r["b_comp_per10k"] >= COMP_WARN_RATE and prev["b_comp_per10k"] >= COMP_WARN_RATE
                    and r["comp_ratio"] >= COMP_WARN_RATIO and prev["comp_ratio"] >= COMP_WARN_RATIO)
    r["pay_warning"] = bool(r["pay_reldeg_pct"] >= PAY_WARN_SINGLE or pay_two_hour)
    r["err_warning"] = err_two_hour
    r["lat_warning"] = bool(lat_level_two or lat_diff_two)
    r["comp_warning"] = comp_two
    r["warning_signal"] = bool(r["pay_warning"] or r["err_warning"] or r["lat_warning"] or r["comp_warning"])
    pay_break = bool(r["pay_reldeg_pct"] >= PAY_BREAK_SINGLE
                     or (prev and r["pay_reldeg_pct"] >= PAY_BREAK_REL and prev["pay_reldeg_pct"] >= PAY_BREAK_REL))
    err_break = bool(r["b_err_pct"] >= ERR_BREAK_B_PCT
                     or (prev and r["err_diff_pp_actual"] >= ERR_BREAK_DIFF_PP and prev["err_diff_pp_actual"] >= ERR_BREAK_DIFF_PP))
    r["pay_breaker"] = pay_break
    r["err_breaker"] = err_break
    r["breaker_signal"] = bool(pay_break or err_break)
    if r["breaker_signal"]:
        r["hour_status"] = "熔断触发"
    elif r["warning_signal"]:
        r["hour_status"] = "预警"
    else:
        r["hour_status"] = "常规"

# 熔断后的处置状态来自附件05运维日志：01:12降级生效，02:00首个完整降级小时，06:00恢复。
for r in traffic_rows:
    if r["idx"] == 25:
        r["treatment_state"] = "触发后部分降级"
    elif 26 <= r["idx"] <= 29:
        r["treatment_state"] = "熔断降级"
    elif 30 <= r["idx"] <= 32:
        r["treatment_state"] = "恢复观察"
    else:
        r["treatment_state"] = "正常放量"

hour_status_counts = Counter(r["hour_status"] for r in traffic_rows)
assert sum(hour_status_counts.values()) == MONITOR_HOURS
warning_rows = [r for r in traffic_rows if r["hour_status"] == "预警"]
breaker_rows = [r for r in traffic_rows if r["hour_status"] == "熔断触发"]
assert len(breaker_rows) == 1 and breaker_rows[0]["hour"] == datetime(2025, 11, 11, 1, 0)
assert [r["hour"] for r in warning_rows] == [datetime(2025, 11, 10, 21, 0), datetime(2025, 11, 11, 0, 0), datetime(2025, 11, 11, 21, 0)]
assert srm_counts == Counter({"稳定": 36, "关注": 3, "预警": 2, "严重预警": 2})
assert abs(overall_srm["chi2"] - 1.2912567826664494) < 1e-9

# ---- 熔断事件时间轴 ----
events = [
    ("E01", datetime(2025, 11, 11, 1, 5), "01:00小时护栏批次闭合", "监控批处理日志 BATCH-20251111-0105", "监控平台"),
    ("E02", datetime(2025, 11, 11, 1, 6), "支付成功率与错误率预警发出", "告警记录 ALM-GUARD-0106", "值班数据分析师"),
    ("E03", datetime(2025, 11, 11, 1, 8), "熔断条件确认并签收", "值班记录 ONDUTY-0108", "实验值班经理"),
    ("E04", datetime(2025, 11, 11, 1, 12), "自动申领模块降级生效", "特性开关 SW-COUPON-AUTO-0112", "实验平台"),
    ("E05", datetime(2025, 11, 11, 3, 40), "优惠券规则引擎连接池修复完成", "变更单 CHG-20251111-0340", "交易系统"),
    ("E06", datetime(2025, 11, 11, 5, 20), "3个完整降级小时复核通过", "复核单 REV-20251111-0520", "实验值班经理"),
    ("E07", datetime(2025, 11, 11, 6, 0), "实验组自动申领模块恢复", "特性开关 SW-COUPON-AUTO-0600", "实验平台"),
]
event_map = {k: v for k, v, *_ in events}
warn_ack_minutes = (event_map["E03"] - event_map["E02"]).total_seconds() / 60
breaker_effect_minutes = (event_map["E04"] - event_map["E03"]).total_seconds() / 60
breaker_duration_minutes = (event_map["E07"] - event_map["E03"]).total_seconds() / 60
fallback_duration_minutes = (event_map["E07"] - event_map["E04"]).total_seconds() / 60
fallback_full_hours = sum(1 for r in traffic_rows if r["treatment_state"] == "熔断降级")
recovery_observation_hours = sum(1 for r in traffic_rows if r["treatment_state"] == "恢复观察")
post_recovery_breaker_count = sum(1 for r in traffic_rows if r["hour"] >= event_map["E07"] and r["breaker_signal"])
assert warn_ack_minutes == 2 and breaker_effect_minutes == 4
assert breaker_duration_minutes == 292 and fallback_duration_minutes == 288
assert fallback_full_hours == 4 and recovery_observation_hours == 3
assert post_recovery_breaker_count == 0

# ---- 异常时段标注：3个确认异常 + 1个候选排除 ----
def overlap_count(rows, start, end, key, value):
    return sum(1 for r in rows if start <= r["hour"] <= end and r[key] == value)


def srm_overlap_count(start, end, level):
    return sum(1 for r in srm_rows if start <= r["end_hour"] <= end and r["level"] == level)


def anomaly_record(code, start, end, typ, conclusion, evidence, ops_event, boundary):
    impact_uv = sum(r["total_uv"] for r in traffic_rows if start <= r["hour"] <= end)
    warn_n = overlap_count(traffic_rows, start, end, "hour_status", "预警")
    break_n = overlap_count(traffic_rows, start, end, "hour_status", "熔断触发")
    srm_critical_n = srm_overlap_count(start, end, "严重预警")
    return OrderedDict([
        ("code", code), ("start", start), ("end", end), ("type", typ), ("conclusion", conclusion),
        ("duration_hours", int((end - start).total_seconds() // 3600) + 1),
        ("impact_uv", impact_uv), ("warning_hours", warn_n), ("breaker_hours", break_n),
        ("srm_critical_windows", srm_critical_n), ("evidence", evidence),
        ("ops_event", ops_event), ("boundary", boundary),
    ])


anomalies = [
    anomaly_record(
        "ANOM-01", datetime(2025, 11, 10, 18, 0), datetime(2025, 11, 10, 23, 0),
        "预热峰值+bucket缓存漂移", "确认异常",
        "18-23点缓存节点读旧bucket映射；滚动6小时SRM在22/23点窗口达严重预警",
        "CHG-20251110-1755 / CHG-20251110-2335", "分流质量问题，不作为实验效应证据",
    ),
    anomaly_record(
        "ANOM-02", datetime(2025, 11, 11, 0, 0), datetime(2025, 11, 11, 1, 0),
        "零点开场峰值+护栏熔断", "确认异常",
        "支付成功率相对劣化与B端错误率在01:00同小时越线，熔断触发",
        "ALM-GUARD-0106 / SW-COUPON-AUTO-0112", "01:00为熔断触发小时，02:00起为降级处置小时",
    ),
    anomaly_record(
        "ANOM-03", datetime(2025, 11, 11, 20, 0), datetime(2025, 11, 11, 21, 0),
        "晚间返场峰值+护栏预警", "确认异常",
        "支付成功率连续2小时相对劣化超过2%，未触发熔断",
        "大促返场push事件 MKT-20251111-2000", "容量预警时段，不扩大实验流量",
    ),
    anomaly_record(
        "CAND-01", datetime(2025, 11, 11, 12, 0), datetime(2025, 11, 11, 12, 0),
        "支付渠道例行维护候选", "候选排除",
        "护栏指标未越线且SRM窗口稳定，不能仅因外部事件标注异常",
        "OPS-NOTICE-1200", "保留为对照候选，不纳入异常时段",
    ),
]
confirmed_anomalies = [a for a in anomalies if a["conclusion"] == "确认异常"]
excluded_candidates = [a for a in anomalies if a["conclusion"] == "候选排除"]
assert len(confirmed_anomalies) == 3 and len(excluded_candidates) == 1

# 计数与勾稽闭合。
traffic_total = sum(r["total_uv"] for r in traffic_rows)
traffic_a = sum(r["a_uv"] for r in traffic_rows)
traffic_b = sum(r["b_uv"] for r in traffic_rows)
traffic_reconcile_diff = traffic_total - traffic_a - traffic_b
srm_count_diff = ROLLING_WINDOWS - sum(srm_counts.values())
hour_count_diff = MONITOR_HOURS - sum(hour_status_counts.values())
assert traffic_reconcile_diff == 0 and srm_count_diff == 0 and hour_count_diff == 0

# ============================================================
# 三、附件01：大促实验监控任务与实验基线
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "实验基线"
kv_rows = [
    ("实验编号", EXP_ID),
    ("实验名称", EXP_NAME),
    ("业务主体", f"{BRAND}（{LEGAL_ENTITY}）"),
    ("实验对象", "结算页优惠券模块：A组手动选择优惠券，B组自动申领最优可用优惠券"),
    ("实验层", "结算页实验层 LYR-CHECKOUT-02；与首页楼层实验层、搜索排序实验层互斥"),
    ("监控窗口", "2025-11-10 00:00至2025-11-11 23:00，共48个小时批次"),
    ("计划分流", "A组50%/B组50%，用户ID哈希，实验期内固定入组"),
    ("监控粒度", "小时级；SRM使用滚动6小时窗口，每小时滑动1小时"),
    ("主监控对象", "运行质量：分流稳定性、SRM漂移、护栏指标、熔断处置、异常时段标注"),
    ("非目标", "本题不判断实验对转化率的因果效果，不输出放量或放弃实验结论"),
    ("大促背景", "11-10晚间预热、11-11零点开场、11-11晚间返场均会出现流量峰值冲击"),
    ("报告出具时间", dt_key(REPORT_TIME)),
]
write_table(ws, 1, ["项目", "内容"], kv_rows, widths=[24, 112], title=f"{BRAND} · {EXP_ID} 监控实验基线")
ws = wb.create_sheet("监控任务清单")
write_table(ws, 1, ["序号", "监控任务", "输入附件", "输出要求"], [
    (1, "建立48小时分流监控索引", "附件02", "逐小时A/B UV、流量阶段、bucket版本、数据质量状态"),
    (2, "计算滚动6小时SRM漂移", "附件02+附件04", "43个窗口的卡方、p值、等级和处置要求"),
    (3, "计算护栏指标小时级越线", "附件03+附件04", "支付成功率、错误率、P95延迟、投诉率的预警与熔断信号"),
    (4, "还原熔断处置与恢复时间轴", "附件03+附件05", "告警、签收、降级、修复、复核、恢复的分钟级SLA"),
    (5, "标注大促异常时段", "附件02-05", "区分确认异常与候选排除，写明峰值冲击与配置故障边界"),
    (6, "形成监控结论与后续动作", "全部附件", "只评价运行质量，不把异常时段当作实验效果证据"),
], widths=[7, 32, 22, 80], title="小时级实验运行质量监控任务清单")
ws = wb.create_sheet("口径说明")
write_table(ws, 1, ["术语", "权威口径"], [
    ("小时UV", "该小时内进入结算页实验曝光的去重用户；跨小时不全局去重，汇总口径称UV小时次"),
    ("UV小时次", "48个小时批次的A/B UV直接相加，用于监控负载和证据量，不用于估计独立用户数"),
    ("滚动6小时窗口", "窗口结束小时h覆盖h-5至h共6个小时；48小时产生43个窗口"),
    ("SRM", "样本比例失配；期望分流为A/B各50%，df=1卡方拟合检验"),
    ("护栏指标", "支付成功率、页面错误率、P95延迟、投诉率；用于保护交易链路与用户体验"),
    ("熔断", "护栏严重越线后自动或半自动停用B组实验策略，B组新会话回退为A组体验"),
    ("异常时段", "有数据证据或运维证据支持、需在监控结论中单独标注的时间范围"),
], widths=[24, 118], title="监控口径说明")
save_plain(wb, ATT, "附件01_大促实验监控任务与实验基线.xlsx")

# ============================================================
# 四、附件02：小时级分流与SRM监控明细
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "小时分流明细"
split_rows = []
for r in traffic_rows:
    split_rows.append([
        r["hour"], r["a_uv"], r["b_uv"], PLANNED_SHARE, r["phase"], r["bucket_version"], r["split_note"],
        r["quality"], r["batch_delay_min"], r["missing_minutes"],
    ])
write_table(ws, 1,
            ["小时开始", "A组UV", "B组UV", "计划A占比", "大促阶段", "bucket版本", "分流备注", "数据质量", "批次延迟分钟", "缺失分钟"],
            split_rows, fmts={1: DT_FMT, 2: INT_FMT, 3: INT_FMT, 4: RATIO6_FMT, 9: INT_FMT, 10: INT_FMT},
            widths=[18, 11, 11, 11, 16, 20, 30, 11, 13, 11],
            title=f"{BRAND} · {EXP_ID} 48小时分流原始明细")
ws = wb.create_sheet("分流系统快照")
snap_rows = []
for r in traffic_rows:
    cache_hit = 96.8 if r["bucket_version"] == "BM-241-cache-old" else (91.5 if r["bucket_version"] == "BM-241" else 92.4)
    config_age = 391 if r["bucket_version"] == "BM-241-cache-old" else (126 if r["idx"] < 18 else 34)
    snap_rows.append([r["hour"], r["bucket_version"], cache_hit, config_age, "murmur3(user_id)%100", "0-49→A；50-99→B"])
write_table(ws, 1,
            ["小时开始", "生效bucket版本", "SDK缓存命中率%", "配置年龄分钟", "哈希规则", "bucket映射"],
            snap_rows, fmts={1: DT_FMT, 3: NUM2_FMT, 4: INT_FMT}, widths=[18, 22, 15, 14, 30, 20],
            title="分流系统逐小时快照（原始运维信号）")
ws = wb.create_sheet("SRM计算口径")
write_table(ws, 1, ["项目", "口径/公式"], [
    ("期望占比", "A组50%、B组50%；期望UV=窗口总UV×0.5"),
    ("卡方统计量", "χ²=(A观察-A期望)²/A期望+(B观察-B期望)²/B期望，df=1"),
    ("p值", "df=1右尾概率；可用2×(1-Φ(sqrt(χ²)))手算复核"),
    ("窗口", "滚动6小时，逐小时滑动；48小时共43个窗口"),
    ("等级", "χ²<2.71稳定；2.71≤χ²<6.63关注；6.63≤χ²<10.83预警；χ²≥10.83严重预警"),
    ("注意", "本附件只提供原始输入和规则，不给出监控结论"),
], widths=[22, 118], title="SRM滚动监控计算口径")
save_plain(wb, ATT, "附件02_小时级分流与SRM监控明细.xlsx")

# ============================================================
# 五、附件03：护栏指标小时级监控明细
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "小时护栏原始明细"
guard_rows = []
for r in traffic_rows:
    guard_rows.append([
        r["hour"], r["a_pay_attempts"], r["a_pay_success"], r["b_pay_attempts"], r["b_pay_success"],
        r["a_errors"], r["b_errors"], r["a_p95_ms"], r["b_p95_ms"], r["a_complaints"], r["b_complaints"],
        r["treatment_state"],
    ])
write_table(ws, 1,
            ["小时开始", "A支付尝试", "A支付成功", "B支付尝试", "B支付成功", "A错误次数", "B错误次数",
             "A_P95毫秒", "B_P95毫秒", "A投诉数", "B投诉数", "实验策略状态"],
            guard_rows, fmts={1: DT_FMT, **{c: INT_FMT for c in range(2, 12)}},
            widths=[18, 11, 11, 11, 11, 11, 11, 11, 11, 10, 10, 14],
            title=f"{BRAND} · {EXP_ID} 48小时护栏指标原始明细")
ws = wb.create_sheet("指标口径说明")
write_table(ws, 1, ["指标", "口径"], [
    ("支付尝试", "进入支付提交动作的用户次数；按组内小时计数"),
    ("支付成功", "支付提交后返回成功且未在10分钟内撤销的次数"),
    ("支付成功率", "支付成功/支付尝试；B组相对劣化=(A成功率-B成功率)/A成功率×100%"),
    ("页面错误率", "结算页或优惠券模块服务端错误次数/对应组小时UV×100%"),
    ("P95延迟", "结算页关键接口小时内P95耗时，单位毫秒"),
    ("投诉率", "客服系统标记与结算/优惠券相关投诉数/对应组小时UV×10000"),
    ("实验策略状态", "正常放量/触发后部分降级/熔断降级/恢复观察，由附件05特性开关与复核日志确认"),
], widths=[22, 118], title="护栏指标口径说明")
ws = wb.create_sheet("采集质量")
quality_rows = []
for r in traffic_rows:
    quality_rows.append([r["hour"], "监控批处理", r["batch_delay_min"], r["missing_minutes"], "完整", "无补数"])
write_table(ws, 1, ["小时开始", "采集链路", "批次延迟分钟", "缺失分钟", "完整性", "补数说明"],
            quality_rows, fmts={1: DT_FMT, 3: INT_FMT, 4: INT_FMT}, widths=[18, 18, 13, 11, 11, 22],
            title="护栏采集质量登记")
save_plain(wb, ATT, "附件03_护栏指标小时级监控明细.xlsx")

# ============================================================
# 六、附件04：监控预警与熔断规则矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SRM规则"
write_table(ws, 1, ["规则编号", "监控对象", "窗口", "阈值", "等级", "处置要求"], [
    ("SRM-00", "A/B样本占比", "滚动6小时", "χ²<2.71", "稳定", "常规监控"),
    ("SRM-01", "A/B样本占比", "滚动6小时", "2.71≤χ²<6.63", "关注", "下一窗口持续观察"),
    ("SRM-02", "A/B样本占比", "滚动6小时", "6.63≤χ²<10.83", "预警", "1小时内复核bucket映射"),
    ("SRM-03", "A/B样本占比", "滚动6小时", "χ²≥10.83", "严重预警", "30分钟内定位并禁止追加放量"),
], widths=[11, 18, 14, 22, 12, 42], title="SRM漂移预警规则")
ws = wb.create_sheet("护栏规则")
write_table(ws, 1, ["规则编号", "指标", "预警条件", "熔断条件", "说明"], [
    ("G1", "支付成功率", "B相对劣化≥4.0%单小时，或连续2小时均≥2.0%", "B相对劣化≥8.0%单小时，或连续2小时均≥5.0%", "保护交易成功率"),
    ("G2", "页面错误率", "B-A错误率差连续2小时均≥0.30pp", "B错误率≥1.50%单小时，或B-A差连续2小时均≥0.80pp", "保护结算链路可用性"),
    ("G3", "P95延迟", "B组P95连续2小时≥1200ms，或B-A差连续2小时≥250ms", "不单独熔断；与G1/G2共同评估", "峰值容量预警"),
    ("G4", "投诉率", "B组投诉/万UV连续2小时≥4.0且B/A倍比≥2.0", "不单独熔断；用于确认用户影响", "辅助解释护栏越线"),
], widths=[10, 18, 52, 52, 34], title="护栏指标预警与熔断规则")
ws = wb.create_sheet("熔断动作矩阵")
write_table(ws, 1, ["动作编号", "触发条件", "动作", "责任角色", "SLA", "恢复条件"], [
    ("CB-01", "G1或G2熔断条件成立", "确认熔断并签收", "实验值班经理", "预警发出后10分钟内", "不适用"),
    ("CB-02", "CB-01完成", "关闭B组自动申领策略，新会话回退A组体验", "实验平台", "确认后15分钟内", "不适用"),
    ("CB-03", "CB-02生效", "定位根因并修复", "交易系统", "60分钟内提交根因初判", "修复变更单完成"),
    ("CB-04", "修复完成", "至少3个完整小时护栏清洁且SRM无新增严重预警", "值班数据分析师", "恢复前必须满足", "复核单通过"),
    ("CB-05", "CB-04通过", "恢复B组实验策略并进入3小时恢复观察", "实验值班经理", "复核通过后下一整点", "恢复观察无熔断"),
], widths=[10, 34, 54, 18, 28, 34], title="护栏熔断动作矩阵")
ws = wb.create_sheet("异常标注规则")
write_table(ws, 1, ["标注类型", "纳入条件", "排除条件", "报告要求"], [
    ("确认异常", "同时满足时间证据、指标证据或运维证据；能说明对监控解释的影响", "无", "标注起止小时、影响UV小时次、预警/熔断/SRM窗口数"),
    ("候选排除", "仅有外部事件或主观怀疑", "护栏未越线且SRM无关注及以上窗口", "明确列为排除，防止过度标注"),
    ("峰值冲击", "大促push、零点开场、返场峰值导致负载显著上升", "不得把所有峰值波动都当配置故障", "与bucket缺陷、服务故障分开表述"),
    ("配置故障", "bucket版本、特性开关或变更日志有直接证据", "不得仅凭指标波动推断", "标注证据编号和修复动作"),
], widths=[16, 58, 42, 54], title="异常时段标注规则")
save_plain(wb, ATT, "附件04_监控预警与熔断规则矩阵.xlsx")

# ============================================================
# 七、附件05：大促峰值事件与运维变更日志
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "大促事件日历"
write_table(ws, 1, ["事件编号", "开始时间", "结束时间", "事件", "预期影响", "证据来源"], [
    ("MKT-20251110-2000", datetime(2025, 11, 10, 20, 0), datetime(2025, 11, 10, 23, 0), "双11预热会场push与直播导流", "结算页流量上升", "营销排期表"),
    ("MKT-20251111-0000", datetime(2025, 11, 11, 0, 0), datetime(2025, 11, 11, 2, 0), "双11零点开场", "支付链路峰值冲击", "营销排期表"),
    ("OPS-NOTICE-1200", datetime(2025, 11, 11, 12, 0), datetime(2025, 11, 11, 12, 30), "支付渠道例行维护窗口", "理论上可能波动", "支付渠道通知"),
    ("MKT-20251111-2000", datetime(2025, 11, 11, 20, 0), datetime(2025, 11, 11, 23, 0), "晚间返场push", "结算页流量二次峰值", "营销排期表"),
], fmts={2: DT_FMT, 3: DT_FMT}, widths=[20, 18, 18, 36, 28, 22], title="双11大促事件日历")
ws = wb.create_sheet("运维变更日志")
write_table(ws, 1, ["变更编号", "时间", "系统", "变更内容", "影响说明", "操作人"], [
    ("CHG-20251110-1755", datetime(2025, 11, 10, 17, 55), "分流平台", "BM-242灰度发布预热，部分边缘节点未刷新BM-241缓存", "可能产生bucket版本混杂", "分流平台值班"),
    ("CHG-20251110-2335", datetime(2025, 11, 10, 23, 35), "分流平台", "强制刷新全部边缘节点bucket缓存并校验BM-242", "分流映射修复", "分流平台值班"),
    ("SW-COUPON-AUTO-0112", datetime(2025, 11, 11, 1, 12), "实验平台", "关闭B组优惠券自动申领策略，新会话回退A组体验", "护栏熔断降级", "实验平台自动策略"),
    ("CHG-20251111-0340", datetime(2025, 11, 11, 3, 40), "交易系统", "扩容优惠券规则引擎连接池并释放阻塞连接", "支付与错误率恢复", "交易系统值班"),
    ("REV-20251111-0520", datetime(2025, 11, 11, 5, 20), "实验值班", "02/03/04三个完整降级小时护栏清洁复核通过", "恢复前置复核", "实验值班经理"),
    ("SW-COUPON-AUTO-0600", datetime(2025, 11, 11, 6, 0), "实验平台", "恢复B组优惠券自动申领策略", "恢复实验暴露", "实验值班经理"),
], fmts={2: DT_FMT}, widths=[22, 18, 14, 64, 28, 18], title="运维变更与特性开关日志")
ws = wb.create_sheet("值班告警签收日志")
write_table(ws, 1, ["记录编号", "时间", "事件", "签收人", "用时分钟", "备注"], [
    ("ALM-GUARD-0106", datetime(2025, 11, 11, 1, 6), "支付成功率与错误率预警发出", "监控系统", 0, "自动告警"),
    ("ONDUTY-0108", datetime(2025, 11, 11, 1, 8), "熔断条件确认并签收", "实验值班经理", 2, "满足CB-01"),
    ("ACT-0112", datetime(2025, 11, 11, 1, 12), "降级动作生效", "实验平台", 4, "满足CB-02"),
    ("REV-0520", datetime(2025, 11, 11, 5, 20), "恢复复核通过", "实验值班经理", 0, "满足CB-04"),
], fmts={2: DT_FMT, 5: INT_FMT}, widths=[20, 18, 40, 18, 11, 28], title="值班告警签收日志")
ws = wb.create_sheet("候选冲击事件")
write_table(ws, 1, ["候选编号", "小时", "候选原因", "需要核查的指标", "标注规则"], [
    ("CAND-01", datetime(2025, 11, 11, 12, 0), "支付渠道例行维护", "支付成功率、错误率、SRM", "护栏未越线且SRM无关注及以上窗口则排除"),
    ("CAND-02", datetime(2025, 11, 10, 18, 0), "预热前边缘节点缓存未刷新", "bucket版本、SRM", "若有版本混杂和SRM漂移证据则纳入确认异常"),
], fmts={2: DT_FMT}, widths=[14, 18, 44, 34, 66], title="异常标注候选事件")
save_plain(wb, ATT, "附件05_大促峰值事件与运维变更日志.xlsx")

# ============================================================
# 八、交付物：小时级质量监控报告（真实公式+OOXML缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "监控结论总览"
ws_split = wb.create_sheet("小时分流稳定性明细")
ws_srm = wb.create_sheet("SRM漂移预警判定")
ws_guard = wb.create_sheet("护栏指标小时明细")
ws_anom = wb.create_sheet("异常时段标注")
ws_cb = wb.create_sheet("熔断处置与恢复")
ws_report = wb.create_sheet("监控报告与后续动作")

DATA_FIRST = 4
DATA_LAST = DATA_FIRST + MONITOR_HOURS - 1  # 51
SRM_FIRST = 4
SRM_LAST = SRM_FIRST + ROLLING_WINDOWS - 1  # 46
ANOM_FIRST = 4
ANOM_LAST = ANOM_FIRST + len(anomalies) - 1

# ---- Sheet2 小时分流稳定性明细 ----
split_header = ["小时开始", "A组UV", "B组UV", "总UV小时次", "A组占比", "A组占比偏差pp", "大促阶段", "bucket版本", "数据质量", "批次延迟分钟"]
ws_split.cell(row=1, column=1, value=f"{BRAND} · {EXP_ID} 小时分流稳定性明细").font = TITLE_FONT
ws_split.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(split_header))
for c, h in enumerate(split_header, 1):
    put(ws_split, 3, c, h, bold=True, fill=HDR_FILL)
for i, r in enumerate(traffic_rows, DATA_FIRST):
    total_cache = r["a_uv"] + r["b_uv"]
    share_cache = r["a_uv"] / total_cache
    dev_cache = (share_cache - PLANNED_SHARE) * 100
    vals = [
        r["hour"], r["a_uv"], r["b_uv"],
        (f"=B{i}+C{i}", total_cache),
        (f"=ROUND(B{i}/D{i},6)", float(q6(D(share_cache)))),
        (f"=ROUND((B{i}/D{i}-0.5)*100,6)", float(q6(D(dev_cache)))),
        r["phase"], r["bucket_version"], r["quality"], r["batch_delay_min"],
    ]
    for c, v in enumerate(vals, 1):
        fmt = DT_FMT if c == 1 else INT_FMT if c in {2, 3, 4, 10} else RATIO6_FMT if c == 5 else NUM4_FMT if c == 6 else None
        put(ws_split, i, c, v, fmt=fmt)
autowidth(ws_split, [18, 11, 11, 13, 11, 14, 16, 22, 11, 13])
wrap_all(ws_split)

# ---- Sheet3 SRM漂移预警判定 ----
srm_header = ["窗口结束小时", "窗口开始小时", "A组UV合计", "B组UV合计", "窗口总UV", "期望A/B组UV", "A组卡方项", "B组卡方项",
              "卡方统计量", "p值", "A组占比", "A组占比偏差pp", "SRM等级", "处置要求"]
ws_srm.cell(row=1, column=1, value=f"{BRAND} · {EXP_ID} 滚动6小时SRM漂移预警").font = TITLE_FONT
ws_srm.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(srm_header))
for c, h in enumerate(srm_header, 1):
    put(ws_srm, 3, c, h, bold=True, fill=HDR_FILL)
for out_i, sr in enumerate(srm_rows, SRM_FIRST):
    first_src = DATA_FIRST + sr["start_idx"]
    last_src = DATA_FIRST + sr["end_idx"]
    vals = [
        sr["end_hour"], sr["start_hour"],
        (f"=SUM('小时分流稳定性明细'!$B${first_src}:$B${last_src})", sr["a_uv"]),
        (f"=SUM('小时分流稳定性明细'!$C${first_src}:$C${last_src})", sr["b_uv"]),
        (f"=C{out_i}+D{out_i}", sr["total_uv"]),
        (f"=E{out_i}/2", sr["expected_a"]),
        (f"=(C{out_i}-F{out_i})^2/F{out_i}", sr["chi2_a"]),
        (f"=(D{out_i}-F{out_i})^2/F{out_i}", sr["chi2_b"]),
        (f"=G{out_i}+H{out_i}", sr["chi2"]),
        (f"=CHIDIST(I{out_i},1)", sr["p"]),
        (f"=ROUND(C{out_i}/E{out_i},6)", float(q6(D(sr["share_a"])))),
        (f"=ROUND((C{out_i}/E{out_i}-0.5)*100,6)", float(q6(D(sr["dev_pp"])))),
        (f"=IF(I{out_i}>=10.83,\"严重预警\",IF(I{out_i}>=6.63,\"预警\",IF(I{out_i}>=2.71,\"关注\",\"稳定\")))", sr["level"]),
        (f"=IF(M{out_i}=\"严重预警\",\"30分钟内定位并禁止追加放量\",IF(M{out_i}=\"预警\",\"1小时内复核bucket映射\",IF(M{out_i}=\"关注\",\"下一窗口持续观察\",\"常规监控\")))", sr["action"]),
    ]
    for c, v in enumerate(vals, 1):
        fmt = DT_FMT if c in {1, 2} else INT_FMT if c in {3, 4, 5} else NUM2_FMT if c in {6, 7, 8} else NUM4_FMT if c in {9, 12} else RATIO6_FMT if c in {10, 11} else None
        put(ws_srm, out_i, c, v, fmt=fmt)
autowidth(ws_srm, [18, 18, 12, 12, 12, 12, 11, 11, 11, 11, 11, 14, 12, 34])
wrap_all(ws_srm)

# ---- Sheet4 护栏指标小时明细 ----
guard_header = ["小时开始", "A支付尝试", "A支付成功", "B支付尝试", "B支付成功", "A错误次数", "B错误次数", "A_P95毫秒", "B_P95毫秒",
                "A投诉数", "B投诉数", "A支付成功率", "B支付成功率", "支付相对劣化%", "A错误率%", "B错误率%", "错误率差pp",
                "延迟差ms", "A投诉/万UV", "B投诉/万UV", "投诉倍比", "支付预警", "错误预警", "延迟预警", "投诉预警",
                "综合预警信号", "熔断信号", "小时质量状态", "实验策略状态"]
ws_guard.cell(row=1, column=1, value=f"{BRAND} · {EXP_ID} 护栏指标小时级监控明细").font = TITLE_FONT
ws_guard.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(guard_header))
for c, h in enumerate(guard_header, 1):
    put(ws_guard, 3, c, h, bold=True, fill=HDR_FILL)
for i, r in enumerate(traffic_rows, DATA_FIRST):
    if i == DATA_FIRST:
        pay_formula = f"=IF(N{i}>=4,\"预警\",\"—\")"
        err_formula = "=\"—\""
        lat_formula = "=\"—\""
        comp_formula = "=\"—\""
        breaker_formula = f"=IF(OR(N{i}>=8,P{i}>=1.5),\"触发\",\"未触发\")"
    else:
        p = i - 1
        pay_formula = f"=IF(OR(N{i}>=4,AND(N{i}>=2,N{p}>=2)),\"预警\",\"—\")"
        err_formula = f"=IF(AND(Q{i}>=0.3,Q{p}>=0.3),\"预警\",\"—\")"
        lat_formula = f"=IF(OR(AND(I{i}>=1200,I{p}>=1200),AND(R{i}>=250,R{p}>=250)),\"预警\",\"—\")"
        comp_formula = f"=IF(AND(T{i}>=4,U{i}>=2,T{p}>=4,U{p}>=2),\"预警\",\"—\")"
        breaker_formula = f"=IF(OR(N{i}>=8,AND(N{i}>=5,N{p}>=5),P{i}>=1.5,AND(Q{i}>=0.8,Q{p}>=0.8)),\"触发\",\"未触发\")"
    vals = [
        r["hour"], r["a_pay_attempts"], r["a_pay_success"], r["b_pay_attempts"], r["b_pay_success"],
        r["a_errors"], r["b_errors"], r["a_p95_ms"], r["b_p95_ms"], r["a_complaints"], r["b_complaints"],
        (f"=C{i}/B{i}", r["a_pay_rate"]),
        (f"=E{i}/D{i}", r["b_pay_rate"]),
        (f"=(L{i}-M{i})/L{i}*100", r["pay_reldeg_pct"]),
        (f"=F{i}/'小时分流稳定性明细'!B{i}*100", r["a_err_pct"]),
        (f"=G{i}/'小时分流稳定性明细'!C{i}*100", r["b_err_pct"]),
        (f"=P{i}-O{i}", r["err_diff_pp_actual"]),
        (f"=I{i}-H{i}", r["lat_diff_ms"]),
        (f"=J{i}/'小时分流稳定性明细'!B{i}*10000", r["a_comp_per10k"]),
        (f"=K{i}/'小时分流稳定性明细'!C{i}*10000", r["b_comp_per10k"]),
        (f"=IF(S{i}=0,0,T{i}/S{i})", r["comp_ratio"]),
        (pay_formula, "预警" if r["pay_warning"] else "—"),
        (err_formula, "预警" if r["err_warning"] else "—"),
        (lat_formula, "预警" if r["lat_warning"] else "—"),
        (comp_formula, "预警" if r["comp_warning"] else "—"),
        (f"=IF(OR(V{i}=\"预警\",W{i}=\"预警\",X{i}=\"预警\",Y{i}=\"预警\"),\"预警\",\"无\")", "预警" if r["warning_signal"] else "无"),
        (breaker_formula, "触发" if r["breaker_signal"] else "未触发"),
        (f"=IF(AA{i}=\"触发\",\"熔断触发\",IF(Z{i}=\"预警\",\"预警\",\"常规\"))", r["hour_status"]),
        r["treatment_state"],
    ]
    for c, v in enumerate(vals, 1):
        fmt = DT_FMT if c == 1 else INT_FMT if c in set(range(2, 12)) | {18} else PCT6_FMT if c in {12, 13} else NUM6_FMT if c in {14, 15, 16, 17, 19, 20, 21} else None
        put(ws_guard, i, c, v, fmt=fmt)
autowidth(ws_guard, [18, 11, 11, 11, 11, 11, 11, 11, 11, 10, 10, 12, 12, 14, 11, 11, 11,
                     10, 12, 12, 10, 10, 10, 10, 10, 12, 10, 12, 14])
wrap_all(ws_guard)

# ---- Sheet5 异常时段标注 ----
anom_header = ["标注编号", "开始小时", "结束小时", "时长小时", "时段类型", "标注结论", "触发证据", "影响UV小时次",
               "护栏预警小时数", "熔断触发小时数", "SRM严重预警窗口数", "关联运维事件", "处置边界"]
ws_anom.cell(row=1, column=1, value=f"{BRAND} · {EXP_ID} 大促异常时段标注").font = TITLE_FONT
ws_anom.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(anom_header))
for c, h in enumerate(anom_header, 1):
    put(ws_anom, 3, c, h, bold=True, fill=HDR_FILL)
for i, a in enumerate(anomalies, ANOM_FIRST):
    uv_formula = (f"=SUMIFS('小时分流稳定性明细'!$D${DATA_FIRST}:$D${DATA_LAST},"
                  f"'小时分流稳定性明细'!$A${DATA_FIRST}:$A${DATA_LAST},\">=\"&B{i},"
                  f"'小时分流稳定性明细'!$A${DATA_FIRST}:$A${DATA_LAST},\"<=\"&C{i})")
    warn_formula = (f"=COUNTIFS('护栏指标小时明细'!$A${DATA_FIRST}:$A${DATA_LAST},\">=\"&B{i},"
                    f"'护栏指标小时明细'!$A${DATA_FIRST}:$A${DATA_LAST},\"<=\"&C{i},"
                    f"'护栏指标小时明细'!$AB${DATA_FIRST}:$AB${DATA_LAST},\"预警\")")
    break_formula = (f"=COUNTIFS('护栏指标小时明细'!$A${DATA_FIRST}:$A${DATA_LAST},\">=\"&B{i},"
                     f"'护栏指标小时明细'!$A${DATA_FIRST}:$A${DATA_LAST},\"<=\"&C{i},"
                     f"'护栏指标小时明细'!$AB${DATA_FIRST}:$AB${DATA_LAST},\"熔断触发\")")
    srm_formula = (f"=COUNTIFS('SRM漂移预警判定'!$A${SRM_FIRST}:$A${SRM_LAST},\">=\"&B{i},"
                   f"'SRM漂移预警判定'!$A${SRM_FIRST}:$A${SRM_LAST},\"<=\"&C{i},"
                   f"'SRM漂移预警判定'!$M${SRM_FIRST}:$M${SRM_LAST},\"严重预警\")")
    vals = [
        a["code"], a["start"], a["end"],
        (f"=(C{i}-B{i})*24+1", a["duration_hours"]),
        a["type"], a["conclusion"], a["evidence"],
        (uv_formula, a["impact_uv"]),
        (warn_formula, a["warning_hours"]),
        (break_formula, a["breaker_hours"]),
        (srm_formula, a["srm_critical_windows"]),
        a["ops_event"], a["boundary"],
    ]
    for c, v in enumerate(vals, 1):
        fmt = DT_FMT if c in {2, 3} else INT_FMT if c in {4, 8, 9, 10, 11} else None
        put(ws_anom, i, c, v, fmt=fmt)
autowidth(ws_anom, [12, 18, 18, 10, 28, 12, 72, 14, 11, 14, 18, 34, 52])
wrap_all(ws_anom)

# ---- Sheet6 熔断处置与恢复 ----
ws_cb.cell(row=1, column=1, value=f"{BRAND} · {EXP_ID} 护栏熔断处置与恢复复核").font = TITLE_FONT
ws_cb.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
event_header = ["事件编号", "时间", "事件", "证据", "责任方", "备注"]
for c, h in enumerate(event_header, 1):
    put(ws_cb, 3, c, h, bold=True, fill=HDR_FILL)
for ri, ev in enumerate(events, 4):
    for c, v in enumerate(list(ev) + ["分钟级时间轴"], 1):
        put(ws_cb, ri, c, v, fmt=DT_FMT if c == 2 else None)
metric_start = 13
metric_rows = [
    ("预警签收时长", ("=ROUND((B6-B5)*1440,0)", warn_ack_minutes), "分钟", "ONDUTY-0108 - ALM-GUARD-0106；SLA≤10分钟"),
    ("熔断生效时长", ("=ROUND((B7-B6)*1440,0)", breaker_effect_minutes), "分钟", "SW-COUPON-AUTO-0112 - ONDUTY-0108；SLA≤15分钟"),
    ("熔断持续时长", ("=ROUND((B10-B6)*1440,0)", breaker_duration_minutes), "分钟", "06:00恢复 - 01:08确认熔断"),
    ("降级覆盖时长", ("=ROUND((B10-B7)*1440,0)", fallback_duration_minutes), "分钟", "06:00恢复 - 01:12降级生效"),
    ("完整降级小时", (f"=COUNTIF('护栏指标小时明细'!$AC${DATA_FIRST}:$AC${DATA_LAST},\"熔断降级\")", fallback_full_hours), "小时", "02/03/04/05点四个完整小时"),
    ("恢复观察小时", (f"=COUNTIF('护栏指标小时明细'!$AC${DATA_FIRST}:$AC${DATA_LAST},\"恢复观察\")", recovery_observation_hours), "小时", "06/07/08点恢复观察"),
    ("恢复后熔断次数", (f"=COUNTIFS('护栏指标小时明细'!$A${DATA_FIRST}:$A${DATA_LAST},\">=\"&B10,'护栏指标小时明细'!$AB${DATA_FIRST}:$AB${DATA_LAST},\"熔断触发\")", post_recovery_breaker_count), "次", "06:00恢复后不得再次触发熔断"),
    ("签收SLA结论", ("=IF(B13<=10,\"达标\",\"逾期\")", "达标"), "判定", "预警签收≤10分钟"),
    ("生效SLA结论", ("=IF(B14<=15,\"达标\",\"逾期\")", "达标"), "判定", "熔断生效≤15分钟"),
]
for c, h in enumerate(["指标", "数值", "单位", "复算口径"], 1):
    put(ws_cb, metric_start - 1, c, h, bold=True, fill=HDR_FILL)
for ri, row in enumerate(metric_rows, metric_start):
    for c, v in enumerate(row, 1):
        fmt = NUM2_FMT if c == 2 and isinstance(v, tuple) and isinstance(v[1], (int, float, Decimal)) else None
        put(ws_cb, ri, c, v, fmt=fmt)
autowidth(ws_cb, [20, 18, 12, 74, 18, 24])
wrap_all(ws_cb)

# ---- Sheet1 监控结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{BRAND} · {EXP_ID} 双11大促小时级实验运行质量监控结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
summary_rows = [
    ("监控小时数", (f"=COUNTA('小时分流稳定性明细'!$A${DATA_FIRST}:$A${DATA_LAST})", MONITOR_HOURS), "小时", "48小时连续监控"),
    ("分流UV小时次合计", (f"=SUM('小时分流稳定性明细'!$D${DATA_FIRST}:$D${DATA_LAST})", traffic_total), "UV小时次", "A/B逐小时UV合计"),
    ("A组UV小时次", (f"=SUM('小时分流稳定性明细'!$B${DATA_FIRST}:$B${DATA_LAST})", traffic_a), "UV小时次", "A组48小时合计"),
    ("B组UV小时次", (f"=SUM('小时分流稳定性明细'!$C${DATA_FIRST}:$C${DATA_LAST})", traffic_b), "UV小时次", "B组48小时合计"),
    ("A组累计占比", ("=ROUND(B6/B5,6)", float(q6(D(traffic_a) / D(traffic_total)))), "比例", "A组UV小时次/总UV小时次"),
    ("滚动6小时SRM窗口数", (f"=COUNTA('SRM漂移预警判定'!$A${SRM_FIRST}:$A${SRM_LAST})", ROLLING_WINDOWS), "窗口", "48-6+1=43"),
    ("SRM稳定窗口", (f"=COUNTIF('SRM漂移预警判定'!$M${SRM_FIRST}:$M${SRM_LAST},\"稳定\")", srm_counts["稳定"]), "窗口", "χ²<2.71"),
    ("SRM关注窗口", (f"=COUNTIF('SRM漂移预警判定'!$M${SRM_FIRST}:$M${SRM_LAST},\"关注\")", srm_counts["关注"]), "窗口", "2.71≤χ²<6.63"),
    ("SRM预警窗口", (f"=COUNTIF('SRM漂移预警判定'!$M${SRM_FIRST}:$M${SRM_LAST},\"预警\")", srm_counts["预警"]), "窗口", "6.63≤χ²<10.83"),
    ("SRM严重预警窗口", (f"=COUNTIF('SRM漂移预警判定'!$M${SRM_FIRST}:$M${SRM_LAST},\"严重预警\")", srm_counts["严重预警"]), "窗口", "χ²≥10.83"),
    ("SRM窗口计数闭合", ("=IF(B9=B10+B11+B12+B13,\"闭合\",\"不闭合\")", "闭合"), "校验", "窗口总数=稳定+关注+预警+严重预警"),
    ("SRM计数勾稽差", ("=B9-SUM(B10:B13)", srm_count_diff), "窗口", "应为0"),
    ("累计SRM卡方", ("=(B6-B5/2)^2/(B5/2)+(B7-B5/2)^2/(B5/2)", overall_srm["chi2"]), "χ²", "48小时累计A/B占比拟合检验"),
    ("累计SRM p值", ("=CHIDIST(B16,1)", overall_srm["p"]), "p", "df=1；保留6位小数"),
    ("常规小时", (f"=COUNTIF('护栏指标小时明细'!$AB${DATA_FIRST}:$AB${DATA_LAST},\"常规\")", hour_status_counts["常规"]), "小时", "无预警且无熔断"),
    ("预警小时", (f"=COUNTIF('护栏指标小时明细'!$AB${DATA_FIRST}:$AB${DATA_LAST},\"预警\")", hour_status_counts["预警"]), "小时", "综合预警但未触发熔断"),
    ("熔断触发小时", (f"=COUNTIF('护栏指标小时明细'!$AB${DATA_FIRST}:$AB${DATA_LAST},\"熔断触发\")", hour_status_counts["熔断触发"]), "小时", "熔断信号成立"),
    ("小时质量计数闭合", ("=IF(B4=B18+B19+B20,\"闭合\",\"不闭合\")", "闭合"), "校验", "监控小时数=常规+预警+熔断触发"),
    ("小时计数勾稽差", ("=B4-SUM(B18:B20)", hour_count_diff), "小时", "应为0"),
    ("确认异常时段", (f"=COUNTIF('异常时段标注'!$F${ANOM_FIRST}:$F${ANOM_LAST},\"确认异常\")", len(confirmed_anomalies)), "段", "ANOM-01/02/03"),
    ("候选排除时段", (f"=COUNTIF('异常时段标注'!$F${ANOM_FIRST}:$F${ANOM_LAST},\"候选排除\")", len(excluded_candidates)), "段", "CAND-01"),
    ("熔断签收时长", ("='熔断处置与恢复'!B13", warn_ack_minutes), "分钟", "预警发出到熔断确认"),
    ("熔断生效时长", ("='熔断处置与恢复'!B14", breaker_effect_minutes), "分钟", "确认到降级生效"),
    ("熔断持续时长", ("='熔断处置与恢复'!B15", breaker_duration_minutes), "分钟", "确认到恢复"),
    ("完整降级小时", ("='熔断处置与恢复'!B17", fallback_full_hours), "小时", "02/03/04/05点"),
    ("恢复后熔断次数", ("='熔断处置与恢复'!B19", post_recovery_breaker_count), "次", "06:00后无再次熔断"),
    ("最大滚动SRM卡方", (f"=MAX('SRM漂移预警判定'!$I${SRM_FIRST}:$I${SRM_LAST})", max_srm["chi2"]), "χ²", dt_key(max_srm["end_hour"]) + "窗口"),
    ("分流计数勾稽差", ("=B5-B6-B7", traffic_reconcile_diff), "UV小时次", "总UV-A-B，应为0"),
]
for c, h in enumerate(["指标", "数值", "单位", "复算口径/说明"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for ri, row in enumerate(summary_rows, 4):
    for c, v in enumerate(row, 1):
        fmt = None
        if c == 2 and isinstance(v, tuple):
            if ri in {8, 17}:
                fmt = RATIO6_FMT
            elif isinstance(v[1], int):
                fmt = INT_FMT
            elif isinstance(v[1], float):
                fmt = NUM4_FMT
        put(ws, ri, c, v, fmt=fmt)
autowidth(ws, [26, 18, 13, 72])
wrap_all(ws)

# ---- Sheet7 监控报告与后续动作 ----
report_rows = [
    ("监控结论", "48小时监控链路完整。分流在11-10 18:00-23:00出现bucket缓存漂移，滚动6小时SRM严重预警集中在22/23点窗口；11-11 01:00护栏熔断一次，01:12降级生效，06:00恢复，恢复后无再次熔断。"),
    ("运行质量判定", "实验监控结论为“可继续运行但须保留异常时段标注”。该结论只评价运行质量，不评价优惠券自动申领对转化率的因果效果。"),
    ("分流处置", "11-10 23:35完成bucket缓存强制刷新；11-11 00:00后新增流量按BM-242执行。11-10 18:00-23:00不得作为主效应未污染证据。"),
    ("护栏处置", f"11-11 01:00支付成功率相对劣化{breaker_rows[0]['pay_reldeg_pct']:.6f}%、B端错误率{breaker_rows[0]['b_err_pct']:.6f}%，同小时熔断触发；01:12关闭B组自动申领策略，03:40完成连接池修复，05:20通过复核，06:00恢复。"),
    ("异常标注", "确认异常3段：预热峰值+bucket缓存漂移、零点峰值+护栏熔断、晚间返场峰值+护栏预警；支付渠道例行维护候选因指标未越线而排除。"),
    ("后续动作1", "把bucket版本与边缘节点缓存年龄纳入SRM预警联动字段，严重预警时自动禁止追加放量。"),
    ("后续动作2", "零点开场前30分钟对优惠券规则引擎连接池做容量压测，支付成功率预警后自动生成熔断预案。"),
    ("后续动作3", "恢复观察3小时内保持小时级人工复核；若再次触发熔断，实验暂停并回滚到A组体验。"),
    ("后续动作4", "后续实验效应分析必须剔除或分层标注ANOM-01/02/03，不得把大促峰值冲击解释为实验效应。"),
]
write_table(ws_report, 1, ["项目", "内容"], report_rows, widths=[22, 126], title="监控报告结论与后续动作")

# 保存并回读验证公式缓存。
deliverable_name = "棉朵BloomBaby_双11大促实验小时级质量监控报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, "; ".join(formula_errors[:10])

# 独立回读关键计数，防止公式行列漂移。
wbv = openpyxl.load_workbook(deliverable_path, data_only=True, read_only=True)
assert wbv["监控结论总览"]["B4"].value == MONITOR_HOURS
assert wbv["监控结论总览"]["B5"].value == traffic_total
assert wbv["监控结论总览"]["B9"].value == ROLLING_WINDOWS
assert wbv["监控结论总览"]["B13"].value == srm_counts["严重预警"]
assert wbv["监控结论总览"]["B19"].value == hour_status_counts["预警"]
assert wbv["监控结论总览"]["B20"].value == hour_status_counts["熔断触发"]
assert wbv["监控结论总览"]["B31"].value == 0

# ============================================================
# 九、stats.json：全部衍生数字实算落盘
# ============================================================
def rr(x, nd=6):
    return round(float(x), nd)


def hour_list(rows):
    return [dt_key(r["hour"]) for r in rows]


key_guard = {dt_key(r["hour"]): OrderedDict([
    ("pay_reldeg_pct", rr(r["pay_reldeg_pct"], 4)),
    ("a_pay_rate", rr(r["a_pay_rate"], 6)),
    ("b_pay_rate", rr(r["b_pay_rate"], 6)),
    ("a_err_pct", rr(r["a_err_pct"], 4)),
    ("b_err_pct", rr(r["b_err_pct"], 4)),
    ("err_diff_pp", rr(r["err_diff_pp_actual"], 4)),
    ("b_p95_ms", r["b_p95_ms"]),
    ("lat_diff_ms", r["lat_diff_ms"]),
    ("b_complaints_per10k", rr(r["b_comp_per10k"], 4)),
    ("comp_ratio", rr(r["comp_ratio"], 4)),
    ("warning", r["warning_signal"]),
    ("breaker", r["breaker_signal"]),
]) for r in traffic_rows if r["warning_signal"] or r["breaker_signal"] or r["idx"] in {24, 25, 26, 30}}

stats = OrderedDict([
    ("task", OrderedDict([
        ("tid", TID), ("brand", BRAND), ("experiment_id", EXP_ID), ("experiment_name", EXP_NAME),
        ("monitor_start", dt_key(MONITOR_START)), ("monitor_hours", MONITOR_HOURS),
        ("rolling_window_hours", ROLLING_N), ("rolling_windows", ROLLING_WINDOWS),
    ])),
    ("traffic", OrderedDict([
        ("total_uv_hours", traffic_total), ("a_uv_hours", traffic_a), ("b_uv_hours", traffic_b),
        ("a_share", rr(traffic_a / traffic_total, 6)), ("b_share", rr(traffic_b / traffic_total, 6)),
        ("planned_share", PLANNED_SHARE), ("reconcile_diff", traffic_reconcile_diff),
        ("peak_uv_hours", max(r["total_uv"] for r in traffic_rows)),
        ("peak_hour", dt_key(max(traffic_rows, key=lambda x: x["total_uv"])["hour"])),
    ])),
    ("srm", OrderedDict([
        ("counts", OrderedDict((k, srm_counts[k]) for k in ["稳定", "关注", "预警", "严重预警"])),
        ("count_diff", srm_count_diff),
        ("overall_chi2", rr(overall_srm["chi2"], 6)), ("overall_p", rr(overall_srm["p"], 6)),
        ("max_chi2", rr(max_srm["chi2"], 6)), ("max_chi2_window_end", dt_key(max_srm["end_hour"])),
        ("critical_windows", [OrderedDict([
            ("window", f"{dt_key(r['start_hour'])}~{dt_key(r['end_hour'])}"),
            ("chi2", rr(r["chi2"], 6)), ("p", rr(r["p"], 6)), ("a_share", rr(r["share_a"], 6)),
        ]) for r in srm_rows if r["level"] == "严重预警"]),
        ("warning_windows", [OrderedDict([
            ("window", f"{dt_key(r['start_hour'])}~{dt_key(r['end_hour'])}"),
            ("chi2", rr(r["chi2"], 6)), ("p", rr(r["p"], 6)), ("a_share", rr(r["share_a"], 6)),
        ]) for r in srm_rows if r["level"] == "预警"]),
    ])),
    ("guardrails", OrderedDict([
        ("hour_status_counts", OrderedDict((k, hour_status_counts[k]) for k in ["常规", "预警", "熔断触发"])),
        ("count_diff", hour_count_diff),
        ("warning_hours", hour_list(warning_rows)),
        ("breaker_hours", hour_list(breaker_rows)),
        ("key_hours", key_guard),
    ])),
    ("circuit_breaker", OrderedDict([
        ("warning_ack_minutes", int(warn_ack_minutes)),
        ("breaker_effect_minutes", int(breaker_effect_minutes)),
        ("breaker_duration_minutes", int(breaker_duration_minutes)),
        ("fallback_duration_minutes", int(fallback_duration_minutes)),
        ("fallback_full_hours", fallback_full_hours),
        ("recovery_observation_hours", recovery_observation_hours),
        ("post_recovery_breaker_count", post_recovery_breaker_count),
    ])),
    ("anomalies", OrderedDict([
        ("confirmed_count", len(confirmed_anomalies)), ("excluded_count", len(excluded_candidates)),
        ("items", [OrderedDict([
            ("code", a["code"]), ("start", dt_key(a["start"])), ("end", dt_key(a["end"])),
            ("type", a["type"]), ("conclusion", a["conclusion"]), ("duration_hours", a["duration_hours"]),
            ("impact_uv_hours", a["impact_uv"]), ("warning_hours", a["warning_hours"]),
            ("breaker_hours", a["breaker_hours"]), ("srm_critical_windows", a["srm_critical_windows"]),
        ]) for a in anomalies]),
    ])),
    ("quality", OrderedDict([
        ("formula_cells", len(expected_cache)),
        ("formula_cache_errors", len(formula_errors)),
        ("attachments", len([f for f in os.listdir(ATT) if f.endswith(".xlsx")])),
        ("deliverables", len([f for f in os.listdir(DEL) if f.endswith(".xlsx")])),
        ("count_reconcile_diff", srm_count_diff + hour_count_diff + traffic_reconcile_diff),
    ])),
])
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("stats.json done")

# ============================================================
# 十、spec.json / TASK.md / docs 任务档案
# ============================================================
def fmt_pct6(x):
    return f"{x * 100:.6f}%"


def fmt_num(x, nd=2):
    return f"{x:.{nd}f}"


crit_desc = "；".join(f"{x['window']} χ²={x['chi2']:.3f}/p={x['p']:.6f}" for x in stats["srm"]["critical_windows"])
warning_desc = "；".join(f"{x['window']} χ²={x['chi2']:.3f}/p={x['p']:.6f}" for x in stats["srm"]["warning_windows"])
row0000 = next(r for r in traffic_rows if r["hour"] == datetime(2025, 11, 11, 0, 0))
row0100 = next(r for r in traffic_rows if r["hour"] == datetime(2025, 11, 11, 1, 0))

attach_list = "附件01_大促实验监控任务与实验基线.xlsx；附件02_小时级分流与SRM监控明细.xlsx；附件03_护栏指标小时级监控明细.xlsx；附件04_监控预警与熔断规则矩阵.xlsx；附件05_大促峰值事件与运维变更日志.xlsx"

prompt = f"""你是{BRAND}实验平台与增长分析联合值班组的资深实验运行质量监控专家。双11大促期间，{EXP_ID}（{EXP_NAME}）正在结算页运行。请仅依据附件01-05，对2025-11-10 00:00至2025-11-11 23:00共48个小时批次做运行质量监控，并输出完整Excel报告。不要使用外部资料，不要评价实验对转化率的因果效果。

必须完成的工作：
1. 建立48小时分流监控索引，核对A/B UV、UV小时次、大促阶段、bucket版本、批次延迟和缺失分钟。
2. 按附件04规则计算43个滚动6小时SRM窗口：观察值、期望值、卡方分项、卡方统计量、p值、A组占比、稳定/关注/预警/严重预警等级与处置要求。p值保留6位小数，卡方必须能手算复核。
3. 逐小时复算护栏指标：支付成功率相对劣化、页面错误率差、P95延迟差、投诉/万UV与倍比；严格按附件04判定预警与熔断信号。
4. 还原熔断处置时间轴：01:06告警、01:08确认、01:12降级生效、03:40修复、05:20复核、06:00恢复；计算签收、生效、持续、降级覆盖和恢复观察时长。
5. 标注异常时段：区分预热峰值+bucket缓存漂移、零点峰值+护栏熔断、晚间返场峰值+护栏预警；对支付渠道例行维护候选做纳入或排除判断。必须区分大促峰值冲击、配置故障和服务故障，不得互相混同。
6. 输出分流稳定性、SRM漂移、护栏熔断、异常时段、处置恢复和后续动作；说明哪些时段不得作为实验效应证据。
7. 输出一份Excel监控报告，至少包含监控结论总览、小时分流稳定性明细、SRM漂移预警判定、护栏指标小时明细、异常时段标注、熔断处置与恢复、监控报告与后续动作。

硬性要求：48小时计数闭合；43个SRM窗口计数闭合；总UV小时次=A组+B组，勾稽差=0；常规/预警/熔断触发小时合计=48；所有比例保留6位小数；关键汇总、SRM、护栏判定、异常影响和熔断SLA使用真实Excel公式，并保留可回读的OOXML缓存值。"""

steps = [
    "读取附件01确认实验边界、48小时监控窗口、小时UV与UV小时次口径，并明确本题只做运行质量监控。",
    "读取附件02逐小时分流明细，核对A/B UV、bucket版本、批次延迟、缺失分钟和大促峰值阶段。",
    "按附件04滚动6小时规则实算43个SRM窗口的卡方、p值、占比偏差、等级和处置要求，识别bucket缓存漂移证据。",
    "读取附件03逐小时护栏原始计数，按支付成功率、错误率、P95延迟、投诉率四类规则实算预警和熔断信号。",
    "结合附件05事件与变更日志还原告警、签收、降级、修复、复核、恢复时间轴，计算分钟级SLA和完整降级小时。",
    "按附件04异常标注规则区分确认异常与候选排除，标注大促峰值冲击、配置故障、服务故障的边界。",
    "完成计数闭合、勾稽差、公式缓存和独立回读校验，形成可审计Excel小时级质量监控报告。",
]

golden = f"""《{deliverable_name}》目标结论

一、总体结论
本次监控覆盖2025-11-10 00:00至2025-11-11 23:00共48个小时批次，合计{traffic_total:,}个UV小时次，其中A组{traffic_a:,}、B组{traffic_b:,}，A组累计占比{traffic_a / traffic_total * 100:.6f}%。分流计数勾稽差为0，监控链路无缺失分钟。结论是实验可继续运行，但必须保留3段确认异常标注；该结论只说明运行质量，不说明优惠券自动申领策略的因果效果。

二、分流稳定性与SRM漂移
48小时累计SRM卡方为{overall_srm['chi2']:.3f}，p={overall_srm['p']:.6f}，累计层面未达到严重漂移。但滚动6小时窗口揭示短时故障：43个窗口中稳定{srm_counts['稳定']}个、关注{srm_counts['关注']}个、预警{srm_counts['预警']}个、严重预警{srm_counts['严重预警']}个，计数闭合并与43个窗口勾稽一致。严重预警为{crit_desc}；预警为{warning_desc}。根因不是自然峰值，而是11-10 18:00-23:00边缘节点仍读旧bucket映射；23:35强制刷新后，11-11零点新增流量恢复BM-242。

三、护栏指标与熔断
小时质量状态为常规{hour_status_counts['常规']}小时、预警{hour_status_counts['预警']}小时、熔断触发{hour_status_counts['熔断触发']}小时，合计48小时闭合。预警小时为{"、".join(hour_list(warning_rows))}。11-11 00:00支付成功率相对劣化{row0000['pay_reldeg_pct']:.6f}%，构成预警；01:00相对劣化{row0100['pay_reldeg_pct']:.6f}%，B端错误率{row0100['b_err_pct']:.6f}%、错误率差{row0100['err_diff_pp_actual']:.6f}pp、P95延迟{row0100['b_p95_ms']}ms，同时满足熔断条件。预热峰值21:00和返场峰值21:00各有护栏预警，但未达到熔断阈值。

四、熔断处置与恢复
01:05小时批次闭合，01:06告警发出，01:08值班经理确认熔断，01:12自动申领模块降级生效。预警签收{int(warn_ack_minutes)}分钟、熔断生效{int(breaker_effect_minutes)}分钟，分别满足10分钟和15分钟SLA。03:40优惠券规则引擎连接池修复，02/03/04三个完整清洁小时复核后，06:00恢复B组实验策略；02-05共四个完整降级小时。熔断持续{int(breaker_duration_minutes)}分钟，降级覆盖{int(fallback_duration_minutes)}分钟，恢复观察{recovery_observation_hours}小时，恢复后熔断0次。

五、异常时段标注
确认异常3段：ANOM-01为11-10 18:00-23:00预热峰值+bucket缓存漂移，影响{confirmed_anomalies[0]['impact_uv']:,}UV小时次并含2个SRM严重预警窗口；ANOM-02为11-11 00:00-01:00零点峰值+护栏熔断，影响{confirmed_anomalies[1]['impact_uv']:,}UV小时次并含1个熔断触发小时；ANOM-03为11-11 20:00-21:00晚间返场峰值+护栏预警，影响{confirmed_anomalies[2]['impact_uv']:,}UV小时次并含1个预警小时。CAND-01支付渠道例行维护因护栏未越线且SRM无异常，明确候选排除。

六、后续动作
第一，bucket版本、边缘节点缓存年龄和SRM严重预警联动，严重预警自动禁止追加放量。第二，零点开场前30分钟完成优惠券规则引擎连接池压测，支付成功率预警后自动生成熔断预案。第三，恢复观察3小时内保持人工复核；再次熔断即暂停实验并回滚A组体验。第四，后续实验效应分析必须剔除或分层标注ANOM-01/02/03，不得把大促峰值冲击、配置故障或服务故障解释为实验效应。

七、交付物说明
交付物包含监控结论总览、小时分流稳定性明细、SRM漂移预警判定、护栏指标小时明细、异常时段标注、熔断处置与恢复、监控报告与后续动作7张工作表。关键汇总、滚动SRM、护栏判定、异常影响和熔断SLA均为真实Excel公式并保留OOXML缓存值，公式缓存回读零误差。"""

rubrics = [
    [
        "监控范围与小时级索引完整性",
        f"正确建立2025-11-10 00:00至2025-11-11 23:00共{MONITOR_HOURS}个小时批次索引，逐小时核对A/B UV、UV小时次、大促阶段、bucket版本、数据质量、批次延迟和缺失分钟；总UV小时次{traffic_total:,}，A组{traffic_a:,}，B组{traffic_b:,}。",
        "小时级实时监控的第一控制点是时间轴和对象边界；漏小时或把UV小时次当全局去重用户，会使SRM、护栏和异常影响量全部失真。",
        "附件01「实验基线」「口径说明」、附件02「小时分流明细」；交付物「小时分流稳定性明细」A-J列。",
        f"监控小时数48；总UV小时次{traffic_total:,}；A+B-总计勾稽差0；缺失分钟0。",
        "可以按小时批次展示负载，但必须明确跨小时不全局去重；流量阶段命名可略有差异，时间点不得错位。",
        "只做日级汇总、漏掉小时、把48小时UV小时次写成独立用户、未核对bucket版本或数据质量。",
    ],
    [
        "滚动6小时SRM计算与等级判定",
        f"正确计算43个滚动6小时SRM窗口，输出观察值、期望值、卡方分项、卡方统计量、p值、A组占比、等级和处置要求；稳定{srm_counts['稳定']}、关注{srm_counts['关注']}、预警{srm_counts['预警']}、严重预警{srm_counts['严重预警']}。",
        "SRM必须用滚动窗口识别短时漂移；累计占比合格不能掩盖大促期间若干小时的结构性分流故障。",
        "附件02「SRM计算口径」、附件04「SRM规则」；交付物「SRM漂移预警判定」A-N列。",
        "窗口数43；df=1；p值保留6位小数；χ²临界2.71/6.63/10.83；窗口计数勾稽差0。",
        "p值可用CHIDIST或等价统计函数复算；只要窗口、期望、卡方和等级一致，不因展示小数位顺序差异判失败。",
        "用48小时累计卡方替代滚动窗口、窗口数错、期望不按50/50、把关注和预警阈值颠倒、p值无法手算复核。",
    ],
    [
        "bucket缓存漂移根因与峰值冲击区隔",
        f"正确识别11-10 18:00-23:00预热峰值期间bucket缓存漂移：严重预警窗口为{crit_desc}；23:35缓存强制刷新后恢复，不得把该漂移归因于自然大促峰值。",
        "大促峰值只会放大样本量和检验灵敏度，不会自动造成系统性A/B占比偏移；根因判定必须结合bucket版本与运维变更证据。",
        "附件02「分流系统快照」、附件05「运维变更日志」；交付物「异常时段标注」ANOM-01。",
        "严重预警窗口2个；预警窗口2个；ANOM-01影响UV小时次容差0。",
        "若表述为配置故障、缓存漂移或bucket映射异常均可；但必须承认峰值冲击是放大因素而非根因。",
        "把所有漂移写成大促正常现象、忽略23:35修复、不引用bucket版本证据、把后续BM-242流量也判为污染。",
    ],
    [
        "护栏指标逐小时复算",
        "正确复算支付成功率相对劣化、页面错误率差、P95延迟差、投诉/万UV与倍比，并按G1-G4判定支付、错误、延迟、投诉预警；不得只看单一指标。",
        "护栏监控的目标是保护交易链路和用户体验；支付成功率、可用性、容量和用户影响必须联合判定。",
        "附件03「小时护栏原始明细」「指标口径说明」、附件04「护栏规则」；交付物「护栏指标小时明细」L-AB列。",
        "预警小时恰为2025-11-10 21:00、2025-11-11 00:00、2025-11-11 21:00；比例保留6位小数，关键率差容差0.05pp。",
        "投诉率可以作为辅助确认而非独立熔断项；延迟规则不单独熔断但必须进入预警证据链。",
        "把支付成功率下降直接当实验效果、漏掉错误率或延迟、把单小时预警规则与连续2小时规则混用、只复制原始计数不复算比率。",
    ],
    [
        "熔断触发条件与小时质量状态闭合",
        f"正确判定11-11 01:00为唯一熔断触发小时：支付相对劣化{row0100['pay_reldeg_pct']:.6f}%、B端错误率{row0100['b_err_pct']:.6f}%；小时质量状态为常规{hour_status_counts['常规']}、预警{hour_status_counts['预警']}、熔断{hour_status_counts['熔断触发']}，合计48。",
        "熔断是运行质量控制，不是实验效果评价；必须由规则阈值触发，且熔断小时与预警小时不能重复计数。",
        "附件04「护栏规则」「熔断动作矩阵」；交付物「护栏指标小时明细」Z-AC列、「监控结论总览」。",
        "熔断触发小时1；小时计数勾稽差0；熔断触发时间容差0小时。",
        "支付或错误任一熔断条件成立即可；本题两者同时成立，回答应体现主要证据。",
        "把预警小时也算熔断、漏掉01:00、把02:00首个完整降级小时当触发小时、三类小时合计不等于48。",
    ],
    [
        "熔断处置时间轴与SLA复核",
        f"准确还原01:05批次闭合、01:06告警、01:08确认、01:12降级生效、03:40修复、05:20复核、06:00恢复；签收{int(warn_ack_minutes)}分钟、生效{int(breaker_effect_minutes)}分钟、熔断持续{int(breaker_duration_minutes)}分钟、完整降级{fallback_full_hours}小时、恢复观察{recovery_observation_hours}小时。",
        "熔断机制的价值取决于分钟级执行闭环；只写‘已熔断’但没有签收、生效、修复、复核和恢复证据，无法证明风险被控制。",
        "附件04「熔断动作矩阵」、附件05「值班告警签收日志」「运维变更日志」；交付物「熔断处置与恢复」。",
        "签收SLA≤10分钟且实际2分钟；生效SLA≤15分钟且实际4分钟；恢复后熔断0次。",
        "分钟数允许因秒级四舍五入差1分钟，但事件顺序、日期小时和SLA结论不得变。",
        "把01:00当降级生效、漏掉恢复复核、把完整降级小时算成3或5、不判断SLA是否达标。",
    ],
    [
        "异常时段标注与候选排除",
        f"正确标注3段确认异常和1段候选排除：ANOM-01预热峰值+bucket缓存漂移、ANOM-02零点峰值+护栏熔断、ANOM-03晚间返场峰值+护栏预警；CAND-01因护栏未越线且SRM无异常而排除。",
        "异常标注要求证据驱动；过度标注会把正常外部事件当故障，不足标注会污染后续实验效应解释。",
        "附件04「异常标注规则」、附件05「大促事件日历」「候选冲击事件」；交付物「异常时段标注」。",
        "确认异常3段、候选排除1段；ANOM影响UV小时次与预警/熔断/SRM窗口计数容差0。",
        "异常名称可重写，但起止小时、类型边界、结论和证据编号必须一致；候选排除必须明说理由。",
        "只标注熔断不标注SRM漂移、把支付渠道维护强行纳入异常、漏掉返场峰值预警、没有说明不得作为实验效应证据。",
    ],
    [
        "运行质量结论边界",
        "明确结论是“可继续运行但须保留异常时段标注”，并说明本题不评价优惠券自动申领对转化率的因果效果；异常时段后续分析应剔除或分层。",
        "监控实验运行质量与检验实验指标差异是不同任务；把护栏波动写成实验效果显著或不显著，属于越界结论。",
        "附件01「实验基线」「监控任务清单」；交付物「监控报告与后续动作」。",
        "不得出现放量/放弃实验结论；必须至少写出3段异常对后续效应分析的处理要求。",
        "可以建议继续监控、容量加固或复核分流，但不得替代正式实验结果检验。",
        "直接宣布实验有效/无效、把支付成功率护栏当主要转化指标、没有运行质量结论、忽略异常时段污染边界。",
    ],
    [
        "Excel公式、OOXML缓存与计数闭合",
        f"交付物关键汇总、逐小时分流、滚动SRM、护栏判定、异常影响和熔断SLA使用真实Excel公式；{len(expected_cache)}个公式单元格缓存回读零误差；SRM窗口、小时质量状态、总UV计数闭合，勾稽差=0。",
        "监控报告必须可复算、可审计；硬编码结果、无缓存公式或计数不闭合会让值班复盘无法验证。",
        "交付物全部工作表，尤其「监控结论总览」「SRM漂移预警判定」「护栏指标小时明细」「熔断处置与恢复」。",
        "公式缓存误差0；计数勾稽差0；比例6位小数；p值6位小数。",
        "公式可以采用等效Excel写法，但引用区域、判定逻辑和缓存结果不得偏离；人工说明不能替代公式。",
        "只贴静态数字、公式无缓存、COUNTIF/SUMIF范围错位、中文文本误以=开头、三类计数不闭合。",
    ],
    [
        "大促实时监控自动化改进（加分项）",
        "在完成基础监控外提出至少3项可执行改进：bucket版本/缓存年龄联动SRM严重预警、峰值前连接池容量压测、支付预警自动生成熔断预案、恢复观察期人工复核、异常标签回流实验分析层。",
        "高质量运行监控不仅复盘本次故障，还应把大促小时级风险沉淀为自动门禁，降低下一次峰值期间的检测和处置延迟。",
        "交付物「监控报告与后续动作」；附件04「熔断动作矩阵」「异常标注规则」。",
        "至少3项改进，每项与本次SRM漂移、护栏熔断、恢复复核或异常标注证据直接对应。",
        "改进可偏流程、系统或数据治理，但不得改变本题已给定的预警阈值和熔断事实。",
        "泛泛写加强监控或培训、未引用具体小时/规则/事件、建议绕过熔断继续放量、把自动化告警替代复核责任。",
    ],
]

spec = OrderedDict([
    ("tid", TID),
    ("s2", "业务实验与因果评估工作流"),
    ("s3", "监控实验运行质量"),
    ("industry", "零售电商"),
    ("meta_hit", False),
    ("skill_desc", ""),
    ("roles", ""),
    ("ability_options", ""),
    ("ability", "待领题后按平台技能能力选项勾选（spec-pending）"),
    ("ability_pick", []),
    ("qualification", "9年以上电商实验平台、增长分析与交易链路稳定性治理经验，主导过双11/618大促期间A/B实验小时级监控、SRM漂移定位、护栏指标熔断、特性开关降级恢复、异常时段标注和实验证据污染隔离；熟悉滚动窗口卡方检验、支付成功率/错误率/延迟/投诉护栏、分钟级值班SLA和可审计Excel监控底稿。"),
    ("prompt", prompt),
    ("attach_list", attach_list),
    ("long_attach1", "5份附件分别承载实验监控基线与口径、48小时分流原始明细、48小时护栏原始计数、SRM/护栏/熔断/异常标注权威规则、大促事件与运维变更证据。小时级质量监控必须跨附件关联分流数据、护栏数据、阈值规则和运维时间轴，缺少任一附件都无法唯一复算滚动SRM漂移、护栏熔断、异常时段边界或分钟级恢复SLA，因此必须作为长附件提供。"),
    ("steps", steps),
    ("golden", golden),
    ("deliverable", deliverable_name),
    ("long_attach2", "理想回复附件是完整Excel小时级实验运行质量监控报告，内含48小时分流明细、43个滚动SRM窗口、护栏指标逐小时判定、熔断处置恢复、异常时段标注、计数闭合和公式缓存；仅文本回复无法承载逐小时证据链、卡方手算复核、COUNTIFS/SUMIFS汇总、分钟级SLA和勾稽差校验，因此必须提供。"),
    ("rubrics", rubrics),
    ("online", False),
    ("difficulty", "high"),
    ("position", "实验运行质量监控专家"),
])
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w"), ensure_ascii=False, indent=1)
print("spec.json done")

task_md = f"""# {TID}

- 二级 skill：业务实验与因果评估工作流
- 三级 skill：监控实验运行质量
- 场景：{BRAND} 双11大促期间运行中实验 {EXP_ID}（{EXP_NAME}）48小时小时级质量监控：分流稳定性+滚动6小时SRM漂移预警+护栏指标熔断+异常时段标注（预热/零点/返场峰值冲击）
- 模板来源：无同 s3 参考包（P2 量产）；结构参照近期干净 P2 包 7709037506009239332 的公式缓存机制
- meta_hit=false：skill_desc/roles/ability_options 留空、ability_pick=[]，领题后回填（spec-pending）
- 状态：答案包已生成（待领题/填表/豆包实验）
- 附件：5 份；交付物：1 份
- 产物：answer.json(94行) / tmp/spec.json / tmp/gen_data.py / tmp/stats.json / tmp/rubrics_fill.json / tmp/form_extra.json / tmp/fill_task.js / tmp/upload_files.js

## 场景摘要

{BRAND}结算页优惠券自动申领实验在2025-11-10 00:00至2025-11-11 23:00接受小时级运行质量监控。监控覆盖双11预热、零点开场、晚间返场三个峰值。核心任务是识别分流稳定性、滚动6小时SRM漂移、护栏指标熔断和大促异常时段，不评价实验因果效果。11-10 18:00-23:00出现bucket缓存漂移；11-11 01:00护栏熔断，01:12降级生效，06:00恢复。

## 关键数字（stats.json 自洽证据）

- 监控范围：48小时、{traffic_total:,} UV小时次；A组{traffic_a:,}、B组{traffic_b:,}；A组占比{traffic_a / traffic_total * 100:.6f}%；总UV计数勾稽差0。
- SRM：滚动6小时窗口43个；稳定{srm_counts['稳定']}、关注{srm_counts['关注']}、预警{srm_counts['预警']}、严重预警{srm_counts['严重预警']}；最大χ²={max_srm['chi2']:.3f}（{dt_key(max_srm['end_hour'])}窗口）。
- 严重预警：{crit_desc}；累计SRM χ²={overall_srm['chi2']:.3f}，p={overall_srm['p']:.6f}。
- 护栏：常规{hour_status_counts['常规']}小时、预警{hour_status_counts['预警']}小时、熔断{hour_status_counts['熔断触发']}小时，合计48闭合；预警小时={"、".join(hour_list(warning_rows))}。
- 熔断：11-11 01:00触发，支付相对劣化{row0100['pay_reldeg_pct']:.6f}%、B端错误率{row0100['b_err_pct']:.6f}%；签收{int(warn_ack_minutes)}分钟、生效{int(breaker_effect_minutes)}分钟、持续{int(breaker_duration_minutes)}分钟、恢复后熔断0次。
- 异常：确认异常3段、候选排除1段；ANOM-01/02/03分别对应bucket缓存漂移、零点护栏熔断、返场峰值预警。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。
"""
open(os.path.join(PKG, "TASK.md"), "w").write(task_md)

docs_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(docs_dir, exist_ok=True)
docs_md = f"""---
title: 监控实验运行质量（双11大促小时级实时监控+SRM漂移+护栏熔断） 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: 2026-12-03
updated: 2026-12-03
owner: self
source: ai
---

# 监控实验运行质量 · 双11大促小时级实时监控

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 业务实验与因果评估工作流 |
| 三级Skill | 监控实验运行质量 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {BRAND}双11大促期间运行中实验{EXP_ID}（{EXP_NAME}）的小时级质量监控：48小时分流稳定性、滚动6小时SRM漂移预警、护栏指标熔断、异常时段标注（预热/零点/返场峰值冲击） |
| 状态 | 待领取（答案包已生成，spec-pending） |
| 提交通道 | Xpert mark-v3 表单（领题补 meta 后 → 豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending，领题后回填）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**大促期间小时级实时监控+熔断**：时间粒度为小时/分钟，判例类型为运行中SRM漂移、护栏熔断、降级恢复和大促峰值冲击标注。
- 与同波 T5「长周期实验周度质量巡检」区隔：T5关注成熟期偏差、样本流失和长周期外部冲击，不做分钟级熔断时间轴。
- 与同波 T6「多实验并行运行质量监控」区隔：T6关注互斥污染、bucket冲突和流量争夺；本题只有一个运行中实验，核心是单实验在双11峰值下的小时级质量证据链。
- 本题不评价实验对转化率的因果效果；支付成功率是护栏指标，不是实验主效应结论。

## 关键数字（tmp/stats.json 实算）

- 监控范围：48小时、{traffic_total:,} UV小时次；A组{traffic_a:,}、B组{traffic_b:,}；A组累计占比{traffic_a / traffic_total * 100:.6f}%；总UV=A+B，勾稽差0。
- SRM：滚动6小时窗口43个；稳定{srm_counts['稳定']}、关注{srm_counts['关注']}、预警{srm_counts['预警']}、严重预警{srm_counts['严重预警']}；最大χ²={max_srm['chi2']:.3f}（{dt_key(max_srm['end_hour'])}）；累计χ²={overall_srm['chi2']:.3f}、p={overall_srm['p']:.6f}。
- 严重预警窗口：{crit_desc}；预警窗口：{warning_desc}。
- 护栏小时质量：常规{hour_status_counts['常规']}、预警{hour_status_counts['预警']}、熔断触发{hour_status_counts['熔断触发']}，合计48闭合；预警小时={"、".join(hour_list(warning_rows))}。
- 熔断：11-11 01:00触发，支付相对劣化{row0100['pay_reldeg_pct']:.6f}%、B端错误率{row0100['b_err_pct']:.6f}%、错误率差{row0100['err_diff_pp_actual']:.6f}pp、P95延迟{row0100['b_p95_ms']}ms；01:08确认、01:12降级生效、06:00恢复。
- SLA：签收{int(warn_ack_minutes)}分钟、熔断生效{int(breaker_effect_minutes)}分钟、熔断持续{int(breaker_duration_minutes)}分钟、完整降级{fallback_full_hours}小时、恢复观察{recovery_observation_hours}小时、恢复后熔断0次。
- 异常标注：确认异常3段（ANOM-01/02/03）、候选排除1段（CAND-01）；CAND-01因护栏未越线且SRM无异常而排除。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/`（5） | 附件01_大促实验监控任务与实验基线.xlsx, 附件02_小时级分流与SRM监控明细.xlsx, 附件03_护栏指标小时级监控明细.xlsx, 附件04_监控预警与熔断规则矩阵.xlsx, 附件05_大促峰值事件与运维变更日志.xlsx |
| `deliverables/`（1） | {deliverable_name}（7 sheet：监控结论总览/小时分流稳定性明细/SRM漂移预警判定/护栏指标小时明细/异常时段标注/熔断处置与恢复/监控报告与后续动作） |
| `tmp/` | spec.json / gen_data.py / stats.json / rubrics_fill.json / form_extra.json / fill_task.js / upload_files.js |

## 豆包实验记录

- 状态：未实测（答案包已生成，待领取后按 SUBMISSION_SOP 流程实测回填）。
"""
open(os.path.join(docs_dir, f"{TID}.md"), "w").write(docs_md)
print("TASK/docs done")
print(f"DONE tid={TID}; uv={traffic_total}; srm={dict(srm_counts)}; hours={dict(hour_status_counts)}; formulas={len(expected_cache)}")
