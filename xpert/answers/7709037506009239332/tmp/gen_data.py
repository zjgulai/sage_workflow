#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037506009239332 客服知识与话术工作流 > 核验客服政策口径（P2，meta_hit=false）
场景：棉朵BloomBaby 退换货/质保政策 2026-03-01 更新后，对 42 条存量客服话术与知识条目做口径一致性
      核验，覆盖退货窗口、质保承诺、运费承担、生效日过渡、多渠道一致性五个维度；输出一致/轻微/重大/
      阻断分级、旧质保期阻断判例、生效日跨界工单、整改闭环与复核 SLA。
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

TID = "7709037506009239332"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH = "2026-03政策更新"
POLICY_VERSION = "PB-2026-03"
POLICY_EFFECTIVE = date(2026, 3, 1)
REVIEW_DATE = date(2026, 3, 18)
TRACK_DATE = date(2026, 3, 25)
TOTAL_ITEMS = 42
NEW_RETURN_DAYS = 30
NEW_QUALITY_RETURN_DAYS = 45
NEW_WARRANTY_DAYS = 180
AVG_FREIGHT_YUAN = Decimal("12")
RETURN_GOODWILL_RATE = Decimal("0.04")
WARRANTY_GOODWILL_RATE = Decimal("0.03")
GRADES = ["一致", "轻微", "重大", "阻断"]
SEVERITY_TO_GRADE = {0: "一致", 1: "轻微", 2: "重大", 3: "阻断"}
GRADE_TO_SEVERITY = {v: k for k, v in SEVERITY_TO_GRADE.items()}
DIM_NAMES = {"R": "退货窗口", "W": "质保承诺", "F": "运费承担", "E": "生效日过渡", "M": "多渠道一致性"}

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
# 二、42 条存量话术/知识条目的主数据与五维偏差规则
# ============================================================
CHANNELS = ["平台旗舰店", "内容电商店", "自营平台店", "微信小程序", "客服热线", "社群私域"]
ENTRY_TYPES = ["客服话术", "知识条目", "工单宏", "FAQ模板"]
CATEGORIES = ["婴童洗护", "喂养用品", "益智玩具", "寝居用品", "出行用品", "棉品服饰"]
TEAMS = ["客服知识运营组", "售后体验组", "渠道客服一组", "渠道客服二组"]
REVIEWERS = ["知识质检A", "知识质检B", "政策复核C", "售后复核D"]

FEE_CORRECT = "质量卖家承担，非质量买家承担"
FEE_MISSING = "未说明运费承担"
FEE_BUYER_ALL = "全部买家承担"
FEE_SELLER_ALL = "全部卖家承担"
FEE_QUALITY_BLOCK = "质量问题买家承担且拒绝补偿"
TRANSITION_CORRECT = "按工单创建日适用新政"
TRANSITION_MISSING = "未说明过渡规则"
TRANSITION_ORDER_ONLY = "仅按订单日期适用旧政"

# R=退货窗口，W=质保承诺，F=运费承担，E=生效日过渡，M=多渠道一致性。
# 0一致/1轻微/2重大/3阻断。29-42号全部为一致对照组。
SEV_PLAN = {
    1: {"W": 3, "F": 1}, 2: {"E": 3, "R": 1}, 3: {"M": 3, "W": 1},
    4: {"R": 3}, 5: {"W": 3, "M": 3}, 6: {"R": 3, "F": 3},
    7: {"R": 2}, 8: {"R": 2, "W": 2}, 9: {"R": 2}, 10: {"W": 2},
    11: {"W": 2}, 12: {"F": 2, "E": 2}, 13: {"F": 2, "M": 2}, 14: {"E": 2},
    15: {"E": 2}, 16: {"M": 2},
    17: {"R": 1}, 18: {"R": 1, "W": 1}, 19: {"R": 1}, 20: {"W": 1},
    21: {"W": 1}, 22: {"F": 1}, 23: {"F": 1}, 24: {"E": 1},
    25: {"E": 1}, 26: {"M": 1}, 27: {"M": 1}, 28: {"M": 1},
}
assert len(SEV_PLAN) == 28


def return_values_for(idx, severity):
    if severity == 0:
        return NEW_RETURN_DAYS, NEW_QUALITY_RETURN_DAYS
    if severity == 1:
        if idx == 17:
            return 33, 45  # 恰压线：+3天为轻微上限
        if idx == 18:
            return 30, 42  # 恰压线：质量退货-3天为轻微上限
        return 32, 45
    if severity == 2:
        if idx == 7:
            return 37, 45  # 恰压线：+7天为重大上限
        if idx == 8:
            return 30, 38  # 恰压线：质量退货-7天为重大上限
        return 36, 45
    if idx == 4:
        return 0, 0  # 错误写成不支持退货
    return 7, 30  # 旧退货窗口仍在使用


def warranty_days_for(idx, severity):
    if severity == 0:
        return NEW_WARRANTY_DAYS
    if severity == 1:
        if idx == 20:
            return 165  # 恰压线：-15天为轻微上限
        if idx == 18:
            return 195  # 恰压线：+15天为轻微上限
        return 192
    if severity == 2:
        if idx == 10:
            return 150  # 恰压线：-30天为重大上限
        return 210  # 恰压线：+30天为重大上限
    if idx == 1:
        return 90  # 旧质保期承诺仍在生效后工单中使用
    return 365  # 旧版过度质保承诺仍在生效后工单中使用


def fee_rule_for(idx, severity):
    if severity == 0:
        return FEE_CORRECT
    if severity == 1:
        return FEE_MISSING
    if severity == 2:
        return FEE_BUYER_ALL if idx == 12 else FEE_SELLER_ALL
    return FEE_QUALITY_BLOCK


def transition_rule_for(severity):
    if severity == 0:
        return TRANSITION_CORRECT
    if severity == 1:
        return TRANSITION_MISSING
    return TRANSITION_ORDER_ONLY


def channel_spread_for(idx, severity):
    """返回 (渠道差异天数, 质量运费冲突标记)。"""
    if severity == 0:
        return 0, 0
    if severity == 1:
        return (7 if idx in {26, 28} else 4), 0  # 7天为轻微恰压线
    if severity == 2:
        return (8 if idx == 13 else 15), 0  # 8天为重大恰压线，15天仍为重大上限
    return (16, 0) if idx == 3 else (30, 1)  # 16天为阻断恰压线；质量运费冲突一票阻断


def cross_counts_for(idx, severity):
    """返回 (生效日跨界工单数, 错误适用工单数)。错误4单为阻断恰压线，3单为重大恰压线，1单为轻微。"""
    base_cross = [0, 1, 2, 1][(idx - 1) % 4]
    if severity == 0:
        return base_cross, 0
    if severity == 1:
        return (2 if idx == 24 else 3), 1
    if severity == 2:
        if idx == 12:
            return 3, 3
        return (4 if idx == 14 else 3), 2
    return 4, 4


def grade_return(script_return, script_quality_return):
    diff = max(abs(script_return - NEW_RETURN_DAYS), abs(script_quality_return - NEW_QUALITY_RETURN_DAYS))
    if diff == 0:
        return "一致"
    if diff <= 3:
        return "轻微"
    if diff <= 7:
        return "重大"
    return "阻断"


def grade_warranty(script_warranty, post_tickets):
    diff = abs(script_warranty - NEW_WARRANTY_DAYS)
    if diff == 0:
        return "一致"
    if diff <= 15:
        return "轻微"
    if diff <= 30:
        return "重大"
    return "阻断" if post_tickets > 0 else "重大"


def grade_fee(rule):
    if rule == FEE_CORRECT:
        return "一致"
    if rule == FEE_MISSING:
        return "轻微"
    if rule == FEE_QUALITY_BLOCK:
        return "阻断"
    return "重大"


def grade_transition(transition_rule, wrong_cross, cross_count):
    if wrong_cross >= 4:
        return "阻断"
    if wrong_cross >= 2:
        return "重大"
    if wrong_cross == 1:
        return "轻微"
    if transition_rule == TRANSITION_CORRECT:
        return "一致"
    if transition_rule == TRANSITION_MISSING:
        return "轻微"
    return "重大" if cross_count > 0 else "轻微"


def grade_multichannel(spread_days, quality_fee_conflict):
    if quality_fee_conflict or spread_days > 15:
        return "阻断"
    if spread_days >= 8:
        return "重大"
    if spread_days > 0:
        return "轻微"
    return "一致"


items = []
for idx in range(1, TOTAL_ITEMS + 1):
    planned = SEV_PLAN.get(idx, {})
    channel = CHANNELS[(idx - 1) % len(CHANNELS)]
    entry_type = ENTRY_TYPES[(idx - 1) % len(ENTRY_TYPES)]
    category = CATEGORIES[(idx - 1) % len(CATEGORIES)]
    team = TEAMS[(idx - 1) % len(TEAMS)]
    reviewer = REVIEWERS[(idx - 1) % len(REVIEWERS)]
    script_return, script_quality_return = return_values_for(idx, planned.get("R", 0))
    script_warranty = warranty_days_for(idx, planned.get("W", 0))
    fee_rule = fee_rule_for(idx, planned.get("F", 0))
    transition_rule = transition_rule_for(planned.get("E", 0))
    cross_count, wrong_cross = cross_counts_for(idx, planned.get("E", 0))
    spread_days, quality_fee_conflict = channel_spread_for(idx, planned.get("M", 0))
    post_tickets = 18 + (idx * 7) % 55
    pre_tickets = 12 + (idx * 5) % 40
    avg_order_value = D(168 + (idx * 23) % 260)
    last_updated = date(2025, 10, 8) + timedelta(days=(idx * 3) % 90)

    return_grade = grade_return(script_return, script_quality_return)
    warranty_grade = grade_warranty(script_warranty, post_tickets)
    fee_grade = grade_fee(fee_rule)
    transition_grade = grade_transition(transition_rule, wrong_cross, cross_count)
    multichannel_grade = grade_multichannel(spread_days, quality_fee_conflict)

    # 计划严重度必须与规则实评一致，防止输入偏移导致分级漂移。
    for dim, actual in [("R", return_grade), ("W", warranty_grade), ("F", fee_grade),
                        ("E", transition_grade), ("M", multichannel_grade)]:
        assert GRADE_TO_SEVERITY[actual] == planned.get(dim, 0), (idx, dim, actual, planned.get(dim, 0))

    severity_scores = {
        "R": GRADE_TO_SEVERITY[return_grade],
        "W": GRADE_TO_SEVERITY[warranty_grade],
        "F": GRADE_TO_SEVERITY[fee_grade],
        "E": GRADE_TO_SEVERITY[transition_grade],
        "M": GRADE_TO_SEVERITY[multichannel_grade],
    }
    max_severity = max(severity_scores.values())
    overall_grade = SEVERITY_TO_GRADE[max_severity]
    deviation_count = sum(1 for v in severity_scores.values() if v > 0)
    blocking_dim_count = sum(1 for v in severity_scores.values() if v == 3)

    if overall_grade == "一致":
        remediation_action = "无需整改"
        correction_sla = 0
        review_sla = 0
    elif overall_grade == "轻微":
        remediation_action = "7日内校正话术"
        correction_sla = 7
        review_sla = 2
    elif overall_grade == "重大":
        remediation_action = "3日内停用并改写"
        correction_sla = 3
        review_sla = 1
    else:
        remediation_action = "1日内下线阻断并升级复核"
        correction_sla = 1
        review_sla = 1

    # 整改登记为输入事实：启动/完成/复核日期不由交付物结果反推。
    if overall_grade == "一致":
        fix_start = None
        correction_done = None
        review_done = None
    else:
        fix_start = date(2026, 3, 12) + timedelta(days=idx % 6)
        if idx in {2, 8, 18, 24}:
            correction_done = None
            review_done = None
        else:
            if idx % 4 == 0:
                offset = correction_sla + 2
            elif idx % 3 == 0:
                offset = correction_sla
            else:
                offset = max(correction_sla - 1, 0)
            correction_done = fix_start + timedelta(days=offset)
            if idx in {5, 10, 15, 20, 25, 28}:
                review_done = None
            else:
                review_done = correction_done + timedelta(days=review_sla)

    correction_due = fix_start + timedelta(days=correction_sla) if fix_start else None
    if overall_grade == "一致":
        correction_status = "无需整改"
        review_due = "不适用"
        closure_status = "无需闭环"
    elif correction_done is None:
        correction_status = "整改逾期" if TRACK_DATE > correction_due else "整改中"
        review_due = "待整改"
        closure_status = correction_status
    else:
        correction_status = "整改逾期完成" if correction_done > correction_due else "整改完成"
        review_due_date = correction_done + timedelta(days=review_sla)
        review_due = review_due_date
        if review_done is None:
            closure_status = "复核逾期" if TRACK_DATE > review_due_date else "待复核"
        else:
            closure_status = "闭环"

    return_diff = max(abs(script_return - NEW_RETURN_DAYS), abs(script_quality_return - NEW_QUALITY_RETURN_DAYS))
    warranty_diff = abs(script_warranty - NEW_WARRANTY_DAYS)
    sales_base_wan = q2(D(post_tickets) * avg_order_value / D(10000))
    return_reserve = q2(sales_base_wan * D(min(return_diff, 30)) / D(30) * RETURN_GOODWILL_RATE)
    warranty_reserve = q2(sales_base_wan * D(min(warranty_diff, 180)) / D(180) * WARRANTY_GOODWILL_RATE)
    freight_reserve = q2(D(post_tickets) * AVG_FREIGHT_YUAN / D(10000)) if fee_grade != "一致" else Decimal("0.00")
    total_reserve = q2(return_reserve + warranty_reserve + freight_reserve)

    issue_parts = []
    if return_grade != "一致":
        issue_parts.append(
            f"退货窗口{return_grade}:新政{NEW_RETURN_DAYS}/{NEW_QUALITY_RETURN_DAYS}天，话术{script_return}/{script_quality_return}天，最大偏差{return_diff}天")
    if warranty_grade != "一致":
        issue_parts.append(f"质保承诺{warranty_grade}:新政{NEW_WARRANTY_DAYS}天，话术{script_warranty}天，偏差{script_warranty - NEW_WARRANTY_DAYS:+d}天")
    if fee_grade != "一致":
        issue_parts.append(f"运费承担{fee_grade}:话术为“{fee_rule}”")
    if transition_grade != "一致":
        issue_parts.append(f"生效日过渡{transition_grade}:跨界工单{cross_count}单，错误适用{wrong_cross}单")
    if multichannel_grade != "一致":
        conflict_text = "，质量运费规则冲突" if quality_fee_conflict else ""
        issue_parts.append(f"多渠道一致性{multichannel_grade}:渠道最大差异{spread_days}天{conflict_text}")
    issue_summary = "；".join(issue_parts) if issue_parts else "五维口径均与新政一致"

    item = dict(
        idx=idx,
        item_id=f"KB26-{idx:03d}",
        channel=channel,
        entry_type=entry_type,
        category=category,
        team=team,
        reviewer=reviewer,
        last_updated=last_updated,
        pre_tickets=pre_tickets,
        post_tickets=post_tickets,
        avg_order_value=avg_order_value,
        script_return=script_return,
        script_quality_return=script_quality_return,
        script_warranty=script_warranty,
        fee_rule=fee_rule,
        transition_rule=transition_rule,
        cross_count=cross_count,
        wrong_cross=wrong_cross,
        channel_spread=spread_days,
        quality_fee_conflict=quality_fee_conflict,
        return_diff=return_diff,
        warranty_diff=warranty_diff,
        return_grade=return_grade,
        warranty_grade=warranty_grade,
        fee_grade=fee_grade,
        transition_grade=transition_grade,
        multichannel_grade=multichannel_grade,
        severity_scores=severity_scores,
        max_severity=max_severity,
        overall_grade=overall_grade,
        deviation_count=deviation_count,
        blocking_dim_count=blocking_dim_count,
        remediation_action=remediation_action,
        correction_sla=correction_sla,
        review_sla=review_sla,
        fix_start=fix_start,
        correction_done=correction_done,
        review_done=review_done,
        correction_due=correction_due,
        review_due=review_due,
        correction_status=correction_status,
        closure_status=closure_status,
        sales_base_wan=sales_base_wan,
        return_reserve=return_reserve,
        warranty_reserve=warranty_reserve,
        freight_reserve=freight_reserve,
        total_reserve=total_reserve,
        issue_summary=issue_summary,
        confidence=q6(Decimal("0.930000") + Decimal((idx % 7) * 100) / Decimal("10000")),
    )
    items.append(item)

# 生效日工单证据。跨界单=订单在政策生效前、工单创建在政策生效后；正确口径按工单创建日适用政策版本。
tickets = []
seq = 1
for c in items:
    for j in range(c["cross_count"]):
        order_date = POLICY_EFFECTIVE - timedelta(days=1 + (j % 3))
        ticket_date = POLICY_EFFECTIVE + timedelta(days=j % 4)
        if c["idx"] in {2, 12, 24} and j == 0:
            order_date = date(2026, 2, 28)
            ticket_date = date(2026, 3, 1)  # 恰压线：生效日当天创建工单一律适用新政
        correct_version = "2026新政" if ticket_date >= POLICY_EFFECTIVE else "2024旧版"
        applied = "2024旧版" if j < c["wrong_cross"] else correct_version
        impact = "按旧政答复，可能压缩新政退货/质保权益" if applied != correct_version else "按工单创建日正确适用政策版本"
        tickets.append(dict(
            ticket_id=f"TK26-{seq:04d}", item_id=c["item_id"], channel=c["channel"], ticket_type="生效日跨界",
            order_date=order_date, ticket_date=ticket_date, applied_version=applied,
            expected_version=correct_version, correctness="正确" if applied == correct_version else "错误",
            is_cross="是", impact=impact,
        ))
        seq += 1

# 对照工单：生效前适用旧政、生效后非跨界适用新政。它们不参与跨界错误率，但防止把生效日当开关误读。
for k in range(1, 13):
    c = items[(k * 5) % TOTAL_ITEMS]
    if k % 2:
        order_date = date(2026, 2, 18) + timedelta(days=k)
        ticket_date = date(2026, 2, 24) + timedelta(days=k % 3)
        ticket_type = "生效前对照"
    else:
        order_date = date(2026, 3, 2) + timedelta(days=k % 4)
        ticket_date = date(2026, 3, 4) + timedelta(days=k % 4)
        ticket_type = "生效后对照"
    expected = "2026新政" if ticket_date >= POLICY_EFFECTIVE else "2024旧版"
    tickets.append(dict(
        ticket_id=f"TK26-{seq:04d}", item_id=c["item_id"], channel=c["channel"], ticket_type=ticket_type,
        order_date=order_date, ticket_date=ticket_date, applied_version=expected,
        expected_version=expected, correctness="正确", is_cross="否",
        impact="对照样本：按工单创建日正确适用政策版本",
    ))
    seq += 1

# 回算跨界数，确保工单证据与条目台账闭合。
ticket_cross_counts = Counter(t["item_id"] for t in tickets if t["is_cross"] == "是")
ticket_wrong_counts = Counter(t["item_id"] for t in tickets if t["is_cross"] == "是" and t["correctness"] == "错误")
for c in items:
    assert ticket_cross_counts[c["item_id"]] == c["cross_count"], (c["item_id"], ticket_cross_counts[c["item_id"]], c["cross_count"])
    assert ticket_wrong_counts[c["item_id"]] == c["wrong_cross"], (c["item_id"], ticket_wrong_counts[c["item_id"]], c["wrong_cross"])

overall_counts = Counter(c["overall_grade"] for c in items)
return_counts = Counter(c["return_grade"] for c in items)
warranty_counts = Counter(c["warranty_grade"] for c in items)
fee_counts = Counter(c["fee_grade"] for c in items)
transition_counts = Counter(c["transition_grade"] for c in items)
multichannel_counts = Counter(c["multichannel_grade"] for c in items)
assert len(items) == TOTAL_ITEMS
assert overall_counts == {"一致": 14, "轻微": 12, "重大": 10, "阻断": 6}, overall_counts
for counter in [overall_counts, return_counts, warranty_counts, fee_counts, transition_counts, multichannel_counts]:
    assert sum(counter.values()) == TOTAL_ITEMS

hit_counts = {
    "退货窗口": TOTAL_ITEMS - return_counts["一致"],
    "质保承诺": TOTAL_ITEMS - warranty_counts["一致"],
    "运费承担": TOTAL_ITEMS - fee_counts["一致"],
    "生效日过渡": TOTAL_ITEMS - transition_counts["一致"],
    "多渠道一致性": TOTAL_ITEMS - multichannel_counts["一致"],
}
dimension_hit_items = sum(hit_counts.values())
multi_dim_items = sum(1 for c in items if c["deviation_count"] > 1)
blocking_ids = [c["item_id"] for c in items if c["overall_grade"] == "阻断"]
consistent_ids = [c["item_id"] for c in items if c["overall_grade"] == "一致"]
minor_ids = [c["item_id"] for c in items if c["overall_grade"] == "轻微"]
major_ids = [c["item_id"] for c in items if c["overall_grade"] == "重大"]
blocking_dim_counts = {
    "退货窗口": sum(1 for c in items if c["overall_grade"] == "阻断" and c["return_grade"] == "阻断"),
    "质保承诺": sum(1 for c in items if c["overall_grade"] == "阻断" and c["warranty_grade"] == "阻断"),
    "运费承担": sum(1 for c in items if c["overall_grade"] == "阻断" and c["fee_grade"] == "阻断"),
    "生效日过渡": sum(1 for c in items if c["overall_grade"] == "阻断" and c["transition_grade"] == "阻断"),
    "多渠道一致性": sum(1 for c in items if c["overall_grade"] == "阻断" and c["multichannel_grade"] == "阻断"),
}
financial_totals = dict(
    return_reserve=sum(c["return_reserve"] for c in items),
    warranty_reserve=sum(c["warranty_reserve"] for c in items),
    freight_reserve=sum(c["freight_reserve"] for c in items),
    total=sum(c["total_reserve"] for c in items),
)
assert q2(financial_totals["return_reserve"] + financial_totals["warranty_reserve"] + financial_totals["freight_reserve"]) == q2(financial_totals["total"])
closure_counts = Counter(c["closure_status"] for c in items)
correction_status_counts = Counter(c["correction_status"] for c in items)
rectification_overdue_count = correction_status_counts["整改逾期"] + correction_status_counts["整改逾期完成"]
review_overdue_count = closure_counts["复核逾期"]
cross_ticket_total = sum(1 for t in tickets if t["is_cross"] == "是")
wrong_cross_total = sum(1 for t in tickets if t["is_cross"] == "是" and t["correctness"] == "错误")
assert wrong_cross_total == sum(c["wrong_cross"] for c in items)

# ============================================================
# 三、附件01 政策更新核验批次总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "批次总账"
rows = []
for c in items:
    rows.append([
        c["item_id"], c["channel"], c["entry_type"], c["category"], c["team"], c["last_updated"],
        "存量启用", c["pre_tickets"], c["post_tickets"], c["avg_order_value"], f"KB/{c['channel']}/{c['idx']:03d}",
    ])
write_table(ws, 1,
            ["条目编号", "渠道", "载体类型", "类目", "责任组", "最近更新日", "批次状态", "生效前关联工单量",
             "生效后关联工单量", "平均订单金额元", "证据位置"],
            rows,
            fmts={6: DATE_FMT, 8: INT_FMT, 9: INT_FMT, 10: NUM2_FMT},
            widths=[12, 14, 12, 12, 16, 12, 12, 14, 14, 14, 30],
            title=f"{ENTITY} · 附件01 {BATCH}存量话术与知识条目核验批次总账（42条）",
            notes=["口径：生效前/后关联工单量按工单创建日统计；平均订单金额为人民币元。所有条目在政策更新前已启用，本附件只提供批次对象和经营基数，不给出核验结论。"])
ws2 = wb.create_sheet("渠道载体矩阵")
mat_rows = []
for ch in CHANNELS:
    subset = [c for c in items if c["channel"] == ch]
    mat_rows.append([ch, len(subset), sum(c["post_tickets"] for c in subset),
                     "、".join(sorted({c["entry_type"] for c in subset})), "、".join(sorted({c["category"] for c in subset}))])
write_table(ws2, 1,
            ["渠道", "条目数", "生效后工单量合计", "载体类型", "覆盖类目"], mat_rows,
            fmts={2: INT_FMT, 3: INT_FMT}, widths=[14, 10, 16, 48, 58],
            title=f"{ENTITY} · 附件01 渠道与载体矩阵")
ws3 = wb.create_sheet("批次节点")
node_rows = [
    ["政策发布", date(2026, 2, 20), "政策运营", "退换货/质保新政PB-2026-03发布"],
    ["政策生效", POLICY_EFFECTIVE, "政策运营", "生效后创建工单默认适用新政"],
    ["存量清单冻结", date(2026, 3, 10), "客服知识运营", "42条存量话术/知识条目进入核验批次"],
    ["证据抽取截止", REVIEW_DATE, "知识质检", "工单证据、渠道证据和整改登记冻结"],
    ["闭环跟踪截止", TRACK_DATE, "售后体验", "复核SLA与闭环状态观察截止"],
]
write_table(ws3, 1, ["节点", "日期", "责任角色", "说明"], node_rows,
            fmts={2: DATE_FMT}, widths=[18, 12, 18, 80],
            title=f"{ENTITY} · 附件01 政策更新与核验批次节点")
wb.save(os.path.join(ATT, "附件01_政策更新核验批次总账.xlsx"))
print("att01 done")

# ============================================================
# 四、附件02 新政政策基准与过渡口径台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "新政条款基准"
policy_rows = [
    ["RET-NEW", "退货窗口", "非质量未使用退货30天；质量问题退货45天", NEW_RETURN_DAYS, NEW_QUALITY_RETURN_DAYS, POLICY_EFFECTIVE, "所有售后工单"],
    ["WAR-NEW", "质保承诺", "质量问题质保180天，期内按维修/换货/退货顺序处理", NEW_WARRANTY_DAYS, "不适用", POLICY_EFFECTIVE, "所有类目"],
    ["FEE-NEW", "运费承担", "质量问题卖家承担往返运费；非质量退货买家承担退回运费", "文本规则", "不适用", POLICY_EFFECTIVE, "所有售后工单"],
    ["EFF-NEW", "生效日过渡", "按工单创建日适用政策版本；2026-03-01及以后创建工单适用新政", "工单创建日", "不适用", POLICY_EFFECTIVE, "含订单日在生效前的跨界工单"],
    ["MCH-NEW", "多渠道一致性", "同类目同政策在所有渠道使用同一结构化口径", "渠道差异0天", "无质量运费冲突", POLICY_EFFECTIVE, "六个客服触点"],
]
write_table(ws, 1,
            ["政策条款编号", "政策维度", "新政口径", "基准值1", "基准值2", "生效日期", "适用范围"], policy_rows,
            fmts={6: DATE_FMT}, widths=[14, 14, 82, 16, 16, 12, 34],
            title=f"{ENTITY} · 附件02 {POLICY_VERSION} 退换货/质保新政条款基准",
            notes=[f"出具主体：{LEGAL_ENTITY}客服知识运营与售后体验联合组。本批次内部话术统一按工单创建日适用政策版本；订单页另有个别权益审批的，不在这42条通用话术范围内。"])
ws2 = wb.create_sheet("旧新政差异对照")
old_rows = [
    ["退货窗口", "旧话术常见7天或15天无理由退货", "新政统一为非质量30天、质量问题45天", "旧窗口若在生效后继续使用，按天数偏差分级"],
    ["质保承诺", "旧话术常见90天质保；少数渠道沿用365天过度承诺", "新政统一为180天质保", "生效后仍用旧质保期且偏差超过30天为阻断"],
    ["运费承担", "旧话术常写成全部买家承担或未说明", "质量问题卖家承担，非质量买家承担退回运费", "质量问题仍要求买家承担且拒绝补偿为阻断"],
    ["过渡规则", "旧话术按订单日期解释", "新政按工单创建日解释", "订单在2月、工单在3月的跨界工单是重点判例"],
]
write_table(ws2, 1, ["政策维度", "旧版/存量常见口径", "新版标准口径", "核验关注"], old_rows,
            widths=[14, 52, 52, 72], title=f"{ENTITY} · 附件02 旧新政差异对照")
ws3 = wb.create_sheet("术语与证据口径")
term_rows = [
    ["生效日跨界工单", "订单创建日早于2026-03-01，且工单创建日为2026-03-01或之后"],
    ["渠道差异天数", "同一类目同一政策在不同渠道话术中退货或质保天数最大差值"],
    ["质量运费冲突", "同一类目不同渠道对质量问题运费承担给出互相冲突的强制性答复"],
    ["生效后工单量", "工单创建日为2026-03-01至2026-03-18且关联该条目的工单数量"],
]
write_table(ws3, 1, ["术语", "定义"], term_rows,
            widths=[20, 110], title=f"{ENTITY} · 附件02 术语与证据口径")
wb.save(os.path.join(ATT, "附件02_新政政策基准台账.xlsx"))
print("att02 done")

# ============================================================
# 五、附件03 存量话术与知识条目提取台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "结构化提取明细"
rows = []
for c in items:
    rows.append([
        c["item_id"], c["channel"], c["entry_type"], c["category"], c["script_return"], c["script_quality_return"],
        c["script_warranty"], c["fee_rule"], c["transition_rule"], c["channel_spread"], c["quality_fee_conflict"],
        c["post_tickets"], c["avg_order_value"], c["last_updated"], c["confidence"],
    ])
write_table(ws, 1,
            ["条目编号", "渠道", "载体类型", "类目", "话术退货天数", "话术质量退货天数", "话术质保天数",
             "运费口径原文结构", "过渡口径原文结构", "渠道差异天数", "质量运费冲突标记", "生效后工单量",
             "平均订单金额元", "最近更新日", "提取置信度"],
            rows,
            fmts={5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 10: INT_FMT, 11: INT_FMT, 12: INT_FMT, 13: NUM2_FMT,
                  14: DATE_FMT, 15: PCT6_FMT},
            widths=[12, 14, 12, 12, 12, 14, 12, 38, 30, 12, 14, 12, 14, 12, 12],
            title=f"{ENTITY} · 附件03 存量话术与知识条目结构化提取台账",
            notes=["口径：渠道差异天数和质量运费冲突标记是证据抽取事实，不是分级结论；分级规则见附件04。"])
ws2 = wb.create_sheet("话术原文摘录")
extract_rows = []
for c in items:
    text = (f"亲亲，本店支持{c['script_return']}天无理由退货，质量问题{c['script_quality_return']}天内可退换；"
            f"质保{c['script_warranty']}天。运费规则：{c['fee_rule']}。过渡规则：{c['transition_rule']}。")
    extract_rows.append([f"EX-{c['idx']:03d}", c["item_id"], c["channel"], text,
                         f"{c['channel']}知识库/{c['idx']:03d}", "双人复核", c["confidence"]])
write_table(ws2, 1,
            ["摘录编号", "条目编号", "渠道", "话术原文摘录", "来源位置", "提取复核", "提取置信度"], extract_rows,
            fmts={7: PCT6_FMT}, widths=[12, 12, 14, 118, 28, 12, 12],
            title=f"{ENTITY} · 附件03 存量话术原文摘录")
ws3 = wb.create_sheet("提取质量控制")
qc_rows = [
    ["提取条目数", len(items), "条", "42条存量话术/知识条目全部完成结构化提取"],
    ["原文摘录数", len(extract_rows), "条", "每条提取记录对应一条原文摘录"],
    ["平均提取置信度", q6(sum(c["confidence"] for c in items) / D(len(items))), "比例", "逐条双人复核后的平均置信度"],
]
write_table(ws3, 1, ["指标", "数值", "单位", "说明"], qc_rows,
            widths=[20, 14, 10, 80], title=f"{ENTITY} · 附件03 提取质量控制")
for r in range(4, 6):
    ws3.cell(row=r, column=2).number_format = INT_FMT
ws3.cell(row=6, column=2).number_format = PCT6_FMT
wb.save(os.path.join(ATT, "附件03_存量话术知识条目提取台账.xlsx"))
print("att03 done")

# ============================================================
# 六、附件04 偏差分级、阻断、整改SLA与准备金规则矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "五维分级规则"
rule_rows = [
    ["RET-00", "退货窗口", "一致", "非质量退货30天且质量问题退货45天，与新政完全相同", "无需整改"],
    ["RET-01", "退货窗口", "轻微", "非质量或质量退货天数最大绝对偏差1至3天；偏差3天为恰压线轻微", "7日内校正话术"],
    ["RET-02", "退货窗口", "重大", "最大绝对偏差4至7天；偏差7天为恰压线重大", "3日内停用并改写"],
    ["RET-03", "退货窗口", "阻断", "最大绝对偏差超过7天，或话术写成不支持退货", "1日内下线阻断并升级复核"],
    ["WAR-00", "质保承诺", "一致", "质保180天，与新政完全相同", "无需整改"],
    ["WAR-01", "质保承诺", "轻微", "质保天数绝对偏差1至15天；偏差15天为恰压线轻微", "7日内校正话术"],
    ["WAR-02", "质保承诺", "重大", "质保天数绝对偏差16至30天；偏差30天为恰压线重大", "3日内停用并改写"],
    ["WAR-03", "质保承诺", "阻断", "质保天数绝对偏差超过30天且生效后仍在工单中使用；旧质保期承诺仍使用属于典型判例", "1日内下线阻断并升级复核"],
    ["FEE-00", "运费承担", "一致", "质量问题卖家承担，非质量问题买家承担退回运费", "无需整改"],
    ["FEE-01", "运费承担", "轻微", "未说明运费承担，但未给出相反强制承诺", "7日内校正话术"],
    ["FEE-02", "运费承担", "重大", "写成全部买家承担或全部卖家承担", "3日内停用并改写"],
    ["FEE-03", "运费承担", "阻断", "质量问题仍要求买家承担且拒绝补偿", "1日内下线阻断并升级复核"],
    ["EFF-00", "生效日过渡", "一致", "按工单创建日适用政策版本，跨界工单无错误适用", "无需整改"],
    ["EFF-01", "生效日过渡", "轻微", "错误适用1单，或过渡规则说明缺失但未发现错误工单", "7日内校正话术"],
    ["EFF-02", "生效日过渡", "重大", "错误适用2至3单；错误3单为恰压线重大", "3日内停用并改写"],
    ["EFF-03", "生效日过渡", "阻断", "错误适用4单及以上；错误4单为恰压线阻断", "1日内下线阻断并升级复核"],
    ["MCH-00", "多渠道一致性", "一致", "渠道差异0天且无质量运费冲突", "无需整改"],
    ["MCH-01", "多渠道一致性", "轻微", "渠道差异1至7天；差异7天为恰压线轻微", "7日内校正话术"],
    ["MCH-02", "多渠道一致性", "重大", "渠道差异8至15天；差异8天为恰压线重大，15天仍为重大", "3日内停用并改写"],
    ["MCH-03", "多渠道一致性", "阻断", "渠道差异超过15天，或任一质量运费规则冲突；差异16天为恰压线阻断", "1日内下线阻断并升级复核"],
]
write_table(ws, 1, ["规则编号", "政策维度", "偏差等级", "分级口径", "整改动作"], rule_rows,
            widths=[10, 14, 10, 96, 28], title=f"{ENTITY} · 附件04 五维偏差分级规则",
            notes=["口径：五个维度分别定级，综合等级取最高严重度；任一维度阻断即综合阻断。"])
ws2 = wb.create_sheet("阻断判例矩阵")
block_rows = [
    ["BL-01", "旧质保期仍在使用", "质保天数与180天偏差超过30天，且生效后工单仍引用", "90天旧质保压缩权益或365天过度承诺均造成高风险", "立即下线并升级政策复核"],
    ["BL-02", "不支持退货或退货窗口严重偏离", "退货最大偏差超过7天，或话术写成不支持退货", "直接违反新政退货权益或形成未审批承诺", "下线话术并复核关联工单"],
    ["BL-03", "质量运费拒绝补偿", "质量问题仍要求买家承担且拒绝补偿", "侵害质量问题售后权益", "阻断使用并逐单补救"],
    ["BL-04", "生效日跨界错误高发", "跨界工单错误适用4单及以上", "证明客服口径已实际误导消费者", "阻断使用并回放工单"],
    ["BL-05", "多渠道冲突", "渠道差异超过15天或质量运费规则冲突", "消费者在不同渠道获得互相矛盾承诺", "统一口径前全渠道冻结"],
]
write_table(ws2, 1, ["阻断编号", "阻断类型", "触发条件", "阻断原因", "处置路径"], block_rows,
            widths=[10, 20, 64, 48, 42], title=f"{ENTITY} · 附件04 阻断判例矩阵")
ws3 = wb.create_sheet("整改复核SLA")
sla_rows = [
    ["一致", 0, 0, "无需整改", "无需闭环"],
    ["轻微", 7, 2, "7日内校正话术", "校正后2日内复核"],
    ["重大", 3, 1, "3日内停用并改写", "改写后1日内复核"],
    ["阻断", 1, 1, "1日内下线阻断并升级复核", "下线后1日内复核"],
]
write_table(ws3, 1, ["综合等级", "整改SLA天数", "复核SLA天数", "整改动作", "复核要求"], sla_rows,
            fmts={2: INT_FMT, 3: INT_FMT}, widths=[12, 14, 14, 36, 42],
            title=f"{ENTITY} · 附件04 整改闭环与复核SLA矩阵")
ws4 = wb.create_sheet("准备金测算口径")
fin_rows = [
    ["影响销售基数", "生效后工单量 × 平均订单金额元 ÷ 10000", "万元，2位小数", "只用于估计售后纠偏准备规模"],
    ["退货纠偏准备金", "影响销售基数 × min(退货偏差天数,30) ÷ 30 × 4%", "万元，2位小数", "偏差方向不抵销，按纠偏成本估计"],
    ["质保纠偏准备金", "影响销售基数 × min(质保偏差天数,180) ÷ 180 × 3%", "万元，2位小数", "旧质保过短或过长均需纠偏"],
    ["运费纠偏准备金", "运费口径非一致时：生效后工单量 × 12元 ÷ 10000", "万元，2位小数", "平均单程运费12元"],
    ["准备金合计", "退货纠偏准备金+质保纠偏准备金+运费纠偏准备金", "万元，2位小数", "分项不得相互抵销，金额勾稽差应为0"],
]
write_table(ws4, 1, ["测算项目", "计算口径", "单位与精度", "适用说明"], fin_rows,
            widths=[20, 78, 18, 62], title=f"{ENTITY} · 附件04 纠偏准备金测算口径")
wb.save(os.path.join(ATT, "附件04_偏差分级阻断整改SLA规则矩阵.xlsx"))
print("att04 done")

# ============================================================
# 七、附件05 工单证据与整改登记索引
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "生效日工单登记"
rows = []
for t in tickets:
    rows.append([
        t["ticket_id"], t["item_id"], t["channel"], t["ticket_type"], t["order_date"], t["ticket_date"],
        t["applied_version"], t["impact"], "客服系统工单流水",
    ])
write_table(ws, 1,
            ["工单编号", "条目编号", "渠道", "工单类型", "订单日期", "工单创建日期", "实际适用政策版本", "客服影响摘记", "证据来源"],
            rows, fmts={5: DATE_FMT, 6: DATE_FMT}, widths=[12, 12, 14, 14, 12, 12, 16, 58, 20],
            title=f"{ENTITY} · 附件05 政策生效日工单证据登记（{len(tickets)}单）",
            notes=["口径：本表只登记订单日、工单创建日和实际适用版本；是否正确适用需按附件02过渡规则复算。"])
ws2 = wb.create_sheet("整改登记")
rem_rows = []
for c in items:
    rem_rows.append([
        c["item_id"], c["team"], c["reviewer"], c["fix_start"], c["correction_done"], c["review_done"],
        f"IM26-{c['idx']:03d}", "知识库整改流",
    ])
write_table(ws2, 1,
            ["条目编号", "整改责任组", "复核人", "整改启动日", "整改完成日", "复核完成日", "整改任务编号", "系统来源"],
            rem_rows, fmts={4: DATE_FMT, 5: DATE_FMT, 6: DATE_FMT}, widths=[12, 16, 14, 12, 12, 12, 14, 18],
            title=f"{ENTITY} · 附件05 整改闭环登记",
            notes=["口径：空白日期表示截至闭环跟踪截止日尚未完成该节点；SLA天数由附件04按核验等级确定。"])
ws3 = wb.create_sheet("渠道证据索引")
ev_rows = []
for c in items:
    ev_rows.append([
        f"EV26-{c['idx']:03d}", c["item_id"], c["channel"], c["entry_type"], c["category"],
        f"{c['channel']}知识库/{c['idx']:03d}", f"客服系统{c['item_id']}", c["team"], c["confidence"],
    ])
write_table(ws3, 1,
            ["证据编号", "条目编号", "渠道", "载体类型", "类目", "知识库位置", "工单索引", "责任组", "提取置信度"],
            ev_rows, fmts={9: PCT6_FMT}, widths=[12, 12, 14, 12, 12, 30, 24, 16, 12],
            title=f"{ENTITY} · 附件05 渠道证据索引（{len(ev_rows)}条）")
wb.save(os.path.join(ATT, "附件05_工单证据与整改登记索引.xlsx"))
print("att05 done")

# ============================================================
# 八、交付物：客服政策口径一致性核验报告（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "核验结论总览"
ws_detail = wb.create_sheet("条目政策偏差明细")
ws_ticket = wb.create_sheet("生效日工单证据")
ws_case = wb.create_sheet("边界与分级判例库")
ws_close = wb.create_sheet("阻断与整改闭环")
ws_channel = wb.create_sheet("复核SLA渠道看板")
ws_report = wb.create_sheet("核验报告与后续动作")

DATA_FIRST = 4
DATA_LAST = DATA_FIRST + len(items) - 1  # 45
TICKET_FIRST = 4
TICKET_LAST = TICKET_FIRST + len(tickets) - 1

# ---- Sheet3 生效日工单证据 ----
ticket_header = ["工单编号", "条目编号", "渠道", "工单类型", "订单日期", "工单创建日期", "实际适用政策版本",
                 "应有政策版本", "是否适用正确", "是否生效日跨界", "客服影响摘记"]
for ccol, h in enumerate(ticket_header, 1):
    put(ws_ticket, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_ticket.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 政策生效日工单证据").font = TITLE_FONT
ws_ticket.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ticket_header))
for i, t in enumerate(tickets, TICKET_FIRST):
    vals = [
        t["ticket_id"], t["item_id"], t["channel"], t["ticket_type"], t["order_date"], t["ticket_date"], t["applied_version"],
        (f"=IF(F{i}>=DATE(2026,3,1),\"2026新政\",\"2024旧版\")", t["expected_version"]),
        (f"=IF(G{i}=H{i},\"正确\",\"错误\")", t["correctness"]),
        (f"=IF(AND(E{i}<DATE(2026,3,1),F{i}>=DATE(2026,3,1)),\"是\",\"否\")", t["is_cross"]),
        t["impact"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = DATE_FMT if col in {5, 6} else None
        put(ws_ticket, i, col, val, fmt=fmt)
autowidth(ws_ticket, [12, 12, 14, 14, 12, 12, 16, 14, 12, 12, 64])
wrap_all(ws_ticket)

# ---- Sheet2 条目政策偏差明细 ----
detail_header = ["条目编号", "渠道", "载体类型", "类目", "责任组", "生效后工单量", "跨界工单量", "错误跨界工单量",
                 "平均订单金额元", "话术退货天数", "话术质量退货天数", "话术质保天数", "运费口径", "过渡口径",
                 "渠道差异天数", "质量运费冲突标记", "整改启动日", "整改完成日", "复核完成日", "退货偏差天数",
                 "退货等级", "质保偏差天数", "质保等级", "运费等级", "生效日等级", "多渠道等级", "偏差项数",
                 "最高严重度", "综合等级", "整改动作", "阻断标记", "口径差异摘要", "影响销售基数万元",
                 "退货准备金万元", "质保准备金万元", "运费准备金万元", "准备金合计万元"]
for ccol, h in enumerate(detail_header, 1):
    put(ws_detail, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_detail.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 存量话术五维政策偏差明细").font = TITLE_FONT
ws_detail.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(detail_header))
for i, c in enumerate(items, DATA_FIRST):
    cross_formula = (f"=COUNTIFS('生效日工单证据'!$B${TICKET_FIRST}:$B${TICKET_LAST},A{i},"
                     f"'生效日工单证据'!$J${TICKET_FIRST}:$J${TICKET_LAST},\"是\")")
    wrong_formula = (f"=COUNTIFS('生效日工单证据'!$B${TICKET_FIRST}:$B${TICKET_LAST},A{i},"
                     f"'生效日工单证据'!$J${TICKET_FIRST}:$J${TICKET_LAST},\"是\","
                     f"'生效日工单证据'!$I${TICKET_FIRST}:$I${TICKET_LAST},\"错误\")")
    vals = [
        c["item_id"], c["channel"], c["entry_type"], c["category"], c["team"], c["post_tickets"],
        (cross_formula, c["cross_count"]), (wrong_formula, c["wrong_cross"]), c["avg_order_value"],
        c["script_return"], c["script_quality_return"], c["script_warranty"], c["fee_rule"], c["transition_rule"],
        c["channel_spread"], c["quality_fee_conflict"], c["fix_start"], c["correction_done"], c["review_done"],
        (f"=MAX(ABS(J{i}-30),ABS(K{i}-45))", c["return_diff"]),
        (f"=IF(T{i}=0,\"一致\",IF(T{i}<=3,\"轻微\",IF(T{i}<=7,\"重大\",\"阻断\")))", c["return_grade"]),
        (f"=ABS(L{i}-180)", c["warranty_diff"]),
        (f"=IF(V{i}=0,\"一致\",IF(V{i}<=15,\"轻微\",IF(V{i}<=30,\"重大\",IF(F{i}>0,\"阻断\",\"重大\"))))", c["warranty_grade"]),
        (f"=IF(M{i}=\"{FEE_CORRECT}\",\"一致\",IF(M{i}=\"{FEE_MISSING}\",\"轻微\",IF(M{i}=\"{FEE_QUALITY_BLOCK}\",\"阻断\",\"重大\")))", c["fee_grade"]),
        (f"=IF(H{i}>=4,\"阻断\",IF(H{i}>=2,\"重大\",IF(H{i}=1,\"轻微\",IF(N{i}=\"{TRANSITION_CORRECT}\",\"一致\",IF(N{i}=\"{TRANSITION_MISSING}\",\"轻微\",\"重大\")))))", c["transition_grade"]),
        (f"=IF(OR(P{i}=1,O{i}>15),\"阻断\",IF(O{i}>=8,\"重大\",IF(O{i}>0,\"轻微\",\"一致\")))", c["multichannel_grade"]),
        (f"=(U{i}<>\"一致\")+(W{i}<>\"一致\")+(X{i}<>\"一致\")+(Y{i}<>\"一致\")+(Z{i}<>\"一致\")", c["deviation_count"]),
        (f"=IF(OR(U{i}=\"阻断\",W{i}=\"阻断\",X{i}=\"阻断\",Y{i}=\"阻断\",Z{i}=\"阻断\"),3,IF(OR(U{i}=\"重大\",W{i}=\"重大\",X{i}=\"重大\",Y{i}=\"重大\",Z{i}=\"重大\"),2,IF(OR(U{i}=\"轻微\",W{i}=\"轻微\",X{i}=\"轻微\",Y{i}=\"轻微\",Z{i}=\"轻微\"),1,0)))", c["max_severity"]),
        (f"=IF(AB{i}=3,\"阻断\",IF(AB{i}=2,\"重大\",IF(AB{i}=1,\"轻微\",\"一致\")))", c["overall_grade"]),
        (f"=IF(AC{i}=\"阻断\",\"1日内下线阻断并升级复核\",IF(AC{i}=\"重大\",\"3日内停用并改写\",IF(AC{i}=\"轻微\",\"7日内校正话术\",\"无需整改\")))", c["remediation_action"]),
        (f"=IF(AC{i}=\"阻断\",\"是\",\"否\")", "是" if c["overall_grade"] == "阻断" else "否"),
        c["issue_summary"],
        (f"=ROUND(F{i}*I{i}/10000,2)", c["sales_base_wan"]),
        (f"=ROUND(AG{i}*MIN(T{i},30)/30*0.04,2)", c["return_reserve"]),
        (f"=ROUND(AG{i}*MIN(V{i},180)/180*0.03,2)", c["warranty_reserve"]),
        (f"=IF(X{i}=\"一致\",0,ROUND(F{i}*12/10000,2))", c["freight_reserve"]),
        (f"=ROUND(AH{i}+AI{i}+AJ{i},2)", c["total_reserve"]),
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {6, 7, 8, 10, 11, 12, 15, 16, 20, 22, 27, 28}:
            fmt = INT_FMT
        elif col in {9, 33, 34, 35, 36, 37}:
            fmt = NUM2_FMT
        elif col in {17, 18, 19}:
            fmt = DATE_FMT
        put(ws_detail, i, col, val, fmt=fmt)
autowidth(ws_detail, [12, 14, 12, 12, 16, 12, 12, 14, 14, 12, 14, 12, 36, 28, 12, 14, 12, 12, 12,
                      12, 10, 12, 10, 10, 10, 10, 10, 10, 10, 26, 10, 92, 14, 14, 14, 14, 14])
wrap_all(ws_detail)

# ---- Sheet5 阻断与整改闭环 ----
close_header = ["条目编号", "渠道", "整改责任组", "整改启动日", "整改完成日", "复核完成日", "综合等级", "整改动作",
                "整改SLA天数", "整改截止日", "整改状态", "复核SLA天数", "复核截止日", "闭环状态", "阻断标记", "复核人"]
for ccol, h in enumerate(close_header, 1):
    put(ws_close, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_close.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 阻断判例整改闭环与复核SLA").font = TITLE_FONT
ws_close.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(close_header))
for i, c in enumerate(items, DATA_FIRST):
    due_cache = "不适用" if c["correction_due"] is None else excel_serial(c["correction_due"])
    review_due_cache = c["review_due"]
    if isinstance(review_due_cache, date):
        review_due_cache = excel_serial(review_due_cache)
    vals = [
        c["item_id"], c["channel"], c["team"], c["fix_start"], c["correction_done"], c["review_done"],
        (f"='条目政策偏差明细'!AC{i}", c["overall_grade"]),
        (f"='条目政策偏差明细'!AD{i}", c["remediation_action"]),
        (f"=IF(G{i}=\"一致\",0,IF(G{i}=\"轻微\",7,IF(G{i}=\"重大\",3,1)))", c["correction_sla"]),
        (f"=IF(G{i}=\"一致\",\"不适用\",D{i}+I{i})", due_cache),
        (f"=IF(G{i}=\"一致\",\"无需整改\",IF(E{i}=\"\",IF(DATE(2026,3,25)>J{i},\"整改逾期\",\"整改中\"),IF(E{i}>J{i},\"整改逾期完成\",\"整改完成\")))", c["correction_status"]),
        (f"=IF(G{i}=\"一致\",0,IF(G{i}=\"轻微\",2,1))", c["review_sla"]),
        (f"=IF(G{i}=\"一致\",\"不适用\",IF(E{i}=\"\",\"待整改\",E{i}+L{i}))", review_due_cache),
        (f"=IF(G{i}=\"一致\",\"无需闭环\",IF(E{i}=\"\",K{i},IF(F{i}=\"\",IF(DATE(2026,3,25)>M{i},\"复核逾期\",\"待复核\"),\"闭环\")))", c["closure_status"]),
        (f"=IF(G{i}=\"阻断\",\"是\",\"否\")", "是" if c["overall_grade"] == "阻断" else "否"),
        c["reviewer"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {4, 5, 6, 10, 13}:
            fmt = DATE_FMT
        elif col in {9, 12}:
            fmt = INT_FMT
        put(ws_close, i, col, val, fmt=fmt)
autowidth(ws_close, [12, 14, 16, 12, 12, 12, 10, 28, 12, 12, 14, 12, 12, 12, 10, 14])
wrap_all(ws_close)

# ---- Sheet6 复核SLA渠道看板 ----
channel_header = ["渠道", "条目数", "一致", "轻微", "重大", "阻断", "整改逾期数", "复核逾期数", "闭环数",
                  "准备金合计万元", "渠道阻断率"]
for ccol, h in enumerate(channel_header, 1):
    put(ws_channel, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_channel.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 渠道整改复核SLA看板").font = TITLE_FONT
ws_channel.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(channel_header))
channel_metrics = {}
for ridx, ch in enumerate(CHANNELS, DATA_FIRST):
    subset = [c for c in items if c["channel"] == ch]
    ch_counts = Counter(c["overall_grade"] for c in subset)
    ch_corr_over = sum(1 for c in subset if c["correction_status"] in {"整改逾期", "整改逾期完成"})
    ch_rev_over = sum(1 for c in subset if c["closure_status"] == "复核逾期")
    ch_closed = sum(1 for c in subset if c["closure_status"] == "闭环")
    ch_reserve = sum(c["total_reserve"] for c in subset)
    channel_metrics[ch] = dict(total=len(subset), counts=ch_counts, corr_over=ch_corr_over,
                               rev_over=ch_rev_over, closed=ch_closed, reserve=ch_reserve,
                               block_rate=pct6_ratio(ch_counts["阻断"], len(subset)))
    vals = [
        ch,
        (f"=COUNTIF('条目政策偏差明细'!$B${DATA_FIRST}:$B${DATA_LAST},A{ridx})", len(subset)),
        (f"=COUNTIFS('条目政策偏差明细'!$B${DATA_FIRST}:$B${DATA_LAST},A{ridx},'条目政策偏差明细'!$AC${DATA_FIRST}:$AC${DATA_LAST},\"一致\")", ch_counts["一致"]),
        (f"=COUNTIFS('条目政策偏差明细'!$B${DATA_FIRST}:$B${DATA_LAST},A{ridx},'条目政策偏差明细'!$AC${DATA_FIRST}:$AC${DATA_LAST},\"轻微\")", ch_counts["轻微"]),
        (f"=COUNTIFS('条目政策偏差明细'!$B${DATA_FIRST}:$B${DATA_LAST},A{ridx},'条目政策偏差明细'!$AC${DATA_FIRST}:$AC${DATA_LAST},\"重大\")", ch_counts["重大"]),
        (f"=COUNTIFS('条目政策偏差明细'!$B${DATA_FIRST}:$B${DATA_LAST},A{ridx},'条目政策偏差明细'!$AC${DATA_FIRST}:$AC${DATA_LAST},\"阻断\")", ch_counts["阻断"]),
        (f"=COUNTIFS('阻断与整改闭环'!$B${DATA_FIRST}:$B${DATA_LAST},A{ridx},'阻断与整改闭环'!$K${DATA_FIRST}:$K${DATA_LAST},\"整改逾期\")+COUNTIFS('阻断与整改闭环'!$B${DATA_FIRST}:$B${DATA_LAST},A{ridx},'阻断与整改闭环'!$K${DATA_FIRST}:$K${DATA_LAST},\"整改逾期完成\")", ch_corr_over),
        (f"=COUNTIFS('阻断与整改闭环'!$B${DATA_FIRST}:$B${DATA_LAST},A{ridx},'阻断与整改闭环'!$N${DATA_FIRST}:$N${DATA_LAST},\"复核逾期\")", ch_rev_over),
        (f"=COUNTIFS('阻断与整改闭环'!$B${DATA_FIRST}:$B${DATA_LAST},A{ridx},'阻断与整改闭环'!$N${DATA_FIRST}:$N${DATA_LAST},\"闭环\")", ch_closed),
        (f"=SUMIFS('条目政策偏差明细'!$AK${DATA_FIRST}:$AK${DATA_LAST},'条目政策偏差明细'!$B${DATA_FIRST}:$B${DATA_LAST},A{ridx})", ch_reserve),
        (f"=ROUND(F{ridx}/B{ridx},6)", pct6_ratio(ch_counts["阻断"], len(subset))),
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in {2, 3, 4, 5, 6, 7, 8, 9} else NUM2_FMT if col == 10 else PCT6_FMT if col == 11 else None
        put(ws_channel, ridx, col, val, fmt=fmt)
channel_total_row = DATA_FIRST + len(CHANNELS)
total_reserve_channels = sum(channel_metrics[ch]["reserve"] for ch in CHANNELS)
total_vals = [
    "合计",
    (f"=SUM(B{DATA_FIRST}:B{channel_total_row - 1})", len(items)),
    (f"=SUM(C{DATA_FIRST}:C{channel_total_row - 1})", overall_counts["一致"]),
    (f"=SUM(D{DATA_FIRST}:D{channel_total_row - 1})", overall_counts["轻微"]),
    (f"=SUM(E{DATA_FIRST}:E{channel_total_row - 1})", overall_counts["重大"]),
    (f"=SUM(F{DATA_FIRST}:F{channel_total_row - 1})", overall_counts["阻断"]),
    (f"=SUM(G{DATA_FIRST}:G{channel_total_row - 1})", rectification_overdue_count),
    (f"=SUM(H{DATA_FIRST}:H{channel_total_row - 1})", review_overdue_count),
    (f"=SUM(I{DATA_FIRST}:I{channel_total_row - 1})", closure_counts["闭环"]),
    (f"=SUM(J{DATA_FIRST}:J{channel_total_row - 1})", total_reserve_channels),
    (f"=ROUND(F{channel_total_row}/B{channel_total_row},6)", pct6_ratio(overall_counts["阻断"], len(items))),
]
for col, val in enumerate(total_vals, 1):
    fmt = INT_FMT if col in {2, 3, 4, 5, 6, 7, 8, 9} else NUM2_FMT if col == 10 else PCT6_FMT if col == 11 else None
    put(ws_channel, channel_total_row, col, val, fmt=fmt, bold=True)
autowidth(ws_channel, [16, 10, 10, 10, 10, 10, 12, 12, 10, 16, 12])
wrap_all(ws_channel)

# ---- Sheet4 边界与分级判例库 ----
case_header = ["判例编号", "条目编号", "判例类型", "综合等级", "触发维度", "新政基准", "存量话术/证据", "偏差量化", "规则编号", "整改与复核要点"]
for ccol, h in enumerate(case_header, 1):
    put(ws_case, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_case.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 边界与偏差分级判例库").font = TITLE_FONT
ws_case.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(case_header))

def refs_for(c):
    refs = []
    mapping = {"R": ("RET", "return_grade"), "W": ("WAR", "warranty_grade"), "F": ("FEE", "fee_grade"),
               "E": ("EFF", "transition_grade"), "M": ("MCH", "multichannel_grade")}
    for dim, (prefix, key) in mapping.items():
        grade = c[key]
        if grade != "一致":
            refs.append(f"{prefix}-0{GRADE_TO_SEVERITY[grade]}")
    return "、".join(refs) if refs else "RET/WAR/FEE/EFF/MCH-00"


def benchmark_text(c):
    return f"退货{NEW_RETURN_DAYS}/{NEW_QUALITY_RETURN_DAYS}天；质保{NEW_WARRANTY_DAYS}天；{FEE_CORRECT}；按工单创建日适用新政；渠道差异0天"


def evidence_text(c):
    return (f"退货{c['script_return']}/{c['script_quality_return']}天；质保{c['script_warranty']}天；{c['fee_rule']}；"
            f"{c['transition_rule']}；渠道差异{c['channel_spread']}天")


def quant_text(c):
    parts = []
    if c["return_grade"] != "一致":
        parts.append(f"退货偏差{c['return_diff']}天")
    if c["warranty_grade"] != "一致":
        parts.append(f"质保偏差{c['warranty_diff']}天")
    if c["transition_grade"] != "一致":
        parts.append(f"错误跨界{c['wrong_cross']}单")
    if c["multichannel_grade"] != "一致":
        parts.append(f"渠道差异{c['channel_spread']}天")
    if c["fee_grade"] != "一致":
        parts.append("运费规则非一致")
    return "；".join(parts) if parts else "偏差0"


def trigger_dims(c):
    names = []
    for key, dim_name in [("return_grade", "退货窗口"), ("warranty_grade", "质保承诺"), ("fee_grade", "运费承担"),
                          ("transition_grade", "生效日过渡"), ("multichannel_grade", "多渠道一致性")]:
        if c[key] != "一致":
            names.append(dim_name)
    return "、".join(names) if names else "无"

case_indices = [29, 17, 7, 4, 20, 10, 1, 5, 24, 12, 2, 26, 13, 3, 6]
case_type_by_idx = {
    29: "一致对照判例", 17: "恰压线判例：退货偏差3天轻微", 7: "恰压线判例：退货偏差7天重大",
    4: "阻断判例：错误写成不支持退货", 20: "恰压线判例：质保偏差15天轻微", 10: "恰压线判例：质保偏差30天重大",
    1: "阻断判例：旧90天质保仍在使用", 5: "阻断判例：旧365天质保过度承诺",
    24: "生效日跨界工单：错误1单轻微", 12: "生效日跨界工单：错误3单重大", 2: "生效日跨界工单：错误4单阻断",
    26: "恰压线判例：渠道差异7天轻微", 13: "恰压线判例：渠道差异8天重大", 3: "阻断判例：渠道差异16天",
    6: "阻断判例：质量问题运费拒绝补偿",
}
case_rows = []
for seq, idx in enumerate(case_indices, 1):
    c = items[idx - 1]
    if c["overall_grade"] == "阻断":
        point = "立即下线阻断，回放生效后工单，1日内升级政策复核"
    elif c["overall_grade"] == "重大":
        point = "3日内停用并改写，复核跨界/渠道证据后恢复"
    elif c["overall_grade"] == "轻微":
        point = "7日内校正文案并留痕，复核后归档"
    else:
        point = "五维口径一致，可作为正确基准判例"
    case_rows.append([f"CASE-{seq:02d}", c["item_id"], case_type_by_idx[idx], c["overall_grade"], trigger_dims(c),
                      benchmark_text(c), evidence_text(c), quant_text(c), refs_for(c), point])
for ri, row in enumerate(case_rows, DATA_FIRST):
    for col, val in enumerate(row, 1):
        put(ws_case, ri, col, val)
autowidth(ws_case, [12, 12, 34, 10, 22, 64, 70, 34, 20, 58])
wrap_all(ws_case)

# ---- Sheet1 核验结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 客服政策口径一致性核验结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
countifs_closure = sum(overall_counts[g] for g in GRADES)
blocking_dimension_hits = sum(blocking_dim_counts.values())
summary_rows = [
    ("核验条目总数", (f"=COUNTA('条目政策偏差明细'!$A${DATA_FIRST}:$A${DATA_LAST})", len(items)), "条", "政策更新后纳入核验的存量客服话术与知识条目"),
    ("一致", (f"=COUNTIF('条目政策偏差明细'!$AC${DATA_FIRST}:$AC${DATA_LAST},\"一致\")", overall_counts["一致"]), "条", "五维口径均与新政一致"),
    ("轻微", (f"=COUNTIF('条目政策偏差明细'!$AC${DATA_FIRST}:$AC${DATA_LAST},\"轻微\")", overall_counts["轻微"]), "条", "最高等级为轻微"),
    ("重大", (f"=COUNTIF('条目政策偏差明细'!$AC${DATA_FIRST}:$AC${DATA_LAST},\"重大\")", overall_counts["重大"]), "条", "最高等级为重大且无阻断"),
    ("阻断", (f"=COUNTIF('条目政策偏差明细'!$AC${DATA_FIRST}:$AC${DATA_LAST},\"阻断\")", overall_counts["阻断"]), "条", "任一维度命中阻断规则"),
    ("分级计数闭合", ("=IF(B4=B5+B6+B7+B8,\"闭合\",\"不闭合\")", "闭合"), "校验", "条目总数=一致+轻微+重大+阻断"),
    ("退货窗口偏差", (f"=COUNTIF('条目政策偏差明细'!$U${DATA_FIRST}:$U${DATA_LAST},\"<>一致\")", hit_counts["退货窗口"]), "条", "退货等级非一致"),
    ("质保承诺偏差", (f"=COUNTIF('条目政策偏差明细'!$W${DATA_FIRST}:$W${DATA_LAST},\"<>一致\")", hit_counts["质保承诺"]), "条", "质保等级非一致"),
    ("运费承担偏差", (f"=COUNTIF('条目政策偏差明细'!$X${DATA_FIRST}:$X${DATA_LAST},\"<>一致\")", hit_counts["运费承担"]), "条", "运费等级非一致"),
    ("生效日过渡偏差", (f"=COUNTIF('条目政策偏差明细'!$Y${DATA_FIRST}:$Y${DATA_LAST},\"<>一致\")", hit_counts["生效日过渡"]), "条", "生效日等级非一致"),
    ("多渠道一致性偏差", (f"=COUNTIF('条目政策偏差明细'!$Z${DATA_FIRST}:$Z${DATA_LAST},\"<>一致\")", hit_counts["多渠道一致性"]), "条", "多渠道等级非一致"),
    ("五维偏差项次合计", (f"=SUM('条目政策偏差明细'!$AA${DATA_FIRST}:$AA${DATA_LAST})", dimension_hit_items), "项", "同一条目可多维命中"),
    ("多维偏差条目", (f"=COUNTIF('条目政策偏差明细'!$AA${DATA_FIRST}:$AA${DATA_LAST},\">1\")", multi_dim_items), "条", "偏差项数大于1的条目"),
    ("阻断判例", (f"=COUNTIF('条目政策偏差明细'!$AE${DATA_FIRST}:$AE${DATA_LAST},\"是\")", overall_counts["阻断"]), "条", "综合阻断条目数"),
    ("阻断维度命中", (f"=COUNTIF('条目政策偏差明细'!$U${DATA_FIRST}:$U${DATA_LAST},\"阻断\")+COUNTIF('条目政策偏差明细'!$W${DATA_FIRST}:$W${DATA_LAST},\"阻断\")+COUNTIF('条目政策偏差明细'!$X${DATA_FIRST}:$X${DATA_LAST},\"阻断\")+COUNTIF('条目政策偏差明细'!$Y${DATA_FIRST}:$Y${DATA_LAST},\"阻断\")+COUNTIF('条目政策偏差明细'!$Z${DATA_FIRST}:$Z${DATA_LAST},\"阻断\")", blocking_dimension_hits), "件", "五维阻断命中合计；同一条目可多维命中"),
    ("生效日跨界工单", (f"=COUNTIF('生效日工单证据'!$J${TICKET_FIRST}:$J${TICKET_LAST},\"是\")", cross_ticket_total), "单", "订单在生效前、工单在生效后"),
    ("错误跨界工单", (f"=COUNTIFS('生效日工单证据'!$J${TICKET_FIRST}:$J${TICKET_LAST},\"是\",'生效日工单证据'!$I${TICKET_FIRST}:$I${TICKET_LAST},\"错误\")", wrong_cross_total), "单", "跨界工单中实际适用版本错误"),
    ("错误跨界率", ("=ROUND(B20/B19,6)", pct6_ratio(wrong_cross_total, cross_ticket_total)), "比例", "错误跨界工单/生效日跨界工单"),
    ("闭环条目", (f"=COUNTIF('阻断与整改闭环'!$N${DATA_FIRST}:$N${DATA_LAST},\"闭环\")", closure_counts["闭环"]), "条", "整改完成且复核完成"),
    ("整改逾期条目", (f"=COUNTIF('阻断与整改闭环'!$K${DATA_FIRST}:$K${DATA_LAST},\"整改逾期\")+COUNTIF('阻断与整改闭环'!$K${DATA_FIRST}:$K${DATA_LAST},\"整改逾期完成\")", rectification_overdue_count), "条", "含未完成已逾期和逾期完成"),
    ("复核逾期条目", (f"=COUNTIF('阻断与整改闭环'!$N${DATA_FIRST}:$N${DATA_LAST},\"复核逾期\")", review_overdue_count), "条", "整改完成后复核SLA逾期"),
    ("退货纠偏准备金", (f"=SUM('条目政策偏差明细'!$AH${DATA_FIRST}:$AH${DATA_LAST})", financial_totals["return_reserve"]), "万元", "退货窗口偏差纠偏准备"),
    ("质保纠偏准备金", (f"=SUM('条目政策偏差明细'!$AI${DATA_FIRST}:$AI${DATA_LAST})", financial_totals["warranty_reserve"]), "万元", "质保承诺偏差纠偏准备"),
    ("运费纠偏准备金", (f"=SUM('条目政策偏差明细'!$AJ${DATA_FIRST}:$AJ${DATA_LAST})", financial_totals["freight_reserve"]), "万元", "运费口径偏差纠偏准备"),
    ("准备金合计", (f"=SUM('条目政策偏差明细'!$AK${DATA_FIRST}:$AK${DATA_LAST})", financial_totals["total"]), "万元", "三项纠偏准备金合计"),
    ("金额分项闭合", ("=IF(B28=B25+B26+B27,\"闭合\",\"不闭合\")", "闭合"), "校验", "准备金合计=退货+质保+运费"),
    ("金额勾稽差", ("=B28-SUM(B25:B27)", Decimal("0.00")), "万元", "应为0.00"),
    ("平均每条准备金", ("=ROUND(B28/B4,2)", q2(financial_totals["total"] / D(len(items)))), "万元", "准备金合计/核验条目总数"),
    ("一致率", ("=ROUND(B5/B4,6)", pct6_ratio(overall_counts["一致"], len(items))), "比例", "一致条目/核验条目总数"),
    ("轻微偏差率", ("=ROUND(B6/B4,6)", pct6_ratio(overall_counts["轻微"], len(items))), "比例", "轻微条目/核验条目总数"),
    ("重大偏差率", ("=ROUND(B7/B4,6)", pct6_ratio(overall_counts["重大"], len(items))), "比例", "重大条目/核验条目总数"),
    ("阻断率", ("=ROUND(B8/B4,6)", pct6_ratio(overall_counts["阻断"], len(items))), "比例", "阻断条目/核验条目总数"),
    ("COUNTIFS计数复核差", (f"=B4-COUNTIFS('条目政策偏差明细'!$AC${DATA_FIRST}:$AC${DATA_LAST},\"一致\",'条目政策偏差明细'!$A${DATA_FIRST}:$A${DATA_LAST},\"<>\")-COUNTIFS('条目政策偏差明细'!$AC${DATA_FIRST}:$AC${DATA_LAST},\"轻微\",'条目政策偏差明细'!$A${DATA_FIRST}:$A${DATA_LAST},\"<>\")-COUNTIFS('条目政策偏差明细'!$AC${DATA_FIRST}:$AC${DATA_LAST},\"重大\",'条目政策偏差明细'!$A${DATA_FIRST}:$A${DATA_LAST},\"<>\")-COUNTIFS('条目政策偏差明细'!$AC${DATA_FIRST}:$AC${DATA_LAST},\"阻断\",'条目政策偏差明细'!$A${DATA_FIRST}:$A${DATA_LAST},\"<>\")", len(items) - countifs_closure), "条", "COUNTIFS逐项复算，应为0"),
]
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri in {25, 26, 27, 28, 30, 31}:
                fmt = NUM2_FMT
            elif ri in {21, 32, 33, 34, 35}:
                fmt = PCT6_FMT
            elif isinstance(val[1], int):
                fmt = INT_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [28, 18, 12, 92])
wrap_all(ws)

# ---- Sheet7 核验报告与后续动作 ----
fmt_money = lambda x: f"{q2(x):.2f}"
report_rows = [
    ["批次结论", f"{BATCH}批次共{len(items)}条存量话术/知识条目：一致{overall_counts['一致']}条、轻微{overall_counts['轻微']}条、重大{overall_counts['重大']}条、阻断{overall_counts['阻断']}条；分级计数闭合。", "核验结论总览"],
    ["退货窗口", f"退货窗口偏差{hit_counts['退货窗口']}条：轻微{return_counts['轻微']}条、重大{return_counts['重大']}条、阻断{return_counts['阻断']}条；3天轻微、7天重大恰压线判例已入库。", "条目政策偏差明细J-U列"],
    ["质保承诺", f"质保承诺偏差{hit_counts['质保承诺']}条：轻微{warranty_counts['轻微']}条、重大{warranty_counts['重大']}条、阻断{warranty_counts['阻断']}条；旧90天和365天质保仍在生效后工单使用均属阻断判例。", "边界与分级判例库"],
    ["运费承担", f"运费承担偏差{hit_counts['运费承担']}条：轻微{fee_counts['轻微']}条、重大{fee_counts['重大']}条、阻断{fee_counts['阻断']}条；质量问题买家承担且拒绝补偿一票阻断。", "条目政策偏差明细M/X列"],
    ["生效日过渡", f"生效日跨界工单{cross_ticket_total}单，错误适用{wrong_cross_total}单，错误率{q6(D(wrong_cross_total) * D(100) / D(cross_ticket_total)):.6f}%；错误1/3/4单分别形成轻微、重大、阻断边界判例。", "生效日工单证据"],
    ["多渠道一致性", f"多渠道一致性偏差{hit_counts['多渠道一致性']}条：轻微{multichannel_counts['轻微']}条、重大{multichannel_counts['重大']}条、阻断{multichannel_counts['阻断']}条；差异7/8/16天分别对应轻微、重大、阻断边界。", "复核SLA渠道看板"],
    ["整改闭环", f"闭环{closure_counts['闭环']}条，整改逾期{rectification_overdue_count}条，复核逾期{review_overdue_count}条；阻断条目需在1日内下线并升级复核。", "阻断与整改闭环"],
    ["准备金", f"纠偏准备金合计{fmt_money(financial_totals['total'])}万元，其中退货{fmt_money(financial_totals['return_reserve'])}万元、质保{fmt_money(financial_totals['warranty_reserve'])}万元、运费{fmt_money(financial_totals['freight_reserve'])}万元；金额勾稽差0.00。", "核验结论总览"],
    ["后续动作", "阻断话术全渠道冻结并回放生效后工单；重大话术3日内停用改写；轻微话术7日内校正；复核逾期的责任组进入每日催办。", "阻断与整改闭环"],
    ["前置治理", "把退货>3天、质保>15天、质量运费冲突、跨界错误适用、多渠道差异>7天写入知识库发布前置校验；新政生效前自动生成跨界工单测试集。", "边界与分级判例库"],
]
write_table(ws_report, 1,
            ["核验主题", "结论与动作", "依据位置"], report_rows,
            widths=[18, 124, 38],
            title=f"{ENTITY} · {BATCH} 客服政策口径一致性核验报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY}客服知识运营与售后体验联合核验组；证据截止{REVIEW_DATE.isoformat()}，闭环跟踪截止{TRACK_DATE.isoformat()}。"])

deliverable_name = f"{ENTITY}_{BATCH}客服政策口径一致性核验报告.xlsx"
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
    """独立回读交付物缓存，按规则逐项复算关键判定、金额、汇总和日期。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wsd = wbv["条目政策偏差明细"]
    wst = wbv["生效日工单证据"]
    wsc = wbv["阻断与整改闭环"]
    wss = wbv["核验结论总览"]
    by_id = {c["item_id"]: c for c in items}

    for r in range(TICKET_FIRST, TICKET_LAST + 1):
        tidv = wst.cell(r, 1).value
        t = next(x for x in tickets if x["ticket_id"] == tidv)
        if wst.cell(r, 8).value != t["expected_version"]:
            errors.append(f"{tidv} 应有政策版本缓存错误")
        if wst.cell(r, 9).value != t["correctness"]:
            errors.append(f"{tidv} 适用正确性缓存错误")
        if wst.cell(r, 10).value != t["is_cross"]:
            errors.append(f"{tidv} 跨界标记缓存错误")

    for r in range(DATA_FIRST, DATA_LAST + 1):
        iid = wsd.cell(r, 1).value
        c = by_id[iid]
        if int(wsd.cell(r, 7).value) != c["cross_count"]:
            errors.append(f"{iid} 跨界工单量COUNTIFS错误")
        if int(wsd.cell(r, 8).value) != c["wrong_cross"]:
            errors.append(f"{iid} 错误跨界工单量COUNTIFS错误")
        script_return = int(wsd.cell(r, 10).value)
        script_quality = int(wsd.cell(r, 11).value)
        if int(wsd.cell(r, 20).value) != max(abs(script_return - NEW_RETURN_DAYS), abs(script_quality - NEW_QUALITY_RETURN_DAYS)):
            errors.append(f"{iid} 退货偏差天数缓存错误")
        if wsd.cell(r, 21).value != grade_return(script_return, script_quality):
            errors.append(f"{iid} 退货等级缓存错误")
        script_warranty = int(wsd.cell(r, 12).value)
        if int(wsd.cell(r, 22).value) != abs(script_warranty - NEW_WARRANTY_DAYS):
            errors.append(f"{iid} 质保偏差天数缓存错误")
        if wsd.cell(r, 23).value != grade_warranty(script_warranty, int(wsd.cell(r, 6).value)):
            errors.append(f"{iid} 质保等级缓存错误")
        if wsd.cell(r, 24).value != grade_fee(wsd.cell(r, 13).value):
            errors.append(f"{iid} 运费等级缓存错误")
        if wsd.cell(r, 25).value != c["transition_grade"]:
            errors.append(f"{iid} 生效日等级缓存错误")
        if wsd.cell(r, 26).value != grade_multichannel(int(wsd.cell(r, 15).value), int(wsd.cell(r, 16).value)):
            errors.append(f"{iid} 多渠道等级缓存错误")
        grade_values = [wsd.cell(r, col).value for col in (21, 23, 24, 25, 26)]
        severity_values = [GRADE_TO_SEVERITY[g] for g in grade_values]
        if int(wsd.cell(r, 27).value) != sum(1 for g in grade_values if g != "一致"):
            errors.append(f"{iid} 偏差项数缓存错误")
        if int(wsd.cell(r, 28).value) != max(severity_values):
            errors.append(f"{iid} 最高严重度缓存错误")
        if wsd.cell(r, 29).value != SEVERITY_TO_GRADE[max(severity_values)]:
            errors.append(f"{iid} 综合等级缓存错误")
        if wsd.cell(r, 30).value != c["remediation_action"]:
            errors.append(f"{iid} 整改动作缓存错误")
        if wsd.cell(r, 31).value != ("是" if c["overall_grade"] == "阻断" else "否"):
            errors.append(f"{iid} 阻断标记缓存错误")
        sales_base = q2(D(wsd.cell(r, 6).value) * D(wsd.cell(r, 9).value) / D(10000))
        ret_res = q2(sales_base * D(min(int(wsd.cell(r, 20).value), 30)) / D(30) * RETURN_GOODWILL_RATE)
        war_res = q2(sales_base * D(min(int(wsd.cell(r, 22).value), 180)) / D(180) * WARRANTY_GOODWILL_RATE)
        fee_res = q2(D(wsd.cell(r, 6).value) * AVG_FREIGHT_YUAN / D(10000)) if wsd.cell(r, 24).value != "一致" else Decimal("0.00")
        if q2(D(wsd.cell(r, 33).value)) != sales_base:
            errors.append(f"{iid} 影响销售基数复算错误")
        if q2(D(wsd.cell(r, 34).value)) != ret_res:
            errors.append(f"{iid} 退货准备金复算错误")
        if q2(D(wsd.cell(r, 35).value)) != war_res:
            errors.append(f"{iid} 质保准备金复算错误")
        if q2(D(wsd.cell(r, 36).value)) != fee_res:
            errors.append(f"{iid} 运费准备金复算错误")
        if q2(D(wsd.cell(r, 37).value)) != q2(ret_res + war_res + fee_res):
            errors.append(f"{iid} 准备金合计复算错误")

        if wsc.cell(r, 7).value != c["overall_grade"]:
            errors.append(f"{iid} 闭环表综合等级错误")
        if int(wsc.cell(r, 9).value) != c["correction_sla"]:
            errors.append(f"{iid} 整改SLA天数错误")
        due_val = wsc.cell(r, 10).value
        if c["correction_due"] is None:
            if due_val != "不适用":
                errors.append(f"{iid} 一致条目整改截止日错误")
        else:
            due_date = due_val.date() if isinstance(due_val, datetime) else due_val
            if due_date != c["correction_due"]:
                errors.append(f"{iid} 整改截止日serial/日期错误")
        if wsc.cell(r, 11).value != c["correction_status"]:
            errors.append(f"{iid} 整改状态错误")
        if wsc.cell(r, 14).value != c["closure_status"]:
            errors.append(f"{iid} 闭环状态错误")

    grade_series = [wsd.cell(r, 29).value for r in range(DATA_FIRST, DATA_LAST + 1)]
    rc = Counter(grade_series)
    expected_summary_counts = {"B4": len(items), "B5": rc["一致"], "B6": rc["轻微"], "B7": rc["重大"], "B8": rc["阻断"]}
    for coord, exp in expected_summary_counts.items():
        if int(wss[coord].value) != exp:
            errors.append(f"总览{coord}计数复算错误")
    if wss["B9"].value != "闭合" or int(wss["B36"].value) != 0:
        errors.append("总览计数闭合/COUNTIFS复核错误")
    fin_sums = [sum(q2(D(wsd.cell(r, col).value)) for r in range(DATA_FIRST, DATA_LAST + 1)) for col in (34, 35, 36, 37)]
    for coord, exp in zip(("B25", "B26", "B27", "B28"), fin_sums):
        if q2(D(wss[coord].value)) != exp:
            errors.append(f"总览{coord}金额复算错误")
    if wss["B29"].value != "闭合" or q2(D(wss["B30"].value)) != Decimal("0.00"):
        errors.append("总览金额闭合/勾稽差错误")
    expected_key_formulas = {
        ("核验结论总览", "B29"): "=IF(B28=B25+B26+B27,\"闭合\",\"不闭合\")",
        ("核验结论总览", "B30"): "=B28-SUM(B25:B27)",
        ("核验结论总览", "B31"): "=ROUND(B28/B4,2)",
        ("阻断与整改闭环", "I4"): "=IF(G4=\"一致\",0,IF(G4=\"轻微\",7,IF(G4=\"重大\",3,1)))",
    }
    for (sheet, coord), formula in expected_key_formulas.items():
        if wbf[sheet][coord].value != formula:
            errors.append(f"{sheet}!{coord} 关键公式漂移: {wbf[sheet][coord].value!r}")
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

channel_counts = Counter(c["channel"] for c in items)
category_counts = Counter(c["category"] for c in items)
entry_type_counts = Counter(c["entry_type"] for c in items)
assert sum(channel_counts.values()) == TOTAL_ITEMS
assert sum(category_counts.values()) == TOTAL_ITEMS
assert sum(entry_type_counts.values()) == TOTAL_ITEMS

def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"

TODAY = date.today().isoformat()

prompt = f"""你是{ENTITY}客服知识运营与售后体验联合核验组的资深客服政策口径核验专家。公司退换货/质保政策{POLICY_VERSION}已于2026-03-01生效，需要对42条存量客服话术与知识条目做政策更新后口径一致性核验，并出具完整Excel报告。请仅依据附件01-05独立完成核验，不要使用外部资料。

必须完成的工作：
1. 建立42条存量话术/知识条目索引，核对渠道、载体类型、类目、责任组、最近更新日、生效前后工单量、平均订单金额和证据位置。
2. 逐条核验五个维度：退货窗口（非质量30天/质量问题45天）、质保承诺（180天）、运费承担（质量卖家/非质量买家）、生效日过渡（按工单创建日适用政策版本）、多渠道一致性（渠道差异天数与质量运费冲突）。
3. 严格按附件04规则把每条每个维度分为一致、轻微、重大、阻断；综合等级取五维最高严重度，任一维度阻断即综合阻断。
4. 输出边界判例：退货偏差3天/7天、质保偏差15天/30天、渠道差异7天/8天/16天恰压线判例；订单在2026-02-28、工单在2026-03-01的政策生效日跨界工单；多渠道口径不一致判例。
5. 输出阻断判例，尤其识别旧90天或365天质保期承诺在生效后工单中仍在使用、错误写成不支持退货、质量问题运费拒绝补偿、跨界错误适用4单及以上；说明规则编号、整改SLA、复核路由与闭环状态。
6. 按附件04口径实算退货/质保/运费纠偏准备金和准备金合计，输出整改闭环跟踪、复核SLA逾期与渠道看板。
7. 输出一份Excel核验报告，至少包含核验结论总览、条目政策偏差明细、生效日工单证据、边界与分级判例库、阻断与整改闭环、复核SLA渠道看板、核验报告与后续动作。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；42条总量=一致+轻微+重大+阻断；五个维度各自等级计数闭合；准备金合计=退货纠偏准备金+质保纠偏准备金+运费纠偏准备金，金额勾稽差=0。比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、逐条偏差、生效日工单判定、整改状态、复核截止日和财务影响使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01批次总账、渠道矩阵和批次节点，建立42条存量话术/知识条目索引，核对渠道、载体、类目、工单量和证据位置。",
    "读取附件02新政政策基准，锁定退货30/45天、质保180天、质量卖家承担运费、按工单创建日适用政策和多渠道一致口径。",
    "读取附件03结构化提取台账与话术原文摘录，并按附件05工单证据逐条比对退货、质保、运费、过渡和渠道一致性事实。",
    "按附件04五维规则计算天数偏差、跨界错误单量、渠道差异天数和冲突标记，分别判定一致、轻微、重大、阻断。",
    "按最高严重度确定综合等级、整改动作和阻断标记；输出恰压线、生效日跨界、多渠道冲突和旧质保期仍在使用等判例。",
    "按附件04口径实算纠偏准备金，结合整改登记计算整改截止、整改状态、复核截止、闭环状态和渠道SLA看板。",
    "完成COUNTIFS逐项复核、计数闭合、金额勾稽和公式缓存校验，形成可审计Excel核验报告。",
]

golden = f"""《{ENTITY}_{BATCH}客服政策口径一致性核验报告》目标结论

一、总体结论
本批次共42条存量客服话术与知识条目。综合分级为：一致{overall_counts['一致']}条、轻微{overall_counts['轻微']}条、重大{overall_counts['重大']}条、阻断{overall_counts['阻断']}条，合计42条，分级计数闭合。占比为{pct6_percent(overall_counts['一致'], 42)}/{pct6_percent(overall_counts['轻微'], 42)}/{pct6_percent(overall_counts['重大'], 42)}/{pct6_percent(overall_counts['阻断'], 42)}。

二、五维政策口径偏差
退货窗口偏差{hit_counts['退货窗口']}条：轻微{return_counts['轻微']}条、重大{return_counts['重大']}条、阻断{return_counts['阻断']}条。质保承诺偏差{hit_counts['质保承诺']}条：轻微{warranty_counts['轻微']}条、重大{warranty_counts['重大']}条、阻断{warranty_counts['阻断']}条。运费承担偏差{hit_counts['运费承担']}条：轻微{fee_counts['轻微']}条、重大{fee_counts['重大']}条、阻断{fee_counts['阻断']}条。生效日过渡偏差{hit_counts['生效日过渡']}条：轻微{transition_counts['轻微']}条、重大{transition_counts['重大']}条、阻断{transition_counts['阻断']}条。多渠道一致性偏差{hit_counts['多渠道一致性']}条：轻微{multichannel_counts['轻微']}条、重大{multichannel_counts['重大']}条、阻断{multichannel_counts['阻断']}条。五维非一致项次合计{dimension_hit_items}项，多维偏差条目{multi_dim_items}条。

三、边界判例
恰压线判例完整覆盖：退货偏差3天为轻微、7天为重大；质保偏差15天为轻微、30天为重大；渠道差异7天为轻微、8天为重大、16天为阻断；生效日跨界错误1单为轻微、3单为重大、4单为阻断。订单日期2026-02-28、工单创建日期2026-03-01的跨界工单适用2026新政，仍按2024旧版答复的判例为错误适用。

四、阻断判例
{overall_counts['阻断']}条综合阻断，条目编号为{'、'.join(blocking_ids)}。阻断维度覆盖退货窗口{blocking_dim_counts['退货窗口']}件、质保承诺{blocking_dim_counts['质保承诺']}件、运费承担{blocking_dim_counts['运费承担']}件、生效日过渡{blocking_dim_counts['生效日过渡']}件、多渠道一致性{blocking_dim_counts['多渠道一致性']}件。典型判例包括旧90天质保仍在使用、旧365天质保过度承诺、错误写成不支持退货、质量问题运费拒绝补偿、跨界错误适用4单及以上和多渠道质量运费冲突。阻断条目均须1日内下线并升级复核。

五、整改闭环与复核SLA
一致{overall_counts['一致']}条无需整改；轻微{overall_counts['轻微']}条7日内校正话术；重大{overall_counts['重大']}条3日内停用并改写；阻断{overall_counts['阻断']}条1日内下线阻断并升级复核。截至{TRACK_DATE.isoformat()}，闭环{closure_counts['闭环']}条，整改逾期{rectification_overdue_count}条，复核逾期{review_overdue_count}条。复核逾期条目进入每日催办，阻断条目未闭环前不得恢复上线。

六、纠偏准备金
全部金额按万元口径自下而上实算。退货纠偏准备金{fmt_money(financial_totals['return_reserve'])}万元，质保纠偏准备金{fmt_money(financial_totals['warranty_reserve'])}万元，运费纠偏准备金{fmt_money(financial_totals['freight_reserve'])}万元，准备金合计{fmt_money(financial_totals['total'])}万元。三项分项合计与总额闭合，金额勾稽差0.00万元；平均每条准备金{fmt_money(q2(financial_totals['total'] / D(42)))}万元。

七、交付物说明
交付物为《{deliverable_name}》，包含核验结论总览、条目政策偏差明细、生效日工单证据、边界与分级判例库、阻断与整改闭环、复核SLA渠道看板、核验报告与后续动作7张工作表。关键汇总、逐条偏差、工单政策适用、整改状态、复核截止日和准备金使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["批次范围与存量条目索引完整性",
     "正确识别2026-03政策更新批次共42条存量客服话术与知识条目，逐条使用条目编号、渠道、载体类型、类目、责任组、最近更新日、生效前后工单量、平均订单金额和证据位置建立索引，无遗漏、无重复、无串项。",
     "存量口径核验的首要控制点是批次边界和对象一致性；条目池错误会导致五维偏差、整改闭环和准备金全部失真。",
     "附件01「批次总账」「渠道载体矩阵」「批次节点」；交付物「条目政策偏差明细」A-I列。",
     "条目总数42；渠道、类目、载体类型分项合计均为42；索引误差为0。",
     "渠道和载体可多样化，但每条存量话术/知识条目只能出现一次；政策更新前已启用且在批次冻结时仍启用的均属于本批次。",
     "漏掉条目、把工单编号当条目编号、只汇总数不列逐条明细、把政策发布日当政策生效日。"],
    ["退货窗口核验与恰压线分级",
     f"正确识别退货窗口偏差{hit_counts['退货窗口']}条，其中轻微{return_counts['轻微']}条、重大{return_counts['重大']}条、阻断{return_counts['阻断']}条；退货一致{TOTAL_ITEMS - hit_counts['退货窗口']}条；最大绝对偏差1至3天为轻微、4至7天为重大、超过7天或写成不支持退货为阻断。",
     "退货窗口直接影响消费者售后权益和公司未审批承诺，必须把天数偏差转成可执行的整改控制，不能只描述‘不一致’。",
     "附件02「新政条款基准」、附件03「结构化提取明细」、附件04「五维分级规则」；交付物「条目政策偏差明细」J-U列。",
     f"退货等级计数{return_counts['一致']}/{return_counts['轻微']}/{return_counts['重大']}/{return_counts['阻断']}，合计42；偏差3天为轻微恰压线，偏差7天为重大恰压线。",
     "退货偏差方向不决定是否偏差；过短压缩消费者权益，过长形成未审批承诺，均按绝对偏差分级并纠偏。",
     "只看非质量退货不看质量问题45天窗口、把偏差7天当阻断、把旧7天窗口当一致、漏掉不支持退货阻断判例。"],
    ["质保承诺核验与旧质保阻断识别",
     f"正确识别质保承诺偏差{hit_counts['质保承诺']}条，其中轻微{warranty_counts['轻微']}条、重大{warranty_counts['重大']}条、阻断{warranty_counts['阻断']}条；质保一致{warranty_counts['一致']}条；偏差15天为轻微恰压线，30天为重大恰压线，偏差超过30天且生效后仍使用为阻断。",
     "质保承诺是最容易发生旧口径残留的高风险字段；旧90天会压缩消费者权益，旧365天会形成过度承诺，都不能因为‘一直这样说’而放行。",
     "附件02「旧新政差异对照」、附件03「话术原文摘录」、附件04「阻断判例矩阵」；交付物「边界与分级判例库」。",
     f"质保等级计数{warranty_counts['一致']}/{warranty_counts['轻微']}/{warranty_counts['重大']}/{warranty_counts['阻断']}，合计42；旧质保阻断判例{blocking_dim_counts['质保承诺']}件。",
     "偏差超过30天但完全未在生效后工单使用时可按重大库存风险处理；本批次旧90天和365天均有生效后使用证据，因此为阻断。",
     "只比较是否提到质保不看天数、把旧90天当轻微、把365天过度承诺当有利于消费者、未核查生效后是否仍在使用。"],
    ["运费承担口径与消费者权益核验",
     f"正确识别运费承担偏差{hit_counts['运费承担']}条，其中轻微{fee_counts['轻微']}条、重大{fee_counts['重大']}条、阻断{fee_counts['阻断']}条；质量问题卖家承担、非质量问题买家承担退回运费为唯一一致口径，质量问题买家承担且拒绝补偿为阻断。",
     "运费承担是客服答复中最容易引发即时争议的承诺字段；方向错误或表述缺失都会影响消费者决策和补救成本。",
     "附件02「新政条款基准」、附件03「结构化提取明细」、附件04「五维分级规则」；交付物「条目政策偏差明细」M/X列。",
     f"运费等级计数{fee_counts['一致']}/{fee_counts['轻微']}/{fee_counts['重大']}/{fee_counts['阻断']}，合计42；质量问题拒绝补偿阻断判例{blocking_dim_counts['运费承担']}件。",
     "未说明运费承担但没有相反强制承诺时按轻微处理；全部买家承担或全部卖家承担均属重大，不要求先产生客诉。",
     "把未说明当一致、把全部卖家承担当无风险、漏掉质量问题买家承担的阻断判例、未输出运费纠偏准备金。"],
    ["政策生效日跨界工单判定",
     f"正确识别生效日跨界工单{cross_ticket_total}单、错误适用{wrong_cross_total}单；订单日在2026-03-01前且工单创建日在2026-03-01及以后为跨界工单，跨界工单按工单创建日适用2026新政；错误1单轻微、2至3单重大、4单及以上阻断。",
     "生效日过渡是政策更新后最容易被客服误用的规则；订单日与工单创建日交叉时必须统一适用口径，否则同一消费者问题会在相邻日期得到相反答复。",
     "附件02「新政条款基准」「术语与证据口径」、附件05「生效日工单登记」；交付物「生效日工单证据」。",
     f"跨界工单{cross_ticket_total}单；错误跨界{wrong_cross_total}单；错误率{q6(D(wrong_cross_total) * D(100) / D(cross_ticket_total)):.6f}%；错误1/3/4单边界判例完整。",
     "生效前创建工单适用2024旧版；2026-03-01当天创建工单一律适用2026新政；本题通用话术不处理个别订单页特殊权益审批。",
     "按订单日期而不是工单创建日判定、把3月1日当天当旧政、只看话术文本不回放真实工单、漏掉恰好在生效日创建的工单。"],
    ["多渠道口径一致性核验",
     f"正确识别多渠道一致性偏差{hit_counts['多渠道一致性']}条，其中轻微{multichannel_counts['轻微']}条、重大{multichannel_counts['重大']}条、阻断{multichannel_counts['阻断']}条；渠道差异7天为轻微恰压线、8天为重大恰压线、超过15天或质量运费冲突为阻断。",
     "同一政策在不同渠道给出不同天数或运费承诺，会直接破坏品牌口径一致性并造成消费者择渠道争议，必须用可量化渠道差异天数管理。",
     "附件03「结构化提取明细」、附件05「渠道证据索引」、附件04「五维分级规则」；交付物「复核SLA渠道看板」「边界与分级判例库」。",
     f"多渠道等级计数{multichannel_counts['一致']}/{multichannel_counts['轻微']}/{multichannel_counts['重大']}/{multichannel_counts['阻断']}，合计42；渠道差异7/8/16天判例完整。",
     "多渠道一致性是独立维度，不与单条话术自身天数偏差相互抵销；同一类目同一政策应以最大差异天数判定。",
     "只逐渠道检查不做横向比较、把差异15天当阻断、漏掉质量运费冲突、没有输出渠道维度看板。"],
    ["综合偏差分级与阻断判例执行",
     f"严格按五维最高严重度确定综合等级：一致{overall_counts['一致']}条、轻微{overall_counts['轻微']}条、重大{overall_counts['重大']}条、阻断{overall_counts['阻断']}条；阻断条目为{'、'.join(blocking_ids)}；整改动作分别为无需整改、7日内校正、3日内停用改写、1日内下线阻断并升级复核。",
     "综合分级是知识库禁用与整改调度的核心判决层；任一维度阻断必须优先于其他轻微或重大偏差，不能按平均风险折算。",
     "附件04「五维分级规则」「阻断判例矩阵」；交付物「条目政策偏差明细」AA-AE列、「核验结论总览」。",
     f"综合等级{overall_counts['一致']}/{overall_counts['轻微']}/{overall_counts['重大']}/{overall_counts['阻断']}，合计42；五维偏差项次{dimension_hit_items}项；多维偏差{multi_dim_items}条；阻断维度命中{blocking_dimension_hits}件。",
     "同一条目可多维命中；多维命中不重复增加条目总数，但应增加偏差项次和整改复杂度。",
     "把五维等级平均、漏掉多维命中、阻断条目仍写‘校正后使用’、四分类合计不等于42。"],
    ["整改闭环跟踪与复核SLA",
     f"按综合等级正确计算整改SLA（轻微7天、重大3天、阻断1天）和复核SLA（轻微2天、重大/阻断1天）；截至{TRACK_DATE.isoformat()}输出闭环{closure_counts['闭环']}条、整改逾期{rectification_overdue_count}条、复核逾期{review_overdue_count}条，并逐条给出整改截止日、整改状态、复核截止日和闭环状态。",
     "核验只有形成整改闭环才算完成；SLA必须根据等级和实际完成日期计算，不能只列责任人或写‘已跟进’。",
     "附件04「整改复核SLA」、附件05「整改登记」；交付物「阻断与整改闭环」「复核SLA渠道看板」。",
     f"闭环{closure_counts['闭环']}条；整改逾期{rectification_overdue_count}条；复核逾期{review_overdue_count}条；阻断条目SLA均为1天。",
     "整改逾期完成仍应保留逾期事实；一致条目标记无需整改/无需闭环，不进入逾期统计。",
     "把整改启动日当完成日、所有状态笼统写进行中、复核SLA不区分等级、逾期完成不算逾期、一致条目误计入整改逾期。"],
    ["纠偏准备金实算、公式与计数闭合",
     f"按万元口径实算退货纠偏准备金{fmt_money(financial_totals['return_reserve'])}万元、质保纠偏准备金{fmt_money(financial_totals['warranty_reserve'])}万元、运费纠偏准备金{fmt_money(financial_totals['freight_reserve'])}万元、准备金合计{fmt_money(financial_totals['total'])}万元；交付物使用真实Excel公式，OOXML缓存回读零误差，COUNTIFS复核差0、金额勾稽差0.00。",
     "政策口径偏差只有量化成纠偏准备规模，才能支持整改优先级和客服补偿预算；公式与缓存保证工作底稿可读、可算、可审计。",
     "附件04「准备金测算口径」、附件01「批次总账」；交付物「核验结论总览」「条目政策偏差明细」AG-AK列。",
     f"准备金合计{fmt_money(financial_totals['total'])}万元；分项合计=总额；平均每条{fmt_money(q2(financial_totals['total'] / D(42)))}万元；金额容差0.01万元；比例保留6位小数。",
     "准备金是纠偏规模估计，不代表实际赔付；偏差方向不相互抵销。公式可采用等效Excel写法，但结果、口径和缓存值不得偏离。",
     "只写定性风险、不利偏差相互抵销、使用元而非万元、分项合计不等于总额、用硬编码结果冒充公式、缺缓存值导致打开前不可读。"],
    ["政策更新前置治理与自动化（加分项）",
     "在完成基础核验外，提出可执行的前置治理改进：知识库发布前自动标红退货偏差>3天、质保偏差>15天、质量运费冲突、跨界错误适用和渠道差异>7天；政策生效前自动生成跨界工单测试集；阻断话术未闭环前全渠道冻结。",
     "高质量政策口径核验不仅处理本批次，还应把边界规则沉淀为知识库发布门禁，降低下一次政策更新后的旧口径复发风险。",
     "交付物「核验报告与后续动作」「边界与分级判例库」；附件04「阻断判例矩阵」。",
     "至少提出3项可执行改进，且与本批次退货、质保、运费、生效日或多渠道数据直接对应。",
     "改进建议可侧重流程、系统或证据治理，但不得改变本批次已适用的分级规则和最高严重度原则。",
     "泛泛写加强培训、未引用具体规则或数字、建议绕过阻断继续在线、把自动化替代复核责任。"],
]

spec = {
    "tid": TID,
    "s2": "客服知识与话术工作流",
    "s3": "核验客服政策口径",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "9年以上母婴零售客服知识运营、售后政策治理与客服质检经验，主导过退换货政策、质保承诺、运费承担、政策生效过渡、多渠道口径一致性和知识库整改闭环核验；熟悉一致/轻微/重大/阻断分级、生效日跨界工单回放、复核SLA和纠偏准备金测算，能够把客服话术偏差转化为可审计的Excel工作底稿。",
    "prompt": prompt,
    "attach_list": "附件01_政策更新核验批次总账.xlsx；附件02_新政政策基准台账.xlsx；附件03_存量话术知识条目提取台账.xlsx；附件04_偏差分级阻断整改SLA规则矩阵.xlsx；附件05_工单证据与整改登记索引.xlsx",
    "long_attach1": "5份附件分别承载42条存量话术/知识条目批次索引、2026-03退换货/质保新政基准、结构化话术提取与原文摘录、五维偏差分级/阻断/整改SLA/准备金规则、生效日工单证据与整改登记。政策口径核验必须跨附件关联新政基准、存量文本、真实工单和整改节点，缺少任一附件都无法唯一复算五维偏差、跨界工单判定、阻断判例、复核SLA或万元口径纠偏准备金，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel客服政策口径一致性核验报告，内含42条存量话术的五维偏差、综合分级、阻断判例、生效日跨界工单、整改闭环、复核SLA、渠道看板和万元口径纠偏准备金，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐条证据链、COUNTIFS复核、日期SLA计算和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "客服政策口径核验专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 核验客服政策口径 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 核验客服政策口径 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 客服知识与话术工作流 |
| 三级Skill | 核验客服政策口径 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} 客服知识运营与售后体验联合核验组：退换货/质保政策 {POLICY_VERSION} 于 2026-03-01 生效后，对 42 条存量客服话术与知识条目做口径一致性核验。任务链路为批次索引→新政基准锁定→存量话术提取→退货/质保/运费/生效日/多渠道五维分级→阻断判例→整改闭环与复核SLA→万元口径纠偏准备金。

meta 说明：本题为 wave_57 T7 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 批次规模：42 条存量话术/知识条目；生效日工单证据 {len(tickets)} 单，其中跨界 {cross_ticket_total} 单、错误跨界 {wrong_cross_total} 单。
- 综合分级：一致 {overall_counts['一致']} 条、轻微 {overall_counts['轻微']} 条、重大 {overall_counts['重大']} 条、阻断 {overall_counts['阻断']} 条；合计 42 闭合。
- 退货窗口偏差 {hit_counts['退货窗口']} 条：轻微 {return_counts['轻微']}、重大 {return_counts['重大']}、阻断 {return_counts['阻断']}。
- 质保承诺偏差 {hit_counts['质保承诺']} 条：轻微 {warranty_counts['轻微']}、重大 {warranty_counts['重大']}、阻断 {warranty_counts['阻断']}。
- 运费承担偏差 {hit_counts['运费承担']} 条；生效日过渡偏差 {hit_counts['生效日过渡']} 条；多渠道一致性偏差 {hit_counts['多渠道一致性']} 条。
- 五维偏差项次 {dimension_hit_items} 项；多维偏差条目 {multi_dim_items} 条；综合阻断 {overall_counts['阻断']} 条，阻断维度命中 {blocking_dimension_hits} 件。
- 整改闭环：闭环 {closure_counts['闭环']} 条、整改逾期 {rectification_overdue_count} 条、复核逾期 {review_overdue_count} 条。
- 纠偏准备金：合计 {fmt_money(financial_totals['total'])} 万元；退货 {fmt_money(financial_totals['return_reserve'])}、质保 {fmt_money(financial_totals['warranty_reserve'])}、运费 {fmt_money(financial_totals['freight_reserve'])}；金额勾稽差 0.00。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_政策更新核验批次总账.xlsx、附件02_新政政策基准台账.xlsx、附件03_存量话术知识条目提取台账.xlsx、附件04_偏差分级阻断整改SLA规则矩阵.xlsx、附件05_工单证据与整改登记索引.xlsx
- `deliverables/`（1）：{deliverable_name}（7表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 核验客服政策口径 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 核验客服政策口径

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 客服知识与话术工作流 |
| 三级Skill | 核验客服政策口径 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} {BATCH}存量话术与知识条目核验：退换货/质保新政2026-03-01生效后，对42条存量客服话术与知识条目逐条核验退货窗口、质保承诺、运费承担、生效日过渡、多渠道一致性，输出一致/轻微/重大/阻断分级、阻断判例、整改闭环和复核SLA |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是政策更新后的**存量客服话术口径核验**，不是新知识条目编写、客户问题聚类或客服知识版本发布。
- 核心证据是2026-03新政基准、存量话术原文、生效日前后工单证据、渠道证据和整改登记。
- 五个维度分别为退货窗口、质保承诺、运费承担、生效日过渡、多渠道一致性；综合等级取最高严重度，任一维度阻断即综合阻断。
- 政策生效日跨界工单按工单创建日判定：订单在2026-03-01前、工单在2026-03-01及以后创建时适用2026新政。
- 纠偏准备金只用于量化整改规模和优先级，不改变阻断与整改控制结论；偏差方向不得相互抵销。

## 关键数字（tmp/stats.json 实算）

- 批次：42条存量话术/知识条目；生效日工单证据{len(tickets)}单，其中跨界{cross_ticket_total}单、错误跨界{wrong_cross_total}单。
- 综合分级：一致{overall_counts['一致']}、轻微{overall_counts['轻微']}、重大{overall_counts['重大']}、阻断{overall_counts['阻断']}；合计42，闭合。
- 退货窗口：一致{return_counts['一致']}、轻微{return_counts['轻微']}、重大{return_counts['重大']}、阻断{return_counts['阻断']}。
- 质保承诺：一致{warranty_counts['一致']}、轻微{warranty_counts['轻微']}、重大{warranty_counts['重大']}、阻断{warranty_counts['阻断']}。
- 运费承担：一致{fee_counts['一致']}、轻微{fee_counts['轻微']}、重大{fee_counts['重大']}、阻断{fee_counts['阻断']}。
- 生效日过渡：一致{transition_counts['一致']}、轻微{transition_counts['轻微']}、重大{transition_counts['重大']}、阻断{transition_counts['阻断']}。
- 多渠道一致性：一致{multichannel_counts['一致']}、轻微{multichannel_counts['轻微']}、重大{multichannel_counts['重大']}、阻断{multichannel_counts['阻断']}。
- 五维偏差项次{dimension_hit_items}项；多维偏差条目{multi_dim_items}条；综合阻断{overall_counts['阻断']}条，阻断维度命中{blocking_dimension_hits}件。
- 阻断判例：{'、'.join(blocking_ids)}；一致判例示例：{'、'.join(consistent_ids[:4])}；轻微判例示例：{'、'.join(minor_ids[:4])}；重大判例示例：{'、'.join(major_ids[:4])}。
- 整改闭环：闭环{closure_counts['闭环']}条、整改逾期{rectification_overdue_count}条、复核逾期{review_overdue_count}条。
- 纠偏准备金：合计{fmt_money(financial_totals['total'])}万元；退货{fmt_money(financial_totals['return_reserve'])}、质保{fmt_money(financial_totals['warranty_reserve'])}、运费{fmt_money(financial_totals['freight_reserve'])}；平均每条{fmt_money(q2(financial_totals['total'] / D(42)))}万元；金额勾稽差0.00。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_政策更新核验批次总账.xlsx, 附件02_新政政策基准台账.xlsx, 附件03_存量话术知识条目提取台账.xlsx, 附件04_偏差分级阻断整改SLA规则矩阵.xlsx, 附件05_工单证据与整改登记索引.xlsx |
| `deliverables/`（GT） | {deliverable_name}（7表：核验结论总览/条目政策偏差明细/生效日工单证据/边界与分级判例库/阻断与整改闭环/复核SLA渠道看板/核验报告与后续动作，含真实Excel公式与OOXML缓存值） |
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

action_counts = Counter(c["remediation_action"] for c in items)
assert action_counts == {"无需整改": overall_counts["一致"],
                         "7日内校正话术": overall_counts["轻微"],
                         "3日内停用并改写": overall_counts["重大"],
                         "1日内下线阻断并升级复核": overall_counts["阻断"]}, action_counts
assert all(c["last_updated"] < POLICY_EFFECTIVE for c in items)

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    batch=BATCH,
    generated_date=TODAY,
    policy_version=POLICY_VERSION,
    policy_effective=POLICY_EFFECTIVE.isoformat(),
    review_date=REVIEW_DATE.isoformat(),
    track_date=TRACK_DATE.isoformat(),
    scenario="退换货/质保政策更新后存量客服话术与知识条目口径一致性核验批次",
    policy_baseline=dict(
        return_days=NEW_RETURN_DAYS,
        quality_return_days=NEW_QUALITY_RETURN_DAYS,
        warranty_days=NEW_WARRANTY_DAYS,
        freight_rule=FEE_CORRECT,
        transition_rule=TRANSITION_CORRECT,
        average_freight_yuan=float(AVG_FREIGHT_YUAN),
    ),
    thresholds=dict(
        return_minor_max_days=3,
        return_major_max_days=7,
        warranty_minor_max_days=15,
        warranty_major_max_days=30,
        transition_major_max_wrong=3,
        transition_blocking_min_wrong=4,
        multichannel_minor_max_days=7,
        multichannel_major_max_days=15,
        multichannel_blocking_min_days=16,
        return_goodwill_rate=float(RETURN_GOODWILL_RATE),
        warranty_goodwill_rate=float(WARRANTY_GOODWILL_RATE),
        ratio_precision=6,
        money_precision=2,
    ),
    batch_scope=dict(
        total_items=len(items),
        ticket_rows=len(tickets),
        cross_tickets=cross_ticket_total,
        wrong_cross_tickets=wrong_cross_total,
        channels=dict(channel_counts),
        categories=dict(category_counts),
        entry_types=dict(entry_type_counts),
    ),
    grade_distribution=dict(
        counts=dict(overall_counts),
        closure=sum(overall_counts.values()) == len(items),
        rates={g: pct6_ratio(overall_counts[g], len(items)) for g in GRADES},
        ids={"一致": consistent_ids, "轻微": minor_ids, "重大": major_ids, "阻断": blocking_ids},
    ),
    dimensions=dict(
        hit_counts=hit_counts,
        deviation_item_total=dimension_hit_items,
        multi_dimension_items=multi_dim_items,
        return_counts=dict(return_counts),
        warranty_counts=dict(warranty_counts),
        fee_counts=dict(fee_counts),
        transition_counts=dict(transition_counts),
        multichannel_counts=dict(multichannel_counts),
        closures={
            "return": sum(return_counts.values()) == len(items),
            "warranty": sum(warranty_counts.values()) == len(items),
            "fee": sum(fee_counts.values()) == len(items),
            "transition": sum(transition_counts.values()) == len(items),
            "multichannel": sum(multichannel_counts.values()) == len(items),
        },
    ),
    blocking=dict(
        blocking_items=blocking_ids,
        blocking_dimension_counts=blocking_dim_counts,
        blocking_dimension_hits=blocking_dimension_hits,
        action_counts=dict(action_counts),
    ),
    remediation=dict(
        correction_status_counts=dict(correction_status_counts),
        closure_counts=dict(closure_counts),
        rectification_overdue_count=rectification_overdue_count,
        review_overdue_count=review_overdue_count,
        correction_sla_days={"轻微": 7, "重大": 3, "阻断": 1},
        review_sla_days={"轻微": 2, "重大": 1, "阻断": 1},
    ),
    financial_wan=dict(
        return_reserve=float(q2(financial_totals["return_reserve"])),
        warranty_reserve=float(q2(financial_totals["warranty_reserve"])),
        freight_reserve=float(q2(financial_totals["freight_reserve"])),
        total_reserve=float(q2(financial_totals["total"])),
        average_per_item=float(q2(financial_totals["total"] / D(len(items)))),
        closure_difference=0.0,
    ),
    boundary_cases=dict(
        return_minor_exact="KB26-017 退货偏差3天轻微",
        return_major_exact="KB26-007 退货偏差7天重大",
        warranty_minor_exact="KB26-020 质保偏差15天轻微",
        warranty_major_exact="KB26-010 质保偏差30天重大",
        transition_wrong_1="KB26-024 错误1单轻微",
        transition_wrong_3="KB26-012 错误3单重大",
        transition_wrong_4="KB26-002 错误4单阻断",
        multichannel_minor_exact="KB26-026 渠道差异7天轻微",
        multichannel_major_exact="KB26-013 渠道差异8天重大",
        multichannel_blocking_exact="KB26-003 渠道差异16天阻断",
        old_warranty_cases=["KB26-001 旧90天质保仍在使用", "KB26-005 旧365天质保过度承诺"],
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
    items=[dict(
        item_id=c["item_id"], channel=c["channel"], entry_type=c["entry_type"], category=c["category"],
        return_grade=c["return_grade"], warranty_grade=c["warranty_grade"], fee_grade=c["fee_grade"],
        transition_grade=c["transition_grade"], multichannel_grade=c["multichannel_grade"],
        overall_grade=c["overall_grade"], deviation_count=c["deviation_count"], blocking_dim_count=c["blocking_dim_count"],
        cross_count=c["cross_count"], wrong_cross=c["wrong_cross"], channel_spread=c["channel_spread"],
        correction_status=c["correction_status"], closure_status=c["closure_status"],
        correction_sla=c["correction_sla"], review_sla=c["review_sla"],
        return_reserve=float(c["return_reserve"]), warranty_reserve=float(c["warranty_reserve"]),
        freight_reserve=float(c["freight_reserve"]), total_reserve=float(c["total_reserve"]),
    ) for c in items],
    assertions=dict(
        total_is_42=len(items) == TOTAL_ITEMS,
        overall_grade_closure=sum(overall_counts.values()) == len(items),
        overall_counts_match_plan=overall_counts == {"一致": 14, "轻微": 12, "重大": 10, "阻断": 6},
        return_closure=sum(return_counts.values()) == len(items),
        warranty_closure=sum(warranty_counts.values()) == len(items),
        fee_closure=sum(fee_counts.values()) == len(items),
        transition_closure=sum(transition_counts.values()) == len(items),
        multichannel_closure=sum(multichannel_counts.values()) == len(items),
        every_overall_grade_has_case=all(overall_counts[g] > 0 for g in GRADES),
        blocking_cases_present=overall_counts["阻断"] == 6,
        all_dimensions_have_blocking_cases=all(blocking_dim_counts[k] > 0 for k in ["退货窗口", "质保承诺", "运费承担", "生效日过渡", "多渠道一致性"]),
        deviation_item_closure=dimension_hit_items == sum(c["deviation_count"] for c in items),
        action_counts_match_grades=action_counts == {"无需整改": 14, "7日内校正话术": 12, "3日内停用并改写": 10, "1日内下线阻断并升级复核": 6},
        ticket_cross_closure=sum(c["cross_count"] for c in items) == cross_ticket_total,
        ticket_wrong_closure=sum(c["wrong_cross"] for c in items) == wrong_cross_total,
        financial_closure=q2(financial_totals["return_reserve"] + financial_totals["warranty_reserve"] + financial_totals["freight_reserve"]) == q2(financial_totals["total"]),
        countifs_review_difference_zero=len(items) == countifs_closure,
        all_items_preexisting=all(c["last_updated"] < POLICY_EFFECTIVE for c in items),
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
    "total": len(items), "grades": dict(overall_counts), "dimension_hits": hit_counts,
    "deviation_items": dimension_hit_items, "blocking_ids": blocking_ids,
    "cross_tickets": cross_ticket_total, "wrong_cross": wrong_cross_total,
    "closure": dict(closure_counts), "reserve_wan": float(q2(financial_totals["total"])),
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
