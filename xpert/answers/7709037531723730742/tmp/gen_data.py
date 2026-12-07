#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037531723730742 渠道战略与拓展工作流 > 核验渠道合同条款（P2，meta_hit=false）
场景：棉朵BloomBaby 2026-Q1 渠道合同条款与审批条件一致性核验批次。36 份渠道合同按账期、
      扣点、独家、违约条款四个维度核验偏差，分级为一致/轻微/重大/阻断，输出签订阻断判例、
      整改期限与万元口径风险敞口。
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

TID = "7709037531723730742"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
BATCH = "2026-Q1"
REVIEW_DATE = date(2026, 2, 10)
SIGNING_DEADLINE = date(2026, 2, 28)
TOTAL_CONTRACTS = 36
FUNDING_RATE = Decimal("0.06")
GRADES = ["一致", "轻微", "重大", "阻断"]
SEVERITY_TO_GRADE = {0: "一致", 1: "轻微", 2: "重大", 3: "阻断"}
GRADE_TO_SEVERITY = {v: k for k, v in SEVERITY_TO_GRADE.items()}
DIM_NAMES = {"S": "账期", "D": "扣点", "E": "独家", "B": "违约"}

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
            # openpyxl 会按日期格式把 Excel serial 转回 datetime；比较前还原 serial。
            cdate = cval.date() if isinstance(cval, datetime) else cval
            if excel_serial(cdate) != exp:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != Excel serial {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors


# ============================================================
# 二、36 份合同的主数据、审批基准与合同文本偏差输入
# ============================================================
CHANNELS = [
    ("星橙优选", "平台电商"), ("蓝鲸到家", "即时零售"), ("云杉电商", "平台电商"),
    ("禾苗严选", "内容电商"), ("鹿鸣母婴", "母婴专营"), ("桃子集市", "内容电商"),
    ("山海优选", "平台电商"), ("青柠生活", "即时零售"), ("童趣联盟", "母婴专营"),
    ("北斗零售", "线下连锁"), ("暖树商城", "平台电商"), ("麦芽仓", "线下连锁"),
]
REGIONS = ["全国", "华东", "华南", "华北", "西南", "线上全域"]
CATEGORIES = ["婴童洗护", "喂养用品", "益智玩具", "寝居用品", "出行用品", "棉品服饰"]
TEAMS = ["渠道拓展一组", "渠道拓展二组", "渠道拓展三组"]
EXCL_RANK = {"无独家": 0, "单类目独家": 1, "区域独家": 2, "平台独家": 3, "全渠道独家": 4}

# S=账期，D=扣点，E=独家，B=违约；0一致/1轻微/2重大/3阻断。
SEV_PLAN = {
    1: {"S": 3, "E": 3}, 2: {"D": 3, "B": 3}, 3: {"S": 3, "E": 3},
    4: {"B": 3}, 5: {"S": 3, "D": 3}, 6: {"E": 3, "B": 3},
    7: {"S": 2}, 8: {"D": 2}, 9: {"E": 2}, 10: {"B": 2},
    11: {"S": 2, "D": 2}, 12: {"E": 2, "B": 2}, 13: {"S": 2, "E": 2}, 14: {"D": 2, "B": 2},
    15: {"S": 1}, 16: {"D": 1}, 17: {"E": 1}, 18: {"B": 1}, 19: {"S": 1},
    20: {"D": 1}, 21: {"E": 1}, 22: {"B": 1}, 23: {"D": 1}, 24: {"B": 1},
}
assert len(SEV_PLAN) == 24


def settlement_diff_for(idx, severity):
    if severity == 1:
        return 3 if idx == 15 else -4
    if severity == 2:
        return [10, 12, 9, 11][(idx - 7) % 4]
    if severity == 3:
        return [22, 20, 25][(idx - 1) % 3]
    return 0


def deduction_diff_for(idx, severity):
    if severity == 1:
        return Decimal("0.003") if idx in {16, 23} else Decimal("-0.002")
    if severity == 2:
        return Decimal("0.010") if idx in {8, 11} else Decimal("0.012")
    if severity == 3:
        return Decimal("0.020") if idx == 2 else Decimal("0.025")
    return Decimal("0")


def exclusivity_terms_for(idx, severity, approved_scope, approved_months):
    """返回 (审批范围, 审批月数, 合同范围, 合同月数, 审批自动续约, 合同自动续约)。"""
    if severity == 1:
        return "单类目独家", 12, "单类目独家", 9, False, False
    if severity == 2:
        return "单类目独家", 12, "区域独家", 15, False, False
    if severity == 3:
        if idx == 1:
            return "无独家", 0, "平台独家", 24, False, True
        if idx == 3:
            return "单类目独家", 12, "全渠道独家", 24, False, False
        return "无独家", 0, "平台独家", 30, False, True
    return approved_scope, approved_months, approved_scope, approved_months, False, False


def breach_terms_for(idx, severity, approved_cap, approved_notice, approved_penalty):
    """返回合同违约责任上限、通知天数、违约金日利率、无限责任、单方处罚、交叉违约。"""
    if severity == 1:
        return q2(approved_cap * Decimal("1.10")), approved_notice - 5, approved_penalty, False, False, False
    if severity == 2:
        return q2(approved_cap * Decimal("1.30")), approved_notice - 20, approved_penalty, False, True, False
    if severity == 3:
        if idx in {2, 6}:
            return None, approved_notice - 35, q6(approved_penalty * Decimal("2.4")), True, True, idx == 6
        return q2(approved_cap * Decimal("1.60")), approved_notice - 20, approved_penalty, False, True, True
    return approved_cap, approved_notice, approved_penalty, False, False, False


def grade_settlement(contract_days, approved_days):
    diff = contract_days - approved_days
    if diff == 0:
        return "一致"
    if diff > 15 or contract_days > 90:
        return "阻断"
    if diff >= 8:
        return "重大"
    return "轻微"


def grade_deduction(contract_rate, approved_rate):
    diff = contract_rate - approved_rate
    if diff == 0:
        return "一致"
    if diff > Decimal("0.015") or contract_rate > Decimal("0.25"):
        return "阻断"
    if diff > Decimal("0.005") or diff < Decimal("-0.005"):
        return "重大"
    return "轻微"


def grade_exclusivity(contract_scope, contract_months, approved_scope, approved_months,
                      contract_auto=False, approved_auto=False):
    if (contract_scope == approved_scope and contract_months == approved_months
            and contract_auto == approved_auto):
        return "一致"
    rank_diff = EXCL_RANK[contract_scope] - EXCL_RANK[approved_scope]
    month_diff = contract_months - approved_months
    if ((EXCL_RANK[contract_scope] >= 3 and EXCL_RANK[approved_scope] <= 1)
            or rank_diff >= 2 or month_diff > 12 or contract_months >= 30
            or (contract_auto and not approved_auto)):
        return "阻断"
    if rank_diff == 1 or (rank_diff == 0 and 0 < month_diff <= 12):
        return "重大"
    return "轻微"


def grade_breach(contract_cap, approved_cap, contract_notice, approved_notice,
                 contract_penalty, approved_penalty, unlimited, unilateral, cross_default):
    cap_increase_ratio = None
    if contract_cap is not None and approved_cap:
        cap_increase_ratio = q6((contract_cap - approved_cap) / approved_cap)
    notice_diff = contract_notice - approved_notice
    penalty_ratio = q6(contract_penalty / approved_penalty) if approved_penalty else Decimal("1")
    if (unlimited or cross_default
            or (cap_increase_ratio is not None and cap_increase_ratio > Decimal("0.5"))
            or notice_diff < -30 or penalty_ratio > Decimal("2")):
        return "阻断"
    if (unilateral
            or (cap_increase_ratio is not None and cap_increase_ratio > Decimal("0.2"))
            or -30 <= notice_diff <= -16 or penalty_ratio > Decimal("1.25")):
        return "重大"
    if (contract_cap != approved_cap or contract_notice != approved_notice
            or contract_penalty != approved_penalty or unilateral or cross_default or unlimited):
        return "轻微"
    return "一致"


contracts = []
for idx in range(1, TOTAL_CONTRACTS + 1):
    channel, channel_type = CHANNELS[(idx - 1) % len(CHANNELS)]
    region = REGIONS[(idx - 1) % len(REGIONS)]
    category = CATEGORIES[(idx - 1) % len(CATEGORIES)]
    approved_settlement = [15, 30, 30, 45, 30, 15][(idx - 1) % 6]
    approved_rate = [Decimal("0.080"), Decimal("0.100"), Decimal("0.120"),
                     Decimal("0.140"), Decimal("0.110"), Decimal("0.090")][(idx - 1) % 6]
    approved_scope = ["无独家", "单类目独家", "区域独家", "无独家", "单类目独家", "区域独家"][(idx - 1) % 6]
    approved_excl_months = {"无独家": 0, "单类目独家": 12, "区域独家": 18}[approved_scope]
    approved_cap = D(30 + (idx * 7) % 70)
    approved_notice = [30, 60, 45, 90][(idx - 1) % 4]
    approved_penalty = [Decimal("0.000200"), Decimal("0.000250"), Decimal("0.000300")][(idx - 1) % 3]

    planned = SEV_PLAN.get(idx, {})
    s_diff = settlement_diff_for(idx, planned.get("S", 0))
    d_diff = deduction_diff_for(idx, planned.get("D", 0))
    (approved_scope, approved_excl_months, contract_scope, contract_excl_months,
     approved_auto, contract_auto) = exclusivity_terms_for(
        idx, planned.get("E", 0), approved_scope, approved_excl_months)
    (contract_cap, contract_notice, contract_penalty, unlimited,
     unilateral, cross_default) = breach_terms_for(
        idx, planned.get("B", 0), approved_cap, approved_notice, approved_penalty)

    contract_settlement = approved_settlement + s_diff
    contract_rate = q6(approved_rate + d_diff)
    settlement_grade = grade_settlement(contract_settlement, approved_settlement)
    deduction_grade = grade_deduction(contract_rate, approved_rate)
    exclusivity_grade = grade_exclusivity(contract_scope, contract_excl_months,
                                          approved_scope, approved_excl_months,
                                          contract_auto, approved_auto)
    breach_grade = grade_breach(contract_cap, approved_cap, contract_notice, approved_notice,
                                contract_penalty, approved_penalty, unlimited, unilateral, cross_default)

    # 计划严重度必须与规则实评一致。该断言防止输入偏移导致分级漂移。
    for dim, actual in [("S", settlement_grade), ("D", deduction_grade),
                        ("E", exclusivity_grade), ("B", breach_grade)]:
        assert GRADE_TO_SEVERITY[actual] == planned.get(dim, 0), (idx, dim, actual, planned.get(dim, 0))

    severity_scores = {
        "S": GRADE_TO_SEVERITY[settlement_grade],
        "D": GRADE_TO_SEVERITY[deduction_grade],
        "E": GRADE_TO_SEVERITY[exclusivity_grade],
        "B": GRADE_TO_SEVERITY[breach_grade],
    }
    max_severity = max(severity_scores.values())
    overall_grade = SEVERITY_TO_GRADE[max_severity]
    deviation_count = sum(1 for v in severity_scores.values() if v > 0)
    blocking_dim_count = sum(1 for v in severity_scores.values() if v == 3)

    if overall_grade == "一致":
        sign_action = "按审批签订"
        review_route = "法务常规复核"
        sla_days = 0
        seal_control = "可用印"
    elif overall_grade == "轻微":
        sign_action = "校正后签订"
        review_route = "法务复核+商务留痕"
        sla_days = 5
        seal_control = "校正前暂停用印"
    elif overall_grade == "重大":
        sign_action = "退回修改复核"
        review_route = "法务负责人+审批人复核"
        sla_days = 10
        seal_control = "不得用印"
    else:
        sign_action = "签订阻断"
        review_route = "升级渠道审批委员会"
        sla_days = 15
        seal_control = "系统锁定用印"
    remediation_due = REVIEW_DATE + timedelta(days=sla_days) if sla_days else None

    gmv_budget = D(120 + (idx * 37) % 360)
    deduction_diff = q6(contract_rate - approved_rate)
    settlement_diff = contract_settlement - approved_settlement
    deduction_exposure = q2(gmv_budget * max(deduction_diff, Decimal("0")))
    settlement_cost = q2(gmv_budget * D(max(settlement_diff, 0)) / D(365) * FUNDING_RATE)
    if unlimited:
        cap_exposure = q2(max(approved_cap * D(2), gmv_budget * Decimal("0.1")) - approved_cap)
    else:
        cap_exposure = q2(max(contract_cap - approved_cap, Decimal("0")))
    total_exposure = q2(deduction_exposure + settlement_cost + cap_exposure)

    submit_date = date(2026, 1, 5) + timedelta(days=(idx * 2) % 18)
    approval_date = submit_date + timedelta(days=5)
    draft_date = approval_date + timedelta(days=3)
    legal_review_date = date(2026, 2, 2) + timedelta(days=(idx - 1) % 5)
    launch_date = date(2026, 3, 15) + timedelta(days=(idx - 1) % 20)

    issue_parts = []
    if settlement_grade != "一致":
        issue_parts.append(f"账期{settlement_grade}:审批{approved_settlement}天/合同{contract_settlement}天，偏差{settlement_diff:+d}天")
    if deduction_grade != "一致":
        pp = q6(deduction_diff * D(100))
        issue_parts.append(f"扣点{deduction_grade}:审批{q6(approved_rate * D(100))}%/合同{q6(contract_rate * D(100))}%，偏差{pp:+f}个百分点")
    if exclusivity_grade != "一致":
        issue_parts.append(f"独家{exclusivity_grade}:审批{approved_scope}{approved_excl_months}个月/合同{contract_scope}{contract_excl_months}个月")
    if breach_grade != "一致":
        cap_text = "无上限" if unlimited else f"{contract_cap}万元"
        issue_parts.append(f"违约{breach_grade}:审批上限{approved_cap}万元/合同{cap_text}，通知{approved_notice}天变{contract_notice}天")
    issue_summary = "；".join(issue_parts) if issue_parts else "四维条款均与审批条件一致"

    c = dict(
        idx=idx,
        contract_id=f"CT26-{idx:03d}",
        approval_id=f"AP26-{idx:03d}",
        evidence_id=f"EV26-{idx:03d}",
        channel=channel,
        channel_type=channel_type,
        region=region,
        category=category,
        team=TEAMS[(idx - 1) % len(TEAMS)],
        contract_version=f"V{1 + (idx % 3)}.0",
        submit_date=submit_date,
        approval_date=approval_date,
        draft_date=draft_date,
        legal_review_date=legal_review_date,
        signing_deadline=SIGNING_DEADLINE,
        launch_date=launch_date,
        gmv_budget=gmv_budget,
        approved_settlement=approved_settlement,
        contract_settlement=contract_settlement,
        settlement_diff=settlement_diff,
        settlement_grade=settlement_grade,
        approved_rate=approved_rate,
        contract_rate=contract_rate,
        deduction_diff=deduction_diff,
        deduction_grade=deduction_grade,
        approved_scope=approved_scope,
        approved_excl_months=approved_excl_months,
        contract_scope=contract_scope,
        contract_excl_months=contract_excl_months,
        excl_month_diff=contract_excl_months - approved_excl_months,
        approved_auto=approved_auto,
        contract_auto=contract_auto,
        exclusivity_grade=exclusivity_grade,
        approved_cap=approved_cap,
        contract_cap=contract_cap,
        contract_cap_text="无上限" if unlimited else contract_cap,
        approved_notice=approved_notice,
        contract_notice=contract_notice,
        notice_diff=contract_notice - approved_notice,
        approved_penalty=approved_penalty,
        contract_penalty=contract_penalty,
        unlimited=unlimited,
        unilateral=unilateral,
        cross_default=cross_default,
        breach_grade=breach_grade,
        severity_scores=severity_scores,
        max_severity=max_severity,
        overall_grade=overall_grade,
        deviation_count=deviation_count,
        blocking_dim_count=blocking_dim_count,
        sign_action=sign_action,
        review_route=review_route,
        sla_days=sla_days,
        remediation_due=remediation_due,
        seal_control=seal_control,
        deduction_exposure=deduction_exposure,
        settlement_cost=settlement_cost,
        cap_exposure=cap_exposure,
        total_exposure=total_exposure,
        issue_summary=issue_summary,
        confidence=q6(Decimal("0.930000") + Decimal((idx % 6) * 100) / Decimal("10000")),
    )
    contracts.append(c)

overall_counts = Counter(c["overall_grade"] for c in contracts)
settlement_counts = Counter(c["settlement_grade"] for c in contracts)
deduction_counts = Counter(c["deduction_grade"] for c in contracts)
exclusivity_counts = Counter(c["exclusivity_grade"] for c in contracts)
breach_counts = Counter(c["breach_grade"] for c in contracts)
action_counts = Counter(c["sign_action"] for c in contracts)
assert len(contracts) == TOTAL_CONTRACTS
assert overall_counts == {"一致": 12, "轻微": 10, "重大": 8, "阻断": 6}, overall_counts
assert settlement_counts == {"一致": 28, "轻微": 2, "重大": 3, "阻断": 3}, settlement_counts
assert deduction_counts == {"一致": 28, "轻微": 3, "重大": 3, "阻断": 2}, deduction_counts
assert exclusivity_counts == {"一致": 28, "轻微": 2, "重大": 3, "阻断": 3}, exclusivity_counts
assert breach_counts == {"一致": 27, "轻微": 3, "重大": 3, "阻断": 3}, breach_counts
for counter in [overall_counts, settlement_counts, deduction_counts, exclusivity_counts, breach_counts]:
    assert sum(counter.values()) == TOTAL_CONTRACTS

hit_counts = {
    "账期": TOTAL_CONTRACTS - settlement_counts["一致"],
    "扣点": TOTAL_CONTRACTS - deduction_counts["一致"],
    "独家": TOTAL_CONTRACTS - exclusivity_counts["一致"],
    "违约": TOTAL_CONTRACTS - breach_counts["一致"],
}
dimension_hit_items = sum(hit_counts.values())
multi_dim_contracts = sum(1 for c in contracts if c["deviation_count"] > 1)
blocking_ids = [c["contract_id"] for c in contracts if c["overall_grade"] == "阻断"]
consistent_ids = [c["contract_id"] for c in contracts if c["overall_grade"] == "一致"]
minor_ids = [c["contract_id"] for c in contracts if c["overall_grade"] == "轻微"]
major_ids = [c["contract_id"] for c in contracts if c["overall_grade"] == "重大"]
financial_totals = dict(
    deduction=sum(c["deduction_exposure"] for c in contracts),
    settlement=sum(c["settlement_cost"] for c in contracts),
    breach=sum(c["cap_exposure"] for c in contracts),
    total=sum(c["total_exposure"] for c in contracts),
)
assert q2(financial_totals["deduction"] + financial_totals["settlement"] + financial_totals["breach"]) == q2(financial_totals["total"])

# ============================================================
# 三、附件01 渠道合同核验批次总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "批次总账"
rows = []
for c in contracts:
    rows.append([
        c["contract_id"], c["channel"], c["channel_type"], c["region"], c["category"], c["team"],
        c["submit_date"], c["contract_version"], c["signing_deadline"], c["gmv_budget"],
        c["approval_id"], c["launch_date"], "待一致性核验",
    ])
write_table(ws, 1,
            ["合同编号", "渠道名称", "渠道类型", "区域范围", "类目范围", "商务负责组", "提交日期", "合同版本",
             "计划签署截止日", "年GMV预算万元", "审批编号", "计划上线日", "批次状态"],
            rows,
            fmts={7: DATE_FMT, 9: DATE_FMT, 10: NUM2_FMT, 12: DATE_FMT},
            widths=[12, 14, 12, 12, 14, 14, 12, 10, 14, 14, 12, 12, 14],
            title=f"{ENTITY} · 附件01 {BATCH}渠道合同一致性核验批次总账（36份）",
            notes=["口径：年GMV预算为万元口径，用于扣点、账期资金占用与违约风险敞口测算；批次内合同均已完成商务审批但尚未用印。"])
ws2 = wb.create_sheet("渠道矩阵")
mat_rows = []
for ctype in sorted({c["channel_type"] for c in contracts}):
    subset = [c for c in contracts if c["channel_type"] == ctype]
    mat_rows.append([ctype, len(subset), sum(c["gmv_budget"] for c in subset),
                     "、".join(sorted({c["region"] for c in subset})), "、".join(sorted({c["category"] for c in subset}))])
write_table(ws2, 1,
            ["渠道类型", "合同份数", "年GMV预算合计万元", "覆盖区域", "覆盖类目"], mat_rows,
            fmts={2: INT_FMT, 3: NUM2_FMT}, widths=[14, 10, 18, 42, 58],
            title=f"{ENTITY} · 附件01 渠道类型与经营基数矩阵")
ws3 = wb.create_sheet("签署节点")
node_rows = []
for c in contracts:
    node_rows.append([c["contract_id"], c["submit_date"], c["approval_date"], c["draft_date"],
                      c["legal_review_date"], c["signing_deadline"], "审批通过待签订", c["team"]])
write_table(ws3, 1,
            ["合同编号", "商务提交日", "审批通过日", "合同文本接收日", "法务核验日", "计划签署截止日", "节点状态", "责任组"],
            node_rows, fmts={2: DATE_FMT, 3: DATE_FMT, 4: DATE_FMT, 5: DATE_FMT, 6: DATE_FMT},
            widths=[12, 12, 12, 14, 12, 14, 18, 14],
            title=f"{ENTITY} · 附件01 合同审批与签署节点台账",
            notes=["口径：法务核验日均早于2026-02-10审核基准日；任何阻断合同不得在计划签署截止日前用印。"])
wb.save(os.path.join(ATT, "附件01_渠道合同核验批次总账.xlsx"))
print("att01 done")

# ============================================================
# 四、附件02 审批条件基准台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "审批条款基准"
rows = []
for c in contracts:
    constraint = []
    if c["approved_scope"] != "无独家":
        constraint.append(f"独家范围限{c['approved_scope']}{c['approved_excl_months']}个月")
    else:
        constraint.append("不得新增平台或全渠道独家")
    constraint.append(f"账期按审批值{c['approved_settlement']}天执行，增减均须复核")
    constraint.append(f"扣点率按审批值{q6(c['approved_rate'] * D(100))}%执行，正负偏差均须复核")
    rows.append([
        c["approval_id"], c["contract_id"], c["channel"], c["approval_date"], c["approved_settlement"],
        c["approved_rate"], c["approved_scope"], c["approved_excl_months"], c["approved_cap"],
        c["approved_notice"], c["approved_penalty"], "是" if c["approved_auto"] else "否", "；".join(constraint),
    ])
write_table(ws, 1,
            ["审批编号", "合同编号", "渠道名称", "审批通过日", "审批账期天数", "审批扣点率", "审批独家范围",
             "审批独家月数", "审批违约责任上限万元", "审批解除通知天数", "审批违约金日利率", "自动续约是否获准", "特别约束"],
            rows,
            fmts={4: DATE_FMT, 5: INT_FMT, 6: PCT6_FMT, 8: INT_FMT, 9: NUM2_FMT, 10: INT_FMT, 11: PCT6_FMT},
            widths=[12, 12, 14, 12, 12, 12, 14, 12, 18, 14, 14, 14, 72],
            title=f"{ENTITY} · 附件02 {BATCH}渠道合作审批条件基准台账",
            notes=["口径：审批扣点率和违约金日利率以小数存储、按6位百分比格式展示；合同文本必须与审批条件逐项一致或按偏差矩阵处置。"])
ws2 = wb.create_sheet("审批决议矩阵")
appr_rows = []
for level, scope, owner, sla in [
    ("标准审批", "无阻断且无重大偏差", "渠道法务+商务负责人", "5个工作日"),
    ("复核审批", "重大偏差已退回修改", "法务负责人+原审批人", "10个工作日"),
    ("委员会审批", "任一签订阻断条款", "渠道审批委员会", "15个工作日"),
]:
    appr_rows.append([level, scope, owner, sla, "先修正合同文本，后恢复签署流程"])
write_table(ws2, 1,
            ["审批层级", "适用范围", "复核责任", "处理SLA", "恢复签署条件"], appr_rows,
            widths=[16, 42, 28, 14, 48], title=f"{ENTITY} · 附件02 审批决议与复核路由矩阵")
ws3 = wb.create_sheet("审批口径说明")
notes_rows = [
    ["账期", "审批账期天数为渠道向棉朵BloomBaby回款的约定周期；天数增加为不利偏差，缩短也须留痕。"],
    ["扣点", "扣点率为渠道按成交额扣取的服务费比例；正偏差增加渠道成本，负偏差也属于未审批变更。"],
    ["独家", "独家范围按无独家、单类目、区域、平台、全渠道递进；期限与自动续约一并核验。"],
    ["违约", "违约责任上限、解除通知期、违约金日利率、单方处罚和交叉违约共同决定违约条款等级。"],
]
write_table(ws3, 1, ["条款维度", "审批口径说明"], notes_rows,
            widths=[14, 110], title=f"{ENTITY} · 附件02 审批条件口径说明")
wb.save(os.path.join(ATT, "附件02_审批条件基准台账.xlsx"))
print("att02 done")

# ============================================================
# 五、附件03 合同文本条款提取台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "条款提取明细"
rows = []
for c in contracts:
    rows.append([
        c["evidence_id"], c["contract_id"], c["contract_version"], c["contract_settlement"], c["contract_rate"],
        c["contract_scope"], c["contract_excl_months"], c["contract_cap_text"], c["contract_notice"],
        c["contract_penalty"], "有" if c["contract_auto"] else "无", "有" if c["unilateral"] else "无",
        "有" if c["cross_default"] else "无", f"第{2 + c['idx'] % 5}章第{1 + c['idx'] % 7}条", c["confidence"],
    ])
write_table(ws, 1,
            ["提取编号", "合同编号", "合同版本", "合同账期天数", "合同扣点率", "合同独家范围", "合同独家月数",
             "合同违约责任上限", "合同解除通知天数", "合同违约金日利率", "自动续约条款", "单方处罚条款", "交叉违约条款",
             "条款位置", "提取置信度"],
            rows,
            fmts={4: INT_FMT, 5: PCT6_FMT, 7: INT_FMT, 9: INT_FMT, 10: PCT6_FMT, 15: PCT6_FMT},
            widths=[12, 12, 10, 12, 12, 14, 12, 16, 14, 14, 12, 12, 12, 16, 12],
            title=f"{ENTITY} · 附件03 合同文本关键条款提取台账",
            notes=["口径：合同违约责任上限列出现“无上限”即表示合同文本未设置责任封顶；提取置信度为条款识别复核评分。"])
ws2 = wb.create_sheet("关键条款摘录")
extract_rows = []
for c in contracts:
    if c["overall_grade"] == "一致":
        continue
    extract_rows.append([
        f"EX-{c['idx']:03d}", c["contract_id"], c["channel"],
        c["issue_summary"], f"合同{c['contract_version']}第{2 + c['idx'] % 5}章", "双人复核",
        "需校正" if c["overall_grade"] in {"轻微", "重大"} else "签订阻断",
    ])
write_table(ws2, 1,
            ["摘录编号", "合同编号", "渠道名称", "偏差条款摘录", "来源位置", "提取复核", "初步处置"],
            extract_rows, widths=[12, 12, 14, 110, 18, 12, 14],
            title=f"{ENTITY} · 附件03 非一致条款摘录（{len(extract_rows)}份合同）")
ws3 = wb.create_sheet("提取质量控制")
qc_rows = [
    ["提取合同数", len(contracts), "份", "36份合同全部完成四维度提取"],
    ["非一致合同数", len(extract_rows), "份", "任一维度非一致即列入摘录"],
    ["一致合同数", len(contracts) - len(extract_rows), "份", "四维度均与审批条件一致"],
    ["平均提取置信度", q6(sum(c["confidence"] for c in contracts) / D(len(contracts))), "比例", "逐条款双人复核后的平均置信度"],
]
write_table(ws3, 1, ["指标", "数值", "单位", "说明"], qc_rows,
            fmts={2: PCT6_FMT}, widths=[20, 14, 10, 72],
            title=f"{ENTITY} · 附件03 条款提取质量控制")
# 修正质量控制表数值格式：前三项为整数，第四项为比例。
for r in range(4, 7):
    ws3.cell(row=r, column=2).number_format = INT_FMT
ws3.cell(row=7, column=2).number_format = PCT6_FMT
wb.save(os.path.join(ATT, "附件03_合同文本条款提取台账.xlsx"))
print("att03 done")

# ============================================================
# 六、附件04 偏差分级与签订阻断规则矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "分级规则"
rule_rows = [
    ["ST-00", "账期", "一致", "合同账期天数与审批账期天数完全相同", "按审批签订"],
    ["ST-01", "账期", "轻微", "偏差不为0且增加不超过7天；账期缩短也属于轻微未审批变更", "校正后签订"],
    ["ST-02", "账期", "重大", "账期增加8至15天", "退回修改复核"],
    ["ST-03", "账期", "阻断", "账期增加超过15天，或合同账期超过90天", "签订阻断"],
    ["DR-00", "扣点", "一致", "合同扣点率与审批扣点率完全相同", "按审批签订"],
    ["DR-01", "扣点", "轻微", "扣点率偏差绝对值不超过0.5个百分点", "校正后签订"],
    ["DR-02", "扣点", "重大", "扣点率正偏差超过0.5且不超过1.5个百分点，或负偏差超过0.5个百分点", "退回修改复核"],
    ["DR-03", "扣点", "阻断", "扣点率正偏差超过1.5个百分点，或合同扣点率超过25%", "签订阻断"],
    ["EX-00", "独家", "一致", "独家范围、期限、自动续约安排均与审批一致", "按审批签订"],
    ["EX-01", "独家", "轻微", "范围不变且期限缩短，或范围收窄但未完成留痕", "校正后签订"],
    ["EX-02", "独家", "重大", "独家范围上升一级，或同范围期限延长不超过12个月", "退回修改复核"],
    ["EX-03", "独家", "阻断", "无/单类目审批被改为平台或全渠道独家、范围上升两级以上、期限增加超过12个月、期限达到30个月或擅自自动续约", "签订阻断"],
    ["BR-00", "违约", "一致", "责任上限、解除通知期、违约金日利率及禁止性条款均一致", "按审批签订"],
    ["BR-01", "违约", "轻微", "责任上限变化不超过20%，解除通知期缩短不超过15天，且无禁止性条款", "校正后签订"],
    ["BR-02", "违约", "重大", "责任上限增加20%至50%、解除通知期缩短16至30天、出现未批准单方处罚或违约金上浮超过25%", "退回修改复核"],
    ["BR-03", "违约", "阻断", "无限责任、交叉违约、责任上限增加超过50%、解除通知期缩短超过30天或违约金超过审批2倍", "签订阻断"],
]
write_table(ws, 1, ["规则编号", "条款维度", "偏差等级", "分级口径", "签订处置"], rule_rows,
            widths=[10, 10, 10, 96, 16], title=f"{ENTITY} · 附件04 四条款偏差分级规则",
            notes=["口径：四个维度分别定级，综合等级取最高严重度；任一维度阻断即签订阻断。"])
ws2 = wb.create_sheet("签订阻断矩阵")
block_rows = [
    ["BL-01", "账期阻断", "合同账期较审批增加超过15天或超过90天", "现金流风险不可接受", "退回商务重谈账期"],
    ["BL-02", "扣点阻断", "扣点率正偏差超过1.5个百分点或超过25%", "渠道经济性被实质改变", "升级审批委员会"],
    ["BL-03", "独家阻断", "未批准平台/全渠道独家、超长期限或擅自自动续约", "限制其他渠道增长路径", "删除独家或重新审批"],
    ["BL-04", "违约阻断", "无限责任、交叉违约或责任上限大幅增加", "法律责任不可控", "法务负责人否决签署"],
    ["BL-05", "多维阻断", "同一合同出现两个及以上阻断维度", "商业与法律风险叠加", "整包退回重谈"],
]
write_table(ws2, 1, ["阻断编号", "阻断类型", "触发条件", "阻断原因", "处置路径"], block_rows,
            widths=[10, 14, 72, 38, 42], title=f"{ENTITY} · 附件04 签订阻断规则矩阵")
ws3 = wb.create_sheet("综合分级矩阵")
route_rows = [
    ["一致", "全部维度一致", "按审批签订", "法务常规复核", 0, "可用印"],
    ["轻微", "最高等级为轻微", "校正后签订", "法务复核+商务留痕", 5, "校正前暂停用印"],
    ["重大", "最高等级为重大且无阻断", "退回修改复核", "法务负责人+审批人复核", 10, "不得用印"],
    ["阻断", "任一维度为阻断", "签订阻断", "升级渠道审批委员会", 15, "系统锁定用印"],
]
write_table(ws3, 1, ["综合等级", "判定条件", "签订动作", "复核路由", "整改SLA天数", "用印控制"], route_rows,
            fmts={5: INT_FMT}, widths=[12, 34, 18, 30, 14, 20],
            title=f"{ENTITY} · 附件04 综合偏差等级与签订动作矩阵")
ws4 = wb.create_sheet("财务测算口径")
fin_rows = [
    ["扣点风险敞口", "年GMV预算万元 × max(扣点率偏差,0)", "只计不利正偏差；负偏差不抵扣其他风险", "万元，2位小数"],
    ["账期资金占用成本", "年GMV预算万元 × max(账期偏差天数,0) ÷ 365 × 6%", "资金成本年利率6%为批次统一口径", "万元，2位小数"],
    ["违约风险增量", "合同责任上限-审批责任上限；无上限时按max(审批上限2倍,年GMV10%)-审批上限测算下限", "无限责任只测下限，不代表真实最大损失", "万元，2位小数"],
    ["超额风险敞口", "扣点风险敞口+账期资金占用成本+违约风险增量", "分项均为不利偏差，不得相互抵销", "万元，2位小数"],
]
write_table(ws4, 1, ["测算项目", "计算口径", "适用说明", "单位与精度"], fin_rows,
            widths=[18, 78, 58, 18], title=f"{ENTITY} · 附件04 合同偏差财务测算口径")
wb.save(os.path.join(ATT, "附件04_偏差分级与签订阻断规则矩阵.xlsx"))
print("att04 done")

# ============================================================
# 七、附件05 渠道经营基数与条款证据索引
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "经营基数台账"
rows = []
for c in contracts:
    rows.append([
        c["contract_id"], c["channel"], c["channel_type"], c["region"], c["category"], c["gmv_budget"],
        FUNDING_RATE, c["launch_date"], "审批预算表+渠道拓展计划", c["team"],
    ])
write_table(ws, 1,
            ["合同编号", "渠道名称", "渠道类型", "区域范围", "类目范围", "年GMV预算万元", "资金成本年利率",
             "计划上线日", "预算依据", "责任组"],
            rows, fmts={6: NUM2_FMT, 7: PCT6_FMT, 8: DATE_FMT},
            widths=[12, 14, 12, 12, 14, 16, 14, 12, 34, 14],
            title=f"{ENTITY} · 附件05 渠道经营基数与资金成本台账",
            notes=["口径：年GMV预算单位为万元；资金成本年利率统一为6%，仅用于测算账期拉长造成的机会成本。"])
ws2 = wb.create_sheet("条款证据索引")
evidence_rows = []
for c in contracts:
    entries = [
        ("账期", f"审批{c['approved_settlement']}天", f"合同{c['contract_settlement']}天"),
        ("扣点", f"审批{q6(c['approved_rate'] * D(100))}%", f"合同{q6(c['contract_rate'] * D(100))}%"),
        ("独家", f"审批{c['approved_scope']}{c['approved_excl_months']}个月", f"合同{c['contract_scope']}{c['contract_excl_months']}个月"),
        ("违约", f"审批上限{c['approved_cap']}万元/通知{c['approved_notice']}天", f"合同{('无上限' if c['unlimited'] else str(c['contract_cap']) + '万元')}/通知{c['contract_notice']}天"),
    ]
    for dim, approved_text, contract_text in entries:
        evidence_rows.append([
            f"{c['evidence_id']}-{dim}", c["contract_id"], dim, approved_text, contract_text,
            f"审批单{c['approval_id']}", f"合同{c['contract_version']}第{2 + c['idx'] % 5}章",
            c["team"], c["confidence"],
        ])
write_table(ws2, 1,
            ["证据编号", "合同编号", "条款维度", "审批条件摘记", "合同文本摘记", "审批来源", "合同来源", "复核责任组", "提取置信度"],
            evidence_rows, fmts={9: PCT6_FMT}, widths=[18, 12, 10, 42, 46, 18, 20, 14, 12],
            title=f"{ENTITY} · 附件05 四条款证据索引（{len(evidence_rows)}项）",
            notes=["口径：每份合同按账期、扣点、独家、违约四项建立证据索引；证据编号可直接回溯审批单和合同章节。"])
assert len(evidence_rows) == TOTAL_CONTRACTS * 4
ws3 = wb.create_sheet("复核抽样登记")
sample_rows = []
for c in contracts:
    if c["overall_grade"] != "一致":
        sample_rows.append([c["contract_id"], c["overall_grade"], c["issue_summary"], c["team"], "复核完成", c["legal_review_date"]])
write_table(ws3, 1,
            ["合同编号", "综合等级", "复核发现", "责任组", "复核状态", "复核日期"], sample_rows,
            fmts={6: DATE_FMT}, widths=[12, 12, 110, 14, 12, 12],
            title=f"{ENTITY} · 附件05 非一致合同复核抽样登记（{len(sample_rows)}份）")
wb.save(os.path.join(ATT, "附件05_渠道经营基数与条款证据索引.xlsx"))
print("att05 done")

# ============================================================
# 八、交付物：渠道合同条款一致性核验报告（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "核验结论总览"
ws_dim = wb.create_sheet("四条款偏差明细")
ws_case = wb.create_sheet("偏差等级判例库")
ws_route = wb.create_sheet("签订阻断与放行明细")
ws_fin = wb.create_sheet("财务影响与整改期限")
ws_rep = wb.create_sheet("核验报告与后续动作")

DATA_FIRST = 4
DATA_LAST = DATA_FIRST + len(contracts) - 1  # 39

# ---- Sheet2 四条款偏差明细 ----
dim_header = ["合同编号", "渠道名称", "年GMV预算万元", "审批账期天数", "合同账期天数", "账期偏差天数", "账期偏差等级",
              "审批扣点率", "合同扣点率", "扣点偏差率", "扣点偏差等级", "审批独家范围", "合同独家范围",
              "审批独家月数", "合同独家月数", "独家月数偏差", "独家偏差等级", "审批违约上限万元", "合同违约上限万元",
              "违约风险增量万元", "审批解除通知天数", "合同解除通知天数", "通知天数偏差", "违约偏差等级",
              "偏差项数", "最高严重度", "综合偏差等级", "条款差异摘要"]
for ccol, h in enumerate(dim_header, 1):
    put(ws_dim, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_dim.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 渠道合同四条款偏差明细").font = TITLE_FONT
ws_dim.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(dim_header))
for i, c in enumerate(contracts, DATA_FIRST):
    vals = [
        c["contract_id"], c["channel"], c["gmv_budget"], c["approved_settlement"], c["contract_settlement"],
        (f"=E{i}-D{i}", c["settlement_diff"]),
        (f"=IF(F{i}=0,\"一致\",IF(OR(F{i}>15,E{i}>90),\"阻断\",IF(F{i}>=8,\"重大\",\"轻微\")))", c["settlement_grade"]),
        c["approved_rate"], c["contract_rate"],
        (f"=I{i}-H{i}", c["deduction_diff"]),
        (f"=IF(J{i}=0,\"一致\",IF(OR(J{i}>0.015,I{i}>0.25),\"阻断\",IF(OR(J{i}>0.005,J{i}<-0.005),\"重大\",\"轻微\")))", c["deduction_grade"]),
        c["approved_scope"], c["contract_scope"], c["approved_excl_months"], c["contract_excl_months"],
        (f"=O{i}-N{i}", c["excl_month_diff"]), c["exclusivity_grade"],
        c["approved_cap"], c["contract_cap_text"],
        (f"=IF(S{i}=\"无上限\",ROUND(MAX(R{i}*2,C{i}*0.1)-R{i},2),ROUND(MAX(S{i}-R{i},0),2))", c["cap_exposure"]),
        c["approved_notice"], c["contract_notice"],
        (f"=V{i}-U{i}", c["notice_diff"]), c["breach_grade"],
        (f"=(G{i}<>\"一致\")+(K{i}<>\"一致\")+(Q{i}<>\"一致\")+(X{i}<>\"一致\")", c["deviation_count"]),
        (f"=IF(OR(G{i}=\"阻断\",K{i}=\"阻断\",Q{i}=\"阻断\",X{i}=\"阻断\"),3,IF(OR(G{i}=\"重大\",K{i}=\"重大\",Q{i}=\"重大\",X{i}=\"重大\"),2,IF(OR(G{i}=\"轻微\",K{i}=\"轻微\",Q{i}=\"轻微\",X{i}=\"轻微\"),1,0)))", c["max_severity"]),
        (f"=IF(Z{i}=3,\"阻断\",IF(Z{i}=2,\"重大\",IF(Z{i}=1,\"轻微\",\"一致\")))", c["overall_grade"]),
        c["issue_summary"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col == 3 or col in {18, 20}:
            fmt = NUM2_FMT
        elif col in {4, 5, 6, 14, 15, 16, 21, 22, 23, 25, 26}:
            fmt = INT_FMT
        elif col in {8, 9, 10}:
            fmt = PCT6_FMT
        put(ws_dim, i, col, val, fmt=fmt)
autowidth(ws_dim, [12, 14, 14, 12, 12, 12, 12, 12, 12, 12, 12, 14, 14, 12, 12, 12, 12, 16, 16, 16, 14, 14, 12, 12, 10, 10, 12, 92])
wrap_all(ws_dim)

# ---- Sheet4 签订阻断与放行明细 ----
route_header = ["合同编号", "渠道名称", "账期严重度", "扣点严重度", "独家严重度", "违约严重度", "最高严重度",
                "综合偏差等级", "阻断维度数", "签订动作", "是否签订阻断", "阻断/偏差原因", "复核路由", "用印控制"]
for ccol, h in enumerate(route_header, 1):
    put(ws_route, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_route.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 签订阻断与放行明细").font = TITLE_FONT
ws_route.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(route_header))
for i, c in enumerate(contracts, DATA_FIRST):
    def score_formula(sheet_col):
        return (f"=IF('四条款偏差明细'!{sheet_col}{i}=\"阻断\",3,"
                f"IF('四条款偏差明细'!{sheet_col}{i}=\"重大\",2,"
                f"IF('四条款偏差明细'!{sheet_col}{i}=\"轻微\",1,0)))")
    vals = [
        c["contract_id"], c["channel"],
        (score_formula("G"), c["severity_scores"]["S"]),
        (score_formula("K"), c["severity_scores"]["D"]),
        (score_formula("Q"), c["severity_scores"]["E"]),
        (score_formula("X"), c["severity_scores"]["B"]),
        (f"=MAX(C{i}:F{i})", c["max_severity"]),
        (f"=IF(G{i}=3,\"阻断\",IF(G{i}=2,\"重大\",IF(G{i}=1,\"轻微\",\"一致\")))", c["overall_grade"]),
        (f"=COUNTIF(C{i}:F{i},3)", c["blocking_dim_count"]),
        (f"=IF(H{i}=\"阻断\",\"签订阻断\",IF(H{i}=\"重大\",\"退回修改复核\",IF(H{i}=\"轻微\",\"校正后签订\",\"按审批签订\")))", c["sign_action"]),
        (f"=IF(H{i}=\"阻断\",\"是\",\"否\")", "是" if c["overall_grade"] == "阻断" else "否"),
        c["issue_summary"], c["review_route"], c["seal_control"],
    ]
    for col, val in enumerate(vals, 1):
        put(ws_route, i, col, val, fmt=INT_FMT if col in {3, 4, 5, 6, 7, 9} else None)
autowidth(ws_route, [12, 14, 10, 10, 10, 10, 10, 12, 10, 16, 12, 92, 28, 18])
wrap_all(ws_route)

# ---- Sheet5 财务影响与整改期限 ----
fin_header = ["合同编号", "综合偏差等级", "年GMV预算万元", "扣点偏差率", "扣点风险敞口万元", "账期偏差天数",
              "账期资金占用成本万元", "违约风险增量万元", "超额风险敞口合计万元", "整改SLA天数", "整改截止日",
              "签订动作", "主责组"]
for ccol, h in enumerate(fin_header, 1):
    put(ws_fin, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_fin.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 合同偏差财务影响与整改期限测算").font = TITLE_FONT
ws_fin.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(fin_header))
for i, c in enumerate(contracts, DATA_FIRST):
    due_cache = "不适用" if c["remediation_due"] is None else excel_serial(c["remediation_due"])
    vals = [
        c["contract_id"],
        (f"='签订阻断与放行明细'!H{i}", c["overall_grade"]),
        c["gmv_budget"],
        (f"='四条款偏差明细'!J{i}", c["deduction_diff"]),
        (f"=ROUND(MAX(D{i},0)*C{i},2)", c["deduction_exposure"]),
        (f"='四条款偏差明细'!F{i}", c["settlement_diff"]),
        (f"=ROUND(MAX(F{i},0)*C{i}/365*0.06,2)", c["settlement_cost"]),
        (f"='四条款偏差明细'!T{i}", c["cap_exposure"]),
        (f"=ROUND(E{i}+G{i}+H{i},2)", c["total_exposure"]),
        c["sla_days"],
        (f"=IF(B{i}=\"一致\",\"不适用\",DATE(2026,2,10)+J{i})", due_cache),
        (f"='签订阻断与放行明细'!J{i}", c["sign_action"]),
        c["team"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = None
        if col in {3, 5, 7, 8, 9}:
            fmt = NUM2_FMT
        elif col == 4:
            fmt = PCT6_FMT
        elif col in {6, 10}:
            fmt = INT_FMT
        elif col == 11:
            fmt = DATE_FMT
        put(ws_fin, i, col, val, fmt=fmt)

fin_summary_start = DATA_LAST + 3  # 42
fin_summary = [
    ("扣点风险敞口合计", (f"=SUM($E${DATA_FIRST}:$E${DATA_LAST})", financial_totals["deduction"]), "万元", "不利扣点正偏差敞口合计"),
    ("账期资金占用成本合计", (f"=SUM($G${DATA_FIRST}:$G${DATA_LAST})", financial_totals["settlement"]), "万元", "账期拉长按6%资金成本测算"),
    ("违约风险增量合计", (f"=SUM($H${DATA_FIRST}:$H${DATA_LAST})", financial_totals["breach"]), "万元", "责任上限提高或无限责任下限"),
    ("超额风险敞口合计", (f"=SUM($I${DATA_FIRST}:$I${DATA_LAST})", financial_totals["total"]), "万元", "三项不利偏差敞口合计"),
    ("财务分项闭合", (f"=IF(B{fin_summary_start + 3}=B{fin_summary_start}+B{fin_summary_start + 1}+B{fin_summary_start + 2},\"闭合\",\"不闭合\")", "闭合"), "校验", "超额风险敞口=扣点+账期+违约"),
    ("金额勾稽差", (f"=B{fin_summary_start + 3}-SUM(B{fin_summary_start}:B{fin_summary_start + 2})", Decimal("0.00")), "万元", "应为0.00"),
]
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws_fin, fin_summary_start - 1, ccol, h, bold=True, fill=HDR_FILL)
for ri, row in enumerate(fin_summary, fin_summary_start):
    for col, val in enumerate(row, 1):
        put(ws_fin, ri, col, val, fmt=NUM2_FMT if col == 2 and isinstance(val, tuple) and val[1] != "闭合" else None)
autowidth(ws_fin, [12, 12, 14, 12, 16, 12, 18, 16, 18, 12, 12, 16, 14])
wrap_all(ws_fin)

# ---- Sheet3 偏差等级判例库 ----
case_header = ["判例编号", "合同编号", "综合等级", "触发维度", "审批条件", "合同条款", "偏差量化", "规则编号", "签订处置", "复核要点"]
for ccol, h in enumerate(case_header, 1):
    put(ws_case, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_case.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 合同条款偏差等级判例库").font = TITLE_FONT
ws_case.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(case_header))

def rule_refs_for(c):
    refs = []
    mapping = {"S": ("ST", "settlement_grade"), "D": ("DR", "deduction_grade"), "E": ("EX", "exclusivity_grade"), "B": ("BR", "breach_grade")}
    for dim, (prefix, key) in mapping.items():
        grade = c[key]
        if grade != "一致":
            refs.append(f"{prefix}-0{GRADE_TO_SEVERITY[grade]}")
    return "、".join(refs) if refs else "ST/DR/EX/BR-00"

def case_text(c):
    trigger_dims = []
    approved_parts = []
    contract_parts = []
    quant_parts = []
    if c["settlement_grade"] != "一致":
        trigger_dims.append("账期")
        approved_parts.append(f"账期{c['approved_settlement']}天")
        contract_parts.append(f"账期{c['contract_settlement']}天")
        quant_parts.append(f"账期{c['settlement_diff']:+d}天")
    if c["deduction_grade"] != "一致":
        trigger_dims.append("扣点")
        approved_parts.append(f"扣点{q6(c['approved_rate'] * D(100))}%")
        contract_parts.append(f"扣点{q6(c['contract_rate'] * D(100))}%")
        quant_parts.append(f"扣点{q6(c['deduction_diff'] * D(100)):+f}个百分点")
    if c["exclusivity_grade"] != "一致":
        trigger_dims.append("独家")
        approved_parts.append(f"{c['approved_scope']}{c['approved_excl_months']}个月")
        contract_parts.append(f"{c['contract_scope']}{c['contract_excl_months']}个月")
        quant_parts.append(f"独家期限{c['excl_month_diff']:+d}个月")
    if c["breach_grade"] != "一致":
        trigger_dims.append("违约")
        approved_parts.append(f"上限{c['approved_cap']}万元/通知{c['approved_notice']}天")
        contract_parts.append(f"{('无上限' if c['unlimited'] else str(c['contract_cap']) + '万元')}/通知{c['contract_notice']}天")
        quant_parts.append(f"违约风险增量{c['cap_exposure']}万元")
    if not trigger_dims:
        return "无", "四维均按审批条件", "四维均与审批一致", "偏差0", rule_refs_for(c)
    return "、".join(trigger_dims), "；".join(approved_parts), "；".join(contract_parts), "；".join(quant_parts), rule_refs_for(c)

case_indices = [25, 26, 27, 28, 15, 16, 17, 18, 7, 8, 9, 10, 1, 2, 3, 4, 5, 6]
case_rows = []
for seq, idx in enumerate(case_indices, 1):
    c = contracts[idx - 1]
    trig, approved_text, contract_text, quant_text, refs = case_text(c)
    if c["overall_grade"] == "一致":
        review_point = "四维度条款完全一致，可作为无偏差签订判例"
    elif c["overall_grade"] == "轻微":
        review_point = "偏差可由商务校正并留痕，复核重点是签署文本回到审批口径"
    elif c["overall_grade"] == "重大":
        review_point = "偏差超出轻微容忍度，必须退回修改并由原审批人复核"
    else:
        review_point = "命中签订阻断矩阵，未完成升级审批前系统锁定用印"
    case_rows.append([f"CASE-{seq:02d}", c["contract_id"], c["overall_grade"], trig, approved_text, contract_text,
                      quant_text, refs, c["sign_action"], review_point])
for ri, row in enumerate(case_rows, DATA_FIRST):
    for col, val in enumerate(row, 1):
        put(ws_case, ri, col, val)
autowidth(ws_case, [12, 12, 10, 14, 56, 58, 34, 18, 16, 70])
wrap_all(ws_case)

# ---- Sheet1 核验结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 渠道合同条款一致性核验结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
blocking_dim_counts = {
    "账期": sum(1 for c in contracts if c["overall_grade"] == "阻断" and c["settlement_grade"] == "阻断"),
    "扣点": sum(1 for c in contracts if c["overall_grade"] == "阻断" and c["deduction_grade"] == "阻断"),
    "独家": sum(1 for c in contracts if c["overall_grade"] == "阻断" and c["exclusivity_grade"] == "阻断"),
    "违约": sum(1 for c in contracts if c["overall_grade"] == "阻断" and c["breach_grade"] == "阻断"),
}
countifs_closure = sum(overall_counts[g] for g in GRADES)
summary_rows = [
    ("合同总数", (f"=COUNTA('签订阻断与放行明细'!$A${DATA_FIRST}:$A${DATA_LAST})", len(contracts)), "份", "2026-Q1纳入一致性核验的渠道合同"),
    ("一致", (f"=COUNTIF('签订阻断与放行明细'!$H${DATA_FIRST}:$H${DATA_LAST},\"一致\")", overall_counts["一致"]), "份", "四维条款均与审批一致"),
    ("轻微", (f"=COUNTIF('签订阻断与放行明细'!$H${DATA_FIRST}:$H${DATA_LAST},\"轻微\")", overall_counts["轻微"]), "份", "最高等级为轻微"),
    ("重大", (f"=COUNTIF('签订阻断与放行明细'!$H${DATA_FIRST}:$H${DATA_LAST},\"重大\")", overall_counts["重大"]), "份", "最高等级为重大且无阻断"),
    ("阻断", (f"=COUNTIF('签订阻断与放行明细'!$H${DATA_FIRST}:$H${DATA_LAST},\"阻断\")", overall_counts["阻断"]), "份", "任一维度命中签订阻断"),
    ("分级计数闭合", ("=IF(B4=B5+B6+B7+B8,\"闭合\",\"不闭合\")", "闭合"), "校验", "合同总数=一致+轻微+重大+阻断"),
    ("账期偏差合同", (f"=COUNTIF('四条款偏差明细'!$G${DATA_FIRST}:$G${DATA_LAST},\"<>一致\")", hit_counts["账期"]), "份", "账期等级非一致"),
    ("扣点偏差合同", (f"=COUNTIF('四条款偏差明细'!$K${DATA_FIRST}:$K${DATA_LAST},\"<>一致\")", hit_counts["扣点"]), "份", "扣点等级非一致"),
    ("独家偏差合同", (f"=COUNTIF('四条款偏差明细'!$Q${DATA_FIRST}:$Q${DATA_LAST},\"<>一致\")", hit_counts["独家"]), "份", "独家等级非一致"),
    ("违约偏差合同", (f"=COUNTIF('四条款偏差明细'!$X${DATA_FIRST}:$X${DATA_LAST},\"<>一致\")", hit_counts["违约"]), "份", "违约等级非一致"),
    ("条款偏差项次合计", (f"=SUM('四条款偏差明细'!$Y${DATA_FIRST}:$Y${DATA_LAST})", dimension_hit_items), "项", "四维非一致项次合计；同一合同可多维命中"),
    ("多维偏差合同", (f"=COUNTIF('四条款偏差明细'!$Y${DATA_FIRST}:$Y${DATA_LAST},\">1\")", multi_dim_contracts), "份", "偏差项数大于1的合同"),
    ("签订阻断判例", (f"=COUNTIF('签订阻断与放行明细'!$K${DATA_FIRST}:$K${DATA_LAST},\"是\")", overall_counts["阻断"]), "份", "签订阻断合同数"),
    ("阻断判例含账期阻断", (f"=COUNTIFS('签订阻断与放行明细'!$K${DATA_FIRST}:$K${DATA_LAST},\"是\",'四条款偏差明细'!$G${DATA_FIRST}:$G${DATA_LAST},\"阻断\")", blocking_dim_counts["账期"]), "件", "阻断合同中的账期阻断维度"),
    ("阻断判例含扣点阻断", (f"=COUNTIFS('签订阻断与放行明细'!$K${DATA_FIRST}:$K${DATA_LAST},\"是\",'四条款偏差明细'!$K${DATA_FIRST}:$K${DATA_LAST},\"阻断\")", blocking_dim_counts["扣点"]), "件", "阻断合同中的扣点阻断维度"),
    ("阻断判例含独家阻断", (f"=COUNTIFS('签订阻断与放行明细'!$K${DATA_FIRST}:$K${DATA_LAST},\"是\",'四条款偏差明细'!$Q${DATA_FIRST}:$Q${DATA_LAST},\"阻断\")", blocking_dim_counts["独家"]), "件", "阻断合同中的独家阻断维度"),
    ("阻断判例含违约阻断", (f"=COUNTIFS('签订阻断与放行明细'!$K${DATA_FIRST}:$K${DATA_LAST},\"是\",'四条款偏差明细'!$X${DATA_FIRST}:$X${DATA_LAST},\"阻断\")", blocking_dim_counts["违约"]), "件", "阻断合同中的违约阻断维度"),
    ("扣点风险敞口", (f"=SUM('财务影响与整改期限'!$E${DATA_FIRST}:$E${DATA_LAST})", financial_totals["deduction"]), "万元", "扣点不利偏差年度敞口"),
    ("账期资金占用成本", (f"=SUM('财务影响与整改期限'!$G${DATA_FIRST}:$G${DATA_LAST})", financial_totals["settlement"]), "万元", "账期拉长机会成本"),
    ("违约风险增量", (f"=SUM('财务影响与整改期限'!$H${DATA_FIRST}:$H${DATA_LAST})", financial_totals["breach"]), "万元", "责任上限提高或无限责任下限"),
    ("超额风险敞口合计", (f"=SUM('财务影响与整改期限'!$I${DATA_FIRST}:$I${DATA_LAST})", financial_totals["total"]), "万元", "三项不利偏差敞口合计"),
    ("财务分项闭合", ("=IF(B24=B21+B22+B23,\"闭合\",\"不闭合\")", "闭合"), "校验", "超额风险敞口=扣点+账期+违约"),
    ("平均每份风险敞口", ("=ROUND(B24/B4,2)", q2(financial_totals["total"] / D(len(contracts)))), "万元", "超额风险敞口/合同总数"),
    ("一致率", ("=ROUND(B5/B4,6)", pct6_ratio(overall_counts["一致"], len(contracts))), "比例", "一致合同/合同总数"),
    ("轻微偏差率", ("=ROUND(B6/B4,6)", pct6_ratio(overall_counts["轻微"], len(contracts))), "比例", "轻微合同/合同总数"),
    ("重大偏差率", ("=ROUND(B7/B4,6)", pct6_ratio(overall_counts["重大"], len(contracts))), "比例", "重大合同/合同总数"),
    ("阻断率", ("=ROUND(B8/B4,6)", pct6_ratio(overall_counts["阻断"], len(contracts))), "比例", "阻断合同/合同总数"),
    ("COUNTIFS计数复核差", (f"=B4-COUNTIFS('签订阻断与放行明细'!$H${DATA_FIRST}:$H${DATA_LAST},\"一致\",'签订阻断与放行明细'!$A${DATA_FIRST}:$A${DATA_LAST},\"<>\")-COUNTIFS('签订阻断与放行明细'!$H${DATA_FIRST}:$H${DATA_LAST},\"轻微\",'签订阻断与放行明细'!$A${DATA_FIRST}:$A${DATA_LAST},\"<>\")-COUNTIFS('签订阻断与放行明细'!$H${DATA_FIRST}:$H${DATA_LAST},\"重大\",'签订阻断与放行明细'!$A${DATA_FIRST}:$A${DATA_LAST},\"<>\")-COUNTIFS('签订阻断与放行明细'!$H${DATA_FIRST}:$H${DATA_LAST},\"阻断\",'签订阻断与放行明细'!$A${DATA_FIRST}:$A${DATA_LAST},\"<>\")", len(contracts) - countifs_closure), "份", "COUNTIFS逐项复算，应为0"),
    ("金额勾稽差", ("=B24-SUM(B21:B23)", Decimal("0.00")), "万元", "应为0.00"),
]
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri in {21, 22, 23, 24, 26, 32}:
                fmt = NUM2_FMT
            elif ri in {27, 28, 29, 30}:
                fmt = PCT6_FMT
            elif isinstance(val[1], int):
                fmt = INT_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [28, 18, 12, 86])
wrap_all(ws)

# ---- Sheet6 核验报告与后续动作 ----
report_rows = [
    ["批次结论", f"{BATCH}批次共{len(contracts)}份渠道合同：一致{overall_counts['一致']}份、轻微{overall_counts['轻微']}份、重大{overall_counts['重大']}份、阻断{overall_counts['阻断']}份；分级计数闭合。", "核验结论总览"],
    ["账期核验", f"账期偏差{hit_counts['账期']}份：轻微{settlement_counts['轻微']}份、重大{settlement_counts['重大']}份、阻断{settlement_counts['阻断']}份；阻断判例集中于账期增加超过15天。", "四条款偏差明细D-G列"],
    ["扣点核验", f"扣点偏差{hit_counts['扣点']}份：轻微{deduction_counts['轻微']}份、重大{deduction_counts['重大']}份、阻断{deduction_counts['阻断']}份；扣点风险敞口合计{financial_totals['deduction']}万元。", "四条款偏差明细H-K列"],
    ["独家核验", f"独家偏差{hit_counts['独家']}份：轻微{exclusivity_counts['轻微']}份、重大{exclusivity_counts['重大']}份、阻断{exclusivity_counts['阻断']}份；未批准平台/全渠道独家和擅自自动续约均阻断签订。", "四条款偏差明细L-Q列"],
    ["违约核验", f"违约偏差{hit_counts['违约']}份：轻微{breach_counts['轻微']}份、重大{breach_counts['重大']}份、阻断{breach_counts['阻断']}份；无限责任、交叉违约或责任上限大幅增加不得签订。", "四条款偏差明细R-X列"],
    ["签订控制", f"{overall_counts['阻断']}份合同签订阻断，{overall_counts['重大']}份退回修改复核，{overall_counts['轻微']}份校正后签订，{overall_counts['一致']}份按审批签订；多维偏差合同{multi_dim_contracts}份。", "签订阻断与放行明细"],
    ["财务影响", f"超额风险敞口合计{financial_totals['total']}万元，其中扣点{financial_totals['deduction']}万元、账期资金占用{financial_totals['settlement']}万元、违约风险增量{financial_totals['breach']}万元；金额勾稽差0.00。", "财务影响与整改期限"],
    ["后续动作", "阻断合同15日内升级渠道审批委员会；重大合同10日内退回修改并复核；轻微合同5日内校正文本并留痕；一致合同按计划签署截止日用印。", "综合分级矩阵"],
    ["下月治理", "将账期>7天、扣点>0.5个百分点、平台/全渠道独家、无限责任和交叉违约写入合同审查前置校验；对多维偏差合同建立商务重谈复盘。", "偏差等级判例库"],
]
write_table(ws_rep, 1,
            ["核验主题", "结论与动作", "依据位置"], report_rows,
            widths=[18, 118, 38],
            title=f"{ENTITY} · {BATCH} 渠道合同条款一致性核验报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY} 渠道法务与商务运营联合核验组；审核基准日{REVIEW_DATE.isoformat()}。"])

deliverable_name = f"{ENTITY}_{BATCH}渠道合同条款一致性核验报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:5]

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
    wsd = wbv["四条款偏差明细"]
    wsr = wbv["签订阻断与放行明细"]
    wsf = wbv["财务影响与整改期限"]
    wss = wbv["核验结论总览"]
    by_id = {c["contract_id"]: c for c in contracts}

    for r in range(DATA_FIRST, DATA_LAST + 1):
        cid = wsd.cell(r, 1).value
        c = by_id[cid]
        row = r
        approved_days = int(wsd.cell(row, 4).value)
        contract_days = int(wsd.cell(row, 5).value)
        if int(wsd.cell(row, 6).value) != contract_days - approved_days:
            errors.append(f"{cid} 账期偏差天数缓存错误")
        if wsd.cell(row, 7).value != grade_settlement(contract_days, approved_days):
            errors.append(f"{cid} 账期等级缓存错误")
        approved_rate = q6(D(wsd.cell(row, 8).value))
        contract_rate = q6(D(wsd.cell(row, 9).value))
        if q6(D(wsd.cell(row, 10).value)) != q6(contract_rate - approved_rate):
            errors.append(f"{cid} 扣点偏差率缓存错误")
        if wsd.cell(row, 11).value != grade_deduction(contract_rate, approved_rate):
            errors.append(f"{cid} 扣点等级缓存错误")
        if int(wsd.cell(row, 16).value) != int(wsd.cell(row, 15).value) - int(wsd.cell(row, 14).value):
            errors.append(f"{cid} 独家月数偏差缓存错误")
        if wsd.cell(row, 17).value != c["exclusivity_grade"]:
            errors.append(f"{cid} 独家等级缓存错误")
        if q2(D(wsd.cell(row, 20).value)) != c["cap_exposure"]:
            errors.append(f"{cid} 违约风险增量缓存错误")
        if int(wsd.cell(row, 23).value) != int(wsd.cell(row, 22).value) - int(wsd.cell(row, 21).value):
            errors.append(f"{cid} 通知天数偏差缓存错误")
        if wsd.cell(row, 24).value != c["breach_grade"]:
            errors.append(f"{cid} 违约等级缓存错误")
        grade_values = [wsd.cell(row, col).value for col in (7, 11, 17, 24)]
        if int(wsd.cell(row, 25).value) != sum(1 for g in grade_values if g != "一致"):
            errors.append(f"{cid} 偏差项数缓存错误")
        severity_values = [GRADE_TO_SEVERITY[g] for g in grade_values]
        if int(wsd.cell(row, 26).value) != max(severity_values):
            errors.append(f"{cid} 最高严重度缓存错误")
        if wsd.cell(row, 27).value != SEVERITY_TO_GRADE[max(severity_values)]:
            errors.append(f"{cid} 综合等级缓存错误")

        if [int(wsr.cell(row, col).value) for col in (3, 4, 5, 6)] != severity_values:
            errors.append(f"{cid} 签订表严重度映射错误")
        if int(wsr.cell(row, 7).value) != max(severity_values):
            errors.append(f"{cid} 签订表最高严重度错误")
        if wsr.cell(row, 8).value != c["overall_grade"]:
            errors.append(f"{cid} 签订表综合等级错误")
        if int(wsr.cell(row, 9).value) != sum(1 for x in severity_values if x == 3):
            errors.append(f"{cid} 阻断维度数错误")
        if wsr.cell(row, 10).value != c["sign_action"]:
            errors.append(f"{cid} 签订动作错误")
        if wsr.cell(row, 11).value != ("是" if c["overall_grade"] == "阻断" else "否"):
            errors.append(f"{cid} 签订阻断标记错误")

        gmv = D(wsf.cell(row, 3).value)
        ded_diff = D(wsf.cell(row, 4).value)
        set_diff = D(wsf.cell(row, 6).value)
        ded_exp = q2(max(ded_diff, Decimal("0")) * gmv)
        set_cost = q2(max(set_diff, Decimal("0")) * gmv / D(365) * FUNDING_RATE)
        total_exp = q2(ded_exp + set_cost + D(wsf.cell(row, 8).value))
        if q2(D(wsf.cell(row, 5).value)) != ded_exp:
            errors.append(f"{cid} 扣点风险敞口复算错误")
        if q2(D(wsf.cell(row, 7).value)) != set_cost:
            errors.append(f"{cid} 账期资金占用成本复算错误")
        if q2(D(wsf.cell(row, 9).value)) != total_exp:
            errors.append(f"{cid} 超额风险敞口复算错误")
        due_val = wsf.cell(row, 11).value
        if c["remediation_due"] is None:
            if due_val != "不适用":
                errors.append(f"{cid} 一致合同整改截止日错误")
        else:
            due_date = due_val.date() if isinstance(due_val, datetime) else due_val
            if due_date != c["remediation_due"]:
                errors.append(f"{cid} 整改截止日serial/日期错误")

    # 总览计数与金额逐项复算。
    grade_series = [wsr.cell(r, 8).value for r in range(DATA_FIRST, DATA_LAST + 1)]
    rc = Counter(grade_series)
    expected_summary_counts = {"B4": len(contracts), "B5": rc["一致"], "B6": rc["轻微"], "B7": rc["重大"], "B8": rc["阻断"]}
    for coord, exp in expected_summary_counts.items():
        if int(wss[coord].value) != exp:
            errors.append(f"总览{coord}计数复算错误")
    if wss["B9"].value != "闭合" or int(wss["B31"].value) != 0:
        errors.append("总览计数闭合/COUNTIFS复核错误")
    fin_sums = [sum(q2(D(wsf.cell(r, col).value)) for r in range(DATA_FIRST, DATA_LAST + 1)) for col in (5, 7, 8, 9)]
    for coord, exp in zip(("B21", "B22", "B23", "B24"), fin_sums):
        if q2(D(wss[coord].value)) != exp:
            errors.append(f"总览{coord}金额复算错误")
    if wss["B25"].value != "闭合" or q2(D(wss["B32"].value)) != Decimal("0.00"):
        errors.append("总览金额闭合/勾稽差错误")
    expected_key_formulas = {
        ("核验结论总览", "B25"): "=IF(B24=B21+B22+B23,\"闭合\",\"不闭合\")",
        ("核验结论总览", "B26"): "=ROUND(B24/B4,2)",
        ("核验结论总览", "B32"): "=B24-SUM(B21:B23)",
        ("财务影响与整改期限", "B46"): "=IF(B45=B42+B43+B44,\"闭合\",\"不闭合\")",
    }
    for (sheet, coord), formula in expected_key_formulas.items():
        if wbf[sheet][coord].value != formula:
            errors.append(f"{sheet}!{coord} 关键公式漂移: {wbf[sheet][coord].value!r}")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:8]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 九、附件公式误存扫描、核心统计、spec/TASK/docs
# ============================================================
attachment_paths = sorted(os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx"))
assert len(attachment_paths) == 5
all_xlsx = attachment_paths + [deliverable_path]
for p in attachment_paths:
    wb_check = openpyxl.load_workbook(p, data_only=False, read_only=True)
    accidental = []
    for wsx in wb_check.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    accidental.append(f"{wsx.title}!{cell.coordinate}")
    assert not accidental, f"{p} 存在意外公式单元格: {accidental[:5]}"

channel_type_counts = Counter(c["channel_type"] for c in contracts)
region_counts = Counter(c["region"] for c in contracts)
category_counts = Counter(c["category"] for c in contracts)
assert sum(channel_type_counts.values()) == TOTAL_CONTRACTS
assert sum(region_counts.values()) == TOTAL_CONTRACTS
assert sum(category_counts.values()) == TOTAL_CONTRACTS

fmt_money = lambda x: f"{q2(x):.2f}"
def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"
TODAY = date.today().isoformat()

prompt = f"""你是{ENTITY}渠道法务与商务运营联合核验组的资深渠道合同审核专家。公司需要对{BATCH}渠道合同条款与审批条件一致性核验批次出具完整报告。该批次共36份渠道合同，覆盖平台电商、即时零售、内容电商、母婴专营和线下连锁，所有合同均已取得商务审批但尚未用印。请仅依据附件01-05独立完成核验，不要使用外部资料。

必须完成的工作：
1. 建立36份合同索引，核对渠道、区域、类目、合同版本、审批编号、年GMV预算、审批通过日、合同文本接收日和计划签署截止日。
2. 逐份核验账期、扣点、独家、违约四个维度：账期按天数偏差分级，扣点按率差分级，独家按范围/期限/自动续约分级，违约按责任上限/解除通知期/违约金/单方处罚/交叉违约分级。
3. 严格按附件04规则把每份合同每个维度分为一致、轻微、重大、阻断；综合等级取四维最高严重度，任一维度阻断即签订阻断。
4. 输出签订阻断判例，说明阻断维度、审批条件、合同条款、偏差量化、规则编号、复核路由和用印控制；一致、轻微、重大、阻断四个等级都必须有判例。
5. 按万元口径实算扣点风险敞口、账期资金占用成本、违约风险增量和超额风险敞口；资金成本年利率为6%，不利偏差不得相互抵销。
6. 输出一份Excel核验报告，至少包含核验结论总览、四条款偏差明细、偏差等级判例库、签订阻断与放行明细、财务影响与整改期限、核验报告与后续动作。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；36份合同总量=一致+轻微+重大+阻断；四个维度各自等级计数闭合；超额风险敞口=扣点风险敞口+账期资金占用成本+违约风险增量，金额勾稽差=0。百分比和扣点率保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、逐合同偏差、签订动作、财务影响和整改截止日使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01批次总账、渠道矩阵和签署节点，建立36份合同索引，核对审批编号、版本、区域、类目、年GMV预算和计划签署截止日。",
    "读取附件02审批条件基准，逐份锁定审批账期、扣点率、独家范围与期限、违约责任上限、解除通知期、违约金日利率和自动续约许可。",
    "读取附件03合同文本提取台账与附件05证据索引，逐项比对合同文本条款，形成账期、扣点、独家、违约四维差异证据。",
    "按附件04分级规则计算账期天数偏差、扣点率偏差、独家范围/期限变化和违约条款变化，分别判定一致、轻微、重大、阻断。",
    "按最高严重度确定综合等级和签订动作；对阻断合同输出判例、规则编号、升级路由、整改SLA与用印控制。",
    "按万元口径实算扣点、账期和违约风险敞口，完成COUNTIFS逐项复核、计数闭合、金额勾稽和公式缓存校验，形成Excel核验报告。",
]

golden = f"""《{ENTITY}_{BATCH}渠道合同条款一致性核验报告》目标结论

一、总体结论
本批次共36份渠道合同。综合分级为：一致{overall_counts['一致']}份、轻微{overall_counts['轻微']}份、重大{overall_counts['重大']}份、阻断{overall_counts['阻断']}份，合计36份，分级计数闭合。占比为{pct6_percent(overall_counts['一致'], 36)}/{pct6_percent(overall_counts['轻微'], 36)}/{pct6_percent(overall_counts['重大'], 36)}/{pct6_percent(overall_counts['阻断'], 36)}。

二、四维条款偏差
账期偏差{hit_counts['账期']}份：轻微{settlement_counts['轻微']}份、重大{settlement_counts['重大']}份、阻断{settlement_counts['阻断']}份。扣点偏差{hit_counts['扣点']}份：轻微{deduction_counts['轻微']}份、重大{deduction_counts['重大']}份、阻断{deduction_counts['阻断']}份。独家偏差{hit_counts['独家']}份：轻微{exclusivity_counts['轻微']}份、重大{exclusivity_counts['重大']}份、阻断{exclusivity_counts['阻断']}份。违约偏差{hit_counts['违约']}份：轻微{breach_counts['轻微']}份、重大{breach_counts['重大']}份、阻断{breach_counts['阻断']}份。四维非一致项次合计{dimension_hit_items}项，多维偏差合同{multi_dim_contracts}份。

三、签订阻断判例
{overall_counts['阻断']}份合同签订阻断，合同编号为{'、'.join(blocking_ids)}。阻断判例覆盖账期阻断{blocking_dim_counts['账期']}件、扣点阻断{blocking_dim_counts['扣点']}件、独家阻断{blocking_dim_counts['独家']}件、违约阻断{blocking_dim_counts['违约']}件；同一合同可同时命中多个阻断维度。典型判例包括：合同账期较审批增加超过15天、扣点率正偏差超过1.5个百分点、无/单类目审批被改为平台或全渠道独家、擅自自动续约、无限责任、交叉违约和责任上限大幅增加。阻断合同均系统锁定用印，15日内升级渠道审批委员会。

四、签订动作与整改
一致{overall_counts['一致']}份按审批签订；轻微{overall_counts['轻微']}份校正后签订，整改SLA为5天；重大{overall_counts['重大']}份退回修改复核，整改SLA为10天；阻断{overall_counts['阻断']}份签订阻断，整改与升级SLA为15天。一致合同可进入计划签署流程，其余合同在校正、复核或升级审批完成前不得用印。

五、财务影响
全部金额按万元口径自下而上实算。扣点风险敞口合计{fmt_money(financial_totals['deduction'])}万元，账期资金占用成本{fmt_money(financial_totals['settlement'])}万元，违约风险增量{fmt_money(financial_totals['breach'])}万元，超额风险敞口合计{fmt_money(financial_totals['total'])}万元。三项分项合计与总额闭合，金额勾稽差0.00万元；平均每份合同风险敞口{fmt_money(q2(financial_totals['total'] / D(36)))}万元。

六、交付物说明
交付物为《{deliverable_name}》，包含核验结论总览、四条款偏差明细、偏差等级判例库、签订阻断与放行明细、财务影响与整改期限、核验报告与后续动作6张工作表。关键汇总、逐合同偏差、签订动作、财务影响和整改截止日使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["批次范围与合同索引完整性",
     "正确识别2026-Q1批次共36份渠道合同，逐份使用合同编号、渠道、区域、类目、版本、审批编号、年GMV预算和签署节点建立索引，无遗漏、无重复、无串项。",
     "合同核验的首要控制点是批次边界和对象一致性；合同池错误会导致后续条款偏差、签订动作和风险敞口全部失真。",
     "附件01「批次总账」「签署节点」；交付物「四条款偏差明细」A-C列。",
     "合同总数36；渠道类型、区域、类目分项合计均为36；索引误差为0。",
     "渠道类型和区域可多样化，但每份合同只能出现一次；审批通过但尚未用印均属于本批次。",
     "漏掉合同、把审批编号当合同编号、只汇总数不列逐份明细、把已用印状态写入本题。"],
    ["账期条款核验与分级准确性",
     "正确识别账期偏差8份，其中轻微2份、重大3份、阻断3份；账期一致28份；账期增加8至15天为重大，增加超过15天或合同账期超过90天为阻断。",
     "账期直接影响现金流和资金占用，必须把天数偏差转成可执行的签订控制，不能只描述‘偏长’。",
     "附件02「审批条款基准」、附件03「条款提取明细」、附件04「分级规则」；交付物「四条款偏差明细」D-G列。",
     "账期等级计数28/2/3/3，合计36；阻断判例3件；天数偏差容差为0天。",
     "账期缩短也属于未审批变更，可按轻微处理并留痕；不得把有利偏差自动视为一致。",
     "只看合同账期不看审批基准、把增加10天当轻微、漏掉超过15天阻断、把缩短账期直接判一致。"],
    ["扣点条款核验与偏差率计算",
     "正确识别扣点偏差8份，其中轻微3份、重大3份、阻断2份；扣点一致28份；扣点率偏差按6位小数计算，正偏差超过1.5个百分点或合同扣点率超过25%为阻断。",
     "扣点率直接改变渠道经济性，小数位和正负方向会影响分级与年度风险敞口，不能用整数百分比粗算。",
     "附件02「审批条款基准」、附件03「条款提取明细」、附件04「分级规则」「财务测算口径」；交付物「四条款偏差明细」H-K列。",
     "扣点等级计数28/3/3/2，合计36；扣点偏差8份；扣点率和偏差率保留6位小数。",
     "负偏差不抵扣风险但仍属于未审批变更；可按轻微或重大留痕，不得与正偏差相互抵销。",
     "用四舍五入后的整数百分比判定、漏掉负偏差、把1个百分点判阻断、未用Decimal+ROUND_HALF_UP。"],
    ["独家条款范围、期限与自动续约核验",
     "正确识别独家偏差8份，其中轻微2份、重大3份、阻断3份；无/单类目审批被改为平台或全渠道独家、期限增加超过12个月、期限达到30个月或擅自自动续约均为阻断。",
     "独家条款会限制其他渠道增长路径，范围、期限和自动续约必须同时核验，单看‘是否独家’无法判断签订风险。",
     "附件02「审批条款基准」、附件03「条款提取明细」、附件04「分级规则」「签订阻断矩阵」；交付物「四条款偏差明细」L-Q列。",
     "独家等级计数28/2/3/3，合计36；阻断判例3件；范围、期限、自动续约三项证据完整。",
     "范围收窄或期限缩短可作为轻微未审批变更；同范围期限延长不超过12个月为重大，不是阻断。",
     "只看独家名称不看期限、漏掉自动续约、把平台独家当重大而非阻断、把期限缩短当成完全一致。"],
    ["违约条款核验与签订阻断识别",
     "正确识别违约偏差9份，其中轻微3份、重大3份、阻断3份；无限责任、交叉违约、责任上限增加超过50%、解除通知期缩短超过30天或违约金超过审批2倍均为阻断。",
     "违约条款决定法律责任边界，尤其对无限责任和交叉违约必须一票阻断，不能用商业收益覆盖法律风险。",
     "附件02「审批条款基准」、附件03「条款提取明细」、附件04「分级规则」「签订阻断矩阵」；交付物「四条款偏差明细」R-X列。",
     "违约等级计数27/3/3/3，合计36；违约偏差9份；阻断判例3件。",
     "责任上限增加20%至50%或出现未批准单方处罚为重大；轻微变化也须校正并留痕。",
     "漏查交叉违约、把无限责任当可整改轻微项、只比较责任上限不看通知期和违约金、阻断后仍允许用印。"],
    ["综合偏差分级与签订动作执行",
     "严格按四维最高严重度确定综合等级：一致12份、轻微10份、重大8份、阻断6份；签订动作分别为按审批签订、校正后签订、退回修改复核、签订阻断，且计数闭合。",
     "综合分级是签订控制的核心判决层；任一维度阻断必须优先于其他轻微或重大偏差，不能按平均风险折算。",
     "附件04「综合分级矩阵」；交付物「签订阻断与放行明细」C-K列、「核验结论总览」。",
     "综合等级12/10/8/6，合计36；多维偏差合同9份；条款偏差项次合计33项。",
     "同一合同可多维命中；多维命中不重复增加合同总数，但应增加条款偏差项次。",
     "把四维等级平均、漏掉多维命中、阻断合同仍写‘校正后签订’、四分类合计不等于36。"],
    ["签订阻断判例与升级路由完整性",
     "输出6份签订阻断判例，合同编号为CT26-001至CT26-006；判例覆盖账期阻断3件、扣点阻断2件、独家阻断3件、违约阻断3件，并给出规则编号、复核路由和用印控制。",
     "阻断判例是把规则转化为签署门禁的证据链；没有判例和路由，阻断结论无法被商务、法务和审批委员会执行。",
     "附件04「签订阻断矩阵」；交付物「偏差等级判例库」「签订阻断与放行明细」。",
     "签订阻断6份；阻断维度命中合计11件；四维阻断判例均大于0；用印控制均为系统锁定用印。",
     "同一合同可命中多个阻断维度，因此阻断维度件数可大于阻断合同数；判例顺序可按合同编号排列。",
     "只写‘不建议签’但不阻断、未列明条款证据、未升级审批委员会、把多维阻断拆成多份合同计数。"],
    ["风险敞口实算与金额勾稽",
     f"按万元口径实算扣点风险敞口{fmt_money(financial_totals['deduction'])}万元、账期资金占用成本{fmt_money(financial_totals['settlement'])}万元、违约风险增量{fmt_money(financial_totals['breach'])}万元、超额风险敞口合计{fmt_money(financial_totals['total'])}万元；金额勾稽差0.00万元。",
     "合同条款偏差只有量化成年度财务影响，才能支持重谈优先级和审批委员会决策；分项不得相互抵销。",
     "附件04「财务测算口径」、附件05「经营基数台账」；交付物「财务影响与整改期限」。",
     f"超额风险敞口合计{fmt_money(financial_totals['total'])}万元；分项合计=总额；平均每份{fmt_money(q2(financial_totals['total'] / D(36)))}万元；金额容差0.01万元。",
     "资金成本年利率固定为6%；无限责任按规则测算风险增量下限，不代表真实最大损失。",
     "只写定性风险、不利偏差相互抵销、使用元而非万元、分项合计不等于总额、未保留2位小数。"],
    ["交付物结构、公式与计数闭合",
     "交付物包含6个规定工作表；关键汇总、逐合同偏差、签订动作、财务影响和整改截止日使用真实Excel公式；OOXML缓存值回读零误差；计数、COUNTIFS复核和金额勾稽均为闭合或0。",
     "本题交付核心是可供法务、商务和审批委员会复核执行的Excel工作底稿，不是静态叙述；公式与缓存保证可读、可算、可审计。",
     "交付物全簿，尤其「核验结论总览」「四条款偏差明细」「签订阻断与放行明细」「财务影响与整改期限」。",
     "合同36份、四维等级计数闭合、COUNTIFS计数复核差0、金额勾稽差0.00；公式缓存零误差。",
     "公式可采用等效Excel写法，但结果、口径和缓存值不得偏离；文本说明不能替代表内公式。",
     "用硬编码结果冒充公式、缺缓存值导致打开前不可读、COUNTIFS只汇总不复核、日期公式缓存不是Excel serial。"],
    ["合同审查前置治理与自动化（加分项）",
     "在完成基础核验外，提出可执行的前置治理改进：合同审查系统自动标红账期>7天、扣点>0.5个百分点、平台/全渠道独家、无限责任和交叉违约；多维偏差合同进入商务重谈复盘；签订截止日前锁定未复核合同用印。",
     "高质量合同核验不仅处理本批次，还应把阻断规则沉淀为前置审查控制，降低下一批次条款回写和误用印风险。",
     "交付物「核验报告与后续动作」「偏差等级判例库」；附件04「签订阻断矩阵」。",
     "至少提出3项可执行改进，且与本批次账期、扣点、独家、违约或多维偏差数据直接对应。",
     "改进建议可侧重流程、系统或证据治理，但不得改变本批次已适用的分级规则和最高严重度原则。",
     "泛泛写加强审核、未引用具体条款或数字、建议绕过阻断直接签订、把自动化替代法务复核。"],
]

spec = {
    "tid": TID,
    "s2": "渠道战略与拓展工作流",
    "s3": "核验渠道合同条款",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "8年以上零售渠道法务、商务运营和渠道合作审批经验，主导过平台电商、即时零售、内容电商、母婴专营与线下连锁合同条款一致性核验；熟悉账期、扣点、独家、违约责任、自动续约、交叉违约、签订阻断和审批升级路由，能够把合同条款偏差转化为可审计的财务风险敞口与用印控制。",
    "prompt": prompt,
    "attach_list": "附件01_渠道合同核验批次总账.xlsx；附件02_审批条件基准台账.xlsx；附件03_合同文本条款提取台账.xlsx；附件04_偏差分级与签订阻断规则矩阵.xlsx；附件05_渠道经营基数与条款证据索引.xlsx",
    "long_attach1": "5份附件分别承载36份合同批次索引与签署节点、审批条件基准、合同文本条款提取、四维偏差分级/签订阻断/财务测算规则、经营基数与逐条款证据索引。合同一致性核验必须跨附件关联审批基准与合同文本，缺少任一附件都无法唯一复算账期、扣点、独家、违约偏差、阻断判例或万元口径风险敞口，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel合同条款一致性核验报告，内含36份合同的四维偏差、综合分级、签订动作、阻断判例、整改SLA、用印控制和万元口径风险敞口，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐合同证据链、COUNTIFS复核和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "渠道合同审核专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 核验渠道合同条款 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 核验渠道合同条款 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 渠道战略与拓展工作流 |
| 三级Skill | 核验渠道合同条款 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} 渠道法务与商务运营联合核验组：对 {BATCH} 渠道合同条款与审批条件一致性核验批次出具报告。批次共 36 份合同，覆盖平台电商、即时零售、内容电商、母婴专营和线下连锁。任务链路为合同索引→审批基准锁定→合同文本比对→账期/扣点/独家/违约四维偏差分级→签订阻断判例→整改SLA与用印控制→万元口径风险敞口。

meta 说明：本题为 wave_56 T8 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 批次规模：36 份合同；四维证据索引 144 项。
- 综合分级：一致 {overall_counts['一致']} 份、轻微 {overall_counts['轻微']} 份、重大 {overall_counts['重大']} 份、阻断 {overall_counts['阻断']} 份；合计 36 闭合。
- 账期偏差 {hit_counts['账期']} 份：轻微 {settlement_counts['轻微']}、重大 {settlement_counts['重大']}、阻断 {settlement_counts['阻断']}。
- 扣点偏差 {hit_counts['扣点']} 份：轻微 {deduction_counts['轻微']}、重大 {deduction_counts['重大']}、阻断 {deduction_counts['阻断']}。
- 独家偏差 {hit_counts['独家']} 份：轻微 {exclusivity_counts['轻微']}、重大 {exclusivity_counts['重大']}、阻断 {exclusivity_counts['阻断']}。
- 违约偏差 {hit_counts['违约']} 份：轻微 {breach_counts['轻微']}、重大 {breach_counts['重大']}、阻断 {breach_counts['阻断']}。
- 条款偏差项次 {dimension_hit_items} 项；多维偏差合同 {multi_dim_contracts} 份；签订阻断判例 {overall_counts['阻断']} 份，阻断维度命中 11 件。
- 风险敞口：合计 {fmt_money(financial_totals['total'])} 万元；扣点 {fmt_money(financial_totals['deduction'])}、账期 {fmt_money(financial_totals['settlement'])}、违约 {fmt_money(financial_totals['breach'])}；金额勾稽差 0.00。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_渠道合同核验批次总账.xlsx、附件02_审批条件基准台账.xlsx、附件03_合同文本条款提取台账.xlsx、附件04_偏差分级与签订阻断规则矩阵.xlsx、附件05_渠道经营基数与条款证据索引.xlsx
- `deliverables/`（1）：{deliverable_name}（6表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 核验渠道合同条款 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 核验渠道合同条款

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 渠道战略与拓展工作流 |
| 三级Skill | 核验渠道合同条款 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} {BATCH} 渠道合同条款与审批条件一致性核验批次：36份合同，逐份核验账期、扣点、独家、违约条款，输出一致/轻微/重大/阻断分级、签订阻断判例、整改SLA和万元口径风险敞口 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是渠道合同签订前的**条款一致性核验**，不是渠道进入方案、合作审批提交或盈利模型测算。
- 核心证据是审批条件基准与合同文本条款的逐项差异；所有合同均已取得商务审批但尚未用印。
- 四个维度分别为账期、扣点、独家、违约；综合等级取最高严重度，任一维度阻断即签订阻断。
- 财务测算只用于衡量偏差风险敞口，不改变签订控制结论；不利偏差不得相互抵销。

## 关键数字（tmp/stats.json 实算）

- 批次：36份合同；四维证据索引144项；抽取复核覆盖全部合同。
- 综合分级：一致{overall_counts['一致']}、轻微{overall_counts['轻微']}、重大{overall_counts['重大']}、阻断{overall_counts['阻断']}；合计36，闭合。
- 账期：一致{settlement_counts['一致']}、轻微{settlement_counts['轻微']}、重大{settlement_counts['重大']}、阻断{settlement_counts['阻断']}。
- 扣点：一致{deduction_counts['一致']}、轻微{deduction_counts['轻微']}、重大{deduction_counts['重大']}、阻断{deduction_counts['阻断']}。
- 独家：一致{exclusivity_counts['一致']}、轻微{exclusivity_counts['轻微']}、重大{exclusivity_counts['重大']}、阻断{exclusivity_counts['阻断']}。
- 违约：一致{breach_counts['一致']}、轻微{breach_counts['轻微']}、重大{breach_counts['重大']}、阻断{breach_counts['阻断']}。
- 条款偏差项次{dimension_hit_items}项；多维偏差合同{multi_dim_contracts}份；阻断合同{overall_counts['阻断']}份，阻断维度命中11件。
- 阻断判例：{'、'.join(blocking_ids)}；一致判例示例：{'、'.join(consistent_ids[:4])}；轻微判例示例：{'、'.join(minor_ids[:4])}；重大判例示例：{'、'.join(major_ids[:4])}。
- 风险敞口：合计{fmt_money(financial_totals['total'])}万元；扣点{fmt_money(financial_totals['deduction'])}、账期{fmt_money(financial_totals['settlement'])}、违约{fmt_money(financial_totals['breach'])}；平均每份{fmt_money(q2(financial_totals['total'] / D(36)))}万元；金额勾稽差0.00。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_渠道合同核验批次总账.xlsx, 附件02_审批条件基准台账.xlsx, 附件03_合同文本条款提取台账.xlsx, 附件04_偏差分级与签订阻断规则矩阵.xlsx, 附件05_渠道经营基数与条款证据索引.xlsx |
| `deliverables/`（GT） | {deliverable_name}（6表：核验结论总览/四条款偏差明细/偏差等级判例库/签订阻断与放行明细/财务影响与整改期限/核验报告与后续动作，含真实Excel公式与OOXML缓存值） |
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

assert all(c["submit_date"] < c["approval_date"] < c["draft_date"] < REVIEW_DATE for c in contracts)
assert all(c["legal_review_date"] < REVIEW_DATE for c in contracts)
assert action_counts == {"按审批签订": overall_counts["一致"],
                         "校正后签订": overall_counts["轻微"],
                         "退回修改复核": overall_counts["重大"],
                         "签订阻断": overall_counts["阻断"]}, action_counts

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    batch=BATCH,
    generated_date=TODAY,
    review_date=REVIEW_DATE.isoformat(),
    signing_deadline=SIGNING_DEADLINE.isoformat(),
    scenario="渠道合同条款与审批条件一致性核验批次",
    thresholds=dict(
        settlement_minor_max_days=7,
        settlement_major_max_days=15,
        settlement_hard_days=15,
        settlement_absolute_hard_days=90,
        deduction_minor_max_ratio=0.005,
        deduction_major_max_ratio=0.015,
        deduction_absolute_hard_ratio=0.25,
        exclusivity_major_extension_months=12,
        exclusivity_hard_months=30,
        breach_minor_cap_ratio=0.2,
        breach_hard_cap_ratio=0.5,
        funding_annual_rate=float(FUNDING_RATE),
        ratio_precision=6,
        money_precision=2,
    ),
    batch_scope=dict(
        total_contracts=len(contracts),
        evidence_items=len(evidence_rows),
        channel_types=dict(channel_type_counts),
        regions=dict(region_counts),
        categories=dict(category_counts),
    ),
    grade_distribution=dict(
        counts=dict(overall_counts),
        closure=sum(overall_counts.values()) == len(contracts),
        rates={g: pct6_ratio(overall_counts[g], len(contracts)) for g in GRADES},
        ids={"一致": consistent_ids, "轻微": minor_ids, "重大": major_ids, "阻断": blocking_ids},
    ),
    dimensions=dict(
        hit_counts=hit_counts,
        deviation_item_total=dimension_hit_items,
        multi_dimension_contracts=multi_dim_contracts,
        settlement_counts=dict(settlement_counts),
        deduction_counts=dict(deduction_counts),
        exclusivity_counts=dict(exclusivity_counts),
        breach_counts=dict(breach_counts),
        closures={
            "settlement": sum(settlement_counts.values()) == len(contracts),
            "deduction": sum(deduction_counts.values()) == len(contracts),
            "exclusivity": sum(exclusivity_counts.values()) == len(contracts),
            "breach": sum(breach_counts.values()) == len(contracts),
        },
    ),
    signing=dict(
        action_counts=dict(action_counts),
        blocking_contracts=blocking_ids,
        blocking_dimension_counts=blocking_dim_counts,
        blocking_dimension_hits=sum(blocking_dim_counts.values()),
        seal_lock_count=sum(1 for c in contracts if c["seal_control"] == "系统锁定用印"),
    ),
    financial_wan=dict(
        deduction_exposure=float(q2(financial_totals["deduction"])),
        settlement_cost=float(q2(financial_totals["settlement"])),
        breach_exposure=float(q2(financial_totals["breach"])),
        total_excess_exposure=float(q2(financial_totals["total"])),
        average_per_contract=float(q2(financial_totals["total"] / D(len(contracts)))),
        closure_difference=0.0,
        funding_rate=float(FUNDING_RATE),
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
    contracts=[dict(
        contract_id=c["contract_id"], channel=c["channel"], channel_type=c["channel_type"],
        region=c["region"], category=c["category"],
        settlement_grade=c["settlement_grade"], deduction_grade=c["deduction_grade"],
        exclusivity_grade=c["exclusivity_grade"], breach_grade=c["breach_grade"],
        overall_grade=c["overall_grade"], deviation_count=c["deviation_count"],
        blocking_dim_count=c["blocking_dim_count"], sign_action=c["sign_action"],
        settlement_diff=c["settlement_diff"], deduction_diff=float(c["deduction_diff"]),
        excl_month_diff=c["excl_month_diff"], notice_diff=c["notice_diff"],
        deduction_exposure=float(c["deduction_exposure"]), settlement_cost=float(c["settlement_cost"]),
        cap_exposure=float(c["cap_exposure"]), total_exposure=float(c["total_exposure"]),
        sla_days=c["sla_days"], remediation_due=c["remediation_due"].isoformat() if c["remediation_due"] else "不适用",
    ) for c in contracts],
    assertions=dict(
        total_is_36=len(contracts) == TOTAL_CONTRACTS,
        overall_grade_closure=sum(overall_counts.values()) == len(contracts),
        overall_counts_match_plan=overall_counts == {"一致": 12, "轻微": 10, "重大": 8, "阻断": 6},
        settlement_closure=sum(settlement_counts.values()) == len(contracts),
        deduction_closure=sum(deduction_counts.values()) == len(contracts),
        exclusivity_closure=sum(exclusivity_counts.values()) == len(contracts),
        breach_closure=sum(breach_counts.values()) == len(contracts),
        every_overall_grade_has_case=all(overall_counts[g] > 0 for g in GRADES),
        blocking_cases_present=overall_counts["阻断"] == 6,
        all_dimensions_have_blocking_cases=all(blocking_dim_counts[k] > 0 for k in ["账期", "扣点", "独家", "违约"]),
        deviation_item_closure=dimension_hit_items == sum(c["deviation_count"] for c in contracts),
        action_counts_match_grades=action_counts == {"按审批签订": 12, "校正后签订": 10, "退回修改复核": 8, "签订阻断": 6},
        evidence_item_closure=len(evidence_rows) == len(contracts) * 4,
        financial_closure=q2(financial_totals["deduction"] + financial_totals["settlement"] + financial_totals["breach"]) == q2(financial_totals["total"]),
        countifs_review_difference_zero=len(contracts) == countifs_closure,
        dates_before_review=all(c["draft_date"] < REVIEW_DATE for c in contracts),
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
    "total": len(contracts), "grades": dict(overall_counts), "dimension_hits": hit_counts,
    "deviation_items": dimension_hit_items, "blocking_ids": blocking_ids,
    "risk_wan": float(q2(financial_totals["total"])), "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
